"""Pruebas unitarias e integración para el simulador de riesgo Monte Carlo / Beta-PERT (v2.5)."""

from __future__ import annotations

from pathlib import Path
import random
import re
import shutil
import subprocess

import httpx
import pytest

from msproject_mcp import server
from msproject_mcp.dashboard_exporter import export_proposal_dashboard_html
from msproject_mcp.inspector import create_inspector_app
from msproject_mcp.proposal_store import ProposalStore
from msproject_mcp.risk_simulator import (
    _percentile_sorted,
    _sample_beta_pert,
    _sample_triangular,
    list_risk_profiles,
    simulate_proposal_monte_carlo,
)


def _synthetic_bc3_with_loe() -> str:
    """BC3 sintético de obra civil con Seguridad y Salud (hamaca LOE)."""
    return (
        "~V|TBC|FIEBDC-3/2024\\20122026|Presto|Obra Demo Riesgo||UTF-8|2|\n"
        "~K|\\2\\2\\3\\2\\2\\2\\2\\2\\EUR|6\\13\\6\\0\\21|\n"
        "~C|OBRA##||Obra Demo Riesgo|0|20122026|0|\n"
        "~C|CAP01#||Movimiento de Tierras|0|20122026|0|\n"
        "~C|CAP02#||Estructuras|0|20122026|0|\n"
        "~C|CAP03#||Firmes y Pavimentos|0|20122026|0|\n"
        "~C|CAP04#||Seguridad y Salud|0|20122026|0|\n"
        "~C|P_EXC|m3|Excavación en desmonte terreno medio|18.5|20122026|0|\n"
        "~C|P_RELL|m3|Relleno compactado con zahorra artificial|26.0|20122026|0|\n"
        "~C|P_HA|m3|Hormigón armado HA-30 en zapata y alzados|210.0|20122026|0|\n"
        "~C|P_AC|kg|Acero corrugado B-500S elaborado|1.95|20122026|0|\n"
        "~C|P_FIRM|m2|Mezcla bituminosa en caliente capa rodadura|19.5|20122026|0|\n"
        "~C|P_SYS|mes|Coordinación seguridad y salud en obra|2200.0|20122026|0|\n"
        "~D|OBRA##|CAP01#\\1\\1\\CAP02#\\1\\1\\CAP03#\\1\\1\\CAP04#\\1\\1\\|\n"
        "~D|CAP01#|P_EXC\\1\\3200\\P_RELL\\1\\1800\\|\n"
        "~D|CAP02#|P_HA\\1\\450\\P_AC\\1\\36000\\|\n"
        "~D|CAP03#|P_FIRM\\1\\5500\\|\n"
        "~D|CAP04#|P_SYS\\1\\5\\|\n"
    )


@pytest.fixture()
def isolated_store(tmp_path: Path):
    store = ProposalStore(persist_dir=tmp_path / "propuestas")
    server.set_proposal_store(store)
    server.set_excel_engine(None)
    server.set_project_adapter(None)
    try:
        yield tmp_path, store
    finally:
        server.set_proposal_store(None)
        server.set_excel_engine(None)
        server.set_project_adapter(None)


def test_beta_pert_and_triangular_samplers_and_reproducibility() -> None:
    profiles = list_risk_profiles()
    assert {p["id"] for p in profiles} == {"bajo", "medio", "alto", "personalizado"}

    rng1 = random.Random(123)
    pert_vals = [_sample_beta_pert(rng1, 8.0, 10.0, 18.0, lam=4.0) for _ in range(4000)]
    assert min(pert_vals) >= 8.0
    assert max(pert_vals) <= 18.0
    # Media teórica PERT = (O + 4M + P) / 6 = (8 + 40 + 18) / 6 = 11.0
    assert abs((sum(pert_vals) / len(pert_vals)) - 11.0) < 0.15

    rng2 = random.Random(123)
    pert_vals_rep = [_sample_beta_pert(rng2, 8.0, 10.0, 18.0, lam=4.0) for _ in range(4000)]
    assert pert_vals == pert_vals_rep

    rng3 = random.Random(7)
    tri_vals = [_sample_triangular(rng3, 5.0, 10.0, 20.0) for _ in range(4000)]
    assert min(tri_vals) >= 5.0
    assert max(tri_vals) <= 20.0
    # Media teórica Triangular = (O + M + P) / 3 = 11.67
    assert abs((sum(tri_vals) / len(tri_vals)) - (35.0 / 3.0)) < 0.2

    s_pert = sorted(pert_vals)
    p10, p50, p80, p90, p95 = (_percentile_sorted(s_pert, q) for q in (10, 50, 80, 90, 95))
    assert p10 <= p50 <= p80 <= p90 <= p95


def test_merge_bias_and_subcritical_threat_detection() -> None:
    # Dos ramas paralelas que convergen en HITO-FIN: A=50d (crítica) y B=48d (casi crítica, holgura=2d)
    prop = {
        "propuesta_id": "PROP-MERGE",
        "version": 1,
        "fecha_inicio_referencia": "2027-01-11",
        "config": {"modo_red": "constructiva", "vincular_elementos_secuencialmente": False},
        "plan": {
            "elementos": [
                {"orden": 1, "codigo_elemento": "A", "nombre_tarea": "Rama A", "lot_code": "LOTE-EST", "duracion_dias": 50.0, "bac_coste_con_ci": 100000.0},
                {"orden": 2, "codigo_elemento": "B", "nombre_tarea": "Rama B", "lot_code": "LOTE-EST", "duracion_dias": 48.0, "bac_coste_con_ci": 90000.0},
            ],
            "nodos_wbs": [
                {"code": "OBRA", "name": "Proyecto Paralelo", "task_type": "resumen", "relative_level": 0, "duration_days": 0.0, "cost": 190000.0, "predecessor_codes": []},
                {"code": "A", "name": "Rama A", "task_type": "normal", "relative_level": 1, "duration_days": 50.0, "cost": 100000.0, "predecessor_codes": []},
                {"code": "B", "name": "Rama B", "task_type": "normal", "relative_level": 1, "duration_days": 48.0, "cost": 90000.0, "predecessor_codes": []},
                {"code": "HITO", "name": "Fin Obra", "task_type": "hito", "relative_level": 1, "duration_days": 0.0, "cost": 0.0, "predecessor_codes": ["A:FC", "B:FC"]},
            ],
        },
    }
    res = simulate_proposal_monte_carlo(
        prop,
        config_override={
            "perfil_incertidumbre": "personalizado",
            "distribucion": "pert",
            "iteraciones": 2000,
            "semilla": 42,
            "factor_optimista_plazo": 0.85,
            "factor_mas_probable_plazo": 1.00,
            "factor_pesimista_plazo": 1.35,
        },
    )
    assert res["status"] == "ok"
    p = res["plazo"]
    assert p["determinista_dias"] == 50.0
    assert p["p10_dias"] <= p["p50_dias"] <= p["p80_dias"] <= p["p90_dias"] <= p["p95_dias"]
    # Merge bias: la envolvente max(A, B) empuja P50 significativamente por encima del determinista 50d
    assert p["p50_dias"] > p["determinista_dias"] + 2.0

    amz_codes = {a["codigo_elemento"] for a in res["amenazas_subcriticas"]}
    assert "B" in amz_codes
    b_item = next(e for e in res["elementos_riesgo"] if e["codigo_elemento"] == "B")
    assert not b_item["critica_determinista"]
    assert b_item["indice_criticidad_pct"] >= 20.0


def test_loe_hammock_handling_deterministic_identity_and_calendar_targets(
    isolated_store: tuple[Path, ProposalStore],
    tmp_path: Path,
) -> None:
    bc3 = tmp_path / "obra_riesgo.bc3"
    bc3.write_text(_synthetic_bc3_with_loe(), encoding="utf-8")

    created = server.proponer_elementos_ejecucion(
        ruta_bc3=str(bc3),
        criterio_condensacion="subcapitulos",
        modo_red="constructiva",
    )
    assert created["status"] == "ok"
    pid = created["propuesta_id"]
    store = isolated_store[1]
    snap = store.get_proposal_snapshot(pid)
    assert snap is not None

    # 1) Identidad determinista exacta cuando factores = 1.0 / 1.0 / 1.0
    det_mc = simulate_proposal_monte_carlo(
        snap,
        config_override={
            "perfil_incertidumbre": "personalizado",
            "iteraciones": 300,
            "coste_indirecto_diario_extra_eur": 0.0,
            "factor_optimista_plazo": 1.0,
            "factor_mas_probable_plazo": 1.0,
            "factor_pesimista_plazo": 1.0,
            "factor_optimista_coste": 1.0,
            "factor_mas_probable_coste": 1.0,
            "factor_pesimista_coste": 1.0,
        },
        fecha_inicio="2027-01-11",
    )
    assert det_mc["status"] == "ok"
    assert abs(det_mc["plazo"]["p50_dias"] - det_mc["plazo"]["determinista_dias"]) < 0.05
    assert abs(det_mc["plazo"]["p90_dias"] - det_mc["plazo"]["determinista_dias"]) < 0.05
    assert abs(det_mc["coste"]["p80_eur"] - det_mc["coste"]["bac_determinista_eur"]) < 0.5

    # 2) Hamaca LOE (Seguridad y Salud): excluida de tornado_plazo pero presente y con coste escalado
    store.configurar_calendario(
        propuesta_id=pid,
        calendario_config={"perfil": "es_madrid", "incluir_puentes_convenio": True},
        fecha_inicio_referencia="2027-03-22",
    )
    snap_cal = store.get_proposal_snapshot(pid)
    assert snap_cal is not None
    mc = simulate_proposal_monte_carlo(
        snap_cal,
        config_override={
            "perfil_incertidumbre": "alto",
            "iteraciones": 1000,
            "semilla": 99,
            "fecha_objetivo": "2027-06-30",
            "presupuesto_objetivo_eur": round(det_mc["coste"]["bac_determinista_eur"] * 1.10, 2),
        },
        fecha_inicio="2027-03-22",
    )
    assert mc["status"] == "ok"
    assert mc["calendario_perfil"] == "es_madrid"
    loe_items = [e for e in mc["elementos_riesgo"] if e["es_hamaca_loe"]]
    assert loe_items, "Debe detectarse al menos la hamaca LOE de Seguridad y Salud"
    tornado_codes = {t["codigo_elemento"] for t in mc["tornado_plazo"]}
    for loe in loe_items:
        assert loe["codigo_elemento"] not in tornado_codes
    # El coste de la hamaca LOE tiene correlación positiva con el coste/plazo por escalado T_sim/T_base
    assert any(loe["correlacion_coste"] > 0.0 for loe in loe_items if loe["bac_eur"] > 0)

    # Fechas reales monotónicas con calendario autonómico + evaluación de objetivos
    assert mc["plazo"]["fecha_fin_p50"] <= mc["plazo"]["fecha_fin_p80"] <= mc["plazo"]["fecha_fin_p90"]
    assert mc["plazo"]["probabilidad_cumplir_objetivo_pct"] is not None
    assert 0.0 <= mc["plazo"]["probabilidad_cumplir_objetivo_pct"] <= 100.0
    assert mc["coste"]["probabilidad_cumplir_objetivo_pct"] is not None
    assert 0.0 <= mc["coste"]["probabilidad_cumplir_objetivo_pct"] <= 100.0

    # Verificar que en Madrid Semana Santa (25-26 mar 2027) empuja la fecha frente a estándar
    mc_std = simulate_proposal_monte_carlo(
        {**snap_cal, "calendario_config": {"perfil": "estandar_sin_festivos"}},
        config_override={"perfil_incertidumbre": "alto", "iteraciones": 1000, "semilla": 99},
        fecha_inicio="2027-03-22",
    )
    assert mc["plazo"]["fecha_fin_p80"] > mc_std["plazo"]["fecha_fin_p80"]


@pytest.mark.anyio
async def test_mcp_tools_http_endpoints_and_offline_dashboard_risk_integration(
    isolated_store: tuple[Path, ProposalStore],
    tmp_path: Path,
) -> None:
    # Invariante estricta: exactamente 26 herramientas MCP
    tools = await server.mcp.list_tools()
    assert len(tools) == 26

    bc3 = tmp_path / "obra_api_riesgo.bc3"
    bc3.write_text(_synthetic_bc3_with_loe(), encoding="utf-8")
    created = server.proponer_elementos_ejecucion(
        ruta_bc3=str(bc3),
        criterio_condensacion="subcapitulos",
        modo_red="constructiva",
    )
    assert created["status"] == "ok"
    pid = created["propuesta_id"]
    first_code = created["elementos_vista_previa"][0]["codigo_elemento"]

    # MCP editar_propuesta_elementos configurar_riesgo + override + deshacer
    cfg_res = server.editar_propuesta_elementos(
        propuesta_id=pid,
        accion="configurar_riesgo",
        riesgo_config={
            "perfil_incertidumbre": "alto",
            "iteraciones": 600,
            "overrides_elementos": {
                first_code: {"optimista_dias": 2.0, "mas_probable_dias": 5.0, "pesimista_dias": 14.0}
            },
        },
    )
    assert cfg_res["status"] == "ok"
    assert cfg_res["riesgo_config"]["perfil_incertidumbre"] == "alto"
    assert first_code in cfg_res["riesgo_config"]["overrides_elementos"]

    sim_mcp = server.consultar_propuesta_elementos(propuesta_id=pid, simular_riesgo=True)
    assert sim_mcp["status"] == "ok"
    assert sim_mcp["config_aplicada"]["iteraciones"] == 600
    assert sim_mcp["plazo"]["p80_dias"] >= sim_mcp["plazo"]["p50_dias"]

    audit_mcp = server.auditar_propuesta_elementos(
        propuesta_id=pid,
        simular_monte_carlo=True,
        iteraciones_mc=400,
        perfil_incertidumbre="bajo",
    )
    assert audit_mcp["status"] == "ok"
    assert "simulacion_monte_carlo" in audit_mcp
    assert audit_mcp["simulacion_monte_carlo"]["config_aplicada"]["perfil_incertidumbre"] == "bajo"

    undo_res = server.editar_propuesta_elementos(propuesta_id=pid, accion="deshacer")
    assert undo_res["status"] == "ok"
    assert undo_res["riesgo_config"]["perfil_incertidumbre"] == "medio"
    assert first_code not in undo_res["riesgo_config"]["overrides_elementos"]

    # Endpoints HTTP del Inspector
    app = create_inspector_app()
    transport = httpx.ASGITransport(app=app)
    async with httpx.AsyncClient(transport=transport, base_url="http://testserver") as client:
        r_prof = await client.get("/api/propuesta/riesgo/perfiles")
        assert r_prof.status_code == 200
        assert len(r_prof.json()["perfiles"]) == 4

        r_cfg = await client.post(
            "/api/propuesta/riesgo/configurar",
            json={
                "propuesta_id": pid,
                "riesgo_config": {"perfil_incertidumbre": "medio", "iteraciones": 500},
            },
        )
        assert r_cfg.status_code == 200
        assert r_cfg.json()["riesgo_config"]["iteraciones"] == 500

        r_sim = await client.post(
            "/api/propuesta/riesgo/simular",
            json={"propuesta_id": pid, "fecha_inicio": "2027-01-11", "persistir": True},
        )
        assert r_sim.status_code == 200
        sim_json = r_sim.json()
        assert sim_json["status"] == "ok"
        assert sim_json["plazo"]["histograma"]
        assert sim_json["coste"]["histograma"]

        # Dashboard HTML offline debe reutilizar riesgo_mc y mantener 0 URLs externas
        store = isolated_store[1]
        html_doc, meta = export_proposal_dashboard_html(store, pid, fecha_inicio="2027-01-11")
        assert meta["propuesta_id"] == pid
        assert "Riesgo de Plazo y Coste" in html_doc
        assert "Tornado de Sensibilidad" in html_doc
        assert "http://" not in html_doc
        assert "https://" not in html_doc

        m_script = re.search(r"<script>([\s\S]*?)</script>", html_doc)
        assert m_script is not None
        if shutil.which("node"):
            js_tmp = tmp_path / "dash_mc_check.js"
            js_tmp.write_text(m_script.group(1), encoding="utf-8")
            proc = subprocess.run(
                ["node", "--check", str(js_tmp)],
                capture_output=True,
                text=True,
                check=False,
            )
            assert proc.returncode == 0, f"node --check falló en Dashboard con riesgo_mc: {proc.stderr}"
