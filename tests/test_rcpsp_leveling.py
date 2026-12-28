"""Pruebas unitarias e integración para nivelación avanzada RCPSP con límite duro de capacidad (v2.6)."""

from __future__ import annotations

from pathlib import Path
import re
import shutil
import subprocess

import httpx
import pytest

from msproject_mcp import server, summarize_tool_result
from msproject_mcp.dashboard_exporter import export_proposal_dashboard_html
from msproject_mcp.inspector import create_inspector_app
from msproject_mcp.proposal_store import ProposalStore
from msproject_mcp.resource_planner import list_rcpsp_priority_rules


def _bc3_four_fronts_plus_loe() -> str:
    """BC3 sintético con 4 frentes de explanación paralelos y 2 partidas de Seguridad y Salud (LOE)."""
    return (
        "~V|TBC|FIEBDC-3/2024|DemoRCPSP|Obra RCPSP Multi-Frente||UTF-8|2|\n"
        "~K|\\2\\2\\3\\2\\2\\2\\2\\2\\EUR|6\\0\\0\\0\\21|\n"
        "~C|OBRA##||Obra RCPSP Multi-Frente|0||0|\n"
        "~C|CAP01#||Explanación y Tierras|0||0|\n"
        "~C|S1#||Desmonte Frente 1|0||0|\n"
        "~C|S2#||Desmonte Frente 2|0||0|\n"
        "~C|S3#||Desmonte Frente 3|0||0|\n"
        "~C|S4#||Desmonte Frente 4|0||0|\n"
        "~C|CAP02#||Seguridad y Salud|0||0|\n"
        "~C|S5#||Coordinación Seguridad|0||0|\n"
        "~C|S6#||Vigilancia Salud|0||0|\n"
        "~C|P1|m3|Excavación en desmonte mecánico F1|15.0||0|\n"
        "~C|P2|m3|Excavación en desmonte mecánico F2|15.0||0|\n"
        "~C|P3|m3|Excavación en desmonte mecánico F3|15.0||0|\n"
        "~C|P4|m3|Excavación en desmonte mecánico F4|15.0||0|\n"
        "~C|PS1|mes|Coordinación seguridad y salud en obra|1500.0||0|\n"
        "~C|PS2|mes|Vigilancia seguridad y salud laboral|1200.0||0|\n"
        "~D|OBRA##|CAP01#\\1\\1\\CAP02#\\1\\1\\|\n"
        "~D|CAP01#|S1#\\1\\1\\S2#\\1\\1\\S3#\\1\\1\\S4#\\1\\1\\|\n"
        "~D|CAP02#|S5#\\1\\1\\S6#\\1\\1\\|\n"
        "~D|S1#|P1\\1\\3600\\|\n"
        "~D|S2#|P2\\1\\4800\\|\n"
        "~D|S3#|P3\\1\\2400\\|\n"
        "~D|S4#|P4\\1\\3600\\|\n"
        "~D|S5#|PS1\\1\\4\\|\n"
        "~D|S6#|PS2\\1\\4\\|\n"
    )


def _bc3_single_task_apu_excess() -> str:
    """BC3 con descompuesto APU cuya demanda instantánea supera una capacidad dura baja."""
    return (
        "~V|TBC|FIEBDC-3/2024\\20122026|Presto|Obra APU RCPSP||UTF-8|2|\n"
        "~K|\\2\\2\\3\\2\\2\\2\\2\\2\\EUR|6\\0\\0\\0\\21|\n"
        "~C|OBRA##||Obra APU RCPSP|0|20122026|0|\n"
        "~C|CAP01#||Cimentaciones|0|20122026|0|\n"
        "~C|SUB01A#||Zapata Sector Único|0|20122026|0|\n"
        "~C|P_HORM|m3|Hormigón armado HA-30 en zapata|0|20122026|0|\n"
        "~C|MO_OFI|h|Oficial 1ª estructura|25.0|20122026|1|\n"
        "~C|MQ_BOM|h|Bomba hormigón|80.0|20122026|2|\n"
        "~D|OBRA##|CAP01#\\1\\1\\|\n"
        "~D|CAP01#|SUB01A#\\1\\1\\|\n"
        "~D|SUB01A#|P_HORM\\1\\180\\|\n"
        "~D|P_HORM|MO_OFI\\1\\1.8\\MQ_BOM\\1\\0.5\\|\n"
    )


@pytest.fixture()
def isolated_env(tmp_path: Path):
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


def test_rcpsp_multi_crew_parallelism_vs_naive_simulation_and_undo(
    isolated_env: tuple[Path, ProposalStore],
) -> None:
    tmp_path, store = isolated_env
    rules = list_rcpsp_priority_rules()
    assert len(rules) == 6
    assert {r["id"] for r in rules} == {
        "auto_optima",
        "holgura_minima",
        "fin_temprano",
        "mayor_trabajo",
        "mayor_bac",
        "orden_edt",
    }

    bc3_path = tmp_path / "rcpsp_four_fronts.bc3"
    bc3_path.write_text(_bc3_four_fronts_plus_loe(), encoding="utf-8")

    created = server.proponer_elementos_ejecucion(
        ruta_bc3=str(bc3_path),
        criterio_condensacion="subcapitulos",
        modo_red="ninguna",
        aplicar_criterio_ingenieril=True,
    )
    assert created["status"] == "ok"
    pid = created["propuesta_id"]
    bac_orig = created["bac_total_con_ci"]

    snap0 = store.get_proposal_snapshot(pid)
    assert snap0 is not None
    prod_els = [e for e in snap0["plan"]["elementos"] if e["lot_code"] != "LOTE-SEG"]
    loe_els = [e for e in snap0["plan"]["elementos"] if e["lot_code"] == "LOTE-SEG"]
    assert len(prod_els) == 4
    assert len(loe_els) == 2

    # Forzar 1 cuadrilla por frente productivo y configurar calendario es_madrid
    server.editar_propuesta_elementos(
        propuesta_id=pid,
        operaciones=[
            {"accion": "modificar_elemento", "codigo_elemento": e["codigo_elemento"], "num_equipos": 1.0}
            for e in prod_els
        ],
    )
    store.configurar_calendario(
        propuesta_id=pid,
        calendario_config={"perfil": "es_madrid", "incluir_puentes_convenio": True},
        fecha_inicio_referencia="2027-03-22",
    )

    # Identificar el recurso real asignado a los frentes productivos y limitar capacidad dura a 2.0
    r_base = server.planificar_recursos_propuesta(propuesta_id=pid, accion="consultar")
    prod_rks = [
        r["res_key"]
        for r in r_base["catalogo_recursos"]
        if r["tipo_recurso"] == "trabajo" and r["grupo"] != "Soporte LOE"
    ]
    assert prod_rks
    cap_overrides = {rk: {"unidades_maximas": 2.0} for rk in prod_rks}
    r_cfg = server.planificar_recursos_propuesta(
        propuesta_id=pid,
        accion="configurar",
        overrides_recursos=cap_overrides,
    )
    assert r_cfg["status"] == "ok"
    assert r_cfg["resumen"]["sobreasignados_count"] >= 2
    ver_before = r_cfg["version"]
    dur_before = store.get_proposal_snapshot(pid)["plan"]["duracion_estimada_red_dias"]

    # 1) Comparar contra nivelación ingenua existente (1 a 1) y deshacer
    naive = server.planificar_recursos_propuesta(
        propuesta_id=pid, accion="nivelar_sobreasignaciones"
    )
    assert naive["status"] == "ok"
    dur_naive = store.get_proposal_snapshot(pid)["plan"]["duracion_estimada_red_dias"]
    undone_naive = server.editar_propuesta_elementos(propuesta_id=pid, accion="deshacer")
    assert undone_naive["status"] == "ok"
    ver_before = undone_naive["version"]

    # 2) simular_rcpsp NO debe mutar la propuesta ni su versión
    sim_auto = server.planificar_recursos_propuesta(
        propuesta_id=pid,
        accion="simular_rcpsp",
        regla_prioridad="auto_optima",
        esquema_sgs="auto",
        excluir_recursos_loe=True,
    )
    assert sim_auto["status"] == "ok"
    assert sim_auto["simulacion_sin_aplicar"] is True
    assert sim_auto["version"] == ver_before
    rep_sim = sim_auto["nivelacion_rcpsp"]
    assert len(rep_sim["comparativa_reglas"]) == 5
    assert rep_sim["sobreasignados_despues_count"] == 0
    assert rep_sim["fecha_fin_despues"] >= rep_sim["fecha_fin_antes"]

    # Verificar que auto_optima <= cualquier regla explícita
    sim_fcfs = server.planificar_recursos_propuesta(
        propuesta_id=pid,
        accion="simular_rcpsp",
        regla_prioridad="orden_edt",
        esquema_sgs="serial",
        excluir_recursos_loe=True,
    )
    assert rep_sim["plazo_despues_dias"] <= sim_fcfs["nivelacion_rcpsp"]["plazo_despues_dias"] + 1e-3

    # La propuesta sigue sin mutar tras las simulaciones
    r_still = server.planificar_recursos_propuesta(propuesta_id=pid, accion="consultar")
    assert r_still["version"] == ver_before
    assert r_still["resumen"]["sobreasignados_count"] >= 2

    # 3) nivelar_rcpsp real: debe aprovechar los 2 carriles paralelos (~mitad que ingenua)
    lvl = server.planificar_recursos_propuesta(
        propuesta_id=pid,
        accion="nivelar_rcpsp",
        regla_prioridad="auto_optima",
        esquema_sgs="auto",
        excluir_recursos_loe=True,
    )
    assert lvl["status"] == "ok"
    assert lvl["version"] == ver_before + 1
    assert lvl["resumen"]["sobreasignados_count"] == 0
    rep_lvl = lvl["nivelacion_rcpsp"]
    assert rep_lvl["plazo_despues_dias"] < dur_naive * 0.65
    assert rep_lvl["recursos_loe_ajustados"]  # Soporte LOE ajustado en capacidad, no serializado

    # Resumen de herramienta incluye campos RCPSP
    tool_sum = summarize_tool_result("planificar_recursos_propuesta", lvl)
    assert "plazo_rcpsp=" in tool_sum
    assert "impacto_plazo_dias=" in tool_sum

    # Confirmar BAC 100% y hamacas LOE NO encadenadas entre sí
    snap_after = store.get_proposal_snapshot(pid)
    assert snap_after is not None
    assert snap_after["plan"]["bac_total_con_ci"] == pytest.approx(bac_orig, abs=0.05)
    loe_codes = {e["codigo_elemento"] for e in loe_els}
    for el in snap_after["plan"]["elementos"]:
        if el["codigo_elemento"] in loe_codes:
            for pr in el.get("predecesoras_internas") or []:
                assert pr.split(":")[0] not in loe_codes

    # 4) Un solo deshacer restaura versión, plazo y sobreasignaciones previas
    undone = server.editar_propuesta_elementos(propuesta_id=pid, accion="deshacer")
    assert undone["status"] == "ok"
    assert undone["duracion_estimada_red_dias"] == pytest.approx(dur_before, abs=0.05)
    r_back = server.planificar_recursos_propuesta(propuesta_id=pid, accion="consultar")
    assert r_back["resumen"]["sobreasignados_count"] >= 2


def test_rcpsp_single_task_capacity_capping_bank_and_apu(
    isolated_env: tuple[Path, ProposalStore],
) -> None:
    tmp_path, store = isolated_env

    # A) Banco de cuadrillas: num_equipos=6 > cap_max=3
    bc3_bank = tmp_path / "bank_cap.bc3"
    bc3_bank.write_text(_bc3_four_fronts_plus_loe(), encoding="utf-8")
    created_b = server.proponer_elementos_ejecucion(
        ruta_bc3=str(bc3_bank),
        criterio_condensacion="subcapitulos",
        modo_red="secuencial",
    )
    pid_b = created_b["propuesta_id"]
    first_prod = next(
        e for e in store.get_proposal_snapshot(pid_b)["plan"]["elementos"] if e["lot_code"] != "LOTE-SEG"
    )
    c1 = first_prod["codigo_elemento"]
    server.editar_propuesta_elementos(
        propuesta_id=pid_b,
        accion="modificar_elemento",
        codigo_elemento=c1,
        num_equipos=6.0,
    )
    dur_c1_6eq = float(
        next(
            e for e in store.get_proposal_snapshot(pid_b)["plan"]["elementos"] if e["codigo_elemento"] == c1
        )["duracion_dias"]
    )
    r_b = server.planificar_recursos_propuesta(propuesta_id=pid_b, accion="consultar")
    prod_rks = [
        r["res_key"]
        for r in r_b["catalogo_recursos"]
        if r["tipo_recurso"] == "trabajo" and r["grupo"] != "Soporte LOE"
    ]
    cap_3 = {rk: {"unidades_maximas": 3.0} for rk in prod_rks}

    # Con ajustar_cuadrillas_a_capacidad=False informa el exceso sin alterar
    blocked = server.planificar_recursos_propuesta(
        propuesta_id=pid_b,
        accion="nivelar_rcpsp",
        overrides_recursos=cap_3,
        ajustar_cuadrillas_a_capacidad=False,
    )
    assert blocked["status"] == "ok"
    assert "aviso" in blocked
    assert blocked["nivelacion_rcpsp"]["elementos_exceden_capacidad_individual"]

    # Con ajustar_cuadrillas_a_capacidad=True reduce equipos a 3.0 y resuelve sobreasignaciones
    fixed_b = server.planificar_recursos_propuesta(
        propuesta_id=pid_b,
        accion="nivelar_rcpsp",
        overrides_recursos=cap_3,
        ajustar_cuadrillas_a_capacidad=True,
    )
    assert fixed_b["status"] == "ok"
    assert fixed_b["resumen"]["sobreasignados_count"] == 0
    assert fixed_b["nivelacion_rcpsp"]["ajustes_cuadrillas_individuales"]
    snap_b = store.get_proposal_snapshot(pid_b)
    el_c1_after = next(e for e in snap_b["plan"]["elementos"] if e["codigo_elemento"] == c1)
    assert el_c1_after["duracion_dias"] == pytest.approx(dur_c1_6eq * 2.0, abs=0.1)

    # B) APU .bc3: estira duracion_fija_dias manteniendo horas y 100% BAC
    bc3_apu = tmp_path / "apu_cap.bc3"
    bc3_apu.write_text(_bc3_single_task_apu_excess(), encoding="utf-8")
    created_a = server.proponer_elementos_ejecucion(
        ruta_bc3=str(bc3_apu),
        criterio_condensacion="subcapitulos",
        modo_red="secuencial",
    )
    pid_a = created_a["propuesta_id"]
    bac_a = created_a["bac_total_con_ci"]
    r_a0 = server.planificar_recursos_propuesta(propuesta_id=pid_a, accion="consultar")
    hrs_a0 = r_a0["resumen"]["total_horas_trabajo"]
    # Forzar capacidad muy baja (0.5 ud) en los recursos APU para provocar exceso individual
    apu_ov = {
        r["res_key"]: {"unidades_maximas": 0.5}
        for r in r_a0["catalogo_recursos"]
        if r["tipo_recurso"] == "trabajo"
    }
    fixed_a = server.planificar_recursos_propuesta(
        propuesta_id=pid_a,
        accion="nivelar_rcpsp",
        overrides_recursos=apu_ov,
        ajustar_cuadrillas_a_capacidad=True,
    )
    assert fixed_a["status"] == "ok"
    assert fixed_a["resumen"]["sobreasignados_count"] == 0
    assert fixed_a["resumen"]["total_horas_trabajo"] == pytest.approx(hrs_a0, abs=0.5)
    assert fixed_a["resumen"]["bac_total_con_ci"] == pytest.approx(bac_a, abs=0.05)
    caps_a = fixed_a["nivelacion_rcpsp"]["ajustes_cuadrillas_individuales"]
    assert caps_a and caps_a[0]["tipo_ajuste"] == "duracion_apu"


@pytest.mark.anyio
async def test_rcpsp_mcp_26_invariant_inspector_and_dashboard_offline(
    isolated_env: tuple[Path, ProposalStore],
) -> None:
    tmp_path, store = isolated_env
    tools = await server.mcp.list_tools()
    assert len(tools) == 26

    bc3_path = tmp_path / "rcpsp_ui.bc3"
    bc3_path.write_text(_bc3_four_fronts_plus_loe(), encoding="utf-8")
    created = server.proponer_elementos_ejecucion(
        ruta_bc3=str(bc3_path),
        criterio_condensacion="subcapitulos",
        modo_red="ninguna",
    )
    pid = created["propuesta_id"]

    app = create_inspector_app()
    transport = httpx.ASGITransport(app=app)
    async with httpx.AsyncClient(transport=transport, base_url="http://testserver") as client:
        r_call = await client.post(
            "/api/call-tool",
            json={
                "name": "planificar_recursos_propuesta",
                "arguments": {
                    "propuesta_id": pid,
                    "accion": "nivelar_rcpsp",
                    "regla_prioridad": "auto_optima",
                    "esquema_sgs": "auto",
                },
            },
        )
        assert r_call.status_code == 200
        body = r_call.json()
        assert body["status"] == "ok"
        assert body["is_error"] is False
        out = body["output"]
        assert out["status"] == "ok"
        assert out["resumen"]["sobreasignados_count"] == 0
        assert "nivelacion_rcpsp" in out

    html_doc, meta = export_proposal_dashboard_html(store, pid, fecha_inicio="2027-01-11")
    assert meta["propuesta_id"] == pid
    assert "RCPSP" in html_doc
    assert "http://" not in html_doc
    assert "https://" not in html_doc

    m_script = re.search(r"<script>([\s\S]*?)</script>", html_doc)
    assert m_script is not None
    if shutil.which("node"):
        js_tmp = tmp_path / "dash_rcpsp_check.js"
        js_tmp.write_text(m_script.group(1), encoding="utf-8")
        proc = subprocess.run(
            ["node", "--check", str(js_tmp)],
            capture_output=True,
            text=True,
            check=False,
        )
        assert proc.returncode == 0, f"node --check falló en Dashboard RCPSP: {proc.stderr}"
