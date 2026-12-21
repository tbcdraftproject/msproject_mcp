"""Pruebas de visualización determinista (Mini-Gantt CPM + Curva S mensual + HTML/CSV) en Propuesta BC3 → EE."""

from __future__ import annotations

import time
from pathlib import Path

import httpx
import pytest

from msproject_mcp import server
from msproject_mcp.inspector import create_inspector_app
from msproject_mcp.proposal_store import ProposalStore


def _synthetic_bc3_with_loe() -> str:
    """BC3 con capítulos paralelos/secuenciales y capítulo de Seguridad y Salud (LOE)."""
    return (
        "~V|TBC|FIEBDC-3/2024\\20122026|Presto|Obra Gantt Demo||UTF-8|2|\n"
        "~K|\\2\\2\\3\\2\\2\\2\\2\\2\\EUR|6\\13\\6\\0\\21|\n"
        "~C|OBRA##||Obra Gantt Demo|0|20122026|0|\n"
        "~C|CAP01#||Obra Civil Principal|0|20122026|0|\n"
        "~C|SUB01A#||Cimentación Estribo 1|0|20122026|0|\n"
        "~C|SUB01B#||Tablero y Drenaje|0|20122026|0|\n"
        "~C|CAP02#||Seguridad y Salud|0|20122026|0|\n"
        "~C|P_CIM|m3|Hormigón armado en zapata|180.0|20122026|0|\n"
        "~C|P_TAB|m3|Hormigón pretensado en tablero|420.0|20122026|0|\n"
        "~C|P_DREN|m|Colector de drenaje longitudinal|95.0|20122026|0|\n"
        "~C|P_SYS|mes|Coordinación seguridad y salud en obra|2500.0|20122026|0|\n"
        "~D|OBRA##|CAP01#\\1\\1\\CAP02#\\1\\1\\|\n"
        "~D|CAP01#|SUB01A#\\1\\1\\SUB01B#\\1\\1\\|\n"
        "~D|SUB01A#|P_CIM\\1\\300\\|\n"
        "~D|SUB01B#|P_TAB\\1\\250\\P_DREN\\1\\200\\|\n"
        "~D|CAP02#|P_SYS\\1\\4\\|\n"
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


@pytest.mark.parametrize("aplicar_ing", [True, False])
def test_proposal_summary_and_element_detail_include_cpm_and_scurve(
    isolated_env: tuple[Path, ProposalStore],
    aplicar_ing: bool,
) -> None:
    tmp_path, _store = isolated_env
    bc3_path = tmp_path / f"gantt_ing_{int(aplicar_ing)}.bc3"
    bc3_path.write_text(_synthetic_bc3_with_loe(), encoding="utf-8")

    created = server.proponer_elementos_ejecucion(
        ruta_bc3=str(bc3_path),
        criterio_condensacion="subcapitulos",
        modo_red="constructiva",
        aplicar_criterio_ingenieril=aplicar_ing,
    )
    assert created["status"] == "ok"
    pid = created["propuesta_id"]

    summary = server.consultar_propuesta_elementos(propuesta_id=pid, limite=100)
    assert summary["status"] == "ok"
    rows = summary["elementos_vista_previa"]
    assert len(rows) >= 2
    assert summary["total_elementos_criticos"] >= 1

    required_cpm_keys = {
        "es_dias",
        "ef_dias",
        "holgura_total_dias",
        "critica",
        "es_loe",
        "tiene_loe",
    }
    for row in rows:
        assert required_cpm_keys.issubset(row.keys())
        assert row["ef_dias"] >= row["es_dias"]

    curva_s = summary["curva_s"]
    assert curva_s["total_meses"] >= 1
    assert curva_s["mes_pico"] >= 1
    assert curva_s["ratio_pico_promedio"] > 0
    serie = curva_s["serie_mensual"]
    assert len(serie) == curva_s["total_meses"]
    assert sum(m["coste_mensual"] for m in serie) == pytest.approx(
        summary["bac_total_con_ci"], abs=0.05
    )
    assert serie[-1]["acumulado_pct"] == pytest.approx(100.0, abs=0.01)

    target_code = rows[0]["codigo_elemento"]
    detail = server.consultar_propuesta_elementos(
        propuesta_id=pid,
        codigo_elemento=target_code,
    )
    assert detail["status"] == "ok"
    assert "cpm" in detail
    for key in ("es_dias", "ef_dias", "holgura_total_dias", "critica", "es_loe"):
        assert key in detail["cpm"]


def test_editing_links_and_duration_updates_cpm_and_scurve_and_undo_restores(
    isolated_env: tuple[Path, ProposalStore],
) -> None:
    tmp_path, _store = isolated_env
    bc3_path = tmp_path / "gantt_edit.bc3"
    bc3_path.write_text(_synthetic_bc3_with_loe(), encoding="utf-8")

    created = server.proponer_elementos_ejecucion(
        ruta_bc3=str(bc3_path),
        criterio_condensacion="subcapitulos",
        modo_red="ninguna",
        aplicar_criterio_ingenieril=True,
    )
    assert created["status"] == "ok"
    pid = created["propuesta_id"]

    before = server.consultar_propuesta_elementos(propuesta_id=pid, limite=100)
    non_loe = [e for e in before["elementos_vista_previa"] if not e["es_loe"]]
    assert len(non_loe) >= 2
    first_code = non_loe[0]["codigo_elemento"]
    second_code = non_loe[1]["codigo_elemento"]

    # Fijar duraciones distintas en paralelo y luego encadenar en serie FC
    par = server.editar_propuesta_elementos(
        propuesta_id=pid,
        operaciones=[
            {
                "accion": "modificar_elemento",
                "codigo_elemento": first_code,
                "duracion_fija_dias": 22.0,
                "predecesoras_internas": [],
            },
            {
                "accion": "modificar_elemento",
                "codigo_elemento": second_code,
                "duracion_fija_dias": 10.0,
                "predecesoras_internas": [],
            },
        ],
    )
    assert par["status"] == "ok"
    par_by_code = {e["codigo_elemento"]: e for e in par["elementos_vista_previa"]}
    assert par_by_code[second_code]["es_dias"] == pytest.approx(0.0, abs=0.01)
    assert par_by_code[second_code]["holgura_total_dias"] >= 11.0
    par_curva = par["curva_s"]["serie_mensual"]

    seq = server.editar_propuesta_elementos(
        propuesta_id=pid,
        accion="modificar_elemento",
        codigo_elemento=second_code,
        predecesoras_internas=[f"{first_code}:FC"],
    )
    assert seq["status"] == "ok"
    seq_by_code = {e["codigo_elemento"]: e for e in seq["elementos_vista_previa"]}
    # Con aplicar_criterio_ingenieril=True y dias_curado_hormigon=7.0, el enlace FC tras hormigón suma +7d de curado.
    assert seq_by_code[second_code]["predecesoras_internas"] == [f"{first_code}:FC+7d"]
    assert seq_by_code[second_code]["es_dias"] == pytest.approx(29.0, abs=0.01)
    assert seq_by_code[second_code]["ef_dias"] == pytest.approx(39.0, abs=0.01)
    assert seq_by_code[second_code]["critica"] is True
    assert seq_by_code[second_code]["holgura_total_dias"] == pytest.approx(0.0, abs=0.01)
    assert seq["curva_s"]["total_meses"] >= 2
    assert seq["curva_s"]["serie_mensual"] != par_curva

    undone = server.editar_propuesta_elementos(propuesta_id=pid, accion="deshacer")
    assert undone["status"] == "ok"
    undo_by_code = {e["codigo_elemento"]: e for e in undone["elementos_vista_previa"]}
    assert undo_by_code[second_code]["es_dias"] == pytest.approx(
        par_by_code[second_code]["es_dias"], abs=0.01
    )
    assert undo_by_code[second_code]["holgura_total_dias"] == pytest.approx(
        par_by_code[second_code]["holgura_total_dias"], abs=0.01
    )
    assert undone["curva_s"]["serie_mensual"] == par_curva


def test_real_pbl_chapter_020201_cpm_scurve_and_speed(
    isolated_env: tuple[Path, ProposalStore],
) -> None:
    _tmp_path, store = isolated_env
    created = server.proponer_elementos_ejecucion(
        hoja="PBL ",
        codigo_capitulo="02.02.01",
        criterio_condensacion="subcapitulos_y_lotes",
        modo_red="constructiva",
        aplicar_criterio_ingenieril=True,
    )
    assert created["status"] == "ok"
    pid = created["propuesta_id"]
    prop = store._get_proposal(pid)
    assert prop is not None

    t0 = time.perf_counter()
    summary = store.build_proposal_summary(prop, limite_elementos=500)
    elapsed_ms = (time.perf_counter() - t0) * 1000.0

    assert elapsed_ms < 50.0, f"build_proposal_summary demasiado lento: {elapsed_ms:.1f} ms"
    assert summary["total_elementos_criticos"] >= 1
    cs = summary["curva_s"]
    assert cs["total_meses"] >= 1
    assert cs["serie_mensual"][-1]["acumulado_pct"] == pytest.approx(100.0, abs=0.01)
    assert sum(m["coste_mensual"] for m in cs["serie_mensual"]) == pytest.approx(
        summary["bac_total_con_ci"], abs=0.05
    )


@pytest.mark.asyncio
async def test_inspector_html_exposes_gantt_scurve_and_csv_controls() -> None:
    app = create_inspector_app()
    transport = httpx.ASGITransport(app=app)
    async with httpx.AsyncClient(transport=transport, base_url="http://testserver") as client:
        resp = await client.get("/")
    assert resp.status_code == 200
    html = resp.text
    for token in (
        "setProposalViewMode",
        "renderProposalGantt",
        "renderProposalSCurve",
        "propFilterOnlyCritical",
        "propRefStartDate",
        "exportProposalScheduleCsv",
    ):
        assert token in html
