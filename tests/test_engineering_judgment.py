"""Criterio ingenieril: LOE/hamaca, banco de productividad, cuadrillas y auditor DCMA-14."""

from __future__ import annotations

from pathlib import Path

import pytest

from msproject_mcp import server
from msproject_mcp.cbs_wbs_condenser import condensar_cbs_a_elementos_ejecucion
from msproject_mcp.engineering_rules import (
    AuditTask,
    build_schedule_quality_audit_report,
    classify_loe_partida,
    compute_auto_crew_count,
    parse_predecessor_links,
    resolve_engineering_productivity,
)
from msproject_mcp.excel_engine import ExcelCalculationEngine
from msproject_mcp.project_adapter import DesktopCOMAdapter
from tests.conftest import FakeCOMApplication, FakeCOMProject, FakeCOMTask


def _plan(xlsm_path: Path, **kw):
    eng = ExcelCalculationEngine(str(xlsm_path))
    return condensar_cbs_a_elementos_ejecucion(
        excel_engine=eng,
        hoja="PBL ",
        criterio_condensacion="subcapitulos_y_lotes",
        modo_red="constructiva",
        objetivo_lineas=240,
        **kw,
    )


def test_loe_classifier_detects_rentals_and_support() -> None:
    c = classify_loe_partida("C860a0001", "mes", 189.0, "Alquiler torretas iluminación", plazo_referencia_meses=21)
    assert c.es_loe and c.tipo == "alquiler_ud_mes" and c.unidades_simultaneas_estimadas == 9.0
    assert classify_loe_partida("X", "m3", 10, "Zahorra artificial").es_loe is False
    assert classify_loe_partida("X", "pa", 1, "Seguridad y salud").es_loe is True


def test_productivity_bank_and_crews() -> None:
    fis = resolve_engineering_productivity("LOTE-EST", "m3", "Hormigón HA-30", 120.0)
    assert fis.modo_duracion == "banco_ingenieril_fisico" and fis.rendimiento_fisico == 60.0
    eur = resolve_engineering_productivity("LOTE-EST", "m3", "Hormigón macro", 5000.0)
    assert eur.modo_duracion == "banco_ingenieril_oficio_eur"
    assert compute_auto_crew_count(100.0, 44.0, 4) == 3
    assert compute_auto_crew_count(500.0, 44.0, 4) == 4
    assert compute_auto_crew_count(10.0, 44.0, 4) == 1


def test_pbl_loe_decoupling_preserves_bac_and_shrinks_duration(xlsm_path: Path) -> None:
    legacy = _plan(xlsm_path, aplicar_criterio_ingenieril=False)
    eng = _plan(xlsm_path)
    assert legacy["status"] == eng["status"] == "ok"
    assert legacy["duracion_estimada_red_dias"] > 4000
    assert eng["duracion_estimada_red_dias"] < 600
    assert eng["cobertura_presupuestaria_pct"] == pytest.approx(100.0)
    assert eng["bac_total_con_ci"] == pytest.approx(legacy["bac_total_con_ci"], abs=1.0)
    sup = eng["supuestos_ingenieriles"]
    assert sup["partidas_loe_detectadas"] >= 2
    assert sup["partidas_banco_fisico"] > 0
    assert "C860a0001" in sup["codigos_loe"]
    el = next(e for e in eng["elementos"] if "C860a0001" in e["codigos_partidas"])
    assert el["duracion_dias"] < 45 or el["partida_conductora_codigo"] != "C860a0001"


def test_plazo_objetivo_reinforces_crews(xlsm_path: Path) -> None:
    base = _plan(xlsm_path)
    target_months = max(1.0, round(base["duracion_estimada_red_dias"] / 22.0 * 0.6, 1))
    tight = _plan(xlsm_path, plazo_objetivo_meses=target_months)
    assert tight["status"] == "ok"
    assert tight["duracion_estimada_red_dias"] <= base["duracion_estimada_red_dias"]
    assert tight["supuestos_ingenieriles"]["plazo_objetivo_meses"] == target_months
    assert tight["cobertura_presupuestaria_pct"] == pytest.approx(100.0)


def test_parse_predecessors() -> None:
    assert parse_predecessor_links("3FS+2d,5CC-1d,7") == [(3, "FS", 2.0), (5, "SS", -1.0), (7, "FS", 0.0)]


def _task(i: int, name: str, **kw) -> FakeCOMTask:
    return FakeCOMTask(ID=i, UniqueID=100 + i, Name=name, Duration=kw.pop("days", 10) * 480.0, **kw)


def _pathological_project() -> FakeCOMApplication:
    t1 = _task(1, "Tablero pretensado", Cost=1000.0, Notes="x", Critical=True)
    t2 = _task(2, "Estribos y cimentación", Cost=1000.0)
    t3 = _task(3, "Alquiler torretas iluminación", Cost=500.0, Critical=True, days=300)
    t4 = _task(4, "Huérfana", Cost=10.0)
    t5 = _task(5, "Excavación", Cost=100.0, days=120)
    t1.ConstraintType = 2
    t1.Predecessors = "5FS-3d"
    t2.Predecessors = "1FS"
    t3.Predecessors = "2CF"
    proj = FakeCOMProject(name="Patológico", tasks=[t1, t2, t3, t4, t5])
    return FakeCOMApplication(active_project=proj)


def test_audit_detects_pathologies_com() -> None:
    adapter = DesktopCOMAdapter(com_loader=_pathological_project)
    rep = adapter.audit_schedule_quality()
    ind = {i.id: i for i in rep.indicadores_dcma}
    assert not ind["DCMA-02"].cumple
    assert not ind["DCMA-04"].cumple
    assert not ind["DCMA-05"].cumple
    assert not ind["DCMA-08"].cumple
    codes = {f.codigo for f in rep.hallazgos_ingenieriles}
    assert "LOE_EN_RUTA_CRITICA" in codes
    assert "SECUENCIA_TECNOLOGICA_INVERTIDA" in codes
    assert rep.indice_calidad_global < 70


def test_audit_clean_schedule_scores_higher() -> None:
    clean = [
        AuditTask(task_id=1, name="Excavación", duration_days=10, cost=100, resource_names=["Eq"], baseline_start="2026-01-01", notes="[CBS_TRACE", total_slack_days=0, start="2026-01-01", finish="2026-01-14"),
        AuditTask(task_id=2, name="Cimentación", duration_days=10, cost=100, resource_names=["Eq"], baseline_start="2026-01-01", notes="[CBS_TRACE", predecessors="1", total_slack_days=0, start="2026-01-15", finish="2026-01-28"),
        AuditTask(task_id=3, name="Firme", duration_days=10, cost=100, resource_names=["Eq"], baseline_start="2026-01-01", notes="[CBS_TRACE", predecessors="2", total_slack_days=0, start="2026-01-29", finish="2026-02-11"),
    ]
    rep = build_schedule_quality_audit_report(project_name="ok", tasks=clean)
    assert rep.indice_calidad_global >= 90
    assert not rep.hallazgos_ingenieriles


def test_audit_server_tool_json() -> None:
    server.set_project_adapter(DesktopCOMAdapter(com_loader=_pathological_project))
    try:
        payload = server.auditar_calidad_cronograma_ms_project()
    finally:
        server.set_project_adapter(None)
    assert payload["status"] == "ok"
    assert "indice_calidad_global" in payload


def test_curing_calendar_and_s_curve(xlsm_path: Path) -> None:
    base = _plan(xlsm_path, dias_curado_hormigon=0.0)
    cur = _plan(xlsm_path, dias_curado_hormigon=7.0)
    sup = cur["supuestos_ingenieriles"]
    assert sup["vinculos_con_curado"] > 0
    assert cur["duracion_estimada_red_dias"] >= base["duracion_estimada_red_dias"]
    assert any("FC+7d" in p for e in cur["elementos"] for p in e["predecesoras_internas"])

    clima = _plan(xlsm_path, factor_climatico_pct=15.0, turnos_por_dia=2.0)
    assert clima["supuestos_ingenieriles"]["calendario_efectivo"]["factor_capacidad_turnos"] == pytest.approx(1.85)
    assert clima["duracion_estimada_red_dias"] < cur["duracion_estimada_red_dias"]

    curva = sup["curva_s_mensual"]
    assert curva and curva[-1]["acumulado_pct"] == pytest.approx(100.0, abs=0.1)
    assert sum(m["coste"] for m in curva) == pytest.approx(cur["bac_total_con_ci"], rel=1e-3)
