"""Pruebas de informes de evolución de producción mensual y carga de trabajo de recursos."""

from __future__ import annotations

import csv
from datetime import datetime
from pathlib import Path
from typing import Any

import formualizer as fz
import pytest

from msproject_mcp.project_adapter import (
    PJ_RESOURCE_TS_ACTUAL_WORK,
    PJ_RESOURCE_TS_COST,
    PJ_RESOURCE_TS_WORK,
    PJ_RESOURCE_TS_WORK_AVAILABILITY,
    PJ_TASK_TS_ACTUAL_COST,
    PJ_TASK_TS_ACTUAL_WORK,
    PJ_TASK_TS_BASELINE_COST,
    PJ_TASK_TS_BCWP,
    PJ_TASK_TS_COST,
    PJ_TASK_TS_WORK,
    PJ_TIMESCALE_MONTHS,
    DesktopCOMAdapter,
    ProjectOnlineConfig,
    ProjectOnlineCSOMAdapter,
    ResourceNotFoundError,
)
from msproject_mcp.server import (
    consultar_carga_trabajo_recursos,
    consultar_detalle_asignaciones_recurso,
    generar_informe_evolucion_produccion_mensual,
    obtener_carga_recursos_recurso,
    obtener_informe_produccion_mensual_recurso,
    set_project_adapter,
)
from tests.conftest import (
    FakeCOMApplication,
    FakeCOMAssignment,
    FakeCOMProject,
    FakeCOMResource,
    FakeCOMTask,
    FakeTimeScaleValue,
)


def test_monthly_production_timescale_com_and_ev_fallback() -> None:
    """Verifica extracción COM TimeScaleData (incluidos '' vacíos y fallback BCWP=0)."""
    summary_task = FakeCOMTask(
        ID=0,
        UniqueID=0,
        Name="Resumen Proyecto",
        Summary=True,
        timescale_map={
            (PJ_TASK_TS_COST, PJ_TIMESCALE_MONTHS): [
                FakeTimeScaleValue(datetime(2026, 6, 1), datetime(2026, 6, 30), 100000.0),
                FakeTimeScaleValue(datetime(2026, 7, 1), datetime(2026, 7, 31), ""),
                FakeTimeScaleValue(datetime(2026, 8, 1), datetime(2026, 8, 31), 50000.0),
            ],
            (PJ_TASK_TS_BASELINE_COST, PJ_TIMESCALE_MONTHS): [
                FakeTimeScaleValue(datetime(2026, 6, 1), datetime(2026, 6, 30), 95000.0),
                FakeTimeScaleValue(datetime(2026, 7, 1), datetime(2026, 7, 31), 0.0),
                FakeTimeScaleValue(datetime(2026, 8, 1), datetime(2026, 8, 31), 55000.0),
            ],
            (PJ_TASK_TS_ACTUAL_COST, PJ_TIMESCALE_MONTHS): [
                FakeTimeScaleValue(datetime(2026, 6, 1), datetime(2026, 6, 30), 80000.0),
                FakeTimeScaleValue(datetime(2026, 7, 1), datetime(2026, 7, 31), None),
                FakeTimeScaleValue(datetime(2026, 8, 1), datetime(2026, 8, 31), 0.0),
            ],
            # Sin Línea Base guardada -> BCWP viene a 0; debe usar % Completado de tareas
            (PJ_TASK_TS_BCWP, PJ_TIMESCALE_MONTHS): [
                FakeTimeScaleValue(datetime(2026, 6, 1), datetime(2026, 6, 30), 0.0),
                FakeTimeScaleValue(datetime(2026, 7, 1), datetime(2026, 7, 31), 0.0),
                FakeTimeScaleValue(datetime(2026, 8, 1), datetime(2026, 8, 31), 0.0),
            ],
            (PJ_TASK_TS_WORK, PJ_TIMESCALE_MONTHS): [
                FakeTimeScaleValue(datetime(2026, 6, 1), datetime(2026, 6, 30), 6000.0),  # 100h
                FakeTimeScaleValue(datetime(2026, 7, 1), datetime(2026, 7, 31), 0.0),
                FakeTimeScaleValue(datetime(2026, 8, 1), datetime(2026, 8, 31), 3000.0),  # 50h
            ],
            (PJ_TASK_TS_ACTUAL_WORK, PJ_TIMESCALE_MONTHS): [
                FakeTimeScaleValue(datetime(2026, 6, 1), datetime(2026, 6, 30), 4800.0),  # 80h
                FakeTimeScaleValue(datetime(2026, 7, 1), datetime(2026, 7, 31), 0.0),
                FakeTimeScaleValue(datetime(2026, 8, 1), datetime(2026, 8, 31), 0.0),
            ],
        },
    )
    t1 = FakeCOMTask(
        ID=1,
        UniqueID=11,
        Name="Movimiento de tierras",
        PercentComplete=80.0,
        Cost=100000.0,
        Start="2026-06-01T08:00:00",
        Finish="2026-06-30T17:00:00",
    )
    t2 = FakeCOMTask(
        ID=2,
        UniqueID=12,
        Name="Pavimentación",
        PercentComplete=0.0,
        Cost=50000.0,
        Start="2026-08-01T08:00:00",
        Finish="2026-08-31T17:00:00",
    )
    proj = FakeCOMProject(
        name="Obra_TimeScale.mpp",
        tasks=[t1, t2],
        project_summary_task=summary_task,
    )
    app = FakeCOMApplication(active_project=proj)

    adapter = DesktopCOMAdapter(com_loader=lambda: app)
    report = adapter.get_monthly_production_report(fecha_inicio="2026-06", fecha_fin="2026-08")

    assert report.data_source == "timescale_com"
    assert report.total_months == 3
    assert report.total_planned_cost == pytest.approx(150000.0)
    assert report.total_baseline_cost == pytest.approx(150000.0)
    assert report.total_earned_value == pytest.approx(80000.0)
    assert report.total_actual_cost == pytest.approx(80000.0)
    assert report.total_planned_work_hours == pytest.approx(150.0)
    assert report.total_actual_work_hours == pytest.approx(80.0)
    assert report.peak_production_month == "2026-06"
    assert report.peak_production_amount == pytest.approx(100000.0)

    jun, jul, aug = report.months
    assert jun.planned_cost == pytest.approx(100000.0)
    assert jun.earned_value == pytest.approx(80000.0)
    assert jun.spi_cumulative == pytest.approx(0.8)
    assert jul.planned_cost == pytest.approx(0.0)
    assert aug.cumulative_planned_cost == pytest.approx(150000.0)
    assert aug.cumulative_planned_pct == pytest.approx(100.0)


def test_monthly_production_proration_chapter_scope_and_exports(
    sample_com_app: FakeCOMApplication,
    tmp_path: Path,
) -> None:
    """Prueba prorrateo calendario, filtro por capitulo_id y exportación xlsx/csv/md."""
    set_project_adapter(DesktopCOMAdapter(com_loader=lambda: sample_com_app))
    try:
        # Capítulo ID=1 incluye tareas 2 (1772.55, 100%) y 3 (169321.86, 50%), excluye tarea 4
        xlsx_target = tmp_path / "curva_s.xlsx"
        res_cap = generar_informe_evolucion_produccion_mensual(
            capitulo_id=1,
            incluir_desglose_tareas=True,
            formato_exportacion="xlsx",
            ruta_archivo_salida=str(xlsx_target),
        )
        assert res_cap["status"] == "ok"
        assert res_cap["data_source"] == "calendar_prorated"
        assert res_cap["scope_chapter_id"] == 1
        assert res_cap["scope_chapter_name"] == "Fase 01 - Demoliciones"
        assert res_cap["total_planned_cost"] == pytest.approx(1772.55 + 169321.86)
        expected_ev = round(1772.55 + 169321.86 * 0.5, 2)
        assert res_cap["total_earned_value"] == pytest.approx(expected_ev)
        assert len(res_cap["months"]) == 1
        assert res_cap["months"][0]["active_tasks_count"] == 2
        assert len(res_cap["months"][0]["active_tasks"]) == 2
        assert xlsx_target.exists()

        # Verifica con formualizer que el .xlsx exportado tiene fórmulas reales válidas
        wb = fz.load_workbook(str(xlsx_target))
        wb.recalc()
        assert wb.evaluate_cell("Produccion_Mensual", 7, 4) == pytest.approx(171094.41)
        assert wb.evaluate_cell("Produccion_Mensual", 6, 7) == pytest.approx(100.0)

        # Exportar proyecto completo a CSV y Markdown
        csv_target = tmp_path / "curva_s.csv"
        md_target = tmp_path / "curva_s.md"
        res_csv = generar_informe_evolucion_produccion_mensual(
            formato_exportacion="csv",
            ruta_archivo_salida=str(csv_target),
        )
        res_md = generar_informe_evolucion_produccion_mensual(
            formato_exportacion="markdown",
            ruta_archivo_salida=str(md_target),
        )
        assert res_csv["status"] == "ok" and res_csv["total_months"] == 2
        assert res_md["status"] == "ok" and md_target.exists()

        with csv_target.open("r", encoding="utf-8-sig") as fh:
            rows = list(csv.reader(fh, delimiter=";"))
        assert len(rows) == 3  # Cabecera + junio + julio
        assert rows[1][0] == "2026-06"
        assert rows[2][0] == "2026-07"
        assert "Evolución de Producción Mensual" in md_target.read_text(encoding="utf-8")

        # Recurso estático project://produccion/mensual
        resource_payload = obtener_informe_produccion_mensual_recurso()
        assert '"total_months": 2' in resource_payload
    finally:
        set_project_adapter(None)


def test_resource_workload_filters_and_material_com_1101_safety(
    sample_com_app: FakeCOMApplication,
) -> None:
    """Verifica carga de trabajo, detección de sobreasignación y seguridad ante error COM 1101."""
    set_project_adapter(DesktopCOMAdapter(com_loader=lambda: sample_com_app))
    try:
        # 1. Solo recursos de trabajo (excluye Material; incluye Jefe de Obra sobreasignado y Topógrafo)
        res_work = consultar_carga_trabajo_recursos(
            tipo_recurso="trabajo",
            escala_temporal="mensual",
        )
        assert res_work["status"] == "ok"
        assert res_work["total_resources_evaluated"] == 2
        assert res_work["overallocated_resources_count"] == 1
        assert res_work["total_work_hours"] == pytest.approx(260.0)
        assert res_work["total_overtime_work_hours"] == pytest.approx(8.0)

        jefe = res_work["resources"][0]
        assert jefe["name"] == "Jefe de Obra"
        assert jefe["overallocated"] is True
        assert jefe["overallocated_periods_count"] == 1
        assert jefe["timephased_workload"][0]["period"] == "2026-06"
        assert jefe["timephased_workload"][0]["overallocated_in_period"] is True
        assert jefe["timephased_workload"][0]["utilization_pct"] > 100.0

        # 2. Filtro solo_sobreasignados=True
        res_over = consultar_carga_trabajo_recursos(solo_sobreasignados=True)
        assert res_over["total_resources_evaluated"] == 1
        assert res_over["resources"][0]["id"] == 1

        # 3. Filtro tipo_recurso="todos" (debe incluir Hormigón HA-25 sin fallar en MaxUnits error 1101)
        res_all = consultar_carga_trabajo_recursos(tipo_recurso="todos", escala_temporal="semanal")
        assert res_all["total_resources_evaluated"] == 3
        material = [r for r in res_all["resources"] if r["resource_type"] == "material"][0]
        assert material["name"] == "Hormigón HA-25"
        assert material["overallocated"] is False
        assert material["cost"] == pytest.approx(89321.86)

        # 4. Filtro por grupo insensible a acentos/mayúsculas
        res_grp = consultar_carga_trabajo_recursos(grupo="topografia")
        assert res_grp["total_resources_evaluated"] == 1
        assert res_grp["resources"][0]["name"] == "Topógrafo"

        # 5. Recurso estático project://recursos/carga
        res_uri_json = obtener_carga_recursos_recurso()
        assert '"overallocated_resources_count": 1' in res_uri_json
    finally:
        set_project_adapter(None)


def test_resource_assignments_detail_and_timescale_resource(
    sample_com_app: FakeCOMApplication,
) -> None:
    """Verifica consulta detallada por ID/nombre, tareas pendientes y ResourceNotFound."""
    set_project_adapter(DesktopCOMAdapter(com_loader=lambda: sample_com_app))
    try:
        # Búsqueda por nombre sin acento y filtro solo_tareas_pendientes=True
        detail = consultar_detalle_asignaciones_recurso(
            nombre_recurso="jefe de obra",
            escala_temporal="mensual",
            solo_tareas_pendientes=True,
        )
        assert detail["status"] == "ok"
        assert detail["resource"]["id"] == 1
        # Tarea 2 está al 100% -> solo queda la tarea 3 pendiente
        assert len(detail["assignments"]) == 1
        assert detail["assignments"][0]["task_id"] == 3
        assert len(detail["overallocated_periods"]) == 1
        assert set(detail["overallocated_periods"][0]["concurrent_tasks"]) == {
            "Desmontaje de señal vertical",
            "Excavación en cajeado",
        }

        # Error controlado cuando no existe el recurso
        missing = consultar_detalle_asignaciones_recurso(recurso_id=999)
        assert missing["status"] == "error"
        assert missing["error_code"] == "resource_not_found"
    finally:
        set_project_adapter(None)


def test_resource_timescale_com_integration() -> None:
    """Verifica lectura directa de Resource.TimeScaleData cuando el objeto COM lo expone."""
    asg = FakeCOMAssignment(
        UniqueID=7001,
        TaskID=1,
        TaskName="Pilotaje estribo",
        ResourceID=1,
        ResourceName="Pilotadora",
        Units=1.0,
        Work=12000.0,  # 200h
        ActualWork=3000.0,  # 50h
        Cost=45000.0,
        Start="2026-06-01T08:00:00",
        Finish="2026-06-30T17:00:00",
    )
    res = FakeCOMResource(
        ID=1,
        UniqueID=701,
        Name="Pilotadora",
        Type=0,
        MaxUnits=1.0,
        PeakUnits=1.25,
        Overallocated=True,
        Work=12000.0,
        ActualWork=3000.0,
        Cost=45000.0,
        Assignments=[asg],
        timescale_map={
            (PJ_RESOURCE_TS_WORK, PJ_TIMESCALE_MONTHS): [
                FakeTimeScaleValue(datetime(2026, 6, 1), datetime(2026, 6, 30), 12000.0)
            ],
            (PJ_RESOURCE_TS_ACTUAL_WORK, PJ_TIMESCALE_MONTHS): [
                FakeTimeScaleValue(datetime(2026, 6, 1), datetime(2026, 6, 30), 3000.0)
            ],
            (PJ_RESOURCE_TS_COST, PJ_TIMESCALE_MONTHS): [
                FakeTimeScaleValue(datetime(2026, 6, 1), datetime(2026, 6, 30), 45000.0)
            ],
            (PJ_RESOURCE_TS_WORK_AVAILABILITY, PJ_TIMESCALE_MONTHS): [
                FakeTimeScaleValue(datetime(2026, 6, 1), datetime(2026, 6, 30), 10560.0)  # 176h
            ],
        },
    )
    proj = FakeCOMProject(resources=[res], start="2026-06-01T08:00:00", finish="2026-06-30T17:00:00")
    adapter = DesktopCOMAdapter(com_loader=lambda: FakeCOMApplication(proj))

    report = adapter.get_resource_assignments_detail(recurso_id=1, escala_temporal="mensual")
    pt = report.resource.timephased_workload[0]
    assert pt.work_hours == pytest.approx(200.0)
    assert pt.actual_work_hours == pytest.approx(50.0)
    assert pt.available_capacity_hours == pytest.approx(176.0)
    assert pt.overallocated_in_period is True
    assert pt.concurrent_tasks == ["Pilotaje estribo"]


def test_project_online_csom_production_and_resources() -> None:
    """Verifica informes de producción mensual y carga de recursos en ProjectOnlineCSOMAdapter."""

    def fake_transport(
        method: str,
        url: str,
        headers: dict[str, str],
        payload: dict[str, Any] | None,
    ) -> tuple[int, dict[str, Any]]:
        if url.endswith("Projects('proj-cloud')"):
            return 200, {"d": {"Name": "Tramo Metro Sur"}}
        if url.endswith("/Tasks"):
            return 200, {
                "d": {
                    "results": [
                        {
                            "Id": "t-1",
                            "TaskIndex": 1,
                            "Name": "Excavación",
                            "Start": "2026-06-01T08:00:00",
                            "Finish": "2026-07-31T17:00:00",
                            "Cost": 100000.0,
                            "BaselineCost": 95000.0,
                            "ActualCost": 45000.0,
                            "PercentComplete": 50.0,
                            "Work": "200h",
                            "ActualWork": "100h",
                            "IsSummary": False,
                            "IsCritical": True,
                        }
                    ]
                }
            }
        if url.endswith("/Resources"):
            return 200, {
                "d": {
                    "results": [
                        {
                            "Id": "r-1",
                            "ResourceIndex": 1,
                            "Name": "Retroexcavadora",
                            "ResourceType": 0,
                            "Group": "Maquinaria",
                            "MaximumCapacity": 1.0,
                            "Work": "200h",
                            "ActualWork": "100h",
                            "Cost": 20000.0,
                            "IsOverallocated": False,
                        }
                    ]
                }
            }
        if url.endswith("/Assignments"):
            return 200, {
                "d": {
                    "results": [
                        {
                            "Id": "a-1",
                            "TaskId": "t-1",
                            "ResourceId": "r-1",
                            "Work": "200h",
                            "ActualWork": "100h",
                            "Cost": 20000.0,
                            "ResourceCapacity": 1.0,
                        }
                    ]
                }
            }
        return 200, {"d": {"results": []}}

    adapter = ProjectOnlineCSOMAdapter(
        config=ProjectOnlineConfig(
            site_url="https://contoso.sharepoint.com/sites/pwa",
            project_id="proj-cloud",
            bearer_token="tok",
        ),
        http_transport=fake_transport,
    )

    prod = adapter.get_monthly_production_report()
    assert prod.project_name == "Tramo Metro Sur"
    assert prod.total_months == 2
    assert prod.total_planned_cost == pytest.approx(100000.0)
    assert prod.total_earned_value == pytest.approx(50000.0)

    workload = adapter.get_resource_workload()
    assert workload.total_resources_evaluated == 1
    assert workload.resources[0].work_hours == pytest.approx(200.0)

    detail = adapter.get_resource_assignments_detail(nombre_recurso="Retroexcavadora")
    assert len(detail.assignments) == 1
    assert detail.assignments[0].critical_task is True

    with pytest.raises(ResourceNotFoundError):
        adapter.get_resource_assignments_detail(recurso_id=777)
