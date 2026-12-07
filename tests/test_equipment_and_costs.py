"""Pruebas de extracción de equipos asociados, tarifas y desglose de costes."""

from __future__ import annotations

import json
from typing import Any

import pytest

from msproject_mcp.project_adapter import (
    DesktopCOMAdapter,
    ProjectOnlineConfig,
    ProjectOnlineCSOMAdapter,
    _format_cost_rate_table,
    _parse_rate_value,
)
from msproject_mcp.server import (
    analizar_ruta_critica,
    consultar_equipos_y_costes,
    obtener_equipos_y_costes_recurso,
    set_project_adapter,
)
from tests.conftest import (
    FakeCOMApplication,
    FakeCOMAssignment,
    FakeCOMProject,
    FakeCOMResource,
    FakeCOMTask,
)


def test_parse_rate_value_localized_formats() -> None:
    assert _parse_rate_value("1.250,50 €/día") == (1250.5, "1.250,50 €/día")
    assert _parse_rate_value("65,00 €/hora") == (65.0, "65,00 €/hora")
    assert _parse_rate_value("$80.25/hr") == (80.25, "$80.25/hr")
    assert _parse_rate_value("1,250.50 USD/day") == (1250.5, "1,250.50 USD/day")
    assert _parse_rate_value(92.5) == (92.5, None)
    assert _parse_rate_value("NA") == (None, None)
    assert _parse_rate_value("N/D") == (None, None)
    assert _parse_rate_value(None) == (None, None)

    assert _format_cost_rate_table(0) == "A"
    assert _format_cost_rate_table(1) == "B"
    assert _format_cost_rate_table(4) == "E"
    assert _format_cost_rate_table("c") == "C"
    assert _format_cost_rate_table(None) == "A"


def test_equipment_and_costs_full_project_task_chapter_and_filters(
    sample_com_project: FakeCOMProject,
) -> None:
    """Verifica desglose completo, filtros por tipo/grupo, búsqueda de tarea y errores."""
    # 1. Sobre sample_com_project: Jefe de Obra, Topógrafo y Hormigón HA-25 (Type=1 con COM 1101)
    set_project_adapter(
        DesktopCOMAdapter(com_loader=lambda: FakeCOMApplication(active_project=sample_com_project))
    )
    try:
        full = consultar_equipos_y_costes()
        assert full["status"] == "ok"
        assert full["total_tasks_evaluated"] == 3
        assert full["tasks_with_equipment_count"] == 3
        assert full["tasks_without_equipment_count"] == 0
        assert full["distinct_equipment_count"] == 3
        assert full["total_tasks_cost"] == pytest.approx(176094.41)
        assert full["total_equipment_cost"] == pytest.approx(173594.41)
        assert full["total_fixed_cost"] == pytest.approx(2500.0)
        assert full["cost_by_resource_type"]["material"] == pytest.approx(89321.86)
        assert full["cost_by_resource_type"]["trabajo"] == pytest.approx(84272.55)
        assert full["cost_by_group"]["Materiales"] == pytest.approx(89321.86)
        assert full["cost_by_group"]["Dirección Técnica"] == pytest.approx(81772.55)

        summary_by_name = {it["name"]: it for it in full["equipment_summary"]}
        assert summary_by_name["Hormigón HA-25"]["standard_rate"] == pytest.approx(105.0)
        assert summary_by_name["Hormigón HA-25"]["material_label"] == "m³"
        assert summary_by_name["Jefe de Obra"]["standard_rate_label"] == "50,00 €/hora"

        for row in full["tasks_breakdown"]:
            assert row["equipment_cost"] + row["fixed_cost"] == pytest.approx(
                row["total_task_cost"]
            )

        # Filtro por tipo_recurso='trabajo': el material filtrado de tarea 3 NO debe contarse como coste fijo
        only_work = consultar_equipos_y_costes(tipo_recurso="trabajo")
        assert only_work["distinct_equipment_count"] == 2
        assert only_work["total_equipment_cost"] == pytest.approx(84272.55)
        t3_work = next(r for r in only_work["tasks_breakdown"] if r["task_id"] == 3)
        assert t3_work["equipment_cost"] == pytest.approx(80000.0)
        assert t3_work["fixed_cost"] == pytest.approx(0.0)

        # Filtro parcial insensible a tildes y mayúsculas por grupo
        by_group = consultar_equipos_y_costes(grupo="direccion")
        assert by_group["distinct_equipment_count"] == 1
        assert by_group["equipment_summary"][0]["name"] == "Jefe de Obra"
        assert by_group["total_equipment_cost"] == pytest.approx(81772.55)

        # Búsqueda por fragmento de nombre de tarea ('cajeado') y por tarea_id
        by_name = consultar_equipos_y_costes(nombre_tarea="cajeado")
        assert by_name["scope_task_id"] == 3
        assert by_name["total_tasks_evaluated"] == 1
        assert [e["resource_name"] for e in by_name["tasks_breakdown"][0]["equipment"]] == [
            "Hormigón HA-25",
            "Jefe de Obra",
        ]

        by_chapter = consultar_equipos_y_costes(capitulo_id=1)
        assert by_chapter["scope_chapter_id"] == 1
        assert by_chapter["scope_chapter_name"] == "Fase 01 - Demoliciones"
        assert by_chapter["total_tasks_evaluated"] == 2

        only_crit = consultar_equipos_y_costes(solo_ruta_critica=True)
        assert only_crit["total_tasks_evaluated"] == 2
        assert only_crit["total_equipment_cost"] == pytest.approx(171094.41)

        ambiguous = consultar_equipos_y_costes(nombre_tarea="de")
        assert ambiguous["status"] == "error"
        assert ambiguous["error_code"] == "ambiguous_task_name"

        missing = consultar_equipos_y_costes(nombre_tarea="No existe esta tarea")
        assert missing["status"] == "error"
        assert missing["error_code"] == "task_not_found"
    finally:
        set_project_adapter(None)

    # 2. Proyecto adicional con maquinaria pesada, subcontrata (Coste), CostPerUse, OvertimeRate y tabla B
    asg_excav = FakeCOMAssignment(
        UniqueID=8001,
        TaskID=1,
        TaskName="Excavación en roca",
        ResourceID=10,
        ResourceName="Retroexcavadora 35t",
        Units=1.0,
        Work=4800.0,
        ActualWork=2400.0,
        Cost=12000.0,
        ActualCost=6000.0,
        BaselineCost=11000.0,
        CostRateTable=1,
    )
    asg_subc = FakeCOMAssignment(
        UniqueID=8002,
        TaskID=1,
        TaskName="Excavación en roca",
        ResourceID=11,
        ResourceName="Subcontrata Voladuras",
        Units=1.0,
        Work=0.0,
        Cost=5000.0,
        ActualCost=5000.0,
        BaselineCost=4500.0,
        CostRateTable="B",
    )
    rich_proj = FakeCOMProject(
        name="Obra_Equipos_Maquinaria.mpp",
        tasks=[
            FakeCOMTask(
                ID=1,
                UniqueID=901,
                Name="Excavación en roca",
                Duration=4800.0,
                PercentComplete=50.0,
                Cost=18500.0,  # 12000 + 5000 equipos + 1500 fijo
                ActualCost=11000.0,
                BaselineCost=17000.0,
                FixedCost=1500.0,
                Critical=True,
                Assignments=[asg_excav, asg_subc],
            ),
            FakeCOMTask(
                ID=2,
                UniqueID=902,
                Name="Hito fin movimiento tierras",
                Duration=0.0,
                Cost=0.0,
            ),
        ],
        resources=[
            FakeCOMResource(
                ID=10,
                UniqueID=301,
                Name="Retroexcavadora 35t",
                Type=0,
                Group="Maquinaria Pesada",
                MaxUnits=1.0,
                StandardRate="150,00 €/hora",
                OvertimeRate="200,00 €/hora",
                CostPerUse="350,00 €",
                Cost=12000.0,
                ActualCost=6000.0,
                BaselineCost=11000.0,
                Assignments=[asg_excav],
            ),
            FakeCOMResource(
                ID=11,
                UniqueID=302,
                Name="Subcontrata Voladuras",
                Type=2,  # Coste
                Group="Subcontratas",
                Cost=5000.0,
                ActualCost=5000.0,
                BaselineCost=4500.0,
                Assignments=[asg_subc],
            ),
        ],
    )
    set_project_adapter(
        DesktopCOMAdapter(com_loader=lambda: FakeCOMApplication(active_project=rich_proj))
    )
    try:
        rich_rep = consultar_equipos_y_costes()
        assert rich_rep["status"] == "ok"
        assert rich_rep["tasks_without_equipment_count"] == 1
        assert rich_rep["total_fixed_cost"] == pytest.approx(1500.0)
        assert rich_rep["total_baseline_equipment_cost"] == pytest.approx(15500.0)
        assert rich_rep["cost_by_resource_type"] == {"trabajo": 12000.0, "coste": 5000.0}
        eq0 = rich_rep["equipment_summary"][0]
        assert eq0["name"] == "Retroexcavadora 35t"
        assert eq0["overtime_rate"] == pytest.approx(200.0)
        assert eq0["cost_per_use"] == pytest.approx(350.0)
        assert eq0["cost_variance"] == pytest.approx(1000.0)
        assert rich_rep["tasks_breakdown"][0]["equipment"][0]["cost_rate_table"] == "B"
    finally:
        set_project_adapter(None)


def test_critical_path_includes_associated_equipment_and_costs(
    sample_com_project: FakeCOMProject,
) -> None:
    """Verifica que analizar_ruta_critica incluya equipos asociados y costes en ruta crítica."""
    set_project_adapter(
        DesktopCOMAdapter(com_loader=lambda: FakeCOMApplication(active_project=sample_com_project))
    )
    try:
        rep = analizar_ruta_critica()
        assert rep["status"] == "ok"
        assert rep["critical_path_cost"] == pytest.approx(171094.41)
        assert rep["critical_path_equipment_cost"] == pytest.approx(171094.41)
        assert rep["critical_path_fixed_cost"] == pytest.approx(0.0)

        by_name = {item["name"]: item for item in rep["critical_path_equipment"]}
        assert set(by_name.keys()) == {"Hormigón HA-25", "Jefe de Obra"}
        assert by_name["Jefe de Obra"]["planned_cost"] == pytest.approx(81772.55)
        assert by_name["Jefe de Obra"]["tasks_count"] == 2
        assert by_name["Hormigón HA-25"]["planned_cost"] == pytest.approx(89321.86)

        t3 = next(t for t in rep["critical_tasks"] if t["id"] == 3)
        assert t3["equipment_cost"] == pytest.approx(169321.86)
        assert len(t3["associated_equipment"]) == 2
    finally:
        set_project_adapter(None)


def test_csom_equipment_and_costs_and_mcp_resource() -> None:
    """Verifica equipos asociados y costes en CSOM REST y en el recurso project://equipos/costes."""

    def fake_transport(
        method: str,
        url: str,
        headers: dict[str, str],
        payload: dict[str, Any] | None,
    ) -> tuple[int, dict[str, Any]]:
        if url.endswith("/Tasks"):
            return 200, {
                "d": {
                    "results": [
                        {
                            "Id": "task-1",
                            "TaskIndex": 1,
                            "Name": "Fresado calzada",
                            "Duration": "4d",
                            "PercentComplete": 50.0,
                            "Cost": 9500.0,
                            "ActualCost": 4500.0,
                            "BaselineCost": 9000.0,
                            "FixedCost": 500.0,
                            "IsCritical": True,
                            "IsSummary": False,
                            "Start": "2026-06-01T08:00:00",
                            "Finish": "2026-06-04T17:00:00",
                        }
                    ]
                }
            }
        if url.endswith("/Resources"):
            return 200, {
                "d": {
                    "results": [
                        {
                            "Id": "res-1",
                            "ResourceIndex": 1,
                            "Name": "Fresadora W200",
                            "ResourceType": 0,
                            "Group": "Maquinaria",
                            "MaximumCapacity": 1.0,
                            "StandardRate": "280,00 €/hora",
                            "OvertimeRate": "320,00 €/hora",
                            "CostPerUse": "120,00 €",
                        }
                    ]
                }
            }
        if url.endswith("/Assignments"):
            return 200, {
                "d": {
                    "results": [
                        {
                            "Id": "asg-1",
                            "TaskId": "task-1",
                            "ResourceId": "res-1",
                            "Units": 1.0,
                            "Work": "32h",
                            "ActualWork": "16h",
                            "Cost": 9000.0,
                            "ActualCost": 4500.0,
                            "BaselineCost": 8500.0,
                            "CostRateTable": "A",
                        }
                    ]
                }
            }
        if url.endswith("/TaskLinks"):
            return 200, {"d": {"results": []}}
        return 200, {"d": {"Name": "Proyecto Cloud Equipos"}}

    adapter = ProjectOnlineCSOMAdapter(
        config=ProjectOnlineConfig(
            site_url="https://contoso.sharepoint.com/sites/pwa",
            project_id="proj-eq",
            bearer_token="tok-xyz",
        ),
        http_transport=fake_transport,
    )
    set_project_adapter(adapter)
    try:
        out = consultar_equipos_y_costes(incluir_detalle_por_tarea=True)
        assert out["status"] == "ok"
        assert out["project_name"] == "Proyecto Cloud Equipos"
        assert out["total_equipment_cost"] == pytest.approx(9000.0)
        assert out["total_fixed_cost"] == pytest.approx(500.0)
        assert out["equipment_summary"][0]["standard_rate"] == pytest.approx(280.0)
        assert out["equipment_summary"][0]["cost_per_use"] == pytest.approx(120.0)

        res_payload = json.loads(obtener_equipos_y_costes_recurso())
        assert res_payload["status"] == "ok"
        assert res_payload["distinct_equipment_count"] == 1

        crit = analizar_ruta_critica()
        assert crit["critical_path_equipment_cost"] == pytest.approx(9000.0)
        assert crit["critical_path_equipment"][0]["name"] == "Fresadora W200"
    finally:
        set_project_adapter(None)
