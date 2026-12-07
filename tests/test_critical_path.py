"""Pruebas del análisis CPM de ruta crítica, holguras, cadena y comparativa línea base."""

from __future__ import annotations

import json
from typing import Any

import pytest

from msproject_mcp.analytics import (
    TaskCriticalInput,
    build_critical_path_report,
    parse_predecessor_links,
)
from msproject_mcp.project_adapter import (
    DesktopCOMAdapter,
    MSProjectAdapterError,
    ProjectOnlineConfig,
    ProjectOnlineCSOMAdapter,
)
from msproject_mcp.server import (
    analizar_ruta_critica,
    obtener_analisis_ruta_critica_recurso,
    set_project_adapter,
)
from tests.conftest import FakeCOMApplication, FakeCOMProject, FakeCOMTask


def test_parse_predecessor_links_spanish_and_english() -> None:
    durations = {2: 10.0, 3: 6.0, 4: 4.0, 5: 8.0}

    simple = parse_predecessor_links("2", hours_per_day=8.0, durations_by_id=durations)
    assert len(simple) == 1
    assert simple[0].predecessor_id == 2
    assert simple[0].link_type == "FS"
    assert simple[0].lag_days == 0.0

    pair = parse_predecessor_links("2,4", hours_per_day=8.0, durations_by_id=durations)
    assert [(p.predecessor_id, p.link_type, p.lag_days) for p in pair] == [
        (2, "FS", 0.0),
        (4, "FS", 0.0),
    ]

    es_links = parse_predecessor_links(
        "2FC+1,5d;4CC-2d", hours_per_day=8.0, durations_by_id=durations
    )
    assert [(p.predecessor_id, p.link_type, p.lag_days) for p in es_links] == [
        (2, "FS", 1.5),
        (4, "SS", -2.0),
    ]

    hours_links = parse_predecessor_links("3FF+4h", hours_per_day=8.0, durations_by_id=durations)
    assert len(hours_links) == 1
    assert hours_links[0].link_type == "FF"
    assert hours_links[0].lag_days == pytest.approx(0.5)

    weeks_links = parse_predecessor_links("5SF+1sem", hours_per_day=8.0, durations_by_id=durations)
    assert len(weeks_links) == 1
    assert weeks_links[0].link_type == "SF"
    assert weeks_links[0].lag_days == pytest.approx(5.0)

    pct_links = parse_predecessor_links("2FS+50%", hours_per_day=8.0, durations_by_id=durations)
    assert len(pct_links) == 1
    assert pct_links[0].link_type == "FS"
    assert pct_links[0].lag_days == pytest.approx(5.0)


def test_cpm_forward_backward_pass_and_driving_chain() -> None:
    """Verifica pasadas CPM ida/vuelta, holgura total/libre, suelta y resiliencia a ciclos."""
    # Red DAG:
    # 1 (10d) -> 2 (5d) -> 5 (4d)  [total rama crítica = 19d]
    # 1 (10d) -> 3 (2d) -> 4 (3d) -> 5 (4d)  [entre 10 y 15 hay 5d -> holgura total = 4d? no: EF4=15, LS5=15 -> TF3=TF4=0? espera: 10+2+3=15 <= 15, TF3=0!]
    # Usaremos duraciones distintas para tener TF != 0 en rama B:
    # Rama A: 1 (10d) -> 2 (8d) -> 5 (4d) => 1..2..5 total 22d
    # Rama B: 1 (10d) -> 3 (3d) -> 4 (2d) -> 5 (4d) => 1..3(EF=13)..4(EF=15)..5(ES=18) => TF3=TF4=3d, FF3=0d, FF4=3d
    # Tarea suelta 6 (5d) sin predecesores ni sucesores => TF6=17d, FF6=17d, unlinked=1
    tasks = [
        TaskCriticalInput(task_id=1, name="Cimentación", duration_days=10.0, cost=10000.0),
        TaskCriticalInput(
            task_id=2, name="Estructura", duration_days=8.0, predecessors="1", cost=20000.0
        ),
        TaskCriticalInput(
            task_id=3, name="Albañilería", duration_days=3.0, predecessors="1", cost=5000.0
        ),
        TaskCriticalInput(
            task_id=4, name="Carpintería", duration_days=2.0, predecessors="3", cost=4000.0
        ),
        TaskCriticalInput(
            task_id=5,
            name="Puesta en marcha",
            duration_days=4.0,
            predecessors="2,4",
            cost=6000.0,
        ),
        TaskCriticalInput(task_id=6, name="Cartel de obra", duration_days=5.0, cost=500.0),
    ]

    report = build_critical_path_report(
        project_name="Obra DAG",
        hours_per_day=8.0,
        tasks=tasks,
        umbral_holgura_dias=5.0,
    )
    assert report.has_dependency_cycle is False
    assert report.cpm_network_duration_days == pytest.approx(22.0)
    assert report.unlinked_tasks_count == 1
    assert report.critical_tasks_count == 3
    assert [t.id for t in report.critical_tasks] == [1, 2, 5]
    assert report.critical_path_cost == pytest.approx(36000.0)
    assert report.critical_chain_task_ids == [1, 2, 5]
    assert report.critical_chain_duration_days == pytest.approx(22.0)
    assert [step.link_from_previous for step in report.critical_chain] == [None, "1FS", "2FS"]

    t5 = next(t for t in report.critical_tasks if t.id == 5)
    assert t5.driving_predecessor_id == 2
    assert t5.cpm_early_start_days == pytest.approx(18.0)
    assert t5.cpm_early_finish_days == pytest.approx(22.0)

    near_by_id = {t.id: t for t in report.near_critical_tasks}
    assert set(near_by_id.keys()) == {3, 4}
    assert near_by_id[3].cpm_total_float_days == pytest.approx(3.0)
    assert near_by_id[3].cpm_free_float_days == pytest.approx(0.0)
    assert near_by_id[4].cpm_total_float_days == pytest.approx(3.0)
    assert near_by_id[4].cpm_free_float_days == pytest.approx(3.0)

    # Resiliencia ante ciclos de dependencia (no debe entrar en bucle infinito)
    cyclic_tasks = [
        TaskCriticalInput(task_id=10, name="A", duration_days=5.0, predecessors="11"),
        TaskCriticalInput(task_id=11, name="B", duration_days=5.0, predecessors="10"),
    ]
    cyclic_report = build_critical_path_report(
        project_name="Obra con ciclo",
        hours_per_day=8.0,
        tasks=cyclic_tasks,
    )
    assert cyclic_report.has_dependency_cycle is True
    assert cyclic_report.total_leaf_tasks_evaluated == 2


def test_com_critical_path_slacks_near_critical_and_filters() -> None:
    """Verifica holguras COM (incluida negativa), casi críticas, filtros y alcance."""
    proj = FakeCOMProject(
        name="Metro_Critico.mpp",
        tasks=[
            FakeCOMTask(
                ID=1,
                UniqueID=101,
                Name="Capítulo 1 - Vial",
                Summary=True,
                OutlineLevel=1,
                Critical=True,
            ),
            FakeCOMTask(
                ID=2,
                UniqueID=102,
                Name="Excavación previa",
                Duration=2400.0,  # 5d
                PercentComplete=100.0,
                Cost=10000.0,
                Critical=True,
                Summary=False,
                OutlineLevel=2,
                TotalSlack=0.0,
                FreeSlack=0.0,
                Start="2026-06-01T08:00:00",
                Finish="2026-06-05T17:00:00",
            ),
            FakeCOMTask(
                ID=3,
                UniqueID=103,
                Name="Pilotes pantalla",
                Duration=4800.0,  # 10d
                PercentComplete=40.0,
                Cost=50000.0,
                Critical=True,
                Summary=False,
                OutlineLevel=2,
                TotalSlack=-960.0,  # -2.0 días (holgura negativa)
                FreeSlack=0.0,
                Predecessors="2",
                ResourceNames="Pilotes S.A.; Grúa 80t",
                Start="2026-06-08T08:00:00",
                Finish="2026-06-19T17:00:00",
            ),
            FakeCOMTask(
                ID=4,
                UniqueID=104,
                Name="Drenaje lateral",
                Duration=1440.0,  # 3d
                PercentComplete=0.0,
                Cost=8000.0,
                Critical=False,
                Summary=False,
                OutlineLevel=2,
                TotalSlack=1440.0,  # +3.0 días (casi crítica <= 5d)
                FreeSlack=960.0,  # +2.0 días
                Predecessors="2",
                Start="2026-06-08T08:00:00",
                Finish="2026-06-10T17:00:00",
            ),
            FakeCOMTask(
                ID=5,
                UniqueID=105,
                Name="Cerramiento ya acabado",
                Duration=960.0,  # 2d
                PercentComplete=100.0,  # Completada: no debe figurar como casi crítica
                Cost=3000.0,
                Critical=False,
                Summary=False,
                OutlineLevel=2,
                TotalSlack=960.0,  # +2.0 días
                FreeSlack=960.0,
            ),
            FakeCOMTask(
                ID=6,
                UniqueID=106,
                Name="Capítulo 2 - Paisajismo",
                Summary=True,
                OutlineLevel=1,
            ),
            FakeCOMTask(
                ID=7,
                UniqueID=107,
                Name="Plantación final",
                Duration=1920.0,  # 4d
                PercentComplete=0.0,
                Cost=4000.0,
                Critical=False,
                Summary=False,
                OutlineLevel=2,
                TotalSlack=4800.0,  # +10.0 días (no crítica ni casi crítica)
                FreeSlack=4800.0,
            ),
        ],
    )
    adapter = DesktopCOMAdapter(com_loader=lambda: FakeCOMApplication(active_project=proj))

    with pytest.raises(MSProjectAdapterError) as exc_info:
        adapter.get_critical_path_analysis(umbral_holgura_dias=-1.0)
    assert exc_info.value.error_code == "invalid_slack_threshold"

    full = adapter.get_critical_path_analysis(umbral_holgura_dias=5.0)
    assert full.total_leaf_tasks_evaluated == 5
    assert full.critical_tasks_count == 2
    assert full.critical_pending_count == 1
    assert full.critical_completed_count == 1
    assert full.negative_slack_tasks_count == 1
    assert [t.id for t in full.critical_tasks] == [2, 3]
    assert full.critical_tasks[1].slack_source == "msproject"
    assert full.critical_tasks[1].total_slack_days == pytest.approx(-2.0)
    assert full.critical_tasks[1].negative_slack is True
    assert full.critical_tasks[1].resource_names == ["Pilotes S.A.", "Grúa 80t"]
    assert full.near_critical_tasks_count == 1
    assert [t.id for t in full.near_critical_tasks] == [4]
    assert full.near_critical_tasks[0].total_slack_days == pytest.approx(3.0)
    assert full.near_critical_tasks[0].free_slack_days == pytest.approx(2.0)

    pending_only = adapter.get_critical_path_analysis(
        umbral_holgura_dias=5.0,
        incluir_casi_criticas=False,
        solo_pendientes=True,
    )
    assert pending_only.critical_tasks_count == 2
    assert [t.id for t in pending_only.critical_tasks] == [3]
    assert pending_only.near_critical_tasks == []

    scoped = adapter.get_critical_path_analysis(capitulo_id=1)
    assert scoped.scope_chapter_id == 1
    assert scoped.scope_chapter_name == "Capítulo 1 - Vial"
    assert scoped.total_leaf_tasks_evaluated == 4


def test_baseline_comparison_and_critical_path_shift() -> None:
    """Distingue líneas base no guardadas ('NA'/'N/D') y detecta cambio de ruta crítica."""
    # Caso A: sin línea base real ('NA' y 'N/D' devueltos por MS Project)
    no_base_proj = FakeCOMProject(
        name="Sin_Base.mpp",
        tasks=[
            FakeCOMTask(
                ID=1,
                UniqueID=11,
                Name="Tarea única",
                Duration=2400.0,
                Critical=True,
                BaselineStart="NA",
                BaselineFinish="N/D",
                BaselineDuration=0.0,
            )
        ],
    )
    adapter_no_base = DesktopCOMAdapter(
        com_loader=lambda: FakeCOMApplication(active_project=no_base_proj)
    )
    rep_no_base = adapter_no_base.get_critical_path_analysis()
    assert rep_no_base.baseline_comparison.has_baseline is False
    assert rep_no_base.baseline_comparison.tasks_with_baseline_count == 0
    assert rep_no_base.critical_tasks[0].baseline_duration_days is None
    assert rep_no_base.critical_tasks[0].finish_variance_working_days is None

    # Caso B: línea base guardada; la Rama B (ID=2) pasa de 5d a 15d (+10d laborables) y supera a la Rama A (ID=1, 10d)
    shifted_proj = FakeCOMProject(
        name="Con_Desvio.mpp",
        tasks=[
            FakeCOMTask(
                ID=1,
                UniqueID=11,
                Name="Rama A - Obra civil",
                Duration=4800.0,  # 10 días
                Cost=50000.0,
                BaselineCost=48000.0,
                Start="2026-06-01T08:00:00",
                Finish="2026-06-12T17:00:00",
                BaselineStart="2026-06-01T08:00:00",
                BaselineFinish="2026-06-12T17:00:00",
                BaselineDuration=4800.0,  # 10 días -> era crítica en línea base
                Critical=False,
            ),
            FakeCOMTask(
                ID=2,
                UniqueID=12,
                Name="Rama B - Suministro especial",
                Duration=7200.0,  # 15 días (antes 5 días)
                Cost=35000.0,
                BaselineCost=30000.0,
                Start="2026-06-01T08:00:00",
                Finish="2026-06-19T17:00:00",  # Viernes sem 3 (+10d laborables respecto 2026-06-05)
                BaselineStart="2026-06-01T08:00:00",
                BaselineFinish="2026-06-05T17:00:00",  # Viernes sem 1
                BaselineDuration=2400.0,  # 5 días -> no era crítica en línea base
                Critical=True,
            ),
        ],
    )
    adapter_shifted = DesktopCOMAdapter(
        com_loader=lambda: FakeCOMApplication(active_project=shifted_proj)
    )
    rep_shifted = adapter_shifted.get_critical_path_analysis()
    comp = rep_shifted.baseline_comparison
    assert comp.has_baseline is True
    assert comp.tasks_with_baseline_count == 2
    assert comp.critical_path_shifted is True
    assert comp.baseline_critical_task_ids == [1]
    assert comp.newly_critical_task_ids == [2]
    assert comp.no_longer_critical_task_ids == [1]
    assert comp.remained_critical_task_ids == []
    assert comp.project_finish_variance_working_days == pytest.approx(5.0)
    assert comp.delayed_critical_tasks_count == 1
    assert comp.max_critical_delay_working_days == pytest.approx(10.0)
    assert comp.top_delayed_critical_tasks[0].id == 2
    assert comp.top_delayed_critical_tasks[0].finish_variance_working_days == pytest.approx(10.0)
    assert comp.top_delayed_critical_tasks[0].duration_variance_days == pytest.approx(10.0)
    assert comp.top_delayed_critical_tasks[0].cost_variance == pytest.approx(5000.0)


def test_csom_critical_path_and_mcp_resource() -> None:
    """Verifica el análisis de ruta crítica en CSOM REST y en tool/resource MCP."""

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
                            "Id": "g-1",
                            "TaskIndex": 1,
                            "Name": "Inicio replanteo",
                            "Duration": "4d",
                            "PercentComplete": 100.0,
                            "Cost": 5000.0,
                            "IsCritical": True,
                            "IsSummary": False,
                            "Start": "2026-06-01T08:00:00",
                            "Finish": "2026-06-04T17:00:00",
                        },
                        {
                            "Id": "g-2",
                            "TaskIndex": 2,
                            "Name": "Zanja canalización",
                            "Duration": "6d",
                            "PercentComplete": 25.0,
                            "Cost": 18000.0,
                            "IsCritical": True,
                            "IsSummary": False,
                            "Start": "2026-06-05T08:00:00",
                            "Finish": "2026-06-12T17:00:00",
                        },
                        {
                            "Id": "g-3",
                            "TaskIndex": 3,
                            "Name": "Arquetas auxiliares",
                            "Duration": "3d",
                            "PercentComplete": 0.0,
                            "Cost": 3500.0,
                            "IsCritical": False,
                            "IsSummary": False,
                            "TotalSlack": "2d",
                            "FreeSlack": "2d",
                            "Start": "2026-06-05T08:00:00",
                            "Finish": "2026-06-09T17:00:00",
                        },
                    ]
                }
            }
        if url.endswith("/TaskLinks"):
            return 200, {
                "d": {
                    "results": [
                        {
                            "StartId": "g-1",
                            "EndId": "g-2",
                            "DependencyType": 1,  # FS
                            "LinkLag": 4800,  # +1 día (4800 décimas de minuto)
                        },
                        {
                            "StartId": "g-1",
                            "EndId": "g-3",
                            "DependencyType": "StartStart",
                            "LinkLag": 0,
                        },
                    ]
                }
            }
        return 200, {"d": {"Name": "Proyecto Cloud CPM"}}

    adapter = ProjectOnlineCSOMAdapter(
        config=ProjectOnlineConfig(
            site_url="https://contoso.sharepoint.com/sites/pwa",
            project_id="proj-cpm",
            bearer_token="tok-123",
        ),
        http_transport=fake_transport,
    )
    set_project_adapter(adapter)
    try:
        tool_out = analizar_ruta_critica(umbral_holgura_dias=4.0)
        assert tool_out["status"] == "ok"
        assert tool_out["project_name"] == "Proyecto Cloud CPM"
        assert tool_out["critical_chain_task_ids"] == [1, 2]
        assert tool_out["critical_chain"][1]["link_from_previous"] == "1FS+1d"
        assert [t["id"] for t in tool_out["near_critical_tasks"]] == [3]

        res_payload = json.loads(obtener_analisis_ruta_critica_recurso())
        assert res_payload["status"] == "ok"
        assert res_payload["critical_tasks_count"] == 2
        assert res_payload["cpm_network_duration_days"] == pytest.approx(11.0)
    finally:
        set_project_adapter(None)
