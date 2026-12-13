"""Pruebas de escalabilidad Bloque P0: Gantt multinivel 200+ líneas, COM transaccional y red constructiva."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pytest

from msproject_mcp import server
from msproject_mcp.project_adapter import (
    PJ_LINK_FINISH_TO_FINISH,
    PJ_LINK_FINISH_TO_START,
    PJ_LINK_START_TO_START,
    DesktopCOMAdapter,
    MSProjectAdapterError,
    ProjectOnlineCSOMAdapter,
    ProjectOnlineConfig,
    validate_wbs_tree_import_request,
)
from tests.conftest import FakeCOMApplication, FakeCOMProject, FakeCOMTask
from tests.test_summary_and_milestones import _RecordingCSOMTransport


@pytest.fixture()
def isolated_p0(xlsm_path: Path):
    try:
        yield xlsm_path
    finally:
        server.set_excel_engine(None)
        server.set_project_adapter(None)


def test_full_pbl_200_plus_line_multilevel_gantt_and_constructive_dag(
    isolated_p0: Path,
) -> None:
    # 1. Vista previa HITL del presupuesto completo PBL (844 partidas + cap 10)
    preview_dag = server.condensar_elementos_ejecucion_ms_project(
        hoja="PBL ",
        criterio_condensacion="subcapitulos_y_lotes",
        objetivo_lineas=240,
        modo_red="constructiva",
        confirmado=False,
    )
    assert preview_dag["status"] == "pending_confirmation"
    prop = preview_dag["proposed_action"]
    assert prop["total_partidas_alcance_origen"] >= 844
    assert prop["total_nodos_wbs"] >= 200
    assert prop["total_hitos"] >= 10
    assert prop["ratio_condensacion"] > 2.0
    assert prop["cobertura_presupuestaria_pct"] == pytest.approx(100.0)

    preview_seq = server.condensar_elementos_ejecucion_ms_project(
        hoja="PBL ",
        criterio_condensacion="subcapitulos_y_lotes",
        objetivo_lineas=240,
        modo_red="secuencial",
        confirmado=False,
    )
    assert preview_seq["status"] == "pending_confirmation"
    assert (
        prop["duracion_estimada_red_dias"]
        < preview_seq["proposed_action"]["duracion_estimada_red_dias"] * 0.65
    )

    # 2. Comparativa constructiva vs lineal sobre >200 líneas (capítulos 01..07+09+10) sin el ítem alquiler 189 meses
    dag_obra = server.condensar_elementos_ejecucion_ms_project(
        hoja="PBL ",
        codigos_capitulos=["01", "02", "03", "04", "05", "06", "07", "09", "10"],
        criterio_condensacion="subcapitulos_y_lotes",
        objetivo_lineas=240,
        modo_red="constructiva",
        confirmado=False,
    )
    seq_obra = server.condensar_elementos_ejecucion_ms_project(
        hoja="PBL ",
        codigos_capitulos=["01", "02", "03", "04", "05", "06", "07", "09", "10"],
        criterio_condensacion="subcapitulos_y_lotes",
        objetivo_lineas=240,
        modo_red="secuencial",
        confirmado=False,
    )
    assert dag_obra["proposed_action"]["total_nodos_wbs"] >= 200
    assert (
        dag_obra["proposed_action"]["duracion_estimada_red_dias"]
        < seq_obra["proposed_action"]["duracion_estimada_red_dias"] * 0.5
    )

    # 3. Volcado completo en DesktopCOMAdapter verificando jerarquía multinivel, hitos y vínculos mixtos
    project = FakeCOMProject(name="Gantt200Plus.mpp", enforce_readonly_summary=True)
    app = FakeCOMApplication(project)
    server.set_project_adapter(DesktopCOMAdapter(com_loader=lambda: app))

    executed = server.condensar_elementos_ejecucion_ms_project(
        hoja="PBL ",
        criterio_condensacion="subcapitulos_y_lotes",
        objetivo_lineas=240,
        confirmado=True,
    )
    assert executed["status"] == "ok"
    assert len(executed["created_tasks"]) >= 200
    assert executed["max_outline_level"] >= 5
    assert executed["summary_tasks_created"] >= 30
    assert executed["operational_tasks_created"] >= 150
    assert executed["milestones_created"] >= 10
    assert executed["links_created"] >= 180
    assert executed["batch_transaction_used"] is True
    assert executed["cbs_condensation_plan"]["cobertura_presupuestaria_pct"] == pytest.approx(100.0)

    com_tasks = [t for t in project.Tasks if t is not None]
    assert len(com_tasks) == len(executed["created_tasks"])
    op_tasks = [t for t in com_tasks if not t.Summary and not t.Milestone]
    assert all("[CBS_TRACE:" in (t.Notes or "") for t in op_tasks)

    all_deps = [dep for t in com_tasks for dep in t.TaskDependencies]
    link_types = {int(dep.Type) for dep in all_deps}
    assert PJ_LINK_FINISH_TO_START in link_types
    assert PJ_LINK_START_TO_START in link_types


def test_com_batch_transaction_suspends_recalc_opens_undo_and_rolls_back_atomically(
    isolated_p0: Path,
) -> None:
    project = FakeCOMProject(name="TxBatch.mpp", enforce_readonly_summary=True)
    app = FakeCOMApplication(project)
    server.set_project_adapter(DesktopCOMAdapter(com_loader=lambda: app))

    res = server.condensar_elementos_ejecucion_ms_project(
        hoja="PBL ",
        criterio_condensacion="subcapitulos_y_lotes",
        objetivo_lineas=240,
        confirmado=True,
    )
    assert res["status"] == "ok"
    assert res["batch_transaction_used"] is True
    assert app.screen_updating_transitions == [False, True]
    assert app.calculation_transitions == [0, -1]
    assert app.calculate_project_calls == 1
    assert app.ScreenUpdating is True
    assert app.Calculation == -1
    assert len(app.undo_history) == 2
    assert app.undo_history[0][0] == "open"
    assert app.undo_history[1][0] == "close"
    assert project.Tasks.recompute_calls <= 3

    # Rollback atómico ante fallo a mitad de lote conservando intactas 2 tareas previas
    existing_1 = FakeCOMTask(ID=1, UniqueID=101, Name="Tarea Previa 1", OutlineLevel=1, Duration=480.0)
    existing_2 = FakeCOMTask(ID=2, UniqueID=102, Name="Tarea Previa 2", OutlineLevel=1, Duration=480.0)
    proj_fail = FakeCOMProject(
        name="Rollback.mpp",
        tasks=[existing_1, existing_2],
        enforce_readonly_summary=True,
    )
    app_fail = FakeCOMApplication(proj_fail)

    orig_add = proj_fail.Tasks.Add
    created_cnt = {"n": 0}

    def failing_add(name: str, before: int | None = None):
        task = orig_add(name, before=before)
        created_cnt["n"] += 1
        if created_cnt["n"] == 25:
            orig_deps_add = task.TaskDependencies.Add

            def broken_deps_add(*args: Any, **kwargs: Any):
                raise RuntimeError("Fallo COM simulado en enlace #25")

            object.__setattr__(task.TaskDependencies, "Add", broken_deps_add)
        return task

    proj_fail.Tasks.Add = failing_add  # type: ignore[method-assign]
    adapter_fail = DesktopCOMAdapter(com_loader=lambda: app_fail)

    nodes = [{"code": "ROOT", "name": "Lote Rollback", "task_type": "resumen", "relative_level": 0}]
    for i in range(1, 35):
        nodes.append(
            {
                "code": f"T{i:02d}",
                "name": f"Actividad {i:02d}",
                "task_type": "normal",
                "relative_level": 1,
                "duration_days": 2.0,
                "predecessor_codes": [f"T{i-1:02d}:FC"] if i > 1 else [],
            }
        )

    with pytest.raises(RuntimeError, match="Fallo COM simulado"):
        adapter_fail.import_wbs_tree(nodes=nodes)

    remaining = [t for t in proj_fail.Tasks if t is not None]
    assert [t.Name for t in remaining] == ["Tarea Previa 1", "Tarea Previa 2"]
    assert app_fail.ScreenUpdating is True
    assert app_fail.Calculation == -1
    assert app_fail.undo_history[0][0] == "open"
    assert app_fail.undo_history[-1][0] == "close"


def test_typed_per_edge_predecessor_codes_in_com_and_csom(
    isolated_p0: Path,
) -> None:
    nodes = [
        {"code": "R", "name": "Obra Piloto", "task_type": "resumen", "relative_level": 0},
        {"code": "A", "name": "Excavación", "task_type": "normal", "relative_level": 1, "duration_days": 5.0},
        {
            "code": "B",
            "name": "Cimentación solapada",
            "task_type": "normal",
            "relative_level": 1,
            "duration_days": 6.0,
            "predecessor_codes": ["A:CC+3d"],
        },
        {
            "code": "C",
            "name": "Remate paralelo",
            "task_type": "normal",
            "relative_level": 1,
            "duration_days": 4.0,
            "predecessor_codes": ["A:FC", "B:FF-1d"],
        },
        {
            "code": "H1",
            "name": "Hito Intermedio",
            "task_type": "hito",
            "relative_level": 1,
            "predecessor_codes": ["B:FC"],
        },
        {
            "code": "HFIN",
            "name": "Hito Final",
            "task_type": "hito",
            "relative_level": 1,
            "predecessor_codes": ["C:FC", "H1:FC"],
        },
    ]

    # 1. Validación rechaza tipo de vínculo inválido en sufix tipado
    with pytest.raises(MSProjectAdapterError) as err_inv:
        validate_wbs_tree_import_request(
            nodes=[
                {"code": "R", "name": "Raíz", "task_type": "resumen", "relative_level": 0},
                {"code": "A", "name": "A", "task_type": "normal", "relative_level": 1, "duration_days": 2.0},
                {
                    "code": "B",
                    "name": "B",
                    "task_type": "normal",
                    "relative_level": 1,
                    "duration_days": 2.0,
                    "predecessor_codes": ["A:XX+2d"],
                },
            ]
        )
    assert err_inv.value.error_code == "invalid_link_type"

    # 2. Desktop COM: verifica Type y Lag exactos por arista e hitos explícitos
    project = FakeCOMProject(name="TypedEdges.mpp", enforce_readonly_summary=True)
    app = FakeCOMApplication(project)
    com_adapter = DesktopCOMAdapter(com_loader=lambda: app)
    com_res = com_adapter.import_wbs_tree(nodes=nodes)
    assert com_res.links_created == 6
    assert com_res.milestones_created == 2

    tasks_by_name = {t.Name: t for t in project.Tasks if t is not None}
    b_deps = list(tasks_by_name["Cimentación solapada"].TaskDependencies)
    assert len(b_deps) == 1
    assert int(b_deps[0].Type) == PJ_LINK_START_TO_START
    assert float(b_deps[0].Lag) == pytest.approx(3.0 * 8.0 * 60.0)

    c_deps = list(tasks_by_name["Remate paralelo"].TaskDependencies)
    assert {(int(d.Type), round(float(d.Lag), 1)) for d in c_deps} == {
        (PJ_LINK_FINISH_TO_START, 0.0),
        (PJ_LINK_FINISH_TO_FINISH, -480.0),
    }

    hfin_deps = list(tasks_by_name["Hito Final"].TaskDependencies)
    assert [d.From.Name for d in hfin_deps] == ["Remate paralelo", "Hito Intermedio"]

    # 3. Project Online CSOM: verifica payloads /Draft/TaskLinks/add por arista
    transport = _RecordingCSOMTransport()
    csom_adapter = ProjectOnlineCSOMAdapter(
        config=ProjectOnlineConfig(
            site_url="https://contoso.sharepoint.com/sites/pwa",
            project_id="proj-typed-edges",
            bearer_token="fake-token",
        ),
        http_transport=transport,
    )
    csom_res = csom_adapter.import_wbs_tree(nodes=nodes)
    assert csom_res.links_created == 6
    link_payloads = [
        p for m, u, p in transport.calls if m == "POST" and u.endswith("/Draft/TaskLinks/add") and p
    ]
    assert len(link_payloads) == 6
    assert any(
        p.get("DependencyType") == PJ_LINK_START_TO_START and p.get("LinkLag") == 14400
        for p in link_payloads
    )
    assert any(
        p.get("DependencyType") == PJ_LINK_FINISH_TO_FINISH and p.get("LinkLag") == -4800
        for p in link_payloads
    )
