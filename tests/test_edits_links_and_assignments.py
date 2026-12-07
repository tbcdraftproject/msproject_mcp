"""Pruebas para avance de tareas, edición, vínculos avanzados FC/CC/FF/CF y asignación de equipos."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any

import pytest

from msproject_mcp import server
from msproject_mcp.gemini_client import MSProjectGeminiOrchestrator
from msproject_mcp.project_adapter import (
    DesktopCOMAdapter,
    ProjectOnlineCSOMAdapter,
    ProjectOnlineConfig,
)
from tests.conftest import (
    FakeCOMApplication,
    FakeCOMProject,
    FakeCOMResource,
    FakeCOMTask,
)


@dataclass
class _FakePart:
    text: str | None = None
    function_call: Any | None = None


@dataclass
class _FakeContent:
    role: str = "model"
    parts: list[_FakePart] = field(default_factory=list)


@dataclass
class _FakeCandidate:
    content: _FakeContent


@dataclass
class _FakeFunctionCall:
    name: str
    args: dict[str, Any] = field(default_factory=dict)


@dataclass
class _FakeGenerateResponse:
    candidates: list[_FakeCandidate]
    text: str = ""


class _StubModelsAPI:
    def __init__(self, responses: list[_FakeGenerateResponse]) -> None:
        self._responses = list(responses)
        self.calls = 0

    def generate_content(self, **kwargs: Any) -> _FakeGenerateResponse:
        idx = min(self.calls, len(self._responses) - 1)
        self.calls += 1
        return self._responses[idx]


class _StubCachesAPI:
    def create(self, **kwargs: Any) -> Any:
        raise AssertionError("No debe crearse caché si el contexto es pequeño")


class _StubGenAIClient:
    def __init__(self, responses: list[_FakeGenerateResponse]) -> None:
        self.models = _StubModelsAPI(responses)
        self.caches = _StubCachesAPI()


class _RecordingCSOMTransport:
    """Simula Project Online CSOM Draft/Publish REST API para mutaciones."""

    def __init__(
        self,
        draft_tasks: list[dict[str, Any]] | None = None,
        draft_links: list[dict[str, Any]] | None = None,
        draft_resources: list[dict[str, Any]] | None = None,
        draft_assignments: list[dict[str, Any]] | None = None,
    ) -> None:
        self.calls: list[tuple[str, str, dict[str, Any] | None]] = []
        self.draft_tasks = list(draft_tasks or [])
        self.draft_links = list(draft_links or [])
        self.draft_resources = list(draft_resources or [])
        self.draft_assignments = list(draft_assignments or [])
        self._next_res_idx = len(self.draft_resources) + 1

    def __call__(
        self,
        method: str,
        url: str,
        headers: dict[str, str],
        payload: dict[str, Any] | None,
    ) -> tuple[int, dict[str, Any]]:
        self.calls.append((method, url, payload))
        if method == "GET" and url.endswith("/Draft/Tasks"):
            return (200, {"d": {"results": list(self.draft_tasks)}})
        if method == "GET" and url.endswith("/Draft/TaskLinks"):
            return (200, {"d": {"results": list(self.draft_links)}})
        if method == "GET" and url.endswith("/Draft/ProjectResources"):
            return (200, {"d": {"results": list(self.draft_resources)}})
        if method == "GET" and url.endswith("/Draft/Assignments"):
            return (200, {"d": {"results": list(self.draft_assignments)}})
        if method == "POST" and url.endswith("/Draft/ProjectResources/add"):
            body = dict(payload or {})
            body.setdefault("ResourceIndex", self._next_res_idx)
            self._next_res_idx += 1
            self.draft_resources.append(body)
            return (200, {"d": body})
        if method == "POST" and url.endswith("/Draft/Assignments/add"):
            body = dict(payload or {})
            self.draft_assignments.append(body)
            return (200, {"d": body})
        if method == "POST" and url.endswith("/Draft/TaskLinks/add"):
            body = dict(payload or {})
            self.draft_links.append(body)
            return (200, {"d": body})
        return (200, {"d": {}})


@pytest.fixture()
def isolated_adapter():
    try:
        yield
    finally:
        server.set_project_adapter(None)


def test_hitl_gates_block_all_four_mutation_tools_when_unconfirmed(
    isolated_adapter,
) -> None:
    t1 = FakeCOMTask(ID=1, UniqueID=101, Name="Replanteo", Duration=960.0)
    t2 = FakeCOMTask(ID=2, UniqueID=102, Name="Excavación", Duration=2400.0)
    project = FakeCOMProject(tasks=[t1, t2], enforce_readonly_summary=True)
    server.set_project_adapter(
        DesktopCOMAdapter(com_loader=lambda: FakeCOMApplication(project))
    )

    p_prog = server.actualizar_avance_tareas_ms_project(
        tarea_id=1, porcentaje_completado=100.0, confirmado=False
    )
    assert p_prog["status"] == "pending_confirmation"
    assert p_prog["proposed_action"]["operation"] == "update_task_progress"
    assert t1.PercentComplete == 0.0

    p_edit = server.modificar_tarea_ms_project(
        tarea_id=2, duracion_dias=10.0, notas="Modificada", confirmado=False
    )
    assert p_edit["status"] == "pending_confirmation"
    assert p_edit["proposed_action"]["operation"] == "update_task"
    assert t2.Duration == pytest.approx(2400.0)
    assert t2.Notes == ""

    p_link = server.vincular_tareas_ms_project(
        predecesora_id=1,
        sucesora_id=2,
        tipo_vinculo="CC",
        retardo_dias=2.0,
        confirmado=False,
    )
    assert p_link["status"] == "pending_confirmation"
    assert p_link["proposed_action"]["operation"] == "manage_task_links"
    assert t2.Predecessors == ""

    p_eq = server.asignar_equipos_ms_project(
        tarea_id=2,
        nombre_recurso="Retroexcavadora CAT",
        tarifa_estandar=65.0,
        confirmado=False,
    )
    assert p_eq["status"] == "pending_confirmation"
    assert p_eq["proposed_action"]["operation"] == "assign_equipment"
    assert len(project.Resources) == 0
    assert len(t2.Assignments) == 0

    # Validaciones previas controladas incluso sin confirmar
    err_pct = server.actualizar_avance_tareas_ms_project(
        tarea_id=1, porcentaje_completado=120.0, confirmado=False
    )
    assert err_pct["status"] == "error"
    assert err_pct["error_code"] == "invalid_percent_complete"

    err_self = server.vincular_tareas_ms_project(
        predecesora_id=1, sucesora_id=1, confirmado=False
    )
    assert err_self["status"] == "error"
    assert err_self["error_code"] == "self_dependency_not_allowed"

    err_ltype = server.vincular_tareas_ms_project(
        predecesora_id=1, sucesora_id=2, tipo_vinculo="XX", confirmado=False
    )
    assert err_ltype["status"] == "error"
    assert err_ltype["error_code"] == "invalid_link_type"

    err_empty_upd = server.modificar_tarea_ms_project(tarea_id=1, confirmado=False)
    assert err_empty_upd["status"] == "error"
    assert err_empty_upd["error_code"] == "no_changes_requested"


def test_update_task_progress_single_batch_and_summary_expansion(
    isolated_adapter,
) -> None:
    t_cap = FakeCOMTask(
        ID=1,
        UniqueID=101,
        Name="Fase 01 - Demoliciones",
        Summary=True,
        OutlineLevel=1,
    )
    t_leaf1 = FakeCOMTask(
        ID=2,
        UniqueID=102,
        Name="Desmontaje señal vertical",
        Duration=2400.0,
        Cost=1772.55,
        OutlineLevel=2,
    )
    t_leaf2 = FakeCOMTask(
        ID=3,
        UniqueID=103,
        Name="Excavación en cajeado",
        Duration=4800.0,
        Cost=50000.0,
        OutlineLevel=2,
    )
    project = FakeCOMProject(
        tasks=[t_cap, t_leaf1, t_leaf2], enforce_readonly_summary=True
    )
    server.set_project_adapter(
        DesktopCOMAdapter(com_loader=lambda: FakeCOMApplication(project))
    )

    # 1. Actualización individual por ID
    res1 = server.actualizar_avance_tareas_ms_project(
        tarea_id=2,
        porcentaje_completado=100.0,
        inicio_real="2026-06-01",
        fin_real="2026-06-05",
        coste_real=1850.0,
        confirmado=True,
    )
    assert res1["status"] == "ok"
    assert res1["updated_count"] == 1
    item1 = res1["updated_tasks"][0]
    assert item1["previous_percent_complete"] == pytest.approx(0.0)
    assert item1["percent_complete"] == pytest.approx(100.0)
    assert item1["actual_cost"] == pytest.approx(1850.0)
    assert "2026-06-01" in str(t_leaf1.ActualStart)
    assert "2026-06-05" in str(t_leaf1.ActualFinish)

    # 2. Lote por nombre parcial con duración restante
    res_batch = server.actualizar_avance_tareas_ms_project(
        actualizaciones=[
            {
                "nombre_tarea": "Excavación",
                "porcentaje_completado": 60.0,
                "inicio_real": "2026-06-08",
                "duracion_restante_dias": 4.0,
            }
        ],
        confirmado=True,
    )
    assert res_batch["status"] == "ok"
    assert res_batch["updated_tasks"][0]["task_id"] == 3
    assert res_batch["updated_tasks"][0]["remaining_duration_days"] == pytest.approx(4.0)
    assert t_leaf2.RemainingDuration == pytest.approx(1920.0)

    # 3. Expansión desde capítulo resumen hacia subtareas hoja
    res_sum = server.actualizar_avance_tareas_ms_project(
        tarea_id=1,
        porcentaje_completado=75.0,
        aplicar_a_subtareas_si_resumen=True,
        confirmado=True,
    )
    assert res_sum["status"] == "ok"
    assert res_sum["updated_count"] == 2
    assert all(it["expanded_from_summary_id"] == 1 for it in res_sum["updated_tasks"])
    assert t_leaf1.PercentComplete == pytest.approx(75.0)
    assert t_leaf2.PercentComplete == pytest.approx(75.0)

    # 4. Bloqueo si aplicar_a_subtareas_si_resumen=False
    err_sum = server.actualizar_avance_tareas_ms_project(
        tarea_id=1,
        porcentaje_completado=50.0,
        aplicar_a_subtareas_si_resumen=False,
        confirmado=True,
    )
    assert err_sum["status"] == "error"
    assert err_sum["error_code"] == "cannot_edit_summary_progress"


def test_modify_task_attributes_milestone_conversion_and_notes_modes(
    isolated_adapter,
) -> None:
    t_cap = FakeCOMTask(
        ID=1, UniqueID=101, Name="Capítulo 01", Summary=True, OutlineLevel=1
    )
    t_work = FakeCOMTask(
        ID=2,
        UniqueID=102,
        Name="Zapatas hormigón",
        Duration=2400.0,
        Cost=10000.0,
        OutlineLevel=2,
    )
    t_m = FakeCOMTask(
        ID=3,
        UniqueID=103,
        Name="Revisión replanteo",
        Duration=480.0,
        OutlineLevel=2,
    )
    project = FakeCOMProject(
        tasks=[t_cap, t_work, t_m], enforce_readonly_summary=True
    )
    server.set_project_adapter(
        DesktopCOMAdapter(com_loader=lambda: FakeCOMApplication(project))
    )

    res_edit = server.modificar_tarea_ms_project(
        tarea_id=2,
        nuevo_nombre="Zapatas HA-30",
        duracion_dias=7.5,
        fecha_inicio="2026-06-10",
        fecha_fin="2026-06-19",
        coste=14500.0,
        coste_fijo=500.0,
        notas="Nota inicial obra",
        modo_notas="reemplazar",
        confirmado=True,
    )
    assert res_edit["status"] == "ok"
    assert res_edit["previous_name"] == "Zapatas hormigón"
    assert res_edit["name"] == "Zapatas HA-30"
    assert res_edit["duration_days"] == pytest.approx(7.5)
    assert res_edit["cost"] == pytest.approx(14500.0)
    assert res_edit["fixed_cost"] == pytest.approx(500.0)
    assert res_edit["notes"] == "Nota inicial obra"
    assert set(res_edit["changes_applied"]) >= {
        "nombre",
        "duracion_dias",
        "fecha_inicio",
        "fecha_fin",
        "coste",
        "coste_fijo",
        "notas",
    }

    res_append = server.modificar_tarea_ms_project(
        nombre_tarea="Zapatas HA-30",
        notas="Segunda observación",
        modo_notas="anadir",
        confirmado=True,
    )
    assert res_append["status"] == "ok"
    assert res_append["notes"] == "Nota inicial obra\nSegunda observación"

    res_hito = server.modificar_tarea_ms_project(
        tarea_id=3,
        convertir_en_hito=True,
        confirmado=True,
    )
    assert res_hito["status"] == "ok"
    assert res_hito["is_milestone"] is True
    assert res_hito["duration_days"] == pytest.approx(0.0)
    assert t_m.Milestone is True
    assert t_m.Duration == pytest.approx(0.0)

    # Protección sobre tarea resumen
    err_sum_dur = server.modificar_tarea_ms_project(
        tarea_id=1, duracion_dias=12.0, confirmado=True
    )
    assert err_sum_dur["status"] == "error"
    assert err_sum_dur["error_code"] == "cannot_set_summary_duration"

    err_sum_cost = server.modificar_tarea_ms_project(
        tarea_id=1, coste=5000.0, confirmado=True
    )
    assert err_sum_cost["status"] == "error"
    assert err_sum_cost["error_code"] == "cannot_set_summary_cost"


def test_advanced_task_links_cc_ff_cf_lags_updates_and_removal_impact_cpm(
    isolated_adapter,
) -> None:
    t_cap = FakeCOMTask(
        ID=1, UniqueID=101, Name="Capítulo Estructura", Summary=True, OutlineLevel=1
    )
    t_a = FakeCOMTask(
        ID=2, UniqueID=102, Name="Encofrado", Duration=4800.0, OutlineLevel=2
    )  # 10d
    t_b = FakeCOMTask(
        ID=3,
        UniqueID=103,
        Name="Ferralla y hormigonado",
        Duration=9600.0,
        OutlineLevel=2,
        Predecessors="2",
    )  # 20d
    t_c = FakeCOMTask(
        ID=4, UniqueID=104, Name="Desencofrado", Duration=2400.0, OutlineLevel=1
    )  # 5d
    t_d = FakeCOMTask(
        ID=5, UniqueID=105, Name="Acabados", Duration=2880.0, OutlineLevel=1
    )  # 6d
    project = FakeCOMProject(
        tasks=[t_cap, t_a, t_b, t_c, t_d], enforce_readonly_summary=True
    )
    server.set_project_adapter(
        DesktopCOMAdapter(com_loader=lambda: FakeCOMApplication(project))
    )

    # Antes: 2 (10d) ->FS 3 (20d) => ruta crítica 30d
    cpm_before = server.analizar_ruta_critica()
    assert cpm_before["cpm_network_duration_days"] == pytest.approx(30.0)

    # 1. Cambiar 2->3 existente de FS a CC+3d (SS+3d) y crear 3->4 FC-2d y 2->5 FF+1d
    res_links = server.vincular_tareas_ms_project(
        vinculos=[
            {
                "predecesora_id": 2,
                "sucesora_id": 3,
                "tipo_vinculo": "CC",
                "retardo_dias": 3.0,
            },
            {
                "predecesora_id": 3,
                "sucesora_id": 4,
                "tipo_vinculo": "FC",
                "retardo_dias": -2.0,
            },
            {
                "predecesora_id": 2,
                "sucesora_id": 5,
                "tipo_vinculo": "FF",
                "retardo_dias": 1.0,
            },
        ],
        confirmado=True,
    )
    assert res_links["status"] == "ok"
    assert res_links["links_processed"] == 3
    assert res_links["items"][0]["action_performed"] == "updated"
    assert res_links["items"][0]["link_type"] == "SS"
    assert res_links["items"][0]["link_type_es"] == "CC"
    assert res_links["items"][0]["lag_days"] == pytest.approx(3.0)
    assert len(t_b.TaskDependencies) == 1
    assert t_b.Predecessors == "2SS+3d"
    assert t_c.Predecessors == "3FS-2d"
    assert t_d.Predecessors == "2FF+1d"

    # Ahora el bloque 2 (0..10) + 3 (3..23) + 4 (21..26) da duración crítica 26d
    cpm_after = server.analizar_ruta_critica()
    assert cpm_after["cpm_network_duration_days"] == pytest.approx(26.0)

    # 2. Eliminar vínculo 2->5 y luego reemplazar predecesoras en tarea 5 con 4->5 CF
    res_del = server.vincular_tareas_ms_project(
        predecesora_id=2,
        sucesora_id=5,
        accion="eliminar",
        confirmado=True,
    )
    assert res_del["status"] == "ok"
    assert res_del["items"][0]["action_performed"] == "removed"
    assert t_d.Predecessors == ""

    res_rep = server.vincular_tareas_ms_project(
        predecesora_id=4,
        sucesora_id=5,
        tipo_vinculo="CF",
        reemplazar_predecesoras_existentes=True,
        confirmado=True,
    )
    assert res_rep["status"] == "ok"
    assert res_rep["replaced_existing_on_successors"] == [5]
    assert t_d.Predecessors == "4SF"

    # 3. Bloquear dependencia jerárquica padre->hija
    err_hier = server.vincular_tareas_ms_project(
        predecesora_id=1, sucesora_id=2, confirmado=True
    )
    assert err_hier["status"] == "error"
    assert err_hier["error_code"] == "hierarchy_dependency_not_allowed"


def test_create_and_assign_work_material_and_cost_equipment_com_1101_safe(
    isolated_adapter,
) -> None:
    t_cap = FakeCOMTask(
        ID=1, UniqueID=101, Name="Capítulo Tierras", Summary=True, OutlineLevel=1
    )
    t_exc = FakeCOMTask(
        ID=2,
        UniqueID=102,
        Name="Excavación mecánica",
        Duration=2400.0,  # 5 días = 40h
        OutlineLevel=2,
    )
    project = FakeCOMProject(tasks=[t_cap, t_exc], enforce_readonly_summary=True)
    server.set_project_adapter(
        DesktopCOMAdapter(com_loader=lambda: FakeCOMApplication(project))
    )

    # Crear y asignar Work + Material + Coste sin disparar FakeCOMError(1101)
    res = server.asignar_equipos_ms_project(
        tarea_id=2,
        equipos=[
            {
                "nombre_recurso": "Retroexcavadora CAT",
                "tipo_recurso": "trabajo",
                "unidades": 2.0,
                "grupo": "Maquinaria",
                "tarifa_estandar": 65.0,
                "tarifa_horas_extra": 90.0,
                "unidades_maximas": 2.0,
            },
            {
                "nombre_recurso": "Acero B500S",
                "tipo_recurso": "material",
                "unidades": 1200.0,
                "grupo": "Materiales",
                "etiqueta_material": "kg",
                "tarifa_estandar": 1.45,
            },
            {
                "nombre_recurso": "Subcontrata Ensayos",
                "tipo_recurso": "coste",
                "grupo": "Ensayos",
                "coste_asignacion": 3500.0,
            },
        ],
        crear_si_no_existe=True,
        confirmado=True,
    )
    assert res["status"] == "ok"
    assert res["resources_created_count"] == 3
    assert res["assignments_created_count"] == 3
    assert len(project.Resources) == 3

    by_name = {a["resource_name"]: a for a in res["assignments"]}
    assert by_name["Retroexcavadora CAT"]["work_hours"] == pytest.approx(80.0)
    assert by_name["Retroexcavadora CAT"]["assignment_cost"] == pytest.approx(5200.0)
    assert by_name["Acero B500S"]["units"] == pytest.approx(1200.0)
    assert by_name["Acero B500S"]["assignment_cost"] == pytest.approx(1740.0)
    assert by_name["Subcontrata Ensayos"]["assignment_cost"] == pytest.approx(3500.0)

    # Actualizar unidades de equipo ya asignado
    res_upd = server.asignar_equipos_ms_project(
        tarea_id=2,
        nombre_recurso="Retroexcavadora CAT",
        unidades=1.0,
        modo_si_ya_asignado="actualizar",
        confirmado=True,
    )
    assert res_upd["status"] == "ok"
    assert res_upd["assignments_updated_count"] == 1
    assert res_upd["assignments"][0]["action_performed"] == "updated"
    assert res_upd["assignments"][0]["assignment_cost"] == pytest.approx(2600.0)

    # Omitir y error si ya está asignado
    res_skip = server.asignar_equipos_ms_project(
        tarea_id=2,
        nombre_recurso="Retroexcavadora CAT",
        unidades=3.0,
        modo_si_ya_asignado="omitir",
        confirmado=True,
    )
    assert res_skip["status"] == "ok"
    assert res_skip["assignments"][0]["action_performed"] == "skipped"

    err_dup = server.asignar_equipos_ms_project(
        tarea_id=2,
        nombre_recurso="Retroexcavadora CAT",
        unidades=3.0,
        modo_si_ya_asignado="error",
        confirmado=True,
    )
    assert err_dup["status"] == "error"
    assert err_dup["error_code"] == "resource_already_assigned"

    # Prohibido asignar a tarea resumen
    err_sum = server.asignar_equipos_ms_project(
        tarea_id=1,
        nombre_recurso="Retroexcavadora CAT",
        confirmado=True,
    )
    assert err_sum["status"] == "error"
    assert err_sum["error_code"] == "cannot_assign_resource_to_summary"

    # Verificar que consultar_equipos_y_costes recoge los 3 equipos asignados
    eq_report = server.consultar_equipos_y_costes(tarea_id=2)
    assert eq_report["status"] == "ok"
    assert {e["name"] for e in eq_report["equipment_summary"]} == {
        "Retroexcavadora CAT",
        "Acero B500S",
        "Subcontrata Ensayos",
    }


@pytest.mark.asyncio
async def test_csom_and_gemini_orchestrator_hitl_for_edits_links_and_equipment(
    isolated_adapter,
) -> None:
    # Parte A: CSOM REST para las 4 operaciones
    config = ProjectOnlineConfig(
        site_url="https://contoso.sharepoint.com/sites/pwa",
        project_id="proj-guid-456",
        bearer_token="fake-token",
    )
    transport = _RecordingCSOMTransport(
        draft_tasks=[
            {"Id": "t-guid-1", "TaskIndex": 1, "Name": "Demoliciones", "Duration": "5d", "OutlineLevel": 1, "PercentComplete": 0},
            {"Id": "t-guid-2", "TaskIndex": 2, "Name": "Excavación", "Duration": "10d", "OutlineLevel": 1, "PercentComplete": 0},
        ],
    )
    csom = ProjectOnlineCSOMAdapter(config=config, http_transport=transport)

    csom_prog = csom.update_task_progress(
        tarea_id=1, porcentaje_completado=100.0, fin_real="2026-06-10"
    )
    assert csom_prog.updated_count == 1
    assert csom_prog.updated_tasks[0].percent_complete == pytest.approx(100.0)

    csom_edit = csom.update_task(
        tarea_id=2, duracion_dias=12.0, notas="Ampliación zanja", modo_notas="reemplazar"
    )
    assert csom_edit.duration_days == pytest.approx(12.0)
    assert csom_edit.notes == "Ampliación zanja"

    csom_link = csom.manage_task_links(
        predecesora_id=1, sucesora_id=2, tipo_vinculo="CC", retardo_dias=3.0
    )
    assert csom_link.links_processed == 1
    assert csom_link.items[0].link_type == "SS"
    assert transport.draft_links[-1]["DependencyType"] == 3
    assert transport.draft_links[-1]["LinkLag"] == 14400

    csom_eq = csom.assign_equipment_to_tasks(
        tarea_id=2,
        nombre_recurso="Motoniveladora",
        tipo_recurso="trabajo",
        unidades=1.0,
        tarifa_estandar=75.0,
        crear_si_no_existe=True,
    )
    assert csom_eq.resources_created_count == 1
    assert csom_eq.assignments_created_count == 1
    assert any(url.endswith("/Draft/publish(true)") for _, url, _ in transport.calls)
    assert any(url.endswith("/Draft/checkIn(true)") for _, url, _ in transport.calls)

    # Parte B: Orquestador Gemini con compuerta HITL
    project = FakeCOMProject(
        tasks=[
            FakeCOMTask(ID=1, UniqueID=101, Name="Replanteo", Duration=480.0),
            FakeCOMTask(ID=2, UniqueID=102, Name="Movimiento tierras", Duration=2400.0),
        ],
        enforce_readonly_summary=True,
    )
    server.set_project_adapter(
        DesktopCOMAdapter(com_loader=lambda: FakeCOMApplication(project))
    )

    stub_pause = _StubGenAIClient(
        responses=[
            _FakeGenerateResponse(
                candidates=[
                    _FakeCandidate(
                        content=_FakeContent(
                            parts=[
                                _FakePart(
                                    function_call=_FakeFunctionCall(
                                        name="vincular_tareas_ms_project",
                                        args={
                                            "predecesora_id": 1,
                                            "sucesora_id": 2,
                                            "tipo_vinculo": "CC",
                                            "retardo_dias": 2.0,
                                            "confirmado": False,
                                        },
                                    )
                                )
                            ]
                        )
                    )
                ]
            ),
            _FakeGenerateResponse(
                candidates=[
                    _FakeCandidate(
                        content=_FakeContent(
                            parts=[_FakePart(text="Propuesto vínculo CC+2d pendiente de confirmación.")]
                        )
                    )
                ],
                text="Propuesto vínculo CC+2d pendiente de confirmación.",
            ),
        ]
    )
    orch_pause = MSProjectGeminiOrchestrator(genai_client=stub_pause, in_process=True)
    paused = await orch_pause.run_prompt(
        "Vincula las tareas 1 y 2 tipo CC con 2 días de retardo.",
        confirmation_handler=None,
    )
    assert len(paused.pending_confirmations) == 1
    assert paused.pending_confirmations[0]["proposed_action"]["operation"] == "manage_task_links"
    assert [t for t in project.Tasks if t is not None][1].Predecessors == ""

    stub_ok = _StubGenAIClient(
        responses=[
            _FakeGenerateResponse(
                candidates=[
                    _FakeCandidate(
                        content=_FakeContent(
                            parts=[
                                _FakePart(
                                    function_call=_FakeFunctionCall(
                                        name="asignar_equipos_ms_project",
                                        args={
                                            "tarea_id": 2,
                                            "nombre_recurso": "Compactador tándem",
                                            "tipo_recurso": "trabajo",
                                            "unidades": 1.0,
                                            "tarifa_estandar": 55.0,
                                            "confirmado": False,
                                        },
                                    )
                                )
                            ]
                        )
                    )
                ]
            ),
            _FakeGenerateResponse(
                candidates=[
                    _FakeCandidate(
                        content=_FakeContent(
                            parts=[_FakePart(text="Equipo creado y asignado tras tu aprobación.")]
                        )
                    )
                ],
                text="Equipo creado y asignado tras tu aprobación.",
            ),
        ]
    )
    orch_ok = MSProjectGeminiOrchestrator(genai_client=stub_ok, in_process=True)
    seen: list[dict[str, Any]] = []

    def _approve(proposal: dict[str, Any]) -> bool:
        seen.append(proposal)
        return True

    approved = await orch_ok.run_prompt(
        "Crea y asigna el Compactador tándem a 55 €/h en la tarea 2.",
        confirmation_handler=_approve,
    )
    assert len(seen) == 1
    assert seen[0]["operation"] == "assign_equipment"
    assert any(
        c["name"] == "asignar_equipos_ms_project"
        and c["args"].get("confirmado") is True
        and c["result"].get("status") == "ok"
        for c in approved.tool_calls_executed
    )
    assert any(r is not None and r.Name == "Compactador tándem" for r in project.Resources)
