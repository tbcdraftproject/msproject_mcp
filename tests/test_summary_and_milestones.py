"""Pruebas de creación de tareas resumen e hitos en MS Project (COM, CSOM, MCP y HITL)."""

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
from tests.conftest import FakeCOMApplication, FakeCOMProject, FakeCOMTask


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
    """Captura llamadas HTTP REST contra SharePoint / Project Online CSOM."""

    def __init__(self, existing_tasks: list[dict[str, Any]] | None = None) -> None:
        self.calls: list[tuple[str, str, dict[str, Any] | None]] = []
        self._existing = list(existing_tasks or [])
        self._next_id = len(self._existing) + 1

    def __call__(
        self,
        method: str,
        url: str,
        headers: dict[str, str],
        payload: dict[str, Any] | None,
    ) -> tuple[int, dict[str, Any]]:
        self.calls.append((method, url, payload))
        if method == "GET" and url.endswith("/Draft/Tasks"):
            return (200, {"d": {"results": list(self._existing)}})
        if method == "POST" and url.endswith("/Draft/Tasks/add"):
            task_idx = self._next_id
            self._next_id += 1
            body = payload or {}
            return (
                200,
                {
                    "d": {
                        "Id": body.get("Id", f"guid-{task_idx}"),
                        "Name": body.get("Name", ""),
                        "Duration": body.get("Duration", "0d"),
                        "IsMilestone": bool(body.get("IsMilestone", False)),
                        "Start": body.get("Start"),
                        "TaskIndex": task_idx,
                    }
                },
            )
        return (200, {"d": {}})


@pytest.fixture()
def isolated_adapter():
    try:
        yield
    finally:
        server.set_project_adapter(None)


def test_hitl_gate_blocks_unconfirmed_milestone_and_summary_creation(
    isolated_adapter,
) -> None:
    project = FakeCOMProject(
        tasks=[FakeCOMTask(ID=1, UniqueID=101, Name="Replanteo", Duration=960.0)],
        enforce_readonly_summary=True,
    )
    server.set_project_adapter(
        DesktopCOMAdapter(com_loader=lambda: FakeCOMApplication(project))
    )

    hito_preview = server.crear_hito_ms_project(
        nombre="Hito: Replanteo aprobado",
        fecha="2026-06-15",
        predecesora_id=1,
        confirmado=False,
    )
    assert hito_preview["status"] == "pending_confirmation"
    assert hito_preview["requires_user_confirmation"] is True
    assert hito_preview["proposed_action"]["operation"] == "create_milestone"
    assert hito_preview["proposed_action"]["is_milestone"] is True
    assert hito_preview["proposed_action"]["duracion_dias"] == pytest.approx(0.0)
    assert len(project.Tasks) == 1

    resumen_preview = server.crear_tarea_resumen_ms_project(
        nombre="Capítulo Obra Civil",
        subtareas=[
            {"nombre": "Zanjas", "duracion_dias": 4},
            {
                "nombre": "Hito: Fin Obra Civil",
                "tipo_tarea": "hito",
                "vincular_con_anterior": True,
            },
        ],
        confirmado=False,
    )
    assert resumen_preview["status"] == "pending_confirmation"
    assert resumen_preview["requires_user_confirmation"] is True
    assert resumen_preview["proposed_action"]["operation"] == "create_summary_task"
    assert resumen_preview["proposed_action"]["is_summary"] is True
    assert len(resumen_preview["proposed_action"]["subtareas"]) == 2
    assert len(project.Tasks) == 1

    generic_preview = server.crear_tarea_ms_project(
        nombre="Hito vía herramienta genérica",
        tipo_tarea="hito",
        confirmado=False,
    )
    assert generic_preview["status"] == "pending_confirmation"
    assert generic_preview["proposed_action"]["is_milestone"] is True
    assert len(project.Tasks) == 1


def test_create_milestone_top_level_dated_and_nested_in_chapter(
    isolated_adapter, sample_com_project
) -> None:
    tasks = [t for t in sample_com_project.Tasks]
    project = FakeCOMProject(
        name=sample_com_project.Name,
        hours_per_day=sample_com_project.HoursPerDay,
        tasks=tasks,
        resources=list(sample_com_project.Resources),
        enforce_readonly_summary=True,
    )
    server.set_project_adapter(
        DesktopCOMAdapter(com_loader=lambda: FakeCOMApplication(project))
    )

    # 1. Hito de nivel superior con fecha, coste y notas
    res_top = server.crear_hito_ms_project(
        nombre="Hito: Entrega Provisional",
        fecha="2026-07-15",
        coste=5000.0,
        notas="Hito contractual de certificación",
        confirmado=True,
    )
    assert res_top["status"] == "ok"
    assert res_top["is_milestone"] is True
    assert res_top["task_type"] == "hito"
    assert res_top["duration_days"] == pytest.approx(0.0)
    assert res_top["outline_level"] == 1

    created_top = [
        t for t in project.Tasks if t is not None and t.Name == "Hito: Entrega Provisional"
    ][0]
    assert created_top.Milestone is True
    assert created_top.Duration == pytest.approx(0.0)
    assert created_top.Cost == pytest.approx(5000.0)
    assert created_top.Notes == "Hito contractual de certificación"
    assert created_top.OutlineLevel == 1
    assert "2026-07-15" in str(created_top.Start)

    # 2. Hito anidado dentro del capítulo 1 ('Fase 01 - Demoliciones') y enlazado a la tarea 3
    res_nested = server.crear_hito_ms_project(
        nombre="Hito: Cierre Fase 01",
        predecesora_id=3,
        tarea_resumen_padre_id=1,
        confirmado=True,
    )
    assert res_nested["status"] == "ok"
    assert res_nested["is_milestone"] is True
    assert res_nested["outline_level"] == 2
    assert res_nested["parent_summary_id"] == 1

    non_none = [t for t in project.Tasks if t is not None]
    nested_idx = [
        i for i, t in enumerate(non_none) if t.Name == "Hito: Cierre Fase 01"
    ][0]
    nested_task = non_none[nested_idx]
    assert nested_task.Milestone is True
    assert nested_task.OutlineLevel == 2
    assert nested_task.Predecessors == "3"
    # Debe insertarse al final del subárbol de Fase 01, antes de las tareas de nivel 1 posteriores
    assert non_none[nested_idx + 1].OutlineLevel == 1


def test_create_summary_task_with_subtasks_and_readonly_com_summary(
    isolated_adapter,
) -> None:
    project = FakeCOMProject(
        tasks=[
            FakeCOMTask(
                ID=1,
                UniqueID=101,
                Name="Trabajos previos",
                Duration=960.0,
                Cost=3000.0,
            ),
        ],
        enforce_readonly_summary=True,
    )
    server.set_project_adapter(
        DesktopCOMAdapter(com_loader=lambda: FakeCOMApplication(project))
    )

    res = server.crear_tarea_resumen_ms_project(
        nombre="Capítulo Estructuras",
        subtareas=[
            {"nombre": "Cimentación", "duracion_dias": 5, "coste": 12000.0},
            {
                "nombre": "Pilares",
                "duracion_dias": 3,
                "vincular_con_anterior": True,
                "coste": 8000.0,
            },
            {
                "nombre": "Hito: Fin Estructuras",
                "tipo_tarea": "hito",
                "vincular_con_anterior": True,
            },
        ],
        confirmado=True,
    )
    assert res["status"] == "ok"
    assert res["task_type"] == "resumen"
    assert res["is_summary"] is True
    assert res["outline_level"] == 1
    assert len(res["created_subtasks"]) == 3

    non_none = [t for t in project.Tasks if t is not None]
    names = [t.Name for t in non_none]
    assert names == [
        "Trabajos previos",
        "Capítulo Estructuras",
        "Cimentación",
        "Pilares",
        "Hito: Fin Estructuras",
    ]
    cap = non_none[1]
    sub1, sub2, hito = non_none[2], non_none[3], non_none[4]
    assert cap.Summary is True
    assert cap.OutlineLevel == 1
    assert sub1.OutlineLevel == 2
    assert sub2.OutlineLevel == 2
    assert hito.OutlineLevel == 2
    assert hito.Milestone is True
    assert hito.Duration == pytest.approx(0.0)
    assert sub2.Predecessors == str(sub1.ID)
    assert hito.Predecessors == str(sub2.ID)
    assert cap.Cost == pytest.approx(20000.0)


def test_create_summary_task_grouping_existing_tasks(isolated_adapter) -> None:
    t1 = FakeCOMTask(
        ID=1, UniqueID=101, Name="Excavación", Duration=1920.0, Cost=1000.0
    )
    t2 = FakeCOMTask(
        ID=2,
        UniqueID=102,
        Name="Hormigón limpieza",
        Duration=960.0,
        Cost=2000.0,
        Predecessors="1",
    )
    t3 = FakeCOMTask(
        ID=3, UniqueID=103, Name="Urbanización final", Duration=1440.0, Cost=4000.0
    )
    project = FakeCOMProject(tasks=[t1, t2, t3], enforce_readonly_summary=True)
    adapter = DesktopCOMAdapter(com_loader=lambda: FakeCOMApplication(project))
    server.set_project_adapter(adapter)

    res = server.crear_tarea_resumen_ms_project(
        nombre="Capítulo Cimentación",
        subtareas_existentes_ids=[1, 2],
        confirmado=True,
    )
    assert res["status"] == "ok"
    assert res["is_summary"] is True
    assert res["task_type"] == "resumen"
    assert len(res["grouped_existing_task_ids"]) == 2

    non_none = [t for t in project.Tasks if t is not None]
    assert [t.Name for t in non_none] == [
        "Capítulo Cimentación",
        "Excavación",
        "Hormigón limpieza",
        "Urbanización final",
    ]
    cap = non_none[0]
    assert cap.ID == 1
    assert cap.Summary is True
    assert cap.OutlineLevel == 1
    assert non_none[1].OutlineLevel == 2
    assert non_none[2].OutlineLevel == 2
    assert non_none[2].Predecessors == str(non_none[1].ID)
    assert non_none[3].OutlineLevel == 1
    assert cap.Cost == pytest.approx(3000.0)

    # El resumen ejecutivo debe excluir la tarea resumen al contar tareas operativas
    summary_report = adapter.get_project_status_summary()
    assert summary_report.total_tasks == 3


@pytest.mark.asyncio
async def test_csom_and_gemini_orchestrator_milestone_and_summary_hitl(
    isolated_adapter,
) -> None:
    # Parte A: CSOM creación de hito y tarea resumen con subtareas
    config = ProjectOnlineConfig(
        site_url="https://contoso.sharepoint.com/sites/pwa",
        project_id="proj-guid-123",
        bearer_token="fake-token",
    )
    transport = _RecordingCSOMTransport()
    csom_adapter = ProjectOnlineCSOMAdapter(
        config=config,
        http_transport=transport,
    )
    csom_hito = csom_adapter.create_task(
        nombre="Hito CSOM",
        tipo_tarea="hito",
        fecha_inicio="2026-08-01",
        notas="Entrega en Project Online",
    )
    assert csom_hito.status == "ok"
    assert csom_hito.is_milestone is True
    assert csom_hito.duration_days == pytest.approx(0.0)

    post_hito = [
        payload
        for method, url, payload in transport.calls
        if method == "POST" and url.endswith("/Draft/Tasks/add")
    ][-1]
    assert post_hito is not None
    assert post_hito["IsMilestone"] is True
    assert post_hito["Duration"] == "0d"
    assert "2026-08-01" in str(post_hito["Start"])
    assert any(url.endswith("/Draft/publish(true)") for _, url, _ in transport.calls)
    assert any(url.endswith("/Draft/checkIn(true)") for _, url, _ in transport.calls)

    transport_sum = _RecordingCSOMTransport()
    csom_adapter_sum = ProjectOnlineCSOMAdapter(
        config=config,
        http_transport=transport_sum,
    )
    csom_sum = csom_adapter_sum.create_task(
        nombre="Capítulo CSOM",
        tipo_tarea="resumen",
        subtareas=[
            {"nombre": "Partida A", "duracion_dias": 4},
            {"nombre": "Hito B", "tipo_tarea": "hito", "vincular_con_anterior": True},
        ],
    )
    assert csom_sum.status == "ok"
    assert csom_sum.is_summary is True
    assert len(csom_sum.created_subtasks) == 2
    assert any(
        url.endswith("/Draft/TaskLinks/add")
        for method, url, _ in transport_sum.calls
        if method == "POST"
    )

    # Parte B: Orquestador Gemini con compuerta HITL para crear_hito_ms_project y crear_tarea_resumen_ms_project
    project = FakeCOMProject(
        tasks=[FakeCOMTask(ID=1, UniqueID=101, Name="Base", Duration=480.0)],
        enforce_readonly_summary=True,
    )
    server.set_project_adapter(
        DesktopCOMAdapter(com_loader=lambda: FakeCOMApplication(project))
    )

    stub_client = _StubGenAIClient(
        responses=[
            _FakeGenerateResponse(
                candidates=[
                    _FakeCandidate(
                        content=_FakeContent(
                            parts=[
                                _FakePart(
                                    function_call=_FakeFunctionCall(
                                        name="crear_tarea_resumen_ms_project",
                                        args={
                                            "nombre": "Capítulo Instalaciones",
                                            "subtareas": [
                                                {"nombre": "Cableado", "duracion_dias": 3},
                                                {
                                                    "nombre": "Hito: Legalización",
                                                    "tipo_tarea": "hito",
                                                    "vincular_con_anterior": True,
                                                },
                                            ],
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
                            parts=[_FakePart(text="He propuesto el capítulo e hito.")]
                        )
                    )
                ],
                text="He propuesto el capítulo e hito.",
            ),
        ]
    )
    orchestrator = MSProjectGeminiOrchestrator(
        genai_client=stub_client,
        in_process=True,
    )
    paused = await orchestrator.run_prompt(
        "Crea el capítulo Instalaciones con Cableado y su hito final.",
        confirmation_handler=None,
    )
    assert len(paused.pending_confirmations) == 1
    assert (
        paused.pending_confirmations[0]["proposed_action"]["operation"]
        == "create_summary_task"
    )
    # Sin confirmar no debe haberse añadido nada a MS Project
    assert len(project.Tasks) == 1

    # Ahora con aprobación explícita HITL
    stub_client_ok = _StubGenAIClient(
        responses=[
            _FakeGenerateResponse(
                candidates=[
                    _FakeCandidate(
                        content=_FakeContent(
                            parts=[
                                _FakePart(
                                    function_call=_FakeFunctionCall(
                                        name="crear_hito_ms_project",
                                        args={
                                            "nombre": "Hito: Entrega Final",
                                            "fecha": "2026-09-01",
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
                            parts=[_FakePart(text="Hito creado tras tu confirmación.")]
                        )
                    )
                ],
                text="Hito creado tras tu confirmación.",
            ),
        ]
    )
    orchestrator_ok = MSProjectGeminiOrchestrator(
        genai_client=stub_client_ok,
        in_process=True,
    )
    seen_proposals: list[dict[str, Any]] = []

    def _approve(proposal: dict[str, Any]) -> bool:
        seen_proposals.append(proposal)
        return True

    approved = await orchestrator_ok.run_prompt(
        "Crea el hito Entrega Final el 2026-09-01.",
        confirmation_handler=_approve,
    )
    assert len(seen_proposals) == 1
    assert seen_proposals[0]["operation"] == "create_milestone"
    assert any(
        c["name"] == "crear_hito_ms_project"
        and c["args"].get("confirmado") is True
        and c["result"].get("status") == "ok"
        for c in approved.tool_calls_executed
    )
    assert any(
        t is not None and t.Name == "Hito: Entrega Final" and t.Milestone
        for t in project.Tasks
    )
