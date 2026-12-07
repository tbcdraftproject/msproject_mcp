"""Pruebas del puente directo Excel BC3 -> Microsoft Project (búsqueda, cálculo, WBS COM/CSOM y HITL)."""

from __future__ import annotations

import json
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
from tests.test_summary_and_milestones import (
    _FakeCandidate,
    _FakeContent,
    _FakeFunctionCall,
    _FakeGenerateResponse,
    _FakePart,
    _RecordingCSOMTransport,
    _StubGenAIClient,
)


@pytest.fixture()
def isolated_bridge():
    try:
        yield
    finally:
        server.set_excel_engine(None)
        server.set_project_adapter(None)


def test_buscar_presupuesto_excel_chapters_text_accents_and_resource(
    isolated_bridge: None,
) -> None:
    # 1. Capítulos raíz 01..10 en PBL con coef CI 1.06 y total proyecto > 20M EUR
    caps = server.buscar_presupuesto_excel(
        hoja="PBL ",
        naturaleza="capitulos",
        nivel_maximo_capitulo=1,
        limite=50,
    )
    assert caps["status"] == "ok"
    assert caps["hoja"] == "PBL "
    assert caps["coef_costes_indirectos"] == pytest.approx(1.06)
    assert caps["total_proyecto_pem"] > 20_000_000.0
    root_codes = [item["codigo"] for item in caps["items"]]
    assert root_codes == [
        "01",
        "02",
        "03",
        "04",
        "05",
        "06",
        "07",
        "08",
        "09",
        "10",
    ]

    # 2. Búsqueda insensible a tildes ("rio dilar") encuentra 02.02.01
    accent_search = server.buscar_presupuesto_excel(
        hoja="PBL ",
        texto="rio dilar",
        limite=20,
    )
    assert accent_search["status"] == "ok"
    assert any(
        item["codigo"] == "02.02.01"
        and "DÍLAR" in item["resumen"].upper()
        for item in accent_search["items"]
    )

    # 3. Filtrado por subcapítulo 01.02 solo partidas
    partidas_01_02 = server.buscar_presupuesto_excel(
        hoja="PBL ",
        capitulo="01.02",
        naturaleza="partidas",
        limite=20,
    )
    assert partidas_01_02["status"] == "ok"
    assert [p["codigo"] for p in partidas_01_02["items"]] == [
        "C320a0e",
        "C330d0bcbe",
        "C330e0bcbe",
        "C65800ad",
    ]

    # 4. Recurso estático project://presupuesto/estructura
    res_json = server.obtener_estructura_presupuesto_recurso()
    res_payload = json.loads(res_json)
    assert res_payload["status"] == "ok"
    assert all(item["naturaleza"] == "Capítulo" for item in res_payload["items"])
    assert all(item["nivel_wbs"] <= 3 for item in res_payload["items"])
    assert any(item["codigo"] == "02.02.01" for item in res_payload["items"])


def test_import_leaf_bc3_chapter_01_02_hitl_and_com_execution(
    isolated_bridge: None,
) -> None:
    pred_task = FakeCOMTask(
        ID=1,
        UniqueID=101,
        Name="Replanteo topográfico inicial",
        Duration=960.0,
        Cost=2500.0,
        OutlineLevel=1,
        enforce_readonly_summary=True,
    )
    project = FakeCOMProject(
        name="ObraBC3_01_02.mpp",
        tasks=[pred_task],
        enforce_readonly_summary=True,
    )
    server.set_project_adapter(
        DesktopCOMAdapter(com_loader=lambda: FakeCOMApplication(project))
    )

    # 1. Modo por defecto condensado (solo_capitulos) con confirmado=False no muta MS Project
    preview_cond = server.importar_capitulo_excel_a_ms_project(
        hoja="PBL ",
        codigo_capitulo="01.02",
        predecesora_id=1,
        confirmado=False,
    )
    assert preview_cond["status"] == "pending_confirmation"
    assert preview_cond["proposed_action"]["modo_desglose"] == "solo_capitulos"
    assert preview_cond["proposed_action"]["total_resumenes"] == 1
    assert preview_cond["proposed_action"]["total_tareas_operativas"] == 1
    assert preview_cond["proposed_action"]["total_hitos"] == 1
    assert "[CBS_TRACE:" in preview_cond["proposed_action"]["nodos_vista_previa"][1]["notas"]

    # 2. Selección explícita acotada (modo_desglose='partidas', 4 <= 15) con HITL
    preview = server.importar_capitulo_excel_a_ms_project(
        hoja="PBL ",
        codigo_capitulo="01.02",
        modo_desglose="partidas",
        predecesora_id=1,
        confirmado=False,
    )
    assert preview["status"] == "pending_confirmation"
    assert preview["requires_user_confirmation"] is True
    proposed = preview["proposed_action"]
    assert proposed["operation"] == "import_excel_bc3_chapter"
    assert proposed["total_resumenes"] == 1
    assert proposed["total_tareas_operativas"] == 4
    assert proposed["total_hitos"] == 1
    assert proposed["vista_previa_truncada"] is False
    assert len(proposed["nodos_vista_previa"]) == 6
    assert len([t for t in project.Tasks if t is not None]) == 1

    # 3. Confirmación ejecuta árbol completo respetando Summary read-only y vínculos
    executed = server.importar_capitulo_excel_a_ms_project(
        hoja="PBL ",
        codigo_capitulo="01.02",
        modo_desglose="partidas",
        predecesora_id=1,
        confirmado=True,
    )
    assert executed["status"] == "ok"
    assert executed["summary_tasks_created"] == 1
    assert executed["operational_tasks_created"] == 4
    assert executed["milestones_created"] == 1
    assert executed["links_created"] == 5
    assert executed["root_name"] == "[01.02] MOVIMIENTO DE TIERRAS"
    assert executed["total_cost"] == pytest.approx(1011736.58)

    created = executed["created_tasks"]
    assert len(created) == 6
    assert created[0]["task_type"] == "resumen"
    assert created[0]["outline_level"] == 1
    assert created[1]["predecessors"] == "1"
    for idx in range(2, 5):
        assert created[idx]["predecessors"] == str(created[idx - 1]["task_id"])
    assert created[5]["task_type"] == "hito"
    assert created[5]["name"] == "Hito: Fin [01.02] MOVIMIENTO DE TIERRAS"
    assert created[5]["predecessors"] == str(created[4]["task_id"])

    com_root = next(
        t for t in project.Tasks if t is not None and t.ID == executed["root_task_id"]
    )
    assert com_root.Summary is True
    assert com_root.Cost == pytest.approx(1011736.58)

    # 4. También soporta anidamiento dentro de una tarea resumen padre existente (condensado por defecto)
    nested = server.importar_capitulo_excel_a_ms_project(
        hoja="PBL ",
        codigo_capitulo="01.02",
        tarea_resumen_padre_id=executed["root_task_id"],
        confirmado=True,
    )
    assert nested["status"] == "ok"
    assert nested["parent_summary_id"] == executed["root_task_id"]
    assert nested["operational_tasks_created"] == 1
    assert nested["created_tasks"][0]["outline_level"] == 2
    assert nested["created_tasks"][1]["outline_level"] == 3


def test_import_multilevel_bc3_chapter_02_02_01_preserves_subchapters_and_cpm(
    isolated_bridge: None,
) -> None:
    project = FakeCOMProject(
        name="PuenteDilar_CPM.mpp",
        tasks=[
            FakeCOMTask(
                ID=1,
                UniqueID=101,
                Name="Hito inicio obra",
                Duration=0.0,
                Milestone=True,
                OutlineLevel=1,
                enforce_readonly_summary=True,
            )
        ],
        enforce_readonly_summary=True,
    )
    server.set_project_adapter(
        DesktopCOMAdapter(com_loader=lambda: FakeCOMApplication(project))
    )

    # 1. Intentar volcado 1:1 de las 26 partidas en 02.02.01 debe bloquearse por Regla 1 (>15)
    blocked = server.importar_capitulo_excel_a_ms_project(
        hoja="PBL ",
        codigo_capitulo="02.02.01",
        modo_desglose="partidas",
        confirmado=False,
    )
    assert blocked["status"] == "error"
    assert blocked["error_code"] == "cbs_1to1_mapping_blocked"
    assert blocked["total_partidas_detectadas"] == 26
    assert len([t for t in project.Tasks if t is not None]) == 1

    # 2. Por defecto (modo condensado solo_capitulos) crea resumen raíz + 3 EE de subcapítulos + hito
    imported = server.importar_capitulo_excel_a_ms_project(
        hoja="PBL ",
        codigo_capitulo="02.02.01",
        conservar_subcapitulos=True,
        tipo_vinculo="CC",
        retardo_dias=2.0,
        fecha_inicio="2026-07-01",
        confirmado=True,
    )
    assert imported["status"] == "ok"
    assert imported["summary_tasks_created"] == 1
    assert imported["operational_tasks_created"] == 3
    assert imported["milestones_created"] == 1
    assert imported["links_created"] == 3

    created = imported["created_tasks"]
    summaries = [c for c in created if c["task_type"] == "resumen"]
    ops = [c for c in created if c["task_type"] == "normal"]
    miles = [c for c in created if c["task_type"] == "hito"]
    assert [s["code"] for s in summaries] == ["02.02.01"]
    assert [op["code"] for op in ops] == ["02.02.01.01", "02.02.01.02", "02.02.01.03"]
    assert summaries[0]["outline_level"] == 1
    assert all(op["outline_level"] == 2 for op in ops)
    assert len(miles) == 1
    assert miles[0]["outline_level"] == 2
    assert "SS+2d" in ops[1]["predecessors"]

    # 3. El analizador CPM evalúa sin errores la red condensada e incluye códigos CBS en status
    cpm = server.analizar_ruta_critica()
    assert cpm["status"] == "ok"
    assert cpm["has_dependency_cycle"] is False
    assert cpm["critical_tasks_count"] >= 1
    assert cpm["cpm_network_duration_days"] > 0.0

    # 4. Conservar_subcapitulos=False también mantiene el resumen único y 3 elementos condensados
    flat_project = FakeCOMProject(name="PlanoDilar.mpp", enforce_readonly_summary=True)
    server.set_project_adapter(
        DesktopCOMAdapter(com_loader=lambda: FakeCOMApplication(flat_project))
    )
    flat = server.importar_capitulo_excel_a_ms_project(
        hoja="PBL ",
        codigo_capitulo="02.02.01",
        conservar_subcapitulos=False,
        confirmado=True,
    )
    assert flat["status"] == "ok"
    assert flat["summary_tasks_created"] == 1
    assert flat["operational_tasks_created"] == 3
    assert flat["milestones_created"] == 1
    assert all(
        c["outline_level"] == 2
        for c in flat["created_tasks"]
        if c["task_type"] == "normal"
    )


def test_import_solo_capitulos_mode_lump_sum_chapter_10_custom_selection_and_div0(
    isolated_bridge: None,
) -> None:
    project = FakeCOMProject(name="ModosBC3.mpp", enforce_readonly_summary=True)
    server.set_project_adapter(
        DesktopCOMAdapter(com_loader=lambda: FakeCOMApplication(project))
    )

    # 1. solo_capitulos con conservar_subcapitulos=True en 02.02
    solo_hier = server.importar_capitulo_excel_a_ms_project(
        hoja="PBL ",
        codigo_capitulo="02.02",
        modo_desglose="solo_capitulos",
        conservar_subcapitulos=True,
        confirmado=True,
    )
    assert solo_hier["status"] == "ok"
    assert solo_hier["summary_tasks_created"] == 3  # 02.02, 02.02.01, 02.02.03
    assert solo_hier["operational_tasks_created"] == 6  # 02.02.01.01..03, 02.02.02, 02.02.03.01..02
    assert solo_hier["milestones_created"] == 1
    assert solo_hier["total_cost"] == pytest.approx(2237268.45)

    # 2. solo_capitulos con conservar_subcapitulos=False aplana los 6 capítulos hoja
    solo_flat = server.importar_capitulo_excel_a_ms_project(
        hoja="PBL ",
        codigo_capitulo="02.02",
        modo_desglose="solo_capitulos",
        conservar_subcapitulos=False,
        confirmado=True,
    )
    assert solo_flat["status"] == "ok"
    assert solo_flat["summary_tasks_created"] == 1
    assert solo_flat["operational_tasks_created"] == 6
    assert solo_flat["milestones_created"] == 1

    # 3. Capítulo 10 (tanto alzado sin partidas hijas)
    cap10 = server.importar_capitulo_excel_a_ms_project(
        hoja="PBL ",
        codigo_capitulo="10",
        confirmado=True,
    )
    assert cap10["status"] == "ok"
    assert cap10["summary_tasks_created"] == 1
    assert cap10["operational_tasks_created"] == 1
    assert cap10["milestones_created"] == 1
    assert cap10["total_cost"] == pytest.approx(256190.14)

    # 4. Selección personalizada codigos_partidas con overrides de cantidad/precio/CI/rendimiento/equipos/fija
    custom = server.importar_capitulo_excel_a_ms_project(
        hoja="PBL ",
        codigos_partidas=["C320a0e", "C65800ad"],
        rendimientos_por_partida={"C320a0e": 1000.0},
        equipos_por_partida={"C320a0e": 2.0},
        duraciones_fijas_por_partida={"C65800ad": 5.0},
        cantidades_por_partida={"C320a0e": 20000.0},
        precios_por_partida={"C320a0e": 6.0},
        coef_costes_indirectos=1.10,
        nombre_resumen_personalizado="Lote Especial Tierras",
        confirmado=True,
    )
    assert custom["status"] == "ok"
    assert custom["root_name"] == "Lote Especial Tierras"
    assert custom["operational_tasks_created"] == 2
    ops_custom = [c for c in custom["created_tasks"] if c["task_type"] == "normal"]
    assert ops_custom[0]["code"] == "C320a0e"
    assert ops_custom[0]["duration_days"] == pytest.approx(10.0)
    assert ops_custom[0]["cost"] == pytest.approx(132000.0)
    assert ops_custom[1]["code"] == "C65800ad"
    assert ops_custom[1]["duration_days"] == pytest.approx(5.0)

    # Verificar ausencia de contaminación en llamadas posteriores sobre el libro real
    clean_after = server.buscar_presupuesto_excel(
        hoja="PBL ",
        capitulo="01.02",
        naturaleza="partidas",
        limite=10,
    )
    c320 = next(i for i in clean_after["items"] if i["codigo"] == "C320a0e")
    assert c320["cantidad"] == pytest.approx(28362.12)
    assert clean_after["coef_costes_indirectos"] == pytest.approx(1.06)

    # 5. División por cero en producción diaria o rendimiento devuelve error estructurado
    div0_prod = server.importar_capitulo_excel_a_ms_project(
        hoja="PBL ",
        codigo_capitulo="01.02",
        produccion_diaria_eur=0.0,
        confirmado=False,
    )
    assert div0_prod["status"] == "error"
    assert div0_prod["error_code"] == "excel_bc3_error"
    assert div0_prod.get("errores_formula") or "0" in str(div0_prod.get("message", ""))

    div0_rend = server.importar_capitulo_excel_a_ms_project(
        hoja="PBL ",
        codigo_capitulo="01.02",
        modo_desglose="partidas",
        rendimientos_por_partida={"C320a0e": 0.0},
        confirmado=False,
    )
    assert div0_rend["status"] == "error"
    assert div0_rend["error_code"] == "excel_bc3_error"
    assert any("DIV/0" in str(err) for err in div0_rend.get("errores_formula", []))


@pytest.mark.asyncio
async def test_csom_and_gemini_orchestrator_bc3_chapter_import_hitl(
    isolated_bridge: None,
) -> None:
    # Parte A: Volcado directo BC3 01.02 (selección acotada 4 partidas) hacia Project Online CSOM
    transport = _RecordingCSOMTransport()
    csom_adapter = ProjectOnlineCSOMAdapter(
        config=ProjectOnlineConfig(
            site_url="https://contoso.sharepoint.com/sites/pwa",
            project_id="proj-bc3-001",
            bearer_token="fake-token",
        ),
        http_transport=transport,
    )
    server.set_project_adapter(csom_adapter)

    csom_res = server.importar_capitulo_excel_a_ms_project(
        hoja="PBL ",
        codigo_capitulo="01.02",
        modo_desglose="partidas",
        confirmado=True,
    )
    assert csom_res["status"] == "ok"
    assert csom_res["summary_tasks_created"] == 1
    assert csom_res["operational_tasks_created"] == 4
    assert csom_res["milestones_created"] == 1
    assert csom_res["links_created"] == 4
    assert any(u.endswith("/checkOut()") for _, u, _ in transport.calls)
    task_adds = [
        p
        for m, u, p in transport.calls
        if m == "POST" and u.endswith("/Draft/Tasks/add") and p is not None
    ]
    assert len(task_adds) == 6
    assert any(p.get("IsMilestone") is True for p in task_adds)
    link_adds = [
        p
        for m, u, p in transport.calls
        if m == "POST" and u.endswith("/Draft/TaskLinks/add")
    ]
    assert len(link_adds) == 4
    assert any(u.endswith("/Draft/publish(true)") for _, u, _ in transport.calls)
    assert any(u.endswith("/Draft/checkIn(true)") for _, u, _ in transport.calls)

    # Parte B: Orquestador Gemini con aprobación HITL automática tras confirmado=False (modo por defecto condensado)
    project = FakeCOMProject(name="GeminiBC3.mpp", enforce_readonly_summary=True)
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
                                        name="importar_capitulo_excel_a_ms_project",
                                        args={
                                            "hoja": "PBL ",
                                            "codigo_capitulo": "01.02",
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
                            parts=[
                                _FakePart(
                                    text="Capítulo 01.02 volcado correctamente en MS Project."
                                )
                            ]
                        )
                    )
                ],
                text="Capítulo 01.02 volcado correctamente en MS Project.",
            ),
        ]
    )
    orchestrator = MSProjectGeminiOrchestrator(
        genai_client=stub_client,
        in_process=True,
    )
    seen_proposals: list[dict[str, Any]] = []

    def _approve(proposal: dict[str, Any]) -> bool:
        seen_proposals.append(proposal)
        return True

    result = await orchestrator.run_prompt(
        "Importa el subcapítulo 01.02 de la hoja PBL a MS Project.",
        confirmation_handler=_approve,
    )
    assert len(seen_proposals) == 1
    assert seen_proposals[0]["operation"] == "import_excel_bc3_chapter"
    assert any(
        call["name"] == "importar_capitulo_excel_a_ms_project"
        and call["args"].get("confirmado") is True
        and call["result"].get("status") == "ok"
        and call["result"].get("operational_tasks_created") == 1
        for call in result.tool_calls_executed
    )
    assert any(
        t is not None and t.Name == "[01.02] MOVIMIENTO DE TIERRAS" and t.Summary
        for t in project.Tasks
    )
