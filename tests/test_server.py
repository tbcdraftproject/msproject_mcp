"""Pruebas unitarias e integración ``stdio`` del servidor ``FastMCP``."""

from __future__ import annotations

import json
import os
import sys
from pathlib import Path

import pytest
from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client

from msproject_mcp.excel_engine import ExcelCalculationEngine
from msproject_mcp.project_adapter import DesktopCOMAdapter
from msproject_mcp.server import (
    calcular_parametros_tarea_excel,
    crear_tarea_ms_project,
    generar_informe_estado_proyecto,
    obtener_resumen_estado_proyecto,
    set_excel_engine,
    set_project_adapter,
)
from tests.conftest import FakeCOMApplication, FakeCOMProject


def test_tools_and_resource_with_mocked_com(
    excel_engine: ExcelCalculationEngine,
    sample_com_app: FakeCOMApplication,
    sample_com_project: FakeCOMProject,
) -> None:
    set_excel_engine(excel_engine)
    set_project_adapter(DesktopCOMAdapter(com_loader=lambda: sample_com_app))
    try:
        # 1. Calcular parámetros desde Excel real
        calc = calcular_parametros_tarea_excel(
            hoja="PBL ",
            parametros_entrada={"codigo": "C301c1a", "rendimiento_diario": 10.0},
        )
        assert calc["status"] == "ok"
        assert calc["duracion_dias"] == pytest.approx(13.5)
        assert calc["coste"] == pytest.approx(1772.55)

        # 2. Compuerta Human-in-the-Loop (confirmado=False NO modifica el plan)
        initial_tasks = len([t for t in sample_com_project.Tasks if t is not None])
        preview = crear_tarea_ms_project(
            nombre="Desmontaje de señal vertical",
            duracion_dias=calc["duracion_dias"],
            predecesora_id=3,
            confirmado=False,
            coste=calc["coste"],
        )
        assert preview["status"] == "pending_confirmation"
        assert preview["requires_user_confirmation"] is True
        assert preview["proposed_action"]["nombre"] == "Desmontaje de señal vertical"
        assert len([t for t in sample_com_project.Tasks if t is not None]) == initial_tasks

        # 3. Ejecución confirmada (confirmado=True)
        created = crear_tarea_ms_project(
            nombre="Desmontaje de señal vertical",
            duracion_dias=calc["duracion_dias"],
            predecesora_id=3,
            confirmado=True,
            coste=calc["coste"],
        )
        assert created["status"] == "ok"
        assert created["task_id"] == 5
        assert created["predecessors"] == [3]

        # 4. Informe de estado y recurso estático
        report_json = generar_informe_estado_proyecto()
        report = json.loads(report_json)
        assert report["status"] == "ok"
        assert report["total_tasks"] == 4

        resource_json = obtener_resumen_estado_proyecto()
        assert json.loads(resource_json) == report
    finally:
        set_excel_engine(None)
        set_project_adapter(None)


def test_tools_return_structured_error_without_active_project() -> None:
    set_project_adapter(
        DesktopCOMAdapter(com_loader=lambda: FakeCOMApplication(active_project=None))
    )
    try:
        err_create = crear_tarea_ms_project(
            nombre="Prueba sin proyecto",
            duracion_dias=2.0,
            confirmado=True,
        )
        assert err_create["status"] == "error"
        assert err_create["error_code"] == "no_active_project"

        err_report = json.loads(generar_informe_estado_proyecto())
        assert err_report["status"] == "error"
        assert err_report["error_code"] == "no_active_project"
    finally:
        set_project_adapter(None)


@pytest.mark.asyncio
async def test_stdio_end_to_end_session(xlsm_path: Path) -> None:
    """Verifica el servidor MCP real arrancado como subproceso sobre transporte stdio."""
    server_params = StdioServerParameters(
        command=sys.executable,
        args=["-m", "msproject_mcp.server"],
        env={
            **os.environ,
            "MSPROJECT_EXCEL_PATH": str(xlsm_path),
            "MSPROJECT_DISABLE_COM": "1",
        },
    )

    async with stdio_client(server_params) as (read_stream, write_stream):
        async with ClientSession(read_stream, write_stream) as session:
            init_res = await session.initialize()
            assert init_res.serverInfo.name == "MSProject_Gemini_Bridge"

            tools_res = await session.list_tools()
            tool_names = {t.name for t in tools_res.tools}
            assert tool_names == {
                "calcular_parametros_tarea_excel",
                "buscar_presupuesto_excel",
                "analizar_archivo_bc3",
                "proponer_elementos_ejecucion",
                "consultar_propuesta_elementos",
                "editar_propuesta_elementos",
                "volcar_propuesta_ms_project",
                "planificar_recursos_propuesta",
                "auditar_propuesta_elementos",
                "diagnosticar_entorno_ms_project",
                "condensar_elementos_ejecucion_ms_project",
                "importar_capitulo_excel_a_ms_project",
                "crear_tarea_ms_project",
                "crear_hito_ms_project",
                "crear_tarea_resumen_ms_project",
                "actualizar_avance_tareas_ms_project",
                "modificar_tarea_ms_project",
                "vincular_tareas_ms_project",
                "asignar_equipos_ms_project",
                "generar_informe_estado_proyecto",
                "analizar_ruta_critica",
                "generar_informe_evolucion_produccion_mensual",
                "consultar_carga_trabajo_recursos",
                "consultar_detalle_asignaciones_recurso",
                "consultar_equipos_y_costes",
                "auditar_calidad_cronograma_ms_project",
            }

            resources_res = await session.list_resources()
            resource_uris = {str(r.uri) for r in resources_res.resources}
            assert {
                "project://presupuesto/estructura",
                "project://conocimiento/cbs-wbs-evm",
                "project://estado/resumen",
                "project://ruta-critica/analisis",
                "project://produccion/mensual",
                "project://recursos/carga",
                "project://equipos/costes",
            }.issubset(resource_uris)

            # Llamada real a calcular_parametros_tarea_excel vía JSON-RPC stdio
            calc_call = await session.call_tool(
                "calcular_parametros_tarea_excel",
                arguments={
                    "hoja": "PBL ",
                    "parametros_entrada": {
                        "codigo": "C301c1a",
                        "rendimiento_diario": 10.0,
                    },
                },
            )
            assert calc_call.isError is False
            calc_payload = json.loads(calc_call.content[0].text)
            assert calc_payload["status"] == "ok"
            assert calc_payload["duracion_dias"] == pytest.approx(13.5)
            assert calc_payload["coste"] == pytest.approx(1772.55)

            # Llamadas Human-in-the-Loop con confirmado=False por stdio
            hitl_call = await session.call_tool(
                "crear_tarea_ms_project",
                arguments={
                    "nombre": "Desmontaje de señal vertical",
                    "duracion_dias": 13.5,
                    "confirmado": False,
                },
            )
            hitl_payload = json.loads(hitl_call.content[0].text)
            assert hitl_payload["status"] == "pending_confirmation"
            assert hitl_payload["requires_user_confirmation"] is True

            hito_call = await session.call_tool(
                "crear_hito_ms_project",
                arguments={
                    "nombre": "Hito: Aprobación replanteo",
                    "fecha": "2026-06-30",
                    "confirmado": False,
                },
            )
            hito_payload = json.loads(hito_call.content[0].text)
            assert hito_payload["status"] == "pending_confirmation"
            assert hito_payload["proposed_action"]["operation"] == "create_milestone"
            assert hito_payload["proposed_action"]["is_milestone"] is True

            resumen_call = await session.call_tool(
                "crear_tarea_resumen_ms_project",
                arguments={
                    "nombre": "Capítulo Estructura",
                    "subtareas": [
                        {"nombre": "Zapatas", "duracion_dias": 5},
                        {"nombre": "Hito Cimentación", "tipo_tarea": "hito", "vincular_con_anterior": True},
                    ],
                    "confirmado": False,
                },
            )
            resumen_payload = json.loads(resumen_call.content[0].text)
            assert resumen_payload["status"] == "pending_confirmation"
            assert resumen_payload["proposed_action"]["operation"] == "create_summary_task"
            assert resumen_payload["proposed_action"]["is_summary"] is True

            for mut_tool, mut_args, expected_op in [
                (
                    "actualizar_avance_tareas_ms_project",
                    {"tarea_id": 2, "porcentaje_completado": 100.0, "confirmado": False},
                    "update_task_progress",
                ),
                (
                    "modificar_tarea_ms_project",
                    {"tarea_id": 3, "duracion_dias": 18.0, "confirmado": False},
                    "update_task",
                ),
                (
                    "vincular_tareas_ms_project",
                    {
                        "predecesora_id": 2,
                        "sucesora_id": 3,
                        "tipo_vinculo": "CC",
                        "retardo_dias": 3.0,
                        "confirmado": False,
                    },
                    "manage_task_links",
                ),
                (
                    "asignar_equipos_ms_project",
                    {
                        "tarea_id": 3,
                        "nombre_recurso": "Retroexcavadora CAT",
                        "tarifa_estandar": 65.0,
                        "confirmado": False,
                    },
                    "assign_equipment",
                ),
                (
                    "importar_capitulo_excel_a_ms_project",
                    {
                        "hoja": "PBL ",
                        "codigo_capitulo": "01.02",
                        "confirmado": False,
                    },
                    "import_excel_bc3_chapter",
                ),
                (
                    "condensar_elementos_ejecucion_ms_project",
                    {
                        "hoja": "PBL ",
                        "codigo_capitulo": "02.02.01",
                        "criterio_condensacion": "subcapitulos",
                        "relacion_interna": "paralelo",
                        "confirmado": False,
                    },
                    "condense_cbs_to_wbs_elements",
                ),
            ]:
                mut_res = await session.call_tool(mut_tool, arguments=mut_args)
                mut_payload = json.loads(mut_res.content[0].text)
                assert mut_payload["status"] == "pending_confirmation"
                assert mut_payload["requires_user_confirmation"] is True
                assert mut_payload["proposed_action"]["operation"] == expected_op

            # Búsqueda y recursos de presupuesto/conocimiento por stdio (no depende de COM)
            search_call = await session.call_tool(
                "buscar_presupuesto_excel",
                arguments={
                    "hoja": "PBL ",
                    "capitulo": "01",
                    "naturaleza": "capitulos",
                    "limite": 20,
                },
            )
            assert search_call.isError is False
            search_payload = json.loads(search_call.content[0].text)
            assert search_payload["status"] == "ok"
            assert any(item["codigo"] == "01.02" for item in search_payload["items"])

            bc3_res = await session.read_resource("project://presupuesto/estructura")
            bc3_payload = json.loads(bc3_res.contents[0].text)
            assert bc3_payload["status"] == "ok"
            assert any(item["codigo"] == "01" for item in bc3_payload["items"])

            know_res = await session.read_resource("project://conocimiento/cbs-wbs-evm")
            know_payload = json.loads(know_res.contents[0].text)
            assert know_payload["status"] == "ok"
            assert "reglas_operativas_mcp" in know_payload
            assert len(know_payload["reglas_operativas_mcp"]) == 5

            # Sin COM activo, todas las herramientas MS Project devuelven JSON de error limpio
            for tool_name, tool_args in [
                ("generar_informe_estado_proyecto", {}),
                ("analizar_ruta_critica", {}),
                ("generar_informe_evolucion_produccion_mensual", {}),
                ("consultar_carga_trabajo_recursos", {}),
                ("consultar_detalle_asignaciones_recurso", {"recurso_id": 1}),
                ("consultar_equipos_y_costes", {}),
                ("auditar_calidad_cronograma_ms_project", {}),
            ]:
                call_res = await session.call_tool(tool_name, arguments=tool_args)
                payload = json.loads(call_res.content[0].text)
                assert payload["status"] == "error"
                assert payload["error_code"] == "msproject_not_running"

            for uri in (
                "project://estado/resumen",
                "project://ruta-critica/analisis",
                "project://produccion/mensual",
                "project://recursos/carga",
                "project://equipos/costes",
            ):
                read_res = await session.read_resource(uri)
                res_payload = json.loads(read_res.contents[0].text)
                assert res_payload["status"] == "error"
