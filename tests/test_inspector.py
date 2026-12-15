"""Pruebas de la ventana de Chat en lenguaje natural e Inspector web MCP en Python."""

from __future__ import annotations

from pathlib import Path
from types import SimpleNamespace
from typing import Any

import httpx
import pytest
from google.genai import errors as genai_errors
from google.genai import types

from msproject_mcp.gemini_client import MSProjectGeminiOrchestrator
from msproject_mcp.inspector import create_inspector_app


@pytest.mark.asyncio
async def test_native_inspector_serves_html_and_executes_mcp_calls(
    xlsm_path: Path,
) -> None:
    app = create_inspector_app(
        server_env={
            "MSPROJECT_EXCEL_PATH": str(xlsm_path),
            "MSPROJECT_DISABLE_COM": "1",
        }
    )
    transport = httpx.ASGITransport(app=app)
    async with httpx.AsyncClient(transport=transport, base_url="http://test") as client:
        # 1. Página HTML principal (Chat + Inspector)
        html_res = await client.get("/")
        assert html_res.status_code == 200
        assert "MSProject_Gemini_Bridge" in html_res.text
        assert "Chat en Lenguaje Natural" in html_res.text

        # 2. Descubrimiento real de herramientas y recursos por stdio
        schema_res = await client.get("/api/schema")
        assert schema_res.status_code == 200
        schema_payload = schema_res.json()
        assert schema_payload["status"] == "ok"
        assert schema_payload["server_name"] == "MSProject_Gemini_Bridge"
        tool_names = {t["name"] for t in schema_payload["tools"]}
        assert tool_names == {
            "calcular_parametros_tarea_excel",
            "buscar_presupuesto_excel",
            "analizar_archivo_bc3",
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
        resource_uris = {r["uri"] for r in schema_payload["resources"]}
        assert {
            "project://presupuesto/estructura",
            "project://conocimiento/cbs-wbs-evm",
            "project://estado/resumen",
            "project://ruta-critica/analisis",
            "project://produccion/mensual",
            "project://recursos/carga",
            "project://equipos/costes",
        }.issubset(resource_uris)

        # 3. Invocación real de calcular_parametros_tarea_excel
        calc_res = await client.post(
            "/api/call-tool",
            json={
                "name": "calcular_parametros_tarea_excel",
                "arguments": {
                    "hoja": "PBL ",
                    "parametros_entrada": {
                        "codigo": "C301c1a",
                        "rendimiento_diario": 10,
                    },
                },
            },
        )
        assert calc_res.status_code == 200
        calc_payload = calc_res.json()
        assert calc_payload["status"] == "ok"
        assert calc_payload["is_error"] is False
        assert calc_payload["output"]["duracion_dias"] == pytest.approx(13.5)
        assert calc_payload["output"]["coste"] == pytest.approx(1772.55)

        # 4. Lectura de recurso estático project://estado/resumen
        read_res = await client.post(
            "/api/read-resource",
            json={"uri": "project://estado/resumen"},
        )
        assert read_res.status_code == 200
        read_payload = read_res.json()
        assert read_payload["status"] == "ok"
        assert read_payload["output"]["status"] == "error"
        assert read_payload["output"]["error_code"] == "msproject_not_running"

        # 5. Validación de entradas inválidas en endpoints
        bad_tool = await client.post("/api/call-tool", json={"arguments": {}})
        assert bad_tool.status_code == 400
        bad_json = await client.post(
            "/api/call-tool",
            content=b"{invalid json",
            headers={"Content-Type": "application/json"},
        )
        assert bad_json.status_code == 400


@pytest.mark.asyncio
async def test_chat_config_multi_turn_and_hitl_confirm(
    xlsm_path: Path,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.delenv("GEMINI_API_KEY", raising=False)
    env_file = tmp_path / ".env"

    turn_counter = 0

    def fake_generate_content(model: str, contents: Any, config: Any) -> Any:
        nonlocal turn_counter
        turn_counter += 1
        if turn_counter == 1:
            fc = SimpleNamespace(
                name="calcular_parametros_tarea_excel",
                args={
                    "hoja": "PBL ",
                    "parametros_entrada": {"codigo": "C301c1a", "rendimiento_diario": 10},
                },
            )
            return SimpleNamespace(
                function_calls=[fc],
                candidates=[
                    SimpleNamespace(
                        content=types.Content(
                            role="model",
                            parts=[types.Part.from_function_call(name=fc.name, args=fc.args)],
                        )
                    )
                ],
                usage_metadata=SimpleNamespace(total_token_count=300),
            )
        if turn_counter == 2:
            fc = SimpleNamespace(
                name="crear_tarea_ms_project",
                args={
                    "nombre": "Desmontaje de señal vertical",
                    "duracion_dias": 13.5,
                    "confirmado": False,
                    "coste": 1772.55,
                },
            )
            return SimpleNamespace(
                function_calls=[fc],
                candidates=[
                    SimpleNamespace(
                        content=types.Content(
                            role="model",
                            parts=[types.Part.from_function_call(name=fc.name, args=fc.args)],
                        )
                    )
                ],
                usage_metadata=SimpleNamespace(total_token_count=450),
            )
        if turn_counter == 3:
            text = "He calculado 13.5 días y 1772.55 €. Confirma abajo para crear la tarea."
            return SimpleNamespace(
                function_calls=[],
                text=text,
                candidates=[
                    SimpleNamespace(
                        content=types.Content(
                            role="model",
                            parts=[types.Part.from_text(text=text)],
                        )
                    )
                ],
                usage_metadata=SimpleNamespace(total_token_count=500),
            )

        # Turno 4 (segundo mensaje del usuario conservando historial previo)
        assert len(contents) >= 5
        text = "Seguimiento confirmado con historial previo."
        return SimpleNamespace(
            function_calls=[],
            text=text,
            candidates=[
                SimpleNamespace(
                    content=types.Content(
                        role="model",
                        parts=[types.Part.from_text(text=text)],
                    )
                )
            ],
            usage_metadata=SimpleNamespace(total_token_count=200),
        )

    fake_client = SimpleNamespace(
        models=SimpleNamespace(generate_content=fake_generate_content),
        caches=SimpleNamespace(
            create=lambda model, config: SimpleNamespace(name="cachedContents/chat-test")
        ),
    )

    server_env = {
        "MSPROJECT_EXCEL_PATH": str(xlsm_path),
        "MSPROJECT_DISABLE_COM": "1",
    }

    def factory(model_name: str) -> MSProjectGeminiOrchestrator:
        return MSProjectGeminiOrchestrator(
            model=model_name,
            genai_client=fake_client,
            server_env=server_env,
        )

    app_no_factory = create_inspector_app(server_env=server_env, dotenv_path=env_file)
    async with httpx.AsyncClient(
        transport=httpx.ASGITransport(app=app_no_factory), base_url="http://test"
    ) as client_cfg:
        cfg_before = await client_cfg.get("/api/config")
        assert cfg_before.status_code == 200
        assert cfg_before.json()["has_api_key"] is False

        no_key_chat = await client_cfg.post("/api/chat", json={"message": "Hola"})
        assert no_key_chat.status_code == 400
        assert no_key_chat.json()["error_code"] == "missing_api_key"

        save_res = await client_cfg.post(
            "/api/config/api-key",
            json={"api_key": "AIzaTestKey123456", "persist": True},
        )
        assert save_res.status_code == 200
        assert save_res.json()["masked_key"] == "****3456"
        assert "GEMINI_API_KEY=AIzaTestKey123456" in env_file.read_text(encoding="utf-8")

        cfg_after = await client_cfg.get("/api/config")
        assert cfg_after.json()["has_api_key"] is True

    app = create_inspector_app(
        server_env=server_env,
        orchestrator_factory=factory,
        dotenv_path=env_file,
    )
    async with httpx.AsyncClient(
        transport=httpx.ASGITransport(app=app), base_url="http://test"
    ) as client:
        # Turno 1 del chat: calcula Excel real y genera confirmación HITL pendiente
        chat1 = await client.post(
            "/api/chat",
            json={
                "session_id": "s1",
                "model": "gemini-2.0-flash",
                "message": "Calcula C301c1a y prepara la tarea en MS Project.",
            },
        )
        assert chat1.status_code == 200
        p1 = chat1.json()
        assert p1["status"] == "ok"
        assert "13.5 días" in p1["reply"]
        assert len(p1["tool_calls"]) == 2
        assert len(p1["pending_confirmations"]) == 1
        pending = p1["pending_confirmations"][0]
        assert pending["confirmed_arguments"]["confirmado"] is True

        # Confirmación HITL (cancelar y luego aprobar vía stdio real)
        cancel_res = await client.post(
            "/api/chat/confirm",
            json={
                "session_id": "s1",
                "decision": "cancel",
                "tool": pending["tool"],
                "arguments": pending["confirmed_arguments"],
            },
        )
        assert cancel_res.status_code == 200
        assert cancel_res.json()["decision"] == "cancelled"

        approve_res = await client.post(
            "/api/chat/confirm",
            json={
                "session_id": "s1",
                "decision": "approve",
                "tool": pending["tool"],
                "arguments": pending["confirmed_arguments"],
            },
        )
        assert approve_res.status_code == 200
        ap = approve_res.json()
        assert ap["decision"] == "approved"
        assert ap["output"]["error_code"] == "msproject_not_running"

        # Turno 2 del chat: conserva historial de conversación
        chat2 = await client.post(
            "/api/chat",
            json={"session_id": "s1", "message": "Perfecto, gracias."},
        )
        assert chat2.status_code == 200
        assert "historial previo" in chat2.json()["reply"]

        reset_res = await client.post("/api/chat/reset", json={"session_id": "s1"})
        assert reset_res.status_code == 200
        assert reset_res.json()["status"] == "ok"


class _InspectorSimulatedGroup(Exception):
    def __init__(self, message: str, exceptions: tuple[BaseException, ...]) -> None:
        super().__init__(message)
        self.exceptions = exceptions


@pytest.mark.asyncio
async def test_inspector_chat_unwraps_taskgroup_errors_and_reports_model_fallback(
    xlsm_path: Path,
) -> None:
    server_env = {
        "MSPROJECT_EXCEL_PATH": str(xlsm_path),
        "MSPROJECT_DISABLE_COM": "1",
    }

    class FailingOrchestrator:
        model = "gemini-3.8-flash"

        async def run_prompt(self, **_kwargs: Any) -> Any:
            raise _InspectorSimulatedGroup(
                "unhandled errors in a TaskGroup (1 sub-exception)",
                (genai_errors.APIError(403, {"error": {"message": "API_KEY_INVALID"}}),),
            )

    app_err = create_inspector_app(
        server_env=server_env,
        orchestrator_factory=lambda _model: FailingOrchestrator(),
    )
    async with httpx.AsyncClient(
        transport=httpx.ASGITransport(app=app_err), base_url="http://test"
    ) as client_err:
        err_res = await client_err.post("/api/chat", json={"message": "Hola"})
        assert err_res.status_code == 500
        err_payload = err_res.json()
        assert err_payload["status"] == "error"
        assert "TaskGroup" not in err_payload["message"]
        assert "GEMINI_API_KEY" in err_payload["message"]
        assert "API_KEY_INVALID" in err_payload["message"]

    def fallback_generate_content(model: str, contents: Any, config: Any) -> Any:
        if model == "gemini-2.0-flash":
            raise genai_errors.APIError(
                404,
                {"error": {"message": "This model models/gemini-2.0-flash is no longer available"}},
            )
        text = "Ok usando gemini-3.6-flash."
        return SimpleNamespace(
            function_calls=[],
            text=text,
            candidates=[
                SimpleNamespace(
                    content=types.Content(
                        role="model",
                        parts=[types.Part.from_text(text=text)],
                    )
                )
            ],
            usage_metadata=SimpleNamespace(total_token_count=100),
        )

    fake_client_fb = SimpleNamespace(
        models=SimpleNamespace(generate_content=fallback_generate_content),
        caches=SimpleNamespace(create=lambda model, config: None),
    )
    app_fb = create_inspector_app(
        server_env=server_env,
        orchestrator_factory=lambda m: MSProjectGeminiOrchestrator(
            model=m,
            genai_client=fake_client_fb,
            server_env=server_env,
            in_process=True,
        ),
    )
    async with httpx.AsyncClient(
        transport=httpx.ASGITransport(app=app_fb), base_url="http://test"
    ) as client_fb:
        ok_res = await client_fb.post(
            "/api/chat",
            json={"model": "gemini-2.0-flash", "message": "Resume el estado"},
        )
        assert ok_res.status_code == 200
        ok_payload = ok_res.json()
        assert ok_payload["status"] == "ok"
        assert ok_payload["model_used"] == "gemini-3.6-flash"
        assert "gemini-3.6-flash" in ok_payload["reply"]
