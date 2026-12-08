"""Pruebas para la observabilidad en vivo (streaming NDJSON, heartbeat y trazas stderr)."""

from __future__ import annotations

import io
import json
import logging
import time
from pathlib import Path
from types import SimpleNamespace
from typing import Any

import httpx
import pytest
from google.genai import types

from msproject_mcp import summarize_tool_args, summarize_tool_result
from msproject_mcp import server
from msproject_mcp.gemini_client import (
    ContextCacheConfig,
    ContextCacheManager,
    GeminiQuotaController,
    MSProjectGeminiOrchestrator,
    QuotaConfig,
)
from msproject_mcp.inspector import create_inspector_app
from msproject_mcp.project_adapter import DesktopCOMAdapter


def test_summarize_tool_args_and_results_cover_domain_payloads() -> None:
    """Los resumidores compactan argumentos largos y extraen métricas clave del dominio."""
    assert summarize_tool_args(None) == "(sin args)"
    assert summarize_tool_args({}) == "(sin args)"

    args_text = summarize_tool_args(
        {
            "hoja": "PBL",
            "texto": "Hormigón estructural HA-25 con vertido con bomba y vibrado en obra larga",
            "ids": [1, 2, 3, 4, 5],
            "confirmado": False,
        },
        max_len=120,
    )
    assert "hoja='PBL'" in args_text
    assert "[5 items]" in args_text
    assert len(args_text) <= 120

    assert "HITL" in summarize_tool_result(
        "crear_hito_ms_project",
        {"status": "pending_confirmation", "tool": "crear_hito_ms_project"},
    )
    assert "Error: Hoja inexistente" in summarize_tool_result(
        "buscar_presupuesto_excel",
        json.dumps({"ok": False, "error": "Hoja inexistente"}),
    )

    estado_summary = summarize_tool_result(
        "generar_informe_estado_proyecto",
        {
            "total_tareas": 14,
            "tareas_resumen": 3,
            "hitos": 2,
            "avance_medio": 45.5,
        },
    )
    assert "total_tareas=14" in estado_summary
    assert "hitos=2" in estado_summary

    cond_summary = summarize_tool_result(
        "condensar_elementos_ejecucion_ms_project",
        {"dry_run": True, "partidas_agrupadas": 28, "duracion_total_dias": 19.5},
    )
    assert "dry_run=True" in cond_summary
    assert "partidas_agrupadas=28" in cond_summary

    eq_summary = summarize_tool_result(
        "consultar_equipos_y_costes",
        {"total_recursos": 6, "coste_total": 18450.0},
    )
    assert "total_recursos=6" in eq_summary
    assert "coste_total=18450.0" in eq_summary


@pytest.mark.asyncio
async def test_orchestrator_emits_progress_events_heartbeat_thoughts_and_streaming_chunks() -> None:
    """El orquestador emite heartbeat, pensamientos, deltas streaming y eventos de tool."""
    captured_events: list[dict[str, Any]] = []

    class FakeSession:
        async def list_tools(self) -> Any:
            return SimpleNamespace(
                tools=[
                    SimpleNamespace(
                        name="generar_informe_estado_proyecto",
                        description="Resume el proyecto",
                        inputSchema={"type": "object", "properties": {}},
                    )
                ]
            )

        async def call_tool(self, name: str, arguments: dict[str, Any]) -> Any:
            payload = {"total_tareas": 9, "hitos": 2, "avance_medio": 50.0}
            return SimpleNamespace(
                isError=False,
                content=[SimpleNamespace(text=json.dumps(payload))],
            )

    turn_counter = 0

    def fake_generate_content_stream(model: str, contents: Any, config: Any) -> Any:
        nonlocal turn_counter
        turn_counter += 1
        if turn_counter == 1:
            # Pausa breve para disparar llm_heartbeat mientras responde el modelo
            time.sleep(0.09)
            thought_part = types.Part(
                text="Necesito consultar el estado del proyecto primero.",
                thought=True,
            )
            fc_part = types.Part(
                function_call=types.FunctionCall(
                    name="generar_informe_estado_proyecto",
                    args={},
                )
            )
            yield SimpleNamespace(
                candidates=[
                    SimpleNamespace(
                        content=types.Content(
                            role="model",
                            parts=[thought_part, fc_part],
                        )
                    )
                ]
            )
        else:
            yield SimpleNamespace(
                candidates=[
                    SimpleNamespace(
                        content=types.Content(
                            role="model",
                            parts=[types.Part.from_text(text="Resumen ")],
                        )
                    )
                ]
            )
            yield SimpleNamespace(
                candidates=[
                    SimpleNamespace(
                        content=types.Content(
                            role="model",
                            parts=[types.Part.from_text(text="completado.")],
                        )
                    )
                ]
            )

    fake_client = SimpleNamespace(
        models=SimpleNamespace(
            generate_content=lambda **_kw: None,
            generate_content_stream=fake_generate_content_stream,
        )
    )
    orchestrator = MSProjectGeminiOrchestrator(
        genai_client=fake_client,
        quota_controller=GeminiQuotaController(QuotaConfig(rpm_limit=100, tpm_limit=1_000_000)),
        cache_manager=ContextCacheManager(ContextCacheConfig(enabled=False)),
        heartbeat_interval_seconds=0.03,
        stream_llm=True,
    )

    result = await orchestrator.run_with_session(
        session=FakeSession(),
        prompt="Dame el estado actual",
        progress_callback=lambda ev: captured_events.append(ev),
    )

    event_types = [ev["type"] for ev in captured_events]
    assert "session_ready" in event_types
    assert "llm_turn_start" in event_types
    assert "llm_heartbeat" in event_types
    assert "llm_thought_delta" in event_types
    assert "tool_call_start" in event_types
    assert "tool_call_end" in event_types
    assert "llm_text_delta" in event_types
    assert "llm_turn_complete" in event_types

    assert result.response_text == "Resumen completado."
    assert "Necesito consultar el estado del proyecto primero." in result.thoughts_text
    assert result.turns == 2
    log_types = {ev["type"] for ev in result.activity_log}
    assert {"session_ready", "llm_turn_start", "tool_call_start", "tool_call_end", "llm_turn_complete"} <= log_types


@pytest.mark.asyncio
async def test_inspector_chat_stream_ndjson_endpoint_and_error_handling(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """POST /api/chat/stream emite NDJSON en vivo y preserva compatibilidad con /api/chat."""
    monkeypatch.delenv("GEMINI_API_KEY", raising=False)
    env_file = tmp_path / ".env"

    def _mock_stream_factory(model_name: str) -> Any:
        class StreamingMockOrchestrator:
            model = model_name

            async def run_prompt(
                self,
                prompt: str,
                history: Any = None,
                progress_callback: Any = None,
            ) -> SimpleNamespace:
                if progress_callback is not None:
                    await progress_callback(
                        {"type": "session_ready", "model": model_name, "message": "MCP listo"}
                    )
                    await progress_callback(
                        {"type": "llm_turn_start", "turn": 1, "message": "Consultando Gemini..."}
                    )
                    await progress_callback(
                        {"type": "llm_text_delta", "turn": 1, "delta": "Hola "}
                    )
                    await progress_callback(
                        {"type": "llm_text_delta", "turn": 1, "delta": "desde stream."}
                    )
                    await progress_callback(
                        {"type": "llm_turn_complete", "turns": 1, "message": "Completado"}
                    )
                return SimpleNamespace(
                    response_text="Hola desde stream.",
                    tool_calls_executed=[],
                    pending_confirmations=[],
                    turns=1,
                    updated_history=[{"prompt": prompt}],
                    model_used=model_name,
                    activity_log=[{"type": "session_ready"}],
                    thoughts_text="",
                )

        return StreamingMockOrchestrator()

    app_no_key = create_inspector_app(dotenv_path=env_file)
    async with httpx.AsyncClient(
        transport=httpx.ASGITransport(app=app_no_key),
        base_url="http://testserver",
    ) as client_no_key:
        page = await client_no_key.get("/")
        assert page.status_code == 200
        assert 'id="verboseToggle"' in page.text
        assert "/api/chat/stream" in page.text

        bad_res = await client_no_key.post(
            "/api/chat/stream",
            json={"message": "Hola", "session_id": "s1"},
        )
        assert bad_res.status_code == 400
        assert bad_res.json()["error_code"] == "missing_api_key"

        empty_res = await client_no_key.post(
            "/api/chat/stream",
            json={"message": "   ", "session_id": "s1"},
        )
        assert empty_res.status_code == 400

    app_stream = create_inspector_app(
        dotenv_path=env_file,
        orchestrator_factory=_mock_stream_factory,
    )
    async with httpx.AsyncClient(
        transport=httpx.ASGITransport(app=app_stream),
        base_url="http://testserver",
    ) as client:
        stream_res = await client.post(
            "/api/chat/stream",
            json={"message": "Resume el proyecto", "session_id": "s-ndjson", "verbose": True},
        )
        assert stream_res.status_code == 200
        assert "application/x-ndjson" in stream_res.headers["content-type"]

        events = [json.loads(line) for line in stream_res.text.splitlines() if line.strip()]
        types_seen = [ev["type"] for ev in events]
        assert types_seen[0] == "chat_started"
        assert "session_ready" in types_seen
        assert "llm_turn_start" in types_seen
        assert "llm_text_delta" in types_seen
        assert types_seen[-1] == "final"
        assert events[-1]["status"] == "ok"
        assert events[-1]["reply"] == "Hola desde stream."

        # Retrocompatibilidad de /api/chat intacta
        classic_res = await client.post(
            "/api/chat",
            json={"message": "Consulta clásica", "session_id": "s-ndjson"},
        )
        assert classic_res.status_code == 200
        assert classic_res.json()["reply"] == "Hola desde stream."

    def _failing_factory(model_name: str) -> Any:
        class FailingOrchestrator:
            model = model_name

            async def run_prompt(self, **_kwargs: Any) -> Any:
                raise RuntimeError("Fallo simulado en el stream")

        return FailingOrchestrator()

    app_fail = create_inspector_app(dotenv_path=env_file, orchestrator_factory=_failing_factory)
    async with httpx.AsyncClient(
        transport=httpx.ASGITransport(app=app_fail),
        base_url="http://testserver",
    ) as client_fail:
        err_res = await client_fail.post(
            "/api/chat/stream",
            json={"message": "Provocar error", "session_id": "s-err"},
        )
        assert err_res.status_code == 200
        err_events = [json.loads(line) for line in err_res.text.splitlines() if line.strip()]
        assert err_events[-1]["type"] == "error"
        assert "Fallo simulado en el stream" in err_events[-1]["message"]


@pytest.mark.asyncio
async def test_server_mcp_tools_emit_stderr_verbose_traces_without_polluting_stdout(
    sample_com_app: Any,
    capsys: pytest.CaptureFixture[str],
) -> None:
    """Las 18 @mcp.tool() preservan su esquema FastMCP y trazan solo a stderr."""
    tools = await server.mcp.list_tools()
    assert len(tools) == 18

    stderr_buf = io.StringIO()
    temp_handler = logging.StreamHandler(stderr_buf)
    temp_handler.setLevel(logging.INFO)
    temp_handler.setFormatter(logging.Formatter("%(levelname)s | %(message)s"))

    server.logger.addHandler(temp_handler)
    server.set_project_adapter(DesktopCOMAdapter(com_loader=lambda: sample_com_app))
    try:
        capsys.readouterr()
        raw = server.generar_informe_estado_proyecto()
        parsed = json.loads(raw)
        assert "total_tasks" in parsed
        stdout_after = capsys.readouterr().out
        assert stdout_after == ""
    finally:
        server.logger.removeHandler(temp_handler)
        server.set_project_adapter(None)

    traces = stderr_buf.getvalue()
    assert "▶ [MCP Tool] generar_informe_estado_proyecto" in traces
    assert "✔ [MCP Tool] generar_informe_estado_proyecto completada en" in traces
    assert "total_tasks=" in traces
