"""Pruebas unitarias e integración del soporte multi-LLM (OpenAI, Anthropic, Ollama y Gemini)."""

from __future__ import annotations

import json
from collections.abc import AsyncIterator
from pathlib import Path
from typing import Any

import httpx
import pytest
from google.genai import types

from msproject_mcp import server
from msproject_mcp.diagnostics import collect_environment_diagnostics
from msproject_mcp.gemini_client import (
    MSProjectGeminiOrchestrator,
    create_in_process_mcp_session,
    create_llm_orchestrator,
    format_exception_message,
)
from msproject_mcp.inspector import create_inspector_app
from msproject_mcp.llm_providers import (
    LLMProviderHTTPError,
    MSProjectHTTPOrchestrator,
    contents_to_anthropic_messages,
    contents_to_openai_messages,
    detect_provider,
    mcp_tools_to_anthropic_tools,
    mcp_tools_to_openai_tools,
    sanitize_tool_call_id,
)
from msproject_mcp.proposal_store import ProposalStore


class _AsyncSSEStream(httpx.AsyncByteStream):
    def __init__(self, events: list[str]) -> None:
        self._chunks = [ev.encode("utf-8") for ev in events]

    async def __aiter__(self) -> AsyncIterator[bytes]:
        for chunk in self._chunks:
            yield chunk


def _sse_response(events: list[str], status_code: int = 200) -> httpx.Response:
    return httpx.Response(
        status_code=status_code,
        headers={"content-type": "text/event-stream"},
        stream=_AsyncSSEStream(events),
    )


def _sample_bc3() -> str:
    return (
        "~V|TBC|FIEBDC-3/2024\\07122026|MultiLLM|Obra Demo||UTF-8|2|\n"
        "~K|\\2\\2\\3\\2\\2\\2\\2\\2\\EUR|6\\13\\6\\0\\21|\n"
        "~C|OBRA##||Obra Demo Multi-LLM|0|07122026|0|\n"
        "~C|CAP01#||Movimiento de tierras|0|07122026|0|\n"
        "~C|SUB01A#||Excavación principal|0|07122026|0|\n"
        "~C|P_EXC|m3|Excavación en zanja|20.0|07122026|0|\n"
        "~D|OBRA##|CAP01#\\1\\1\\|\n"
        "~D|CAP01#|SUB01A#\\1\\1\\|\n"
        "~D|SUB01A#|P_EXC\\1\\500\\|\n"
    )


def test_detect_provider_and_sanitize_ids() -> None:
    assert detect_provider("gemini-3.6-flash") == ("gemini", "gemini-3.6-flash")
    assert detect_provider("models/gemini-2.5-flash-lite") == (
        "gemini",
        "models/gemini-2.5-flash-lite",
    )
    assert detect_provider("gpt-4.1") == ("openai", "gpt-4.1")
    assert detect_provider("o4-mini") == ("openai", "o4-mini")
    assert detect_provider("openai:gpt-5-mini") == ("openai", "gpt-5-mini")
    assert detect_provider("claude-sonnet-4-5") == ("anthropic", "claude-sonnet-4-5")
    assert detect_provider("claude:claude-opus-4-1") == ("anthropic", "claude-opus-4-1")
    assert detect_provider("anthropic:custom-claude") == ("anthropic", "custom-claude")
    assert detect_provider("ollama:qwen2.5:14b") == ("ollama", "qwen2.5:14b")
    assert detect_provider("ollama:deepseek-r1:14b") == ("ollama", "deepseek-r1:14b")
    assert detect_provider("unknown-model", {"LLM_PROVIDER": "openai"}) == (
        "openai",
        "unknown-model",
    )

    clean = sanitize_tool_call_id("call:abc/def.123" * 8, "fallback")
    assert len(clean) <= 64
    assert all(ch.isalnum() or ch in ("_", "-") for ch in clean)


@pytest.mark.asyncio
async def test_all_26_mcp_tools_convert_for_openai_and_anthropic() -> None:
    async with create_in_process_mcp_session({"MSPROJECT_DISABLE_COM": "1"}) as (session, _):
        listed = await session.list_tools()
        tools = listed.tools
        assert len(tools) == 26

    oa_tools = mcp_tools_to_openai_tools(tools)
    an_tools = mcp_tools_to_anthropic_tools(tools, enable_cache=True)
    assert len(oa_tools) == 26
    assert len(an_tools) == 26
    for t in oa_tools:
        assert t["type"] == "function"
        fn = t["function"]
        assert len(fn["name"]) <= 64
        assert fn["parameters"]["type"] == "object"
        assert isinstance(fn["parameters"]["properties"], dict)
    for idx, t in enumerate(an_tools):
        assert t["input_schema"]["type"] == "object"
        assert isinstance(t["input_schema"]["properties"], dict)
        if idx == len(an_tools) - 1:
            assert t["cache_control"] == {"type": "ephemeral"}
        else:
            assert "cache_control" not in t


def test_history_converters_handle_thoughts_orphans_and_unclosed_calls() -> None:
    history = [
        types.Content(role="user", parts=[types.Part.from_text(text="Hola")]),
        types.Content(
            role="model",
            parts=[
                types.Part(text="pensamiento interno", thought=True),
                types.Part(
                    function_call=types.FunctionCall(
                        id="call_1",
                        name="crear_tarea_ms_project",
                        args={"nombre": "Zanja", "confirmado": False},
                    )
                ),
            ],
        ),
        types.Content(
            role="user",
            parts=[
                types.Part(
                    function_response=types.FunctionResponse(
                        id="call_1",
                        name="crear_tarea_ms_project",
                        response={"status": "pending_confirmation"},
                    )
                )
            ],
        ),
        types.Content(role="model", parts=[types.Part.from_text(text="Pendiente confirmar")]),
        types.Content(
            role="user",
            parts=[
                types.Part(
                    function_response=types.FunctionResponse(
                        id="orphan_99",
                        name="otra_tool",
                        response={"ok": True},
                    )
                ),
                types.Part.from_text(text="Sigue ahora"),
            ],
        ),
        types.Content(
            role="model",
            parts=[
                types.Part(
                    function_call=types.FunctionCall(
                        id="call_unclosed",
                        name="generar_informe_estado_proyecto",
                        args={},
                    )
                )
            ],
        ),
    ]

    oa_msgs = contents_to_openai_messages(history, "Sistema prueba")
    assert oa_msgs[0] == {"role": "system", "content": "Sistema prueba"}
    assert any(m["role"] == "tool" and m["tool_call_id"] == "call_1" for m in oa_msgs)
    assert any(m["role"] == "tool" and m["tool_call_id"] == "call_unclosed" for m in oa_msgs)
    assert not any("pensamiento interno" in str(m.get("content") or "") for m in oa_msgs)

    an_msgs = contents_to_anthropic_messages(history)
    assert an_msgs[-1]["role"] == "user"
    assert an_msgs[-1]["content"][0]["type"] == "tool_result"
    assert an_msgs[-1]["content"][0]["tool_use_id"] == "call_unclosed"
    for msg in an_msgs:
        for blk in msg["content"]:
            if blk["type"] == "text":
                assert blk["text"].strip() != ""
                assert "pensamiento interno" not in blk["text"]


def test_create_llm_orchestrator_dispatch_and_error_formatting(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setenv("GEMINI_API_KEY", "g-test")
    monkeypatch.setenv("OPENAI_API_KEY", "sk-test")
    monkeypatch.setenv("ANTHROPIC_API_KEY", "sk-ant-test")

    assert isinstance(create_llm_orchestrator("gemini-3.6-flash"), MSProjectGeminiOrchestrator)
    oa = create_llm_orchestrator("gpt-4.1")
    an = create_llm_orchestrator("claude-sonnet-4-5")
    ol = create_llm_orchestrator("ollama:qwen2.5:14b")
    assert isinstance(oa, MSProjectHTTPOrchestrator) and oa.provider == "openai"
    assert isinstance(an, MSProjectHTTPOrchestrator) and an.provider == "anthropic"
    assert isinstance(ol, MSProjectHTTPOrchestrator) and ol.provider == "ollama"

    assert "OPENAI_API_KEY" in format_exception_message(
        LLMProviderHTTPError("openai", 401, "Incorrect API key")
    )
    assert "ANTHROPIC_API_KEY" in format_exception_message(
        LLMProviderHTTPError("anthropic", 403, "Invalid key")
    )
    assert "ollama pull" in format_exception_message(
        LLMProviderHTTPError("ollama", 404, "model not found")
    )


def _isolate_llm_env(monkeypatch: pytest.MonkeyPatch) -> None:
    for key in (
        "GEMINI_API_KEY",
        "OPENAI_API_KEY",
        "ANTHROPIC_API_KEY",
        "OLLAMA_API_KEY",
        "OLLAMA_MODEL",
        "CUSTOM_LLM_MODELS",
        "LLM_DEFAULT_MODEL",
    ):
        monkeypatch.setenv(key, "")
        monkeypatch.delenv(key, raising=False)


@pytest.mark.asyncio
async def test_openai_sse_hitl_confirm_and_switch_to_anthropic_same_session(
    tmp_path: Path,
    xlsm_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    _isolate_llm_env(monkeypatch)

    env_file = tmp_path / ".env"
    seen_requests: list[tuple[str, dict[str, Any], dict[str, str]]] = []
    anthropic_attempts = {"count": 0}

    def _mock_handler(request: httpx.Request) -> httpx.Response:
        body = json.loads(request.content.decode("utf-8")) if request.content else {}
        hdrs = {k.lower(): v for k, v in request.headers.items()}
        seen_requests.append((str(request.url), body, hdrs))

        if str(request.url).endswith("/chat/completions") and "api.openai.com" in str(request.url):
            assert "temperature" not in body
            assert body.get("stream_options") == {"include_usage": True}
            return _sse_response(
                [
                    'data: {"choices":[{"delta":{"reasoning_content":"Preparando tarea."}}]}\n\n',
                    'data: {"choices":[{"delta":{"tool_calls":[{"index":0,"id":"call_oa_1","function":{"name":"crear_tarea_ms_project","arguments":"{\\"nombre\\":\\"Prueba MultiLLM\\","}}]}}]}\n\n',
                    'data: {"choices":[{"delta":{"tool_calls":[{"index":0,"function":{"arguments":"\\"duracion_dias\\":4,\\"confirmado\\":false}"}}]}}]}\n\n',
                    'data: {"usage":{"prompt_tokens":120,"completion_tokens":30}}\n\n',
                    "data: [DONE]\n\n",
                ]
            )

        if str(request.url).endswith("/messages") and "api.anthropic.com" in str(request.url):
            anthropic_attempts["count"] += 1
            if anthropic_attempts["count"] == 1:
                return httpx.Response(
                    400,
                    json={"error": {"message": "cache_control not supported by proxy"}},
                )
            # Verifica que el historial cruzado OpenAI -> HITL -> Anthropic es válido
            roles = [m["role"] for m in body["messages"]]
            assert roles[0] == "user"
            assert any(
                blk.get("type") == "tool_result"
                for m in body["messages"]
                if m["role"] == "user" and isinstance(m["content"], list)
                for blk in m["content"]
            )
            return _sse_response(
                [
                    'data: {"type":"message_start","message":{"usage":{"input_tokens":200}}}\n\n',
                    'data: {"type":"content_block_delta","index":0,"delta":{"type":"thinking_delta","thinking":"Revisando historial."}}\n\n',
                    'data: {"type":"content_block_delta","index":1,"delta":{"type":"text_delta","text":"Todo listo "}}\n\n',
                    'data: {"type":"content_block_delta","index":1,"delta":{"type":"text_delta","text":"desde Claude."}}\n\n',
                    'data: {"type":"message_delta","usage":{"output_tokens":15}}\n\n',
                ]
            )

        return httpx.Response(404, json={"error": {"message": f"Unexpected URL {request.url}"}})

    transport = httpx.MockTransport(_mock_handler)
    server_env = {"MSPROJECT_EXCEL_PATH": str(xlsm_path), "MSPROJECT_DISABLE_COM": "1"}
    app = create_inspector_app(
        server_env=server_env,
        dotenv_path=env_file,
        http_transport=transport,
    )

    async with httpx.AsyncClient(
        transport=httpx.ASGITransport(app=app),
        base_url="http://test",
    ) as client:
        # Sin claves -> 400 específico por proveedor
        r_oa_miss = await client.post("/api/chat/stream", json={"model": "gpt-4.1", "message": "Hola"})
        assert r_oa_miss.status_code == 400
        assert r_oa_miss.json()["error_code"] == "missing_api_key"
        assert "OPENAI_API_KEY" in r_oa_miss.json()["message"]

        r_an_miss = await client.post(
            "/api/chat",
            json={"model": "claude-sonnet-4-5", "message": "Hola"},
        )
        assert r_an_miss.status_code == 400
        assert "ANTHROPIC_API_KEY" in r_an_miss.json()["message"]

        # Guardar claves OpenAI y Anthropic + modelo extra
        sv_oa = await client.post(
            "/api/config/api-key",
            json={"provider": "openai", "api_key": "sk-test-openai-9999", "persist": True},
        )
        assert sv_oa.status_code == 200
        assert sv_oa.json()["masked_key"] == "****9999"

        sv_an = await client.post(
            "/api/config/api-key",
            json={
                "provider": "anthropic",
                "api_key": "sk-ant-test-7777",
                "custom_model": "claude:claude-opus-4-1",
                "set_default": False,
                "persist": True,
            },
        )
        assert sv_an.status_code == 200
        assert "claude:claude-opus-4-1" in sv_an.json()["custom_models"]

        env_txt = env_file.read_text(encoding="utf-8")
        assert "OPENAI_API_KEY=sk-test-openai-9999" in env_txt
        assert "ANTHROPIC_API_KEY=sk-ant-test-7777" in env_txt

        # Turno 1 en OpenAI SSE streaming -> tool call -> HITL pendiente
        stream_res = await client.post(
            "/api/chat/stream",
            json={
                "session_id": "multi-1",
                "model": "gpt-4.1",
                "message": "Crea la tarea Prueba MultiLLM de 4 días",
            },
        )
        assert stream_res.status_code == 200
        events = [json.loads(line) for line in stream_res.text.splitlines() if line.strip()]
        assert any(e.get("type") == "llm_thought_delta" for e in events)
        assert any(e.get("type") == "hitl_pending" for e in events)
        final_ev = [e for e in events if e.get("type") == "final"][-1]
        assert final_ev["model_used"] == "gpt-4.1"
        assert len(final_ev["pending_confirmations"]) == 1
        pending = final_ev["pending_confirmations"][0]

        # Cancelar HITL
        cancel_res = await client.post(
            "/api/chat/confirm",
            json={
                "session_id": "multi-1",
                "decision": "cancel",
                "tool": pending["tool"],
                "arguments": pending["confirmed_arguments"],
            },
        )
        assert cancel_res.status_code == 200

        # Turno 2 en Anthropic Claude sobre la MISMA sesión (con fallback automático de cache_control)
        an_res = await client.post(
            "/api/chat/stream",
            json={
                "session_id": "multi-1",
                "model": "claude-sonnet-4-5",
                "message": "Confírmame el estado del chat",
            },
        )
        assert an_res.status_code == 200
        an_events = [json.loads(line) for line in an_res.text.splitlines() if line.strip()]
        assert anthropic_attempts["count"] == 2
        assert any(e.get("type") == "llm_thought_delta" for e in an_events)
        an_final = [e for e in an_events if e.get("type") == "final"][-1]
        assert an_final["reply"] == "Todo listo desde Claude."
        assert an_final["model_used"] == "claude-sonnet-4-5"


@pytest.mark.asyncio
async def test_ollama_local_no_key_discovery_diagnostics_and_multi_llm_audit(
    tmp_path: Path,
    xlsm_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    _isolate_llm_env(monkeypatch)

    bc3_path = tmp_path / "demo.bc3"
    bc3_path.write_text(_sample_bc3(), encoding="utf-8")
    store = ProposalStore(persist_dir=tmp_path / "propuestas")
    server.set_proposal_store(store)
    server.set_excel_engine(None)
    server.set_project_adapter(None)
    try:
        prop = server.proponer_elementos_ejecucion(
            ruta_bc3=str(bc3_path),
            criterio_condensacion="subcapitulos",
        )
        pid = prop["propuesta_id"]

        def _mock_handler(request: httpx.Request) -> httpx.Response:
            url = str(request.url)
            if url.endswith("/api/tags"):
                return httpx.Response(
                    200,
                    json={"models": [{"name": "qwen2.5:14b"}, {"name": "llama3.3:latest"}]},
                )
            if "11434/v1/chat/completions" in url:
                return _sse_response(
                    [
                        'data: {"choices":[{"delta":{"content":"Respuesta local de Ollama."}}]}\n\n',
                        "data: [DONE]\n\n",
                    ]
                )
            if "api.openai.com/v1/chat/completions" in url:
                payload = {
                    "resumen_ejecutivo": "Propuesta revisada correctamente por OpenAI.",
                    "puntos_fuertes": ["Trazabilidad completa"],
                    "riesgos_clave": ["Ninguno crítico"],
                    "sugerencias_ia": [],
                }
                return httpx.Response(
                    200,
                    json={"choices": [{"message": {"content": json.dumps(payload)}}]},
                )
            if "api.anthropic.com/v1/messages" in url:
                payload = {
                    "resumen_ejecutivo": "Propuesta revisada correctamente por Claude.",
                    "puntos_fuertes": ["Cobertura BAC 100%"],
                    "riesgos_clave": [],
                    "sugerencias_ia": [],
                }
                return httpx.Response(
                    200,
                    json={"content": [{"type": "text", "text": json.dumps(payload)}]},
                )
            return httpx.Response(404, json={"error": {"message": url}})

        env_file = tmp_path / ".env"
        transport = httpx.MockTransport(_mock_handler)
        app = create_inspector_app(
            server_env={
                "MSPROJECT_EXCEL_PATH": str(xlsm_path),
                "MSPROJECT_DISABLE_COM": "1",
                "OPENAI_API_KEY": "sk-audit-openai",
                "ANTHROPIC_API_KEY": "sk-audit-claude",
            },
            dotenv_path=env_file,
            http_transport=transport,
        )

        async with httpx.AsyncClient(
            transport=httpx.ASGITransport(app=app),
            base_url="http://test",
        ) as client:
            disc = await client.get("/api/config/ollama-models")
            assert disc.status_code == 200
            assert disc.json()["models"] == ["ollama:qwen2.5:14b", "ollama:llama3.3:latest"]

            ol_chat = await client.post(
                "/api/chat/stream",
                json={"model": "ollama:qwen2.5:14b", "message": "Hola local"},
            )
            assert ol_chat.status_code == 200
            ol_events = [json.loads(line) for line in ol_chat.text.splitlines() if line.strip()]
            ol_final = [e for e in ol_events if e.get("type") == "final"][-1]
            assert ol_final["reply"] == "Respuesta local de Ollama."

            aud_oa = await client.post(
                "/api/propuesta/auditar",
                json={"propuesta_id": pid, "usar_ia": True, "model": "gpt-4.1"},
            )
            assert aud_oa.status_code == 200
            assert aud_oa.json()["dictamen_ia"]["fuente"] == "ia_openai"
            assert aud_oa.json()["dictamen_ia"]["modelo_usado"] == "gpt-4.1"

            aud_an = await client.post(
                "/api/propuesta/auditar",
                json={"propuesta_id": pid, "usar_ia": True, "model": "claude-sonnet-4-5"},
            )
            assert aud_an.status_code == 200
            assert aud_an.json()["dictamen_ia"]["fuente"] == "ia_anthropic"

        # Diagnóstico reporta OK cuando solo OPENAI_API_KEY está configurada
        diag = collect_environment_diagnostics(
            server_env={"MSPROJECT_DISABLE_COM": "1", "OPENAI_API_KEY": "sk-only-1234"},
            dotenv_path=env_file,
            bc3_upload_dir=tmp_path / "bc3_imports",
            proposals_dir=tmp_path / "propuestas",
        )
        checks = {c["id"]: c for c in diag["checks"]}
        assert checks["gemini_api"]["estado"] == "ok"
        assert "OpenAI" in checks["gemini_api"]["detalle"]
        assert checks["gemini_api"]["datos"]["providers"]["openai"]["has_api_key"] is True
    finally:
        server.set_proposal_store(None)
        server.set_excel_engine(None)
        server.set_project_adapter(None)
