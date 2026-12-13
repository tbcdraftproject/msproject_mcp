from __future__ import annotations

import json
from types import SimpleNamespace
from typing import Any

import pytest
from google.genai import errors as genai_errors
from google.genai import types

from msproject_mcp.gemini_client import (
    FALLBACK_GEMINI_MODELS,
    GeminiQuotaController,
    MSProjectGeminiOrchestrator,
    ModelOverloadedError,
    QuotaConfig,
    compact_history_for_gemini,
    mcp_tools_to_gemini_tools,
    resolve_thinking_config,
)
from msproject_mcp.server import mcp


class _Err(Exception):
    code = 503


def _controller(sleeps):
    async def fake_sleep(s):
        sleeps.append(s)

    return GeminiQuotaController(QuotaConfig(), sleep_fn=fake_sleep)


@pytest.mark.asyncio
async def test_overload_fail_fast_after_two_503():
    sleeps: list[float] = []
    ctl = _controller(sleeps)
    calls = {"n": 0}

    async def op():
        calls["n"] += 1
        raise _Err("503 UNAVAILABLE")

    with pytest.raises(ModelOverloadedError):
        await ctl.execute_with_retry(op, overload_fail_fast=2)
    assert calls["n"] == 2
    assert len(sleeps) == 1


@pytest.mark.asyncio
async def test_default_keeps_retrying_on_503():
    sleeps: list[float] = []
    ctl = _controller(sleeps)
    calls = {"n": 0}

    async def op():
        calls["n"] += 1
        raise _Err("503 UNAVAILABLE")

    with pytest.raises(_Err):
        await ctl.execute_with_retry(op)
    assert calls["n"] == ctl.config.max_retries + 1


def test_thinking_config_per_model(monkeypatch):
    monkeypatch.delenv("GEMINI_THINKING_LEVEL", raising=False)
    cfg = resolve_thinking_config("gemini-3.8-flash")
    assert cfg is not None and cfg.thinking_level.value == "LOW"
    assert resolve_thinking_config("gemini-2.5-flash-lite") is None
    monkeypatch.setenv("GEMINI_THINKING_LEVEL", "off")
    assert resolve_thinking_config("gemini-3.8-flash") is None
    monkeypatch.setenv("GEMINI_THINKING_LEVEL", "minimal")
    assert resolve_thinking_config("gemini-3.8-flash").thinking_level.value == "LOW"


@pytest.mark.asyncio
async def test_default_and_fallback_model_order() -> None:
    assert FALLBACK_GEMINI_MODELS[0] == "gemini-3.6-flash"
    assert FALLBACK_GEMINI_MODELS[1] == "gemini-3.5-flash-lite"

    mcp_tools = await mcp.list_tools()

    class FakeSession:
        async def list_tools(self) -> Any:
            return SimpleNamespace(tools=mcp_tools)

        async def call_tool(self, name: str, arguments: dict[str, Any]) -> Any:
            raise AssertionError(f"No se esperaba llamada a herramienta: {name}")

    models_tried: list[str] = []

    def fake_generate_content(model: str, contents: Any, config: Any) -> Any:
        models_tried.append(model)
        if model == "gemini-3.6-flash":
            raise genai_errors.APIError(
                503,
                {"error": {"message": "This model is currently experiencing high demand", "status": "UNAVAILABLE"}},
            )
        text = "Ok tras fallback rápido a 3.5-flash-lite."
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
            usage_metadata=SimpleNamespace(total_token_count=90),
        )

    fake_client = SimpleNamespace(
        models=SimpleNamespace(generate_content=fake_generate_content),
        caches=SimpleNamespace(create=lambda model, config: None),
    )

    async def fake_sleep(_seconds: float) -> None:
        return None

    orchestrator = MSProjectGeminiOrchestrator(
        model="gemini-3.6-flash",
        genai_client=fake_client,
        quota_controller=GeminiQuotaController(QuotaConfig(), sleep_fn=fake_sleep),
    )
    events: list[dict[str, Any]] = []
    result = await orchestrator.run_with_session(
        session=FakeSession(),
        prompt="Estado del plan",
        progress_callback=events.append,
    )

    assert models_tried == ["gemini-3.6-flash", "gemini-3.6-flash", "gemini-3.5-flash-lite"]
    assert result.model_used == "gemini-3.5-flash-lite"
    assert any(ev.get("type") == "model_fallback" and ev.get("to_model") == "gemini-3.5-flash-lite" for ev in events)
    ready_ev = next(ev for ev in events if ev.get("type") == "session_ready")
    assert ready_ev["tools_count"] == len(mcp_tools)


@pytest.mark.asyncio
async def test_gemini_tool_compaction_reduces_size_and_preserves_rules(monkeypatch) -> None:
    mcp_tools = await mcp.list_tools()
    orig_descriptions = {t.name: t.description for t in mcp_tools}
    orig_schemas = {t.name: json.dumps(t.inputSchema, ensure_ascii=False, sort_keys=True) for t in mcp_tools}

    monkeypatch.setenv("GEMINI_COMPACT_TOOLS", "off")
    raw_gemini = mcp_tools_to_gemini_tools(mcp_tools)
    raw_bytes = len(json.dumps(raw_gemini[0].model_dump(exclude_none=True), ensure_ascii=False))

    monkeypatch.setenv("GEMINI_COMPACT_TOOLS", "1")
    compact_gemini = mcp_tools_to_gemini_tools(mcp_tools)
    compact_bytes = len(json.dumps(compact_gemini[0].model_dump(exclude_none=True), ensure_ascii=False))

    assert compact_bytes <= raw_bytes * 0.75

    decls = {d.name: d for d in (compact_gemini[0].function_declarations or [])}
    import_decl = decls["importar_capitulo_excel_a_ms_project"]
    assert "Regla" in (import_decl.description or "")
    import_props = (import_decl.parameters_json_schema or {}).get("properties", {})
    assert "description" in import_props.get("hoja", {})
    assert "description" in import_props.get("codigo_capitulo", {})

    cond_decl = decls["condensar_elementos_ejecucion_ms_project"]
    assert "CBS_TRACE" in (cond_decl.description or "")

    # FastMCP server tool contracts remain untouched
    after_tools = await mcp.list_tools()
    for t in after_tools:
        assert t.description == orig_descriptions[t.name]
        assert json.dumps(t.inputSchema, ensure_ascii=False, sort_keys=True) == orig_schemas[t.name]


def test_history_compaction_shrinks_stale_tool_outputs_and_keeps_turn_boundaries(monkeypatch) -> None:
    big_items = [
        {
            "fila": 10 + i,
            "codigo": f"C301c{i:02d}",
            "naturaleza": "Partida",
            "resumen": "Excavación y carga de tierras en zanja con medios mecánicos " * 2,
            "cantidad": 120.5 + i,
            "coste_pem": 4500.25 + i,
        }
        for i in range(50)
    ]
    big_payload = {
        "status": "ok",
        "hoja": "PBL ",
        "total_coincidencias": 50,
        "items": big_items,
    }

    history = [
        types.Content(role="user", parts=[types.Part.from_text(text="Busca partidas del capítulo 01")]),
        types.Content(
            role="model",
            parts=[types.Part.from_function_call(name="buscar_presupuesto_excel", args={"hoja": "PBL"})],
        ),
        types.Content(
            role="user",
            parts=[types.Part.from_function_response(name="buscar_presupuesto_excel", response=big_payload)],
        ),
        types.Content(role="model", parts=[types.Part.from_text(text="Encontré 50 partidas.")]),
        types.Content(role="user", parts=[types.Part.from_text(text="Condensa el capítulo 01")]),
        types.Content(role="model", parts=[types.Part.from_text(text="Propuesta lista.")]),
    ]
    orig_snapshot = json.dumps(big_payload, ensure_ascii=False)

    monkeypatch.setenv("GEMINI_MAX_HISTORY_MESSAGES", "24")
    monkeypatch.setenv("GEMINI_HISTORY_TOOL_MAX_CHARS", "2500")
    compacted = compact_history_for_gemini(history)

    assert len(compacted) == len(history)
    # Original input history objects were not mutated
    assert len(history[2].parts[0].function_response.response["items"]) == 50
    assert json.dumps(history[2].parts[0].function_response.response, ensure_ascii=False) == orig_snapshot

    compacted_resp = compacted[2].parts[0].function_response.response
    compacted_bytes = len(json.dumps(compacted_resp, ensure_ascii=False))
    assert compacted_bytes < len(orig_snapshot) * 0.25
    assert len(compacted_resp["items"]) == 8
    assert "_compactado_para_contexto" in compacted_resp

    # Sliding window of 5 falls on index 1 (model function_call), so it must back off/advance cleanly
    # to the next plain user prompt boundary (index 4), never starting on model or function_response!
    monkeypatch.setenv("GEMINI_MAX_HISTORY_MESSAGES", "5")
    windowed = compact_history_for_gemini(history)
    assert len(windowed) == 2
    assert windowed[0].role == "user"
    assert all(getattr(p, "function_response", None) is None for p in (windowed[0].parts or []))

