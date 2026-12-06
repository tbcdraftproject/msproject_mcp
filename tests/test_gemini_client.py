"""Pruebas del cliente Google Gemini: cuotas (15 RPM / 1M TPM), backoff, caching y tool-calling."""

from __future__ import annotations

import asyncio
from types import SimpleNamespace
from typing import Any

import pytest
from google.genai import errors as genai_errors
from google.genai import types

from msproject_mcp.gemini_client import (
    DEFAULT_GEMINI_MODEL,
    ContextCacheConfig,
    ContextCacheManager,
    GeminiQuotaController,
    MSProjectGeminiOrchestrator,
    QuotaConfig,
    mcp_tools_to_gemini_tools,
)
from msproject_mcp.server import mcp


@pytest.mark.asyncio
async def test_mcp_tools_convert_to_gemini_tool_declarations() -> None:
    mcp_tools = await mcp.list_tools()
    gemini_tools = mcp_tools_to_gemini_tools(mcp_tools)
    assert len(gemini_tools) == 1
    decls = gemini_tools[0].function_declarations or []
    names = {d.name for d in decls}
    assert names == {
        "calcular_parametros_tarea_excel",
        "crear_tarea_ms_project",
        "generar_informe_estado_proyecto",
        "generar_informe_evolucion_produccion_mensual",
        "consultar_carga_trabajo_recursos",
        "consultar_detalle_asignaciones_recurso",
    }


@pytest.mark.asyncio
async def test_quota_controller_enforces_15_rpm_and_1m_tpm() -> None:
    now = 100.0
    sleeps: list[float] = []

    def fake_clock() -> float:
        return now

    async def fake_sleep(seconds: float) -> None:
        nonlocal now
        sleeps.append(seconds)
        now += seconds

    controller = GeminiQuotaController(
        config=QuotaConfig(rpm_limit=15, tpm_limit=1_000_000, window_seconds=60.0),
        clock=fake_clock,
        sleep_fn=fake_sleep,
    )

    # 15 peticiones dentro de la ventana pasan sin espera
    for _ in range(15):
        await controller.acquire(estimated_tokens=10_000)
    assert sleeps == []

    # La petición #16 debe esperar hasta que venza la ventana de 60s
    await controller.acquire(estimated_tokens=10_000)
    assert len(sleeps) == 1
    assert sleeps[0] == pytest.approx(60.001)

    # Verifica límite TPM (1M tokens/min): limpiar ventana avanzando reloj
    now += 61.0
    sleeps.clear()
    await controller.acquire(estimated_tokens=600_000)
    await controller.acquire(estimated_tokens=600_000)
    assert len(sleeps) == 1
    assert sleeps[0] == pytest.approx(60.001)


@pytest.mark.asyncio
async def test_quota_controller_retries_429_with_exponential_backoff() -> None:
    sleeps: list[float] = []

    async def fake_sleep(seconds: float) -> None:
        sleeps.append(seconds)

    controller = GeminiQuotaController(
        config=QuotaConfig(
            max_retries=3,
            base_backoff_seconds=1.0,
            max_backoff_seconds=8.0,
            jitter_ratio=0.0,
        ),
        sleep_fn=fake_sleep,
    )

    attempts = 0

    async def flaky_call() -> Any:
        nonlocal attempts
        attempts += 1
        if attempts < 3:
            raise genai_errors.APIError(429, {"error": {"message": "Rate limit"}})
        return SimpleNamespace(text="OK", usage_metadata=SimpleNamespace(total_token_count=350))

    res = await controller.execute_with_retry(flaky_call, estimated_tokens=500)
    assert res.text == "OK"
    assert attempts == 3
    assert sleeps == [1.0, 2.0]


@pytest.mark.asyncio
async def test_context_cache_manager_creates_and_falls_back_cleanly() -> None:
    tools = [
        types.Tool(
            function_declarations=[
                types.FunctionDeclaration(
                    name="dummy",
                    description="dummy",
                    parameters_json_schema={"type": "object", "properties": {}},
                )
            ]
        )
    ]

    # Caso 1: caché creado con éxito
    fake_client_ok = SimpleNamespace(
        caches=SimpleNamespace(
            create=lambda model, config: SimpleNamespace(name="cachedContents/abc123")
        )
    )
    mgr_ok = ContextCacheManager(ContextCacheConfig(enabled=True, ttl="1800s"))
    cache_name = await mgr_ok.prepare_cache(
        client=fake_client_ok,
        model=DEFAULT_GEMINI_MODEL,
        system_instruction="Instr",
        tools=tools,
    )
    assert cache_name == "cachedContents/abc123"
    cfg_cached = mgr_ok.build_generate_config("Instr", tools)
    assert cfg_cached.cached_content == "cachedContents/abc123"
    assert cfg_cached.tools is None

    # Caso 2: error por tamaño mínimo de tokens -> fallback inline
    def failing_create(model: str, config: Any) -> Any:
        raise genai_errors.APIError(400, {"error": {"message": "Too few tokens to cache"}})

    fake_client_fallback = SimpleNamespace(caches=SimpleNamespace(create=failing_create))
    mgr_fb = ContextCacheManager(ContextCacheConfig(enabled=True))
    assert (
        await mgr_fb.prepare_cache(
            client=fake_client_fallback,
            model=DEFAULT_GEMINI_MODEL,
            system_instruction="Instr",
            tools=tools,
        )
        is None
    )
    cfg_inline = mgr_fb.build_generate_config("Instr", tools)
    assert cfg_inline.cached_content is None
    assert cfg_inline.tools == tools


@pytest.mark.asyncio
async def test_orchestrator_loop_with_human_in_the_loop_approval() -> None:
    mcp_tools = await mcp.list_tools()

    class FakeSession:
        def __init__(self) -> None:
            self.calls: list[tuple[str, dict[str, Any]]] = []

        async def list_tools(self) -> Any:
            return SimpleNamespace(tools=mcp_tools)

        async def call_tool(self, name: str, arguments: dict[str, Any]) -> Any:
            self.calls.append((name, arguments))
            if name == "calcular_parametros_tarea_excel":
                return SimpleNamespace(
                    structuredContent={"status": "ok", "duracion_dias": 13.5, "coste": 1772.55}
                )
            if name == "crear_tarea_ms_project":
                if not arguments.get("confirmado"):
                    return SimpleNamespace(
                        structuredContent={
                            "status": "pending_confirmation",
                            "requires_user_confirmation": True,
                            "proposed_action": arguments,
                        }
                    )
                return SimpleNamespace(
                    structuredContent={
                        "status": "ok",
                        "task_id": 10,
                        "name": arguments["nombre"],
                        "duration_days": arguments["duracion_dias"],
                    }
                )
            raise AssertionError(f"Tool inesperada: {name}")

    turn_idx = 0

    def fake_generate_content(model: str, contents: Any, config: Any) -> Any:
        nonlocal turn_idx
        turn_idx += 1
        assert model == DEFAULT_GEMINI_MODEL
        if turn_idx == 1:
            fc = SimpleNamespace(
                name="calcular_parametros_tarea_excel",
                args={"hoja": "PBL ", "parametros_entrada": {"codigo": "C301c1a"}},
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
                usage_metadata=SimpleNamespace(total_token_count=400),
            )
        if turn_idx == 2:
            fc = SimpleNamespace(
                name="crear_tarea_ms_project",
                args={
                    "nombre": "Desmontaje de señal vertical",
                    "duracion_dias": 13.5,
                    "confirmado": False,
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
                usage_metadata=SimpleNamespace(total_token_count=550),
            )
        return SimpleNamespace(
            function_calls=[],
            text="Tarea creada con ID 10 (13.5 días, 1772.55 €).",
            candidates=[
                SimpleNamespace(
                    content=types.Content(
                        role="model",
                        parts=[
                            types.Part.from_text(
                                text="Tarea creada con ID 10 (13.5 días, 1772.55 €)."
                            )
                        ],
                    )
                )
            ],
            usage_metadata=SimpleNamespace(total_token_count=600),
        )

    fake_genai_client = SimpleNamespace(
        models=SimpleNamespace(generate_content=fake_generate_content),
        caches=SimpleNamespace(
            create=lambda model, config: SimpleNamespace(name="cachedContents/test-cache")
        ),
    )

    session = FakeSession()
    orchestrator = MSProjectGeminiOrchestrator(genai_client=fake_genai_client)
    res = await orchestrator.run_with_session(
        session=session,
        prompt="Calcula la partida C301c1a y créala en MS Project.",
        confirmation_handler=lambda proposed: True,
    )

    assert "ID 10" in res.response_text
    assert res.cached_content_name == "cachedContents/test-cache"
    assert [c[0] for c in session.calls] == [
        "calcular_parametros_tarea_excel",
        "crear_tarea_ms_project",
        "crear_tarea_ms_project",
    ]
    assert session.calls[1][1]["confirmado"] is False
    assert session.calls[2][1]["confirmado"] is True
