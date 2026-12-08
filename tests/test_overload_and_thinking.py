from __future__ import annotations

import pytest

from msproject_mcp.gemini_client import (
    GeminiQuotaController,
    ModelOverloadedError,
    QuotaConfig,
    resolve_thinking_config,
)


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
