"""Adaptadores nativos multi-proveedor LLM (OpenAI / ChatGPT, Anthropic / Claude y Ollama).

Reutiliza ``httpx`` (ya incluido con ``mcp``) y la representación canónica
``google.genai.types.Content`` del historial para permitir cambiar de proveedor
en caliente dentro del mismo chat, conservando streaming SSE, razonamiento,
tool-calling MCP y la compuerta Human-in-the-Loop (HITL).
"""

from __future__ import annotations

import asyncio
import json
import os
import re
import sys
import time
from collections.abc import Mapping, Sequence
from contextlib import suppress
from dataclasses import dataclass
from typing import Any

import httpx
from google.genai import types
from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client

from msproject_mcp import (
    configure_stderr_logging,
    summarize_tool_args,
    summarize_tool_result,
)

logger = configure_stderr_logging(logger_name="msproject_mcp.llm_providers")


@dataclass(frozen=True)
class ProviderSpec:
    """Metadatos operativos de un proveedor LLM soportado por el puente MCP."""

    id: str
    label: str
    env_key: str
    base_url_env: str | None
    default_base_url: str | None
    requires_api_key: bool
    help_url: str
    placeholder: str
    models: tuple[str, ...]
    short_label: str


PROVIDER_SPECS: dict[str, ProviderSpec] = {
    "gemini": ProviderSpec(
        id="gemini",
        label="Google Gemini",
        env_key="GEMINI_API_KEY",
        base_url_env=None,
        default_base_url=None,
        requires_api_key=True,
        help_url="aistudio.google.com/apikey",
        placeholder="AIza...",
        models=(
            "gemini-3.6-flash",
            "gemini-3.8-flash",
            "gemini-3.5-flash-lite",
            "gemini-2.5-flash-lite",
        ),
        short_label="Gemini",
    ),
    "openai": ProviderSpec(
        id="openai",
        label="OpenAI (ChatGPT)",
        env_key="OPENAI_API_KEY",
        base_url_env="OPENAI_BASE_URL",
        default_base_url="https://api.openai.com/v1",
        requires_api_key=True,
        help_url="platform.openai.com/api-keys",
        placeholder="sk-...",
        models=(
            "gpt-4.1",
            "gpt-4.1-mini",
            "gpt-4o",
            "o4-mini",
        ),
        short_label="OpenAI",
    ),
    "anthropic": ProviderSpec(
        id="anthropic",
        label="Anthropic (Claude)",
        env_key="ANTHROPIC_API_KEY",
        base_url_env="ANTHROPIC_BASE_URL",
        default_base_url="https://api.anthropic.com/v1",
        requires_api_key=True,
        help_url="console.anthropic.com/settings/keys",
        placeholder="sk-ant-...",
        models=(
            "claude-sonnet-4-5",
            "claude-haiku-4-5",
            "claude-3-7-sonnet-latest",
            "claude-3-5-sonnet-latest",
        ),
        short_label="Claude",
    ),
    "ollama": ProviderSpec(
        id="ollama",
        label="Ollama (Local)",
        env_key="OLLAMA_API_KEY",
        base_url_env="OLLAMA_BASE_URL",
        default_base_url="http://127.0.0.1:11434/v1",
        requires_api_key=False,
        help_url="ollama.com (local 127.0.0.1:11434)",
        placeholder="Opcional (solo si hay proxy)",
        models=(
            "ollama:qwen2.5:14b",
            "ollama:llama3.3",
            "ollama:mistral-small",
        ),
        short_label="Ollama",
    ),
}

_PROVIDER_PREFIXES: dict[str, str] = {
    "gemini": "gemini",
    "openai": "openai",
    "anthropic": "anthropic",
    "claude": "anthropic",
    "ollama": "ollama",
}

_OPENAI_O_SERIES_RE = re.compile(r"^o[134](?:[-_]|$)", re.IGNORECASE)
_CALL_ID_SANITIZE_RE = re.compile(r"[^a-zA-Z0-9_-]+")


class LLMProviderHTTPError(Exception):
    """Error HTTP devuelto por OpenAI, Anthropic u Ollama compatible con retry de cuota."""

    def __init__(
        self,
        provider: str,
        status_code: int,
        detail: str = "",
    ) -> None:
        self.provider = provider
        self.status_code = int(status_code)
        self.code = int(status_code)
        self.detail = str(detail or "").strip()
        msg = f"{provider} HTTP {self.status_code}"
        if self.detail:
            msg = f"{msg}: {self.detail}"
        super().__init__(msg)


def normalize_provider_id(raw: str | None) -> str | None:
    """Normaliza un identificador o alias de proveedor LLM."""
    if not raw:
        return None
    token = str(raw).strip().lower()
    return _PROVIDER_PREFIXES.get(token)


def detect_provider(
    model: str | None,
    env: Mapping[str, str] | None = None,
) -> tuple[str, str]:
    """Determina ``(provider_id, clean_api_model_name)`` a partir del nombre del modelo."""
    raw = str(model or "").strip()
    if ":" in raw:
        prefix, rest = raw.split(":", 1)
        mapped = _PROVIDER_PREFIXES.get(prefix.strip().lower())
        if mapped and rest.strip():
            return mapped, rest.strip()

    lower = raw.lower()
    if lower.startswith("gemini-") or lower.startswith("models/gemini-"):
        return "gemini", raw
    if lower.startswith("claude-"):
        return "anthropic", raw
    if (
        lower.startswith("gpt-")
        or lower.startswith("chatgpt-")
        or _OPENAI_O_SERIES_RE.match(raw)
    ):
        return "openai", raw

    eff_env = env if env is not None else os.environ
    fallback_raw = eff_env.get("LLM_PROVIDER", "gemini")
    fallback = normalize_provider_id(fallback_raw) or "gemini"
    return fallback, raw


def parse_custom_models(raw: str | None) -> list[str]:
    """Parsea una lista separada por comas de modelos personalizados (``CUSTOM_LLM_MODELS``)."""
    if not raw:
        return []
    out: list[str] = []
    seen: set[str] = set()
    for chunk in str(raw).split(","):
        item = chunk.strip()
        if item and item not in seen:
            seen.add(item)
            out.append(item)
    return out


def _resolve_base_url(
    provider: str,
    explicit_base_url: str | None = None,
    env: Mapping[str, str] | None = None,
) -> str:
    spec = PROVIDER_SPECS[provider]
    eff_env = env if env is not None else os.environ
    raw = (
        (explicit_base_url or "").strip()
        or (eff_env.get(spec.base_url_env, "").strip() if spec.base_url_env else "")
        or (spec.default_base_url or "")
    )
    return raw.rstrip("/")


def _ollama_native_root(base_url: str | None = None) -> str:
    raw = _resolve_base_url("ollama", base_url)
    if raw.endswith("/v1"):
        raw = raw[:-3]
    return raw.rstrip("/")


async def discover_ollama_models(
    base_url: str | None = None,
    http_transport: httpx.AsyncBaseTransport | None = None,
    timeout: float = 1.5,
) -> list[str]:
    """Consulta ``GET {root}/api/tags`` de Ollama y devuelve ``['ollama:<nombre>', ...]``."""
    root = _ollama_native_root(base_url)
    tags_url = f"{root}/api/tags"
    async with httpx.AsyncClient(
        transport=http_transport,
        timeout=httpx.Timeout(timeout),
    ) as client:
        resp = await client.get(tags_url)
        if resp.status_code >= 400:
            raise LLMProviderHTTPError("ollama", resp.status_code, resp.text[:500])
        payload = resp.json()
    models: list[str] = []
    seen: set[str] = set()
    for item in payload.get("models") or []:
        if not isinstance(item, dict):
            continue
        name = str(item.get("name") or item.get("model") or "").strip()
        if not name:
            continue
        tagged = name if name.lower().startswith("ollama:") else f"ollama:{name}"
        if tagged not in seen:
            seen.add(tagged)
            models.append(tagged)
    return models


def sanitize_tool_call_id(raw_id: str | None, fallback: str) -> str:
    """Normaliza IDs de llamadas a herramientas a ``^[a-zA-Z0-9_-]{1,64}$``."""
    candidate = _CALL_ID_SANITIZE_RE.sub("_", str(raw_id or "").strip()).strip("_")
    if not candidate:
        candidate = _CALL_ID_SANITIZE_RE.sub("_", str(fallback or "call_0")).strip("_")
    if not candidate:
        candidate = "call_0"
    return candidate[:64]


def _extract_mcp_tool_schema(
    tool: Any,
    *,
    compact: bool,
) -> tuple[str, str, dict[str, Any]]:
    from msproject_mcp.gemini_client import (
        _normalize_json_schema,
        compact_tool_docstring_for_gemini,
    )

    input_schema = getattr(tool, "inputSchema", None)
    if input_schema is None and isinstance(tool, dict):
        input_schema = tool.get("inputSchema")
    name = getattr(tool, "name", None) or (tool.get("name") if isinstance(tool, dict) else "")
    raw_description = (
        getattr(tool, "description", None)
        or (tool.get("description") if isinstance(tool, dict) else "")
        or ""
    )
    if compact:
        final_desc, param_docs = compact_tool_docstring_for_gemini(str(raw_description))
        norm_schema = _normalize_json_schema(
            input_schema,
            compact=True,
            param_docs=param_docs,
        )
    else:
        final_desc = str(raw_description)
        norm_schema = _normalize_json_schema(input_schema, compact=False)

    if norm_schema.get("type") != "object":
        norm_schema["type"] = "object"
    norm_schema.setdefault("properties", {})
    return str(name), final_desc, norm_schema


def mcp_tools_to_openai_tools(
    mcp_tools: Sequence[Any],
    *,
    compact: bool | None = None,
) -> list[dict[str, Any]]:
    """Convierte definiciones MCP ``Tool`` al formato ``tools`` de OpenAI Chat Completions."""
    from msproject_mcp.gemini_client import _is_compact_tools_enabled

    eff_compact = _is_compact_tools_enabled() if compact is None else bool(compact)
    out: list[dict[str, Any]] = []
    for tool in mcp_tools:
        name, desc, schema = _extract_mcp_tool_schema(tool, compact=eff_compact)
        if not name:
            continue
        out.append(
            {
                "type": "function",
                "function": {
                    "name": name,
                    "description": desc,
                    "parameters": schema,
                },
            }
        )
    return out


def mcp_tools_to_anthropic_tools(
    mcp_tools: Sequence[Any],
    *,
    compact: bool | None = None,
    enable_cache: bool = True,
) -> list[dict[str, Any]]:
    """Convierte definiciones MCP ``Tool`` al formato ``tools`` de Anthropic Messages."""
    from msproject_mcp.gemini_client import _is_compact_tools_enabled

    eff_compact = _is_compact_tools_enabled() if compact is None else bool(compact)
    out: list[dict[str, Any]] = []
    for tool in mcp_tools:
        name, desc, schema = _extract_mcp_tool_schema(tool, compact=eff_compact)
        if not name:
            continue
        out.append(
            {
                "name": name,
                "description": desc,
                "input_schema": schema,
            }
        )
    if enable_cache and out:
        last = dict(out[-1])
        last["cache_control"] = {"type": "ephemeral"}
        out[-1] = last
    return out


def _part_get(part: Any, key: str, default: Any = None) -> Any:
    if isinstance(part, Mapping):
        return part.get(key, default)
    return getattr(part, key, default)


def _content_role_and_parts(item: Any) -> tuple[str, list[Any]]:
    if isinstance(item, Mapping):
        role = str(item.get("role") or "user")
        parts = list(item.get("parts") or [])
    else:
        role = str(getattr(item, "role", None) or "user")
        parts = list(getattr(item, "parts", None) or [])
    return role, parts


def _json_str(value: Any) -> str:
    if isinstance(value, str):
        return value
    return json.dumps(value, ensure_ascii=False, default=str)


def _match_pending_call_id(
    pending_calls: list[tuple[str, str]],
    fn_name: str,
    raw_id: str | None,
) -> str | None:
    if not pending_calls:
        return None
    if raw_id:
        clean_id = sanitize_tool_call_id(raw_id, "call_0")
        for idx, (cid, _cname) in enumerate(pending_calls):
            if cid == clean_id:
                pending_calls.pop(idx)
                return cid
    if fn_name:
        for idx, (cid, cname) in enumerate(pending_calls):
            if cname == fn_name:
                pending_calls.pop(idx)
                return cid
    cid, _cname = pending_calls.pop(0)
    return cid


def contents_to_openai_messages(
    contents: Sequence[Any],
    system_instruction: str,
) -> list[dict[str, Any]]:
    """Convierte el historial canónico ``types.Content`` al esquema de OpenAI/Ollama."""
    messages: list[dict[str, Any]] = []
    if system_instruction:
        messages.append({"role": "system", "content": system_instruction})

    pending_calls: list[tuple[str, str]] = []
    auto_seq = 0

    def _flush_unclosed_calls() -> None:
        nonlocal pending_calls
        while pending_calls:
            cid, cname = pending_calls.pop(0)
            messages.append(
                {
                    "role": "tool",
                    "tool_call_id": cid,
                    "content": json.dumps(
                        {
                            "status": "interrupted",
                            "tool": cname,
                            "message": "Llamada previa sin resultado registrado al cambiar de turno.",
                        },
                        ensure_ascii=False,
                    ),
                }
            )

    for item in contents:
        role, parts = _content_role_and_parts(item)
        if not parts:
            continue

        if role in ("model", "assistant"):
            _flush_unclosed_calls()
            texts: list[str] = []
            tool_calls: list[dict[str, Any]] = []
            for part in parts:
                if bool(_part_get(part, "thought", False)):
                    continue
                pt_text = _part_get(part, "text", None)
                if isinstance(pt_text, str) and pt_text:
                    texts.append(pt_text)
                fc = _part_get(part, "function_call", None)
                if fc is not None:
                    fn_name = str(_part_get(fc, "name", "") or "")
                    fn_args = _part_get(fc, "args", None) or {}
                    raw_id = _part_get(fc, "id", None)
                    call_id = sanitize_tool_call_id(raw_id, f"call_{auto_seq}_{fn_name}")
                    auto_seq += 1
                    existing_ids = {cid for cid, _ in pending_calls}
                    while call_id in existing_ids:
                        call_id = sanitize_tool_call_id(f"{call_id}_{auto_seq}", f"call_{auto_seq}")
                        auto_seq += 1
                    pending_calls.append((call_id, fn_name))
                    tool_calls.append(
                        {
                            "id": call_id,
                            "type": "function",
                            "function": {
                                "name": fn_name,
                                "arguments": json.dumps(dict(fn_args), ensure_ascii=False, default=str),
                            },
                        }
                    )
            if tool_calls or texts:
                msg: dict[str, Any] = {"role": "assistant"}
                msg["content"] = "\n".join(texts) if texts else None
                if tool_calls:
                    msg["tool_calls"] = tool_calls
                messages.append(msg)
        else:
            user_texts: list[str] = []
            tool_msgs: list[dict[str, Any]] = []
            orphan_texts: list[str] = []
            for part in parts:
                if bool(_part_get(part, "thought", False)):
                    continue
                fr = _part_get(part, "function_response", None)
                if fr is not None:
                    fn_name = str(_part_get(fr, "name", "") or "")
                    raw_id = _part_get(fr, "id", None)
                    resp_obj = _part_get(fr, "response", None)
                    matched_id = _match_pending_call_id(pending_calls, fn_name, raw_id)
                    serialized = _json_str(resp_obj if resp_obj is not None else {})
                    if matched_id is not None:
                        tool_msgs.append(
                            {
                                "role": "tool",
                                "tool_call_id": matched_id,
                                "content": serialized,
                            }
                        )
                    else:
                        orphan_texts.append(
                            f"[Resultado previo de herramienta {fn_name}]: {serialized}"
                        )
                    continue
                pt_text = _part_get(part, "text", None)
                if isinstance(pt_text, str) and pt_text:
                    user_texts.append(pt_text)

            if tool_msgs:
                messages.extend(tool_msgs)
            if user_texts or orphan_texts:
                _flush_unclosed_calls()
                messages.append(
                    {
                        "role": "user",
                        "content": "\n".join([*orphan_texts, *user_texts]),
                    }
                )

    _flush_unclosed_calls()
    return messages


def contents_to_anthropic_messages(
    contents: Sequence[Any],
) -> list[dict[str, Any]]:
    """Convierte ``types.Content`` a mensajes válidos de Anthropic Messages API."""
    messages: list[dict[str, Any]] = []
    pending_calls: list[tuple[str, str]] = []
    auto_seq = 0

    def _append_msg(role: str, blocks: list[dict[str, Any]], *, tool_results_first: bool = False) -> None:
        if not blocks:
            return
        if messages and messages[-1]["role"] == role:
            existing = list(messages[-1]["content"])
            if role == "user" and tool_results_first:
                tr_new = [b for b in blocks if b.get("type") == "tool_result"]
                other_new = [b for b in blocks if b.get("type") != "tool_result"]
                tr_old = [b for b in existing if b.get("type") == "tool_result"]
                other_old = [b for b in existing if b.get("type") != "tool_result"]
                messages[-1]["content"] = [*tr_old, *tr_new, *other_old, *other_new]
            else:
                messages[-1]["content"] = [*existing, *blocks]
        else:
            ordered = blocks
            if role == "user" and tool_results_first:
                tr = [b for b in blocks if b.get("type") == "tool_result"]
                other = [b for b in blocks if b.get("type") != "tool_result"]
                ordered = [*tr, *other]
            messages.append({"role": role, "content": ordered})

    def _flush_unclosed_calls() -> None:
        nonlocal pending_calls
        if not pending_calls:
            return
        blocks: list[dict[str, Any]] = []
        while pending_calls:
            cid, cname = pending_calls.pop(0)
            blocks.append(
                {
                    "type": "tool_result",
                    "tool_use_id": cid,
                    "content": json.dumps(
                        {
                            "status": "interrupted",
                            "tool": cname,
                            "message": "Llamada previa sin resultado registrado al cambiar de turno.",
                        },
                        ensure_ascii=False,
                    ),
                }
            )
        _append_msg("user", blocks, tool_results_first=True)

    for item in contents:
        role, parts = _content_role_and_parts(item)
        if not parts:
            continue

        if role in ("model", "assistant"):
            _flush_unclosed_calls()
            blocks: list[dict[str, Any]] = []
            for part in parts:
                if bool(_part_get(part, "thought", False)):
                    continue
                pt_text = _part_get(part, "text", None)
                if isinstance(pt_text, str) and pt_text.strip():
                    blocks.append({"type": "text", "text": pt_text})
                fc = _part_get(part, "function_call", None)
                if fc is not None:
                    fn_name = str(_part_get(fc, "name", "") or "")
                    fn_args = _part_get(fc, "args", None) or {}
                    raw_id = _part_get(fc, "id", None)
                    call_id = sanitize_tool_call_id(raw_id, f"call_{auto_seq}_{fn_name}")
                    auto_seq += 1
                    existing_ids = {cid for cid, _ in pending_calls}
                    while call_id in existing_ids:
                        call_id = sanitize_tool_call_id(f"{call_id}_{auto_seq}", f"call_{auto_seq}")
                        auto_seq += 1
                    pending_calls.append((call_id, fn_name))
                    blocks.append(
                        {
                            "type": "tool_use",
                            "id": call_id,
                            "name": fn_name,
                            "input": dict(fn_args),
                        }
                    )
            _append_msg("assistant", blocks)
        else:
            tool_result_blocks: list[dict[str, Any]] = []
            text_blocks: list[dict[str, Any]] = []
            for part in parts:
                if bool(_part_get(part, "thought", False)):
                    continue
                fr = _part_get(part, "function_response", None)
                if fr is not None:
                    fn_name = str(_part_get(fr, "name", "") or "")
                    raw_id = _part_get(fr, "id", None)
                    resp_obj = _part_get(fr, "response", None)
                    matched_id = _match_pending_call_id(pending_calls, fn_name, raw_id)
                    serialized = _json_str(resp_obj if resp_obj is not None else {})
                    if matched_id is not None:
                        tool_result_blocks.append(
                            {
                                "type": "tool_result",
                                "tool_use_id": matched_id,
                                "content": serialized,
                            }
                        )
                    else:
                        text_blocks.append(
                            {
                                "type": "text",
                                "text": f"[Resultado previo de herramienta {fn_name}]: {serialized}",
                            }
                        )
                    continue
                pt_text = _part_get(part, "text", None)
                if isinstance(pt_text, str) and pt_text.strip():
                    text_blocks.append({"type": "text", "text": pt_text})

            if tool_result_blocks:
                _append_msg("user", tool_result_blocks, tool_results_first=True)
            if text_blocks:
                _flush_unclosed_calls()
                _append_msg("user", text_blocks, tool_results_first=False)

    _flush_unclosed_calls()
    return messages


def _extract_error_detail(raw_body: str) -> str:
    txt = (raw_body or "").strip()
    if not txt:
        return ""
    try:
        parsed = json.loads(txt)
        if isinstance(parsed, dict):
            err = parsed.get("error")
            if isinstance(err, dict) and err.get("message"):
                return str(err["message"])
            if isinstance(err, str) and err:
                return err
            if parsed.get("message"):
                return str(parsed["message"])
    except Exception:
        pass
    return txt[:600]


def _safe_parse_json_args(raw: str) -> dict[str, Any]:
    txt = (raw or "").strip()
    if not txt:
        return {}
    try:
        parsed = json.loads(txt)
        return parsed if isinstance(parsed, dict) else {"value": parsed}
    except json.JSONDecodeError:
        return {}


@dataclass
class _TurnResponse:
    text: str
    thoughts: str
    tool_calls: list[dict[str, Any]]
    prompt_tokens: int | None = None
    output_tokens: int | None = None
    cached_tokens: int = 0


def _is_context_cache_enabled() -> bool:
    return os.environ.get("MSPROJECT_CONTEXT_CACHE", "1").strip().lower() not in (
        "0",
        "false",
        "no",
        "off",
    )


class MSProjectHTTPOrchestrator:
    """Orquestador MCP para OpenAI (ChatGPT), Anthropic (Claude) y Ollama."""

    def __init__(
        self,
        model: str,
        provider: str | None = None,
        api_key: str | None = None,
        base_url: str | None = None,
        quota_controller: Any | None = None,
        system_instruction: str | None = None,
        server_command: str | None = None,
        server_args: list[str] | None = None,
        server_env: dict[str, str] | None = None,
        in_process: bool = False,
        heartbeat_interval_seconds: float = 2.0,
        stream_llm: bool = True,
        http_transport: httpx.AsyncBaseTransport | None = None,
        timeout_seconds: float = 120.0,
    ) -> None:
        from msproject_mcp.gemini_client import (
            DEFAULT_SYSTEM_INSTRUCTION,
            GeminiQuotaController,
            QuotaConfig,
        )

        det_provider, clean_model = detect_provider(model, server_env)
        eff_provider = normalize_provider_id(provider) or det_provider
        if eff_provider not in ("openai", "anthropic", "ollama"):
            raise ValueError(
                f"Proveedor HTTP no soportado: {eff_provider!r}. Usa 'openai', 'anthropic' u 'ollama'."
            )
        spec = PROVIDER_SPECS[eff_provider]
        self.provider = eff_provider
        self.api_model = clean_model
        self.model = str(model or clean_model).strip() or clean_model
        self.base_url = _resolve_base_url(eff_provider, base_url, server_env)
        self.system_instruction = (
            DEFAULT_SYSTEM_INSTRUCTION if system_instruction is None else system_instruction
        )
        self.quota_controller = quota_controller or GeminiQuotaController(
            QuotaConfig(rpm_limit=120, tpm_limit=2_000_000, max_retries=3)
        )
        self.server_command = server_command or sys.executable
        self.server_args = server_args or ["-m", "msproject_mcp.server"]
        self.server_env = server_env
        self.in_process = in_process
        self.heartbeat_interval_seconds = float(heartbeat_interval_seconds)
        self.stream_llm = bool(stream_llm)
        self.http_transport = http_transport
        self.timeout_seconds = float(timeout_seconds)

        env_key_val = (
            (server_env.get(spec.env_key) if server_env and spec.env_key in server_env else None)
            if spec.env_key
            else None
        )
        resolved_key = (
            api_key
            if api_key is not None and str(api_key).strip()
            else (
                env_key_val.strip()
                if isinstance(env_key_val, str) and env_key_val.strip()
                else os.environ.get(spec.env_key, "").strip()
            )
        )
        if spec.requires_api_key and not resolved_key:
            raise ValueError(
                f"Falta la variable de entorno {spec.env_key} para inicializar {spec.label}."
            )
        self._api_key = resolved_key

    def _build_timeout(self) -> httpx.Timeout:
        return httpx.Timeout(
            connect=min(20.0, self.timeout_seconds),
            read=self.timeout_seconds,
            write=30.0,
            pool=30.0,
        )

    async def _call_openai_compat(
        self,
        *,
        messages: list[dict[str, Any]],
        tools: list[dict[str, Any]],
        use_streaming: bool,
        turns: int,
        emit: Any,
        client: httpx.AsyncClient,
    ) -> _TurnResponse:
        url = f"{self.base_url}/chat/completions"
        headers: dict[str, str] = {"Content-Type": "application/json"}
        if self._api_key:
            headers["Authorization"] = f"Bearer {self._api_key}"

        body: dict[str, Any] = {
            "model": self.api_model,
            "messages": messages,
            "stream": use_streaming,
        }
        if tools:
            body["tools"] = tools
        if use_streaming and self.provider == "openai":
            body["stream_options"] = {"include_usage": True}

        if not use_streaming:
            resp = await client.post(url, headers=headers, json=body)
            if resp.status_code >= 400:
                raise LLMProviderHTTPError(
                    self.provider,
                    resp.status_code,
                    _extract_error_detail(resp.text),
                )
            data = resp.json()
            choices = data.get("choices") or []
            msg = (choices[0].get("message") or {}) if choices else {}
            text = str(msg.get("content") or "")
            thoughts = str(msg.get("reasoning_content") or msg.get("reasoning") or "")
            if thoughts:
                await emit({"type": "llm_thought_delta", "turn": turns, "delta": thoughts})
            raw_tcs = msg.get("tool_calls") or []
            tcs: list[dict[str, Any]] = []
            for idx, tc in enumerate(raw_tcs):
                if not isinstance(tc, dict):
                    continue
                fn = tc.get("function") or {}
                fn_name = str(fn.get("name") or "")
                raw_args = fn.get("arguments")
                args_dict = (
                    dict(raw_args)
                    if isinstance(raw_args, dict)
                    else _safe_parse_json_args(str(raw_args or ""))
                )
                call_id = sanitize_tool_call_id(tc.get("id"), f"call_{turns}_{idx}_{fn_name}")
                tcs.append({"id": call_id, "name": fn_name, "args": args_dict})
            if text and not tcs:
                await emit({"type": "llm_text_delta", "turn": turns, "delta": text})
            usage = data.get("usage") or {}
            prompt_toks = usage.get("prompt_tokens")
            out_toks = usage.get("completion_tokens")
            pt_details = usage.get("prompt_tokens_details") or {}
            cached_toks = int(pt_details.get("cached_tokens") or 0)
            return _TurnResponse(
                text=text,
                thoughts=thoughts,
                tool_calls=tcs,
                prompt_tokens=prompt_toks if isinstance(prompt_toks, int) else None,
                output_tokens=out_toks if isinstance(out_toks, int) else None,
                cached_tokens=cached_toks,
            )

        text_parts: list[str] = []
        thought_parts: list[str] = []
        tc_acc: dict[int, dict[str, Any]] = {}
        prompt_toks: int | None = None
        out_toks: int | None = None
        cached_toks = 0

        async with client.stream("POST", url, headers=headers, json=body) as resp:
            if resp.status_code >= 400:
                err_bytes = await resp.aread()
                raise LLMProviderHTTPError(
                    self.provider,
                    resp.status_code,
                    _extract_error_detail(err_bytes.decode("utf-8", errors="replace")),
                )
            async for raw_line in resp.aiter_lines():
                line = raw_line.strip()
                if not line or not line.startswith("data:"):
                    continue
                data_str = line[5:].strip()
                if data_str == "[DONE]":
                    break
                try:
                    chunk = json.loads(data_str)
                except json.JSONDecodeError:
                    continue
                if not isinstance(chunk, dict):
                    continue
                usage = chunk.get("usage")
                if isinstance(usage, dict):
                    if isinstance(usage.get("prompt_tokens"), int):
                        prompt_toks = usage["prompt_tokens"]
                    if isinstance(usage.get("completion_tokens"), int):
                        out_toks = usage["completion_tokens"]
                    pt_details = usage.get("prompt_tokens_details")
                    if isinstance(pt_details, dict):
                        cached_toks = int(pt_details.get("cached_tokens") or 0)
                choices = chunk.get("choices") or []
                if not choices:
                    continue
                delta = choices[0].get("delta") or {}
                if not isinstance(delta, dict):
                    continue
                r_delta = delta.get("reasoning_content") or delta.get("reasoning")
                if isinstance(r_delta, str) and r_delta:
                    thought_parts.append(r_delta)
                    await emit({"type": "llm_thought_delta", "turn": turns, "delta": r_delta})
                c_delta = delta.get("content")
                if isinstance(c_delta, str) and c_delta:
                    text_parts.append(c_delta)
                    await emit({"type": "llm_text_delta", "turn": turns, "delta": c_delta})
                for tc_delta in delta.get("tool_calls") or []:
                    if not isinstance(tc_delta, dict):
                        continue
                    idx = int(tc_delta.get("index", 0))
                    slot = tc_acc.setdefault(
                        idx,
                        {"id": "", "name": "", "arguments": []},
                    )
                    if tc_delta.get("id"):
                        slot["id"] = str(tc_delta["id"])
                    fn_delta = tc_delta.get("function") or {}
                    if isinstance(fn_delta, dict):
                        if fn_delta.get("name"):
                            slot["name"] += str(fn_delta["name"])
                        if fn_delta.get("arguments"):
                            slot["arguments"].append(str(fn_delta["arguments"]))

        tcs = []
        for idx in sorted(tc_acc):
            slot = tc_acc[idx]
            fn_name = str(slot["name"] or "")
            if not fn_name:
                continue
            call_id = sanitize_tool_call_id(slot["id"], f"call_{turns}_{idx}_{fn_name}")
            args_dict = _safe_parse_json_args("".join(slot["arguments"]))
            tcs.append({"id": call_id, "name": fn_name, "args": args_dict})

        return _TurnResponse(
            text="".join(text_parts),
            thoughts="".join(thought_parts),
            tool_calls=tcs,
            prompt_tokens=prompt_toks,
            output_tokens=out_toks,
            cached_tokens=cached_toks,
        )

    async def _call_anthropic(
        self,
        *,
        messages: list[dict[str, Any]],
        mcp_tools: Sequence[Any],
        use_streaming: bool,
        turns: int,
        emit: Any,
        client: httpx.AsyncClient,
    ) -> _TurnResponse:
        from msproject_mcp.gemini_client import _safe_env_int

        url = f"{self.base_url}/messages"
        headers = {
            "Content-Type": "application/json",
            "x-api-key": self._api_key,
            "anthropic-version": "2023-06-01",
        }
        max_tokens = max(256, _safe_env_int("ANTHROPIC_MAX_TOKENS", 4096))
        use_cache = _is_context_cache_enabled()

        for attempt_idx in range(2):
            tools = mcp_tools_to_anthropic_tools(mcp_tools, enable_cache=use_cache)
            body: dict[str, Any] = {
                "model": self.api_model,
                "max_tokens": max_tokens,
                "messages": messages,
                "stream": use_streaming,
            }
            if self.system_instruction:
                if use_cache:
                    body["system"] = [
                        {
                            "type": "text",
                            "text": self.system_instruction,
                            "cache_control": {"type": "ephemeral"},
                        }
                    ]
                else:
                    body["system"] = self.system_instruction
            if tools:
                body["tools"] = tools

            try:
                if not use_streaming:
                    resp = await client.post(url, headers=headers, json=body)
                    if resp.status_code >= 400:
                        raise LLMProviderHTTPError(
                            "anthropic",
                            resp.status_code,
                            _extract_error_detail(resp.text),
                        )
                    data = resp.json()
                    text_parts: list[str] = []
                    thought_parts: list[str] = []
                    tcs: list[dict[str, Any]] = []
                    for blk_idx, blk in enumerate(data.get("content") or []):
                        if not isinstance(blk, dict):
                            continue
                        btype = blk.get("type")
                        if btype == "thinking":
                            th = str(blk.get("thinking") or "")
                            if th:
                                thought_parts.append(th)
                                await emit({"type": "llm_thought_delta", "turn": turns, "delta": th})
                        elif btype == "text":
                            tx = str(blk.get("text") or "")
                            if tx:
                                text_parts.append(tx)
                        elif btype == "tool_use":
                            fn_name = str(blk.get("name") or "")
                            call_id = sanitize_tool_call_id(
                                blk.get("id"), f"call_{turns}_{blk_idx}_{fn_name}"
                            )
                            inp = blk.get("input")
                            args_dict = dict(inp) if isinstance(inp, dict) else {}
                            tcs.append({"id": call_id, "name": fn_name, "args": args_dict})
                    final_text = "".join(text_parts)
                    if final_text and not tcs:
                        await emit({"type": "llm_text_delta", "turn": turns, "delta": final_text})
                    usage = data.get("usage") or {}
                    p_tok = usage.get("input_tokens")
                    o_tok = usage.get("output_tokens")
                    c_tok = int(usage.get("cache_read_input_tokens") or 0)
                    return _TurnResponse(
                        text=final_text,
                        thoughts="".join(thought_parts),
                        tool_calls=tcs,
                        prompt_tokens=p_tok if isinstance(p_tok, int) else None,
                        output_tokens=o_tok if isinstance(o_tok, int) else None,
                        cached_tokens=c_tok,
                    )

                text_parts = []
                thought_parts = []
                blocks: dict[int, dict[str, Any]] = {}
                p_tok = None
                o_tok = None
                c_tok = 0

                async with client.stream("POST", url, headers=headers, json=body) as resp:
                    if resp.status_code >= 400:
                        err_bytes = await resp.aread()
                        raise LLMProviderHTTPError(
                            "anthropic",
                            resp.status_code,
                            _extract_error_detail(err_bytes.decode("utf-8", errors="replace")),
                        )
                    async for raw_line in resp.aiter_lines():
                        line = raw_line.strip()
                        if not line or not line.startswith("data:"):
                            continue
                        data_str = line[5:].strip()
                        if not data_str or data_str == "[DONE]":
                            continue
                        try:
                            ev = json.loads(data_str)
                        except json.JSONDecodeError:
                            continue
                        if not isinstance(ev, dict):
                            continue
                        ev_type = ev.get("type")
                        if ev_type == "error":
                            err_obj = ev.get("error") or {}
                            err_msg = (
                                str(err_obj.get("message") or err_obj)
                                if isinstance(err_obj, dict)
                                else str(err_obj)
                            )
                            raise LLMProviderHTTPError("anthropic", 500, err_msg)
                        if ev_type == "message_start":
                            msg_obj = ev.get("message") or {}
                            usage = msg_obj.get("usage") or {}
                            if isinstance(usage.get("input_tokens"), int):
                                p_tok = usage["input_tokens"]
                            c_tok = int(usage.get("cache_read_input_tokens") or c_tok)
                        elif ev_type == "message_delta":
                            usage = ev.get("usage") or {}
                            if isinstance(usage.get("output_tokens"), int):
                                o_tok = usage["output_tokens"]
                        elif ev_type == "content_block_start":
                            idx = int(ev.get("index", 0))
                            cb = ev.get("content_block") or {}
                            if isinstance(cb, dict):
                                blocks[idx] = {
                                    "type": cb.get("type"),
                                    "id": cb.get("id") or "",
                                    "name": cb.get("name") or "",
                                    "json_parts": [],
                                    "initial_input": cb.get("input"),
                                }
                        elif ev_type == "content_block_delta":
                            idx = int(ev.get("index", 0))
                            delta = ev.get("delta") or {}
                            if not isinstance(delta, dict):
                                continue
                            dtype = delta.get("type")
                            if dtype == "text_delta":
                                txt = str(delta.get("text") or "")
                                if txt:
                                    text_parts.append(txt)
                                    await emit(
                                        {"type": "llm_text_delta", "turn": turns, "delta": txt}
                                    )
                            elif dtype == "thinking_delta":
                                th = str(delta.get("thinking") or "")
                                if th:
                                    thought_parts.append(th)
                                    await emit(
                                        {"type": "llm_thought_delta", "turn": turns, "delta": th}
                                    )
                            elif dtype == "input_json_delta":
                                pj = str(delta.get("partial_json") or "")
                                if pj:
                                    slot = blocks.setdefault(
                                        idx,
                                        {
                                            "type": "tool_use",
                                            "id": "",
                                            "name": "",
                                            "json_parts": [],
                                            "initial_input": None,
                                        },
                                    )
                                    slot["json_parts"].append(pj)

                tcs = []
                for idx in sorted(blocks):
                    slot = blocks[idx]
                    if slot.get("type") != "tool_use":
                        continue
                    fn_name = str(slot.get("name") or "")
                    if not fn_name:
                        continue
                    call_id = sanitize_tool_call_id(
                        slot.get("id"), f"call_{turns}_{idx}_{fn_name}"
                    )
                    joined_json = "".join(slot.get("json_parts") or [])
                    if joined_json.strip():
                        args_dict = _safe_parse_json_args(joined_json)
                    elif isinstance(slot.get("initial_input"), dict):
                        args_dict = dict(slot["initial_input"])
                    else:
                        args_dict = {}
                    tcs.append({"id": call_id, "name": fn_name, "args": args_dict})

                return _TurnResponse(
                    text="".join(text_parts),
                    thoughts="".join(thought_parts),
                    tool_calls=tcs,
                    prompt_tokens=p_tok,
                    output_tokens=o_tok,
                    cached_tokens=c_tok,
                )
            except LLMProviderHTTPError as exc:
                if (
                    attempt_idx == 0
                    and use_cache
                    and exc.status_code == 400
                    and "cache_control" in exc.detail.lower()
                ):
                    logger.info(
                        "Anthropic/proxy rechazó cache_control; reintentando inline sin caché."
                    )
                    use_cache = False
                    continue
                raise

        raise RuntimeError("Fallo inesperado invocando Anthropic Messages API.")

    async def run_prompt(
        self,
        prompt: str,
        max_turns: int | None = None,
        confirmation_handler: Any | None = None,
        static_cache_context: list[Any] | None = None,
        history: Sequence[Any] | None = None,
        progress_callback: Any | None = None,
        stream_llm: bool | None = None,
    ) -> Any:
        """Abre una sesión MCP (en memoria o ``stdio``) y ejecuta el bucle tool-calling."""
        from msproject_mcp.gemini_client import (
            _safe_env_int,
            create_in_process_mcp_session,
            extract_primary_exception,
        )

        eff_max_turns = (
            max(1, int(max_turns))
            if max_turns is not None
            else max(1, _safe_env_int("GEMINI_MAX_TURNS", 12))
        )
        if self.in_process:
            async with create_in_process_mcp_session(self.server_env) as (session, _init):
                return await self.run_with_session(
                    session=session,
                    prompt=prompt,
                    max_turns=eff_max_turns,
                    confirmation_handler=confirmation_handler,
                    static_cache_context=static_cache_context,
                    history=history,
                    progress_callback=progress_callback,
                    stream_llm=stream_llm,
                )

        env = dict(os.environ)
        if self.server_env:
            env.update(self.server_env)

        server_params = StdioServerParameters(
            command=self.server_command,
            args=self.server_args,
            env=env,
            encoding_error_handler="replace",
        )
        try:
            async with stdio_client(server_params) as (read_stream, write_stream):
                async with ClientSession(read_stream, write_stream) as session:
                    await session.initialize()
                    return await self.run_with_session(
                        session=session,
                        prompt=prompt,
                        max_turns=eff_max_turns,
                        confirmation_handler=confirmation_handler,
                        static_cache_context=static_cache_context,
                        history=history,
                        progress_callback=progress_callback,
                        stream_llm=stream_llm,
                    )
        except BaseException as exc:
            if hasattr(exc, "exceptions"):
                primary = extract_primary_exception(exc)
                if isinstance(primary, Exception):
                    raise primary from exc
            raise

    async def run_with_session(
        self,
        session: Any,
        prompt: str,
        max_turns: int | None = None,
        confirmation_handler: Any | None = None,
        static_cache_context: list[Any] | None = None,
        history: Sequence[Any] | None = None,
        progress_callback: Any | None = None,
        stream_llm: bool | None = None,
    ) -> Any:
        """Ejecuta el bucle multi-turno sobre una ``ClientSession`` MCP activa."""
        from msproject_mcp.gemini_client import (
            OrchestrationResult,
            _notify_progress,
            _parse_mcp_call_tool_result,
            _safe_env_int,
            compact_history_for_gemini,
            compact_tool_payload_for_gemini,
            estimate_prompt_tokens,
        )

        del static_cache_context
        max_turns = (
            max(1, int(max_turns))
            if max_turns is not None
            else max(1, _safe_env_int("GEMINI_MAX_TURNS", 12))
        )
        run_t0 = time.perf_counter()
        activity_log: list[dict[str, Any]] = []
        all_thoughts: list[str] = []
        spec = PROVIDER_SPECS[self.provider]

        async def _emit(event: dict[str, Any]) -> None:
            payload = {**event, "ts_ms": round((time.perf_counter() - run_t0) * 1000.0, 1)}
            if payload.get("type") not in ("llm_text_delta", "llm_thought_delta"):
                activity_log.append(payload)
            await _notify_progress(progress_callback, payload)

        tools_result = await session.list_tools()
        mcp_tools = list(getattr(tools_result, "tools", tools_result) or [])
        openai_tools = (
            mcp_tools_to_openai_tools(mcp_tools)
            if self.provider in ("openai", "ollama")
            else []
        )
        tools_count = len(mcp_tools)
        cached_flag = self.provider == "anthropic" and _is_context_cache_enabled()

        await _emit(
            {
                "type": "session_ready",
                "model": self.model,
                "provider": self.provider,
                "tools_count": tools_count,
                "cached": cached_flag,
                "message": (
                    f"Sesión MCP lista ({tools_count} herramientas · {spec.short_label} {self.api_model})"
                ),
            }
        )

        contents: list[Any] = compact_history_for_gemini(history)
        contents.append(
            types.Content(
                role="user",
                parts=[types.Part.from_text(text=prompt)],
            )
        )
        executed_calls: list[dict[str, Any]] = []
        pending_confirmations: list[dict[str, Any]] = []
        turns = 0
        use_streaming = self.stream_llm if stream_llm is None else bool(stream_llm)

        async with httpx.AsyncClient(
            transport=self.http_transport,
            timeout=self._build_timeout(),
        ) as http_client:
            for _ in range(max_turns):
                turns += 1
                turn_t0 = time.perf_counter()
                estimated_tokens = estimate_prompt_tokens(
                    contents,
                    system_instruction=self.system_instruction,
                    tools=None,
                )
                turn_msg = (
                    f"Turno {turns}/{max_turns}: consultando a {spec.short_label} "
                    f"{self.api_model} (~{estimated_tokens} tokens)..."
                )
                logger.info("🧠 [%s %d/%d] %s", spec.short_label, turns, max_turns, turn_msg)
                await _emit(
                    {
                        "type": "llm_turn_start",
                        "turn": turns,
                        "max_turns": max_turns,
                        "model": self.model,
                        "provider": self.provider,
                        "estimated_tokens": estimated_tokens,
                        "streaming": use_streaming,
                        "message": turn_msg,
                    }
                )

                async def _invoke_turn() -> _TurnResponse:
                    if self.provider == "anthropic":
                        anth_msgs = contents_to_anthropic_messages(contents)
                        return await self._call_anthropic(
                            messages=anth_msgs,
                            mcp_tools=mcp_tools,
                            use_streaming=use_streaming,
                            turns=turns,
                            emit=_emit,
                            client=http_client,
                        )
                    oa_msgs = contents_to_openai_messages(contents, self.system_instruction)
                    return await self._call_openai_compat(
                        messages=oa_msgs,
                        tools=openai_tools,
                        use_streaming=use_streaming,
                        turns=turns,
                        emit=_emit,
                        client=http_client,
                    )

                async def _heartbeat_loop() -> None:
                    interval = self.heartbeat_interval_seconds
                    if interval <= 0:
                        return
                    while True:
                        await asyncio.sleep(interval)
                        elapsed_s = round(time.perf_counter() - turn_t0, 1)
                        hb_msg = (
                            f"Esperando respuesta de {spec.short_label} "
                            f"{self.api_model} ({elapsed_s:.1f}s)..."
                        )
                        await _emit(
                            {
                                "type": "llm_heartbeat",
                                "turn": turns,
                                "model": self.model,
                                "provider": self.provider,
                                "wait_seconds": elapsed_s,
                                "message": hb_msg,
                            }
                        )

                heartbeat_task = asyncio.create_task(_heartbeat_loop())
                try:
                    turn_resp: _TurnResponse = await self.quota_controller.execute_with_retry(
                        _invoke_turn,
                        estimated_tokens=estimated_tokens,
                        on_wait=_emit,
                    )
                finally:
                    heartbeat_task.cancel()
                    with suppress(asyncio.CancelledError):
                        await heartbeat_task

                if turn_resp.thoughts:
                    all_thoughts.append(turn_resp.thoughts)

                if isinstance(turn_resp.prompt_tokens, int):
                    usage_msg = (
                        f"Tokens turno {turns}: prompt={turn_resp.prompt_tokens} "
                        f"(cacheados={turn_resp.cached_tokens}), salida={turn_resp.output_tokens}"
                    )
                    await _emit(
                        {
                            "type": "llm_usage",
                            "turn": turns,
                            "model": self.model,
                            "provider": self.provider,
                            "prompt_tokens": turn_resp.prompt_tokens,
                            "cached_tokens": turn_resp.cached_tokens,
                            "message": usage_msg,
                        }
                    )

                model_parts: list[types.Part] = []
                if turn_resp.text:
                    model_parts.append(types.Part.from_text(text=turn_resp.text))
                for tc in turn_resp.tool_calls:
                    model_parts.append(
                        types.Part(
                            function_call=types.FunctionCall(
                                id=tc["id"],
                                name=tc["name"],
                                args=tc["args"],
                            )
                        )
                    )
                if model_parts:
                    contents.append(types.Content(role="model", parts=model_parts))

                if not turn_resp.tool_calls:
                    total_ms = round((time.perf_counter() - run_t0) * 1000.0, 1)
                    done_msg = (
                        f"Respuesta completada en {turns} turno(s) "
                        f"({len(executed_calls)} tool(s), {total_ms / 1000.0:.1f}s)"
                    )
                    await _emit(
                        {
                            "type": "llm_turn_complete",
                            "turns": turns,
                            "model": self.model,
                            "provider": self.provider,
                            "tool_calls_count": len(executed_calls),
                            "pending_confirmations_count": len(pending_confirmations),
                            "elapsed_ms": total_ms,
                            "message": done_msg,
                        }
                    )
                    return OrchestrationResult(
                        response_text=turn_resp.text,
                        tool_calls_executed=executed_calls,
                        cached_content_name=None,
                        turns=turns,
                        updated_history=contents,
                        pending_confirmations=pending_confirmations,
                        model_used=self.model,
                        activity_log=activity_log,
                        thoughts_text="".join(all_thoughts),
                    )

                response_parts: list[types.Part] = []
                turn_new_pending: list[dict[str, Any]] = []
                live_max_chars = _safe_env_int("GEMINI_LIVE_TOOL_MAX_CHARS", 20000)

                for tc in turn_resp.tool_calls:
                    call_id = str(tc["id"])
                    tool_name = str(tc["name"])
                    tool_args = dict(tc.get("args") or {})
                    args_summary = summarize_tool_args(tool_args)
                    await _emit(
                        {
                            "type": "tool_call_start",
                            "turn": turns,
                            "tool": tool_name,
                            "args_summary": args_summary,
                            "message": f"Ejecutando herramienta MCP {tool_name}({args_summary})...",
                        }
                    )
                    tool_t0 = time.perf_counter()
                    raw_result = await session.call_tool(tool_name, arguments=tool_args)
                    parsed_result = _parse_mcp_call_tool_result(raw_result)
                    tool_ms = round((time.perf_counter() - tool_t0) * 1000.0, 1)
                    res_summary = summarize_tool_result(tool_name, parsed_result)
                    await _emit(
                        {
                            "type": "tool_call_end",
                            "turn": turns,
                            "tool": tool_name,
                            "elapsed_ms": tool_ms,
                            "result_summary": res_summary,
                            "message": f"{tool_name} completada en {tool_ms:.0f} ms -> {res_summary}",
                        }
                    )
                    executed_calls.append(
                        {"name": tool_name, "args": tool_args, "result": parsed_result}
                    )

                    if (
                        isinstance(parsed_result, dict)
                        and parsed_result.get("status") == "pending_confirmation"
                    ):
                        if confirmation_handler is not None:
                            decision = confirmation_handler(
                                parsed_result.get("proposed_action", tool_args)
                            )
                            approved = (
                                await decision
                                if asyncio.iscoroutine(decision)
                                else bool(decision)
                            )
                            if approved:
                                confirmed_args = {**tool_args, "confirmado": True}
                                await _emit(
                                    {
                                        "type": "tool_call_start",
                                        "turn": turns,
                                        "tool": tool_name,
                                        "args_summary": summarize_tool_args(confirmed_args),
                                        "message": f"Aplicando {tool_name} confirmado en MS Project...",
                                    }
                                )
                                c_t0 = time.perf_counter()
                                confirmed_raw = await session.call_tool(
                                    tool_name, arguments=confirmed_args
                                )
                                parsed_result = _parse_mcp_call_tool_result(confirmed_raw)
                                c_ms = round((time.perf_counter() - c_t0) * 1000.0, 1)
                                await _emit(
                                    {
                                        "type": "tool_call_end",
                                        "turn": turns,
                                        "tool": tool_name,
                                        "elapsed_ms": c_ms,
                                        "result_summary": summarize_tool_result(
                                            tool_name, parsed_result
                                        ),
                                        "message": f"{tool_name} aplicado en {c_ms:.0f} ms",
                                    }
                                )
                                executed_calls.append(
                                    {
                                        "name": tool_name,
                                        "args": confirmed_args,
                                        "result": parsed_result,
                                    }
                                )
                            else:
                                parsed_result = {
                                    "status": "cancelled_by_user",
                                    "message": "El usuario canceló la operación en MS Project.",
                                    "proposed_action": parsed_result.get("proposed_action"),
                                }
                        else:
                            await _emit(
                                {
                                    "type": "hitl_pending",
                                    "turn": turns,
                                    "tool": tool_name,
                                    "message": f"Pendiente confirmación humana (HITL) para {tool_name}",
                                }
                            )
                            pending_entry = {
                                "tool": tool_name,
                                "message": str(parsed_result.get("message") or ""),
                                "proposed_action": parsed_result.get(
                                    "proposed_action", tool_args
                                ),
                                "confirmed_arguments": {
                                    **tool_args,
                                    "confirmado": True,
                                },
                            }
                            pending_confirmations.append(pending_entry)
                            turn_new_pending.append(pending_entry)

                    compacted_res = (
                        compact_tool_payload_for_gemini(
                            parsed_result,
                            max_chars=live_max_chars,
                            max_list_items=40,
                        )
                        if isinstance(parsed_result, dict)
                        else {"result": parsed_result}
                    )
                    response_parts.append(
                        types.Part(
                            function_response=types.FunctionResponse(
                                id=call_id,
                                name=tool_name,
                                response=compacted_res,
                            )
                        )
                    )

                contents.append(types.Content(role="user", parts=response_parts))

                if turn_new_pending:
                    hitl_lines = [
                        p["message"]
                        or f"Confirmación requerida antes de ejecutar {p['tool']} en Microsoft Project."
                        for p in turn_new_pending
                    ]
                    hitl_reply = "\n".join(hitl_lines)
                    contents.append(
                        types.Content(
                            role="model",
                            parts=[types.Part.from_text(text=hitl_reply)],
                        )
                    )
                    total_ms = round((time.perf_counter() - run_t0) * 1000.0, 1)
                    done_msg = (
                        f"Pendiente confirmación humana tras {turns} turno(s) "
                        f"({len(executed_calls)} tool(s), {total_ms / 1000.0:.1f}s)"
                    )
                    await _emit(
                        {
                            "type": "llm_turn_complete",
                            "turns": turns,
                            "model": self.model,
                            "provider": self.provider,
                            "tool_calls_count": len(executed_calls),
                            "pending_confirmations_count": len(pending_confirmations),
                            "elapsed_ms": total_ms,
                            "message": done_msg,
                        }
                    )
                    return OrchestrationResult(
                        response_text=hitl_reply,
                        tool_calls_executed=executed_calls,
                        cached_content_name=None,
                        turns=turns,
                        updated_history=contents,
                        pending_confirmations=pending_confirmations,
                        model_used=self.model,
                        activity_log=activity_log,
                        thoughts_text="".join(all_thoughts),
                    )

        total_ms = round((time.perf_counter() - run_t0) * 1000.0, 1)
        limit_msg = "Se alcanzó el límite máximo de turnos de llamadas a herramientas MCP."
        await _emit(
            {
                "type": "llm_turn_complete",
                "turns": turns,
                "model": self.model,
                "provider": self.provider,
                "tool_calls_count": len(executed_calls),
                "pending_confirmations_count": len(pending_confirmations),
                "elapsed_ms": total_ms,
                "message": limit_msg,
            }
        )
        return OrchestrationResult(
            response_text=limit_msg,
            tool_calls_executed=executed_calls,
            cached_content_name=None,
            turns=turns,
            updated_history=contents,
            pending_confirmations=pending_confirmations,
            model_used=self.model,
            activity_log=activity_log,
            thoughts_text="".join(all_thoughts),
        )


async def invoke_http_json_completion(
    prompt: str,
    model: str,
    *,
    api_key: str = "",
    base_url: str | None = None,
    http_transport: httpx.AsyncBaseTransport | None = None,
    timeout_seconds: float = 90.0,
) -> tuple[str, str]:
    """Ejecuta una llamada puntual de respuesta JSON sobre OpenAI, Anthropic u Ollama."""
    from msproject_mcp.gemini_client import _safe_env_int

    provider, clean_model = detect_provider(model)
    if provider not in ("openai", "anthropic", "ollama"):
        raise ValueError(f"Proveedor HTTP no soportado para auditoría JSON: {provider!r}")

    eff_base = _resolve_base_url(provider, base_url)
    spec = PROVIDER_SPECS[provider]
    eff_key = (api_key or "").strip() or os.environ.get(spec.env_key, "").strip()
    if spec.requires_api_key and not eff_key:
        raise ValueError(
            f"Falta la variable de entorno {spec.env_key} para consultar {spec.label}."
        )

    async with httpx.AsyncClient(
        transport=http_transport,
        timeout=httpx.Timeout(timeout_seconds),
    ) as client:
        if provider == "anthropic":
            headers = {
                "Content-Type": "application/json",
                "x-api-key": eff_key,
                "anthropic-version": "2023-06-01",
            }
            payload: dict[str, Any] = {
                "model": clean_model,
                "max_tokens": max(256, _safe_env_int("ANTHROPIC_MAX_TOKENS", 4096)),
                "messages": [{"role": "user", "content": prompt}],
            }
            resp = await client.post(f"{eff_base}/messages", headers=headers, json=payload)
            if resp.status_code >= 400:
                raise LLMProviderHTTPError(
                    provider,
                    resp.status_code,
                    _extract_error_detail(resp.text),
                )
            data = resp.json()
            texts = [
                str(blk.get("text") or "")
                for blk in (data.get("content") or [])
                if isinstance(blk, dict) and blk.get("type") == "text"
            ]
            return "\n".join(texts).strip(), clean_model

        headers = {"Content-Type": "application/json"}
        if eff_key:
            headers["Authorization"] = f"Bearer {eff_key}"
        payload = {
            "model": clean_model,
            "messages": [{"role": "user", "content": prompt}],
        }
        if provider == "openai":
            payload["response_format"] = {"type": "json_object"}
        resp = await client.post(f"{eff_base}/chat/completions", headers=headers, json=payload)
        if resp.status_code >= 400:
            raise LLMProviderHTTPError(
                provider,
                resp.status_code,
                _extract_error_detail(resp.text),
            )
        data = resp.json()
        choices = data.get("choices") or []
        msg = (choices[0].get("message") or {}) if choices else {}
        return str(msg.get("content") or "").strip(), clean_model
