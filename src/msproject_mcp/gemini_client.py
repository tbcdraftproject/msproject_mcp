"""Cliente y orquestador Google Gemini (``gemini-3.8-flash``) conectado al servidor MCP.

Incluye:
- Conexión MCP por ``stdio`` o sesión en memoria (``create_in_process_mcp_session``).
- Desempaquetado recursivo de ``ExceptionGroup`` / ``TaskGroup`` para mensajes claros.
- Conversión automática de esquemas MCP ``Tool`` a ``google.genai.types.Tool``.
- Control estricto de cuotas (15 RPM / 1M TPM) con ventana deslizante y reintentos
  con retardo exponencial ante errores transitorios (429 / 5xx) y fallback de modelo (404).
- Preparación de **Context Caching** (``client.caches.create`` +
  ``GenerateContentConfig(cached_content=...)``) para instrucciones y esquemas
  repetitivos, con fallback automático si no se supera el umbral mínimo de tokens.
"""

from __future__ import annotations

import argparse
import asyncio
import inspect
import json
import os
import random
import re
import sys
import textwrap
import threading
import time
from collections import deque
from collections.abc import AsyncIterator, Awaitable, Callable, Iterator, Sequence
from contextlib import asynccontextmanager, contextmanager, suppress
from dataclasses import dataclass, field
from pathlib import Path
from types import SimpleNamespace
from typing import Any

import anyio
import httpx
from google import genai
from google.genai import errors as genai_errors
from google.genai import types
from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client
from mcp.shared.memory import create_client_server_memory_streams
from pydantic import BaseModel, Field

from msproject_mcp import (
    configure_stderr_logging,
    summarize_tool_args,
    summarize_tool_result,
)

try:
    from dotenv import load_dotenv as _load_dotenv
except ImportError:
    _load_dotenv = None

_REPO_ROOT = Path(__file__).resolve().parents[2]
if _load_dotenv is not None:
    _load_dotenv(_REPO_ROOT / ".env", override=False)

logger = configure_stderr_logging(logger_name="msproject_mcp.gemini_client")

DEFAULT_GEMINI_MODEL = os.environ.get("GEMINI_MODEL", "gemini-3.6-flash")
FALLBACK_GEMINI_MODELS: tuple[str, ...] = (
    "gemini-3.6-flash",
    "gemini-3.5-flash-lite",
    "gemini-3.8-flash",
    "gemini-2.5-flash-lite",
)

# Nº de fallos 503 consecutivos tolerados antes de cambiar al siguiente modelo.
OVERLOAD_FAIL_FAST_ATTEMPTS = 2


class ModelOverloadedError(Exception):
    """El modelo respondió 503/UNAVAILABLE repetidamente; conviene cambiar de modelo."""

    def __init__(self, original: BaseException) -> None:
        super().__init__(str(original))
        self.original = original


def resolve_thinking_config(model: str | None) -> types.ThinkingConfig | None:
    """``thinking_level`` (por defecto LOW) solo para modelos ``gemini-3*``.

    Se controla con ``GEMINI_THINKING_LEVEL`` = low|medium|high|minimal|off.
    Los modelos 2.5 usan ``thinking_budget`` y rechazarían ``thinking_level`` (400).
    """
    if not model or not model.startswith("gemini-3"):
        return None
    raw = os.environ.get("GEMINI_THINKING_LEVEL", "low").strip().lower()
    if raw in ("off", "none", ""):
        return None
    level = getattr(types.ThinkingLevel, raw.upper(), None)
    if level is None:
        level = types.ThinkingLevel.LOW
    # gemini-3.8-flash no admite MINIMAL (error de validación).
    if level == types.ThinkingLevel.MINIMAL and "3.8" in model:
        level = types.ThinkingLevel.LOW
    return types.ThinkingConfig(thinking_level=level)

DEFAULT_SYSTEM_INSTRUCTION = (
    "Eres un asistente de Dirección de Proyectos de Ingeniería Civil conectado a "
    "Microsoft Project, a un libro presupuestario Excel (formualizer) y a presupuestos "
    "nativos FIEBDC-3 (.bc3) mediante herramientas MCP.\n"
    "Reglas operativas de dominio CBS–WBS:\n"
    "1. Utiliza `buscar_presupuesto_excel` (recurso `project://presupuesto/estructura`) "
    "para presupuestos Excel o `analizar_archivo_bc3` para ficheros `.bc3`, consulta las "
    "reglas en `project://conocimiento/cbs-wbs-evm`, y emplea `calcular_parametros_tarea_excel` "
    "para recalcular fórmulas puntuales en memoria.\n"
    "2. Utiliza `generar_informe_estado_proyecto` para métricas globales (incluida "
    "trazabilidad CBS) y `analizar_ruta_critica` para holgura total/libre, tareas casi "
    "críticas, cadena conductora y comparativa contra la línea base; usa "
    "`auditar_calidad_cronograma_ms_project` (DCMA-14 + coherencia constructiva) "
    "antes de dar por bueno un Gantt grande.\n"
    "3. Utiliza `generar_informe_evolucion_produccion_mensual` para obtener la Curva S "
    "EVM (PV, EV, AC, SPI, CPI y exportación a xlsx/csv/markdown).\n"
    "4. Utiliza `consultar_carga_trabajo_recursos`, "
    "`consultar_detalle_asignaciones_recurso` y `consultar_equipos_y_costes` para "
    "analizar ocupación horaria, sobreasignaciones, tarifas, equipos asociados y costes.\n"
    "5. PROHIBICIÓN DE MAPEO 1:1 MASIVO (Regla 1): nunca vuelques decenas de partidas "
    "individuales una a una como tareas del Gantt. Usa de forma preferente el flujo "
    "editable de propuestas cuando el usuario importe un `.bc3` o quiera revisar, "
    "cuestionar o modificar los Elementos de Ejecución antes de volcar a Project: "
    "`proponer_elementos_ejecucion` → `consultar_propuesta_elementos` → "
    "`editar_propuesta_elementos` → `planificar_recursos_propuesta` "
    "(APU `.bc3` + banco de cuadrillas, tarifas y nivelación) → "
    "`auditar_propuesta_elementos` → `volcar_propuesta_ms_project` (`confirmado=False` "
    "y luego `confirmado=True`, con `asignar_recursos=True` por defecto). Para condensación directa usa "
    "`condensar_elementos_ejecucion_ms_project` (subcapítulos, `subcapitulos_y_lotes` "
    "con `modo_red='constructiva'` y `objetivo_lineas` para Gantt completos de 200+ "
    "líneas en 1 sola llamada, con criterio ingenieril (`aplicar_criterio_ingenieril`, "
    "`plazo_objetivo_meses`, hamacas LOE para `ud·mes`), lotes de subcontrata, "
    "zonificación o sistemas constructivos con D(E_k) = max en paralelo o sum en serie "
    "y trazabilidad `[CBS_TRACE]`), o `importar_capitulo_excel_a_ms_project` "
    "(condensado por defecto; selecciones de partidas acotadas a <= 15), además de "
    "`crear_tarea_ms_project`, `crear_tarea_resumen_ms_project` o `crear_hito_ms_project`.\n"
    "6. Para registrar avance real de obra, modificar tareas existentes, gestionar "
    "vínculos FC/CC/FF/CF con retardos/adelantos y dar de alta o asignar equipos a "
    "tareas usa `actualizar_avance_tareas_ms_project`, `modificar_tarea_ms_project`, "
    "`vincular_tareas_ms_project` y `asignar_equipos_ms_project`. Nunca ejecutes "
    "ninguna herramienta de creación, condensación o modificación con `confirmado=True` "
    "sin antes haber mostrado el resumen de `confirmado=False` y obtenido confirmación "
    "explícita del usuario."
)

_COLLATERAL_EXCEPTION_NAMES = frozenset(
    {"BrokenResourceError", "ClosedResourceError", "EndOfStream", "CancelledError"}
)


def unwrap_exceptions(exc: BaseException) -> list[BaseException]:
    """Extrae recursivamente todas las excepciones hoja de un ``ExceptionGroup``."""
    sub = getattr(exc, "exceptions", None)
    if isinstance(sub, (tuple, list)) and len(sub) > 0:
        leaves: list[BaseException] = []
        for item in sub:
            if isinstance(item, BaseException):
                leaves.extend(unwrap_exceptions(item))
        if leaves:
            return leaves
    return [exc]


def extract_primary_exception(exc: BaseException) -> BaseException:
    """Devuelve la excepción raíz principal ignorando errores colaterales de cierre de stream."""
    leaves = unwrap_exceptions(exc)
    non_collateral = [
        item for item in leaves if type(item).__name__ not in _COLLATERAL_EXCEPTION_NAMES
    ]
    if non_collateral:
        return non_collateral[0]
    return leaves[0]


def _is_model_not_found(exc: BaseException) -> bool:
    primary = extract_primary_exception(exc)
    code = getattr(primary, "code", None) or getattr(primary, "status_code", None)
    raw = str(primary).strip()
    upper = raw.upper()
    if code == 404:
        return True
    return "404" in raw and any(
        tok in upper
        for tok in ("NOT_FOUND", "NO LONGER AVAILABLE", "NOT FOUND", "RETIRED", "DEPRECATED")
    )


def format_exception_message(exc: BaseException) -> str:
    """Formatea errores (incluyendo ``TaskGroup`` / ``ExceptionGroup``) en mensajes claros."""
    from msproject_mcp.llm_providers import LLMProviderHTTPError, PROVIDER_SPECS

    primary = extract_primary_exception(exc)
    if isinstance(primary, LLMProviderHTTPError):
        spec = PROVIDER_SPECS.get(primary.provider)
        label = spec.label if spec else primary.provider
        env_key = spec.env_key if spec else "API_KEY"
        help_url = spec.help_url if spec else ""
        detail = primary.detail or str(primary)
        if primary.status_code in (401, 403):
            return (
                f"Clave {env_key} inválida o sin permisos para {label}. "
                f"Revísala en el botón '🔑 Clave API' ({help_url}). Detalle: {detail}"
            )
        if primary.status_code == 404:
            if primary.provider == "ollama":
                return (
                    f"El modelo Ollama no está descargado localmente. Ejecuta 'ollama pull <modelo>' "
                    f"o pulsa 'Detectar Ollama' en '🔑 Clave API'. Detalle: {detail}"
                )
            return (
                f"El modelo seleccionado no está disponible en {label} (404). "
                f"Selecciona otro modelo o añade uno personalizado en '🔑 Clave API'. Detalle: {detail}"
            )
        if primary.status_code == 429:
            return (
                f"Límite de cuota o tasa alcanzado en {label} (429). "
                f"Espera unos segundos y vuelve a intentarlo. Detalle: {detail}"
            )
        return f"Error de {label} (HTTP {primary.status_code}): {detail}"

    if isinstance(primary, httpx.ConnectError):
        raw_conn = str(primary).strip()
        if "11434" in raw_conn or "ollama" in raw_conn.lower():
            return (
                "No se pudo conectar con Ollama en local (por defecto http://127.0.0.1:11434). "
                "Asegúrate de haber iniciado 'ollama serve' y descargado el modelo ('ollama pull <modelo>'). "
                f"Detalle: {raw_conn}"
            )
        return f"No se pudo conectar con el servidor del proveedor LLM: {raw_conn}"

    if isinstance(primary, httpx.TimeoutException):
        return (
            "Tiempo de espera agotado consultando al proveedor LLM. "
            f"Vuelve a intentarlo o elige un modelo más rápido. Detalle: {primary}"
        )

    code = getattr(primary, "code", None) or getattr(primary, "status_code", None)
    raw = str(primary).strip()
    upper = raw.upper()

    if (
        code in (401, 403)
        or (code == 400 and ("API_KEY" in upper or "API KEY" in upper))
        or "API_KEY_INVALID" in upper
        or "API KEY NOT VALID" in upper
    ):
        return (
            "Clave GEMINI_API_KEY inválida o sin permisos. Revísala en el botón "
            "'🔑 Clave API' (consíguela en aistudio.google.com/apikey). Detalle: "
            + raw
        )
    if _is_model_not_found(primary):
        return (
            "El modelo de Gemini seleccionado no está disponible o fue retirado por Google. "
            "Selecciona 'gemini-3.6-flash', 'gemini-3.8-flash' o 'gemini-3.5-flash-lite'. Detalle: "
            + raw
        )
    if code == 429 or "RESOURCE_EXHAUSTED" in upper:
        return (
            "Límite de cuota de Google Gemini alcanzado (429). Espera unos segundos y "
            "vuelve a intentarlo. Detalle: "
            + raw
        )
    if raw and "unhandled errors in a TaskGroup" not in raw:
        return raw
    return f"{type(primary).__name__}: {raw}" if raw else type(primary).__name__


class QuotaConfig(BaseModel):
    """Parámetros de límite de cuota y backoff exponencial para Gemini."""

    rpm_limit: int = Field(default=15, ge=1)
    tpm_limit: int = Field(default=1_000_000, ge=1)
    window_seconds: float = Field(default=60.0, gt=0)
    max_retries: int = Field(default=5, ge=0)
    base_backoff_seconds: float = Field(default=1.0, gt=0)
    max_backoff_seconds: float = Field(default=32.0, gt=0)
    jitter_ratio: float = Field(default=0.15, ge=0.0, le=1.0)


@dataclass
class _UsageEntry:
    timestamp: float
    tokens: int


class GeminiQuotaController:
    """Controlador de tasa (15 RPM / 1M TPM) con ventana deslizante y backoff exponencial."""

    def __init__(
        self,
        config: QuotaConfig | None = None,
        clock: Callable[[], float] | None = None,
        sleep_fn: Callable[[float], Awaitable[None]] | None = None,
        rng: random.Random | None = None,
    ) -> None:
        self.config = config or QuotaConfig()
        self._clock = clock or time.monotonic
        self._sleep_fn = sleep_fn or asyncio.sleep
        self._rng = rng or random.Random()
        self._entries: deque[_UsageEntry] = deque()
        self._lock = asyncio.Lock()

    def _prune(self, now: float) -> None:
        cutoff = now - self.config.window_seconds
        while self._entries and self._entries[0].timestamp <= cutoff:
            self._entries.popleft()

    def _current_tpm(self) -> int:
        return sum(item.tokens for item in self._entries)

    async def acquire(
        self,
        estimated_tokens: int = 1024,
        on_wait: ProgressCallback | None = None,
    ) -> _UsageEntry:
        """Espera si se alcanzan los límites de RPM o TPM y registra la petición."""
        est_tokens = max(1, int(estimated_tokens))
        while True:
            wait_seconds = 0.0
            async with self._lock:
                now = self._clock()
                self._prune(now)

                if len(self._entries) >= self.config.rpm_limit:
                    oldest = self._entries[0]
                    wait_seconds = max(
                        wait_seconds,
                        (oldest.timestamp + self.config.window_seconds) - now + 0.001,
                    )

                current_tpm = self._current_tpm()
                if (
                    est_tokens <= self.config.tpm_limit
                    and current_tpm + est_tokens > self.config.tpm_limit
                    and self._entries
                ):
                    freed = 0
                    needed = (current_tpm + est_tokens) - self.config.tpm_limit
                    for entry in self._entries:
                        freed += entry.tokens
                        if freed >= needed:
                            wait_seconds = max(
                                wait_seconds,
                                (entry.timestamp + self.config.window_seconds)
                                - now
                                + 0.001,
                            )
                            break

                if wait_seconds <= 0.0:
                    entry = _UsageEntry(timestamp=now, tokens=est_tokens)
                    self._entries.append(entry)
                    return entry

            logger.info(
                "Cuota Gemini alcanzada (RPM=%d/%d, TPM=%d/%d). Esperando %.3fs...",
                len(self._entries),
                self.config.rpm_limit,
                self._current_tpm(),
                self.config.tpm_limit,
                wait_seconds,
            )
            if on_wait is not None:
                await _notify_progress(
                    on_wait,
                    {
                        "type": "quota_wait",
                        "reason": "rate_limit",
                        "wait_seconds": round(wait_seconds, 2),
                        "rpm": len(self._entries),
                        "rpm_limit": self.config.rpm_limit,
                        "tpm": self._current_tpm(),
                        "tpm_limit": self.config.tpm_limit,
                        "message": (
                            f"Cuota Gemini alcanzada (RPM {len(self._entries)}/{self.config.rpm_limit}). "
                            f"Esperando {wait_seconds:.1f}s..."
                        ),
                    },
                )
            await self._sleep_fn(wait_seconds)

    @staticmethod
    def is_retryable_error(exc: BaseException) -> bool:
        """Determina si una excepción de Gemini corresponde a cuota (429) o fallo transitorio (5xx)."""
        target = extract_primary_exception(exc)
        code = getattr(target, "code", None) or getattr(target, "status_code", None)
        if isinstance(code, int) and code in (429, 500, 502, 503, 504):
            return True
        text = str(target).upper()
        return any(
            token in text
            for token in ("429", "RESOURCE_EXHAUSTED", "RATE_LIMIT", "503", "UNAVAILABLE")
        )

    @staticmethod
    def is_overload_error(exc: BaseException) -> bool:
        """Sobrecarga del modelo (503/UNAVAILABLE), distinta de la cuota 429."""
        target = extract_primary_exception(exc)
        code = getattr(target, "code", None) or getattr(target, "status_code", None)
        if isinstance(code, int):
            return code == 503
        text = str(target).upper()
        return "503" in text or "UNAVAILABLE" in text

    def compute_backoff(self, attempt: int) -> float:
        """Calcula retardo exponencial acotado con jitter positivo."""
        raw_delay = min(
            self.config.max_backoff_seconds,
            self.config.base_backoff_seconds * (2**attempt),
        )
        jitter = raw_delay * self.config.jitter_ratio * self._rng.random()
        return round(raw_delay + jitter, 4)

    async def execute_with_retry(
        self,
        operation: Callable[[], Awaitable[Any]],
        estimated_tokens: int = 1024,
        on_wait: ProgressCallback | None = None,
        overload_fail_fast: int | None = None,
    ) -> Any:
        """Ejecuta una llamada a Gemini respetando RPM/TPM y reintentos exponenciales.

        Si ``overload_fail_fast`` es un entero N, tras N fallos consecutivos por
        sobrecarga (503/UNAVAILABLE) se lanza ``ModelOverloadedError`` para que el
        llamador cambie de modelo en vez de seguir reintentando el mismo.
        """
        last_exc: Exception | None = None
        overload_streak = 0
        for attempt in range(self.config.max_retries + 1):
            entry = await self.acquire(
                estimated_tokens=estimated_tokens,
                on_wait=on_wait,
            )
            try:
                result = await operation()
                usage = getattr(result, "usage_metadata", None)
                total_tokens = getattr(usage, "total_token_count", None)
                if isinstance(total_tokens, int) and total_tokens > 0:
                    entry.tokens = total_tokens
                return result
            except Exception as exc:
                last_exc = exc
                if attempt >= self.config.max_retries or not self.is_retryable_error(exc):
                    raise
                if overload_fail_fast is not None and self.is_overload_error(exc):
                    overload_streak += 1
                    if overload_streak >= overload_fail_fast:
                        raise ModelOverloadedError(exc) from exc
                else:
                    overload_streak = 0
                delay = self.compute_backoff(attempt)
                logger.warning(
                    "Error transitorio en Gemini (intento %d/%d): %s. Reintentando en %.2fs.",
                    attempt + 1,
                    self.config.max_retries,
                    exc,
                    delay,
                )
                if on_wait is not None:
                    await _notify_progress(
                        on_wait,
                        {
                            "type": "quota_wait",
                            "reason": "transient_error",
                            "attempt": attempt + 1,
                            "max_retries": self.config.max_retries,
                            "wait_seconds": round(delay, 2),
                            "error": str(exc),
                            "message": (
                                f"Error transitorio en Gemini (intento {attempt + 1}/{self.config.max_retries}). "
                                f"Reintentando en {delay:.1f}s..."
                            ),
                        },
                    )
                await self._sleep_fn(delay)

        if last_exc is not None:
            raise last_exc
        raise RuntimeError("Fallo inesperado en GeminiQuotaController.execute_with_retry")


def _is_compact_tools_enabled() -> bool:
    """Activa por defecto la compactación de metadatos de herramientas para Gemini."""
    return os.environ.get("GEMINI_COMPACT_TOOLS", "1").strip().lower() not in (
        "0",
        "false",
        "no",
        "off",
    )


def _safe_env_int(name: str, default: int) -> int:
    raw = os.environ.get(name, "").strip()
    if not raw:
        return default
    try:
        return int(raw)
    except ValueError:
        return default


def compact_tool_docstring_for_gemini(description: str) -> tuple[str, dict[str, str]]:
    """Separa el resumen operativo (manteniendo reglas de dominio) y descripciones cortas de ``Args:``."""
    dedented = textwrap.dedent(description or "").strip().replace("``", "`")
    if not dedented:
        return "", {}

    parts = re.split(r"\n\s*(?:Args|Parameters|Returns|Raises):\s*\n", dedented, maxsplit=1)
    summary = re.sub(r"[ \t]+", " ", parts[0]).strip()
    summary = re.sub(r"\n{2,}", "\n", summary)

    param_docs: dict[str, str] = {}
    args_match = re.search(
        r"\n\s*(?:Args|Parameters):\s*\n(.*?)(?:\n\s*(?:Returns|Raises):\s*\n|\Z)",
        "\n" + dedented,
        flags=re.S,
    )
    if args_match:
        cur_name: str | None = None
        cur_lines: list[str] = []
        for raw_line in args_match.group(1).splitlines():
            pm = re.match(
                r"^\s{2,8}([a-zA-Z_][a-zA-Z0-9_]*)\s*(?:\([^)]*\))?:\s*(.*)$",
                raw_line,
            )
            if pm:
                if cur_name:
                    txt = re.sub(r"\s+", " ", " ".join(cur_lines)).strip()
                    first_sent = re.split(r"(?<=\.)\s+(?=[A-ZÁÉÍÓÚ(])", txt, maxsplit=1)[0]
                    param_docs[cur_name] = first_sent[:140]
                cur_name = pm.group(1)
                cur_lines = [pm.group(2)]
            elif cur_name and raw_line.strip():
                cur_lines.append(raw_line.strip())
        if cur_name:
            txt = re.sub(r"\s+", " ", " ".join(cur_lines)).strip()
            first_sent = re.split(r"(?<=\.)\s+(?=[A-ZÁÉÍÓÚ(])", txt, maxsplit=1)[0]
            param_docs[cur_name] = first_sent[:140]

    return summary, param_docs


def _strip_schema_bloat(node: Any) -> Any:
    if isinstance(node, dict):
        out: dict[str, Any] = {}
        for k, v in node.items():
            if k == "$schema":
                continue
            if k == "title" and isinstance(v, str):
                continue
            if k == "default" and v is None:
                continue
            out[k] = _strip_schema_bloat(v)
        return out
    if isinstance(node, list):
        return [_strip_schema_bloat(item) for item in node]
    return node


def _normalize_json_schema(
    schema: dict[str, Any] | None,
    *,
    compact: bool = True,
    param_docs: dict[str, str] | None = None,
) -> dict[str, Any]:
    if not schema:
        return {"type": "object", "properties": {}}
    if compact:
        cleaned = _strip_schema_bloat(schema)
    else:
        cleaned = {k: v for k, v in schema.items() if k != "$schema"}
    if not isinstance(cleaned, dict):
        return {"type": "object", "properties": {}}
    if "type" not in cleaned and "properties" in cleaned:
        cleaned["type"] = "object"
    if cleaned.get("type") == "object":
        cleaned.setdefault("properties", {})
    if compact and param_docs:
        props = cleaned.get("properties")
        if isinstance(props, dict):
            for pname, pschema in props.items():
                if (
                    isinstance(pschema, dict)
                    and "description" not in pschema
                    and pname in param_docs
                    and param_docs[pname]
                ):
                    pschema["description"] = param_docs[pname]
    return cleaned


def mcp_tools_to_gemini_tools(mcp_tools: Sequence[Any]) -> list[types.Tool]:
    """Convierte definiciones ``mcp.types.Tool`` en ``google.genai.types.Tool``."""
    compact = _is_compact_tools_enabled()
    declarations: list[types.FunctionDeclaration] = []
    for tool in mcp_tools:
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
        declarations.append(
            types.FunctionDeclaration(
                name=str(name),
                description=final_desc,
                parameters_json_schema=norm_schema,
            )
        )
    if not declarations:
        return []
    return [types.Tool(function_declarations=declarations)]


def compact_tool_payload_for_gemini(
    payload: dict[str, Any],
    *,
    max_chars: int = 2500,
    max_list_items: int = 8,
) -> dict[str, Any]:
    """Compacta respuestas de herramientas voluminosas sin alterar el resultado MCP original."""
    if max_chars <= 0 or not isinstance(payload, dict):
        return payload
    serialized = json.dumps(payload, ensure_ascii=False, default=str)
    if len(serialized) <= max_chars:
        return payload

    str_limit = max(600, max_chars // 2)
    compacted: dict[str, Any] = {}
    trimmed = False
    omitted_notes: list[str] = []

    for k, v in payload.items():
        if isinstance(v, list) and len(v) > max_list_items:
            compacted[k] = v[:max_list_items]
            omitted_notes.append(f"{k}:{len(v) - max_list_items}")
            trimmed = True
        elif isinstance(v, dict):
            sub: dict[str, Any] = {}
            sub_changed = False
            for sk, sv in v.items():
                if isinstance(sv, list) and len(sv) > max_list_items:
                    sub[sk] = sv[:max_list_items]
                    omitted_notes.append(f"{k}.{sk}:{len(sv) - max_list_items}")
                    sub_changed = True
                    trimmed = True
                elif isinstance(sv, str) and len(sv) > str_limit:
                    sub[sk] = sv[:str_limit] + "… [truncado]"
                    sub_changed = True
                    trimmed = True
                else:
                    sub[sk] = sv
            compacted[k] = sub if sub_changed else v
        elif isinstance(v, str) and len(v) > str_limit:
            compacted[k] = v[:str_limit] + "… [truncado]"
            trimmed = True
        else:
            compacted[k] = v

    if trimmed:
        detail = f"; omitidos={', '.join(omitted_notes)}" if omitted_notes else ""
        compacted["_compactado_para_contexto"] = (
            f"Payload reducido (máx {max_list_items} elementos por lista{detail}) para ahorrar tokens."
        )
    return compacted


def compact_history_for_gemini(history: Sequence[Any] | None) -> list[Any]:
    """Recorta historial antiguo en límites seguros y compacta ``function_response`` pasados."""
    if not history:
        return []
    max_messages = _safe_env_int("GEMINI_MAX_HISTORY_MESSAGES", 24)
    tool_max_chars = _safe_env_int("GEMINI_HISTORY_TOOL_MAX_CHARS", 2500)

    items: list[Any] = list(history)
    if max_messages > 0 and len(items) > max_messages:
        start_min = len(items) - max_messages
        for idx in range(start_min, len(items)):
            item = items[idx]
            if getattr(item, "role", None) != "user":
                continue
            parts = getattr(item, "parts", None) or []
            if any(getattr(part, "function_response", None) is not None for part in parts):
                continue
            items = items[idx:]
            break

    if tool_max_chars > 0:
        for i, content_item in enumerate(items):
            parts = getattr(content_item, "parts", None)
            if not parts:
                continue
            changed = False
            new_parts: list[Any] = []
            for part in parts:
                fn_resp = getattr(part, "function_response", None)
                resp_data = getattr(fn_resp, "response", None) if fn_resp is not None else None
                if isinstance(resp_data, dict):
                    new_resp = compact_tool_payload_for_gemini(
                        resp_data,
                        max_chars=tool_max_chars,
                        max_list_items=8,
                    )
                    if new_resp is not resp_data:
                        changed = True
                        if hasattr(part, "model_copy") and hasattr(fn_resp, "model_copy"):
                            new_part = part.model_copy(
                                update={
                                    "function_response": fn_resp.model_copy(
                                        update={"response": new_resp}
                                    )
                                }
                            )
                        else:
                            new_part = types.Part.from_function_response(
                                name=str(getattr(fn_resp, "name", "")),
                                response=new_resp,
                            )
                        new_parts.append(new_part)
                        continue
                new_parts.append(part)
            if changed:
                if hasattr(content_item, "model_copy"):
                    items[i] = content_item.model_copy(update={"parts": new_parts})
                else:
                    items[i] = types.Content(
                        role=getattr(content_item, "role", "user"),
                        parts=new_parts,
                    )

    return items


def estimate_prompt_tokens(
    contents: Sequence[Any],
    system_instruction: str | None = None,
    tools: Sequence[Any] | None = None,
) -> int:
    """Estima conservadoramente tokens de entrada (~4 caracteres/token) para TPM."""
    chars = len(system_instruction or "")
    if tools:
        for tool in tools:
            if hasattr(tool, "model_dump"):
                chars += len(json.dumps(tool.model_dump(exclude_none=True), ensure_ascii=False))
            else:
                chars += len(str(tool))
    for item in contents:
        chars += len(str(item))
    return max(256, (chars // 4) + 256)


class ContextCacheConfig(BaseModel):
    """Configuración para Context Caching de instrucciones y esquemas MCP."""

    enabled: bool = True
    ttl: str = "3600s"
    display_name: str = "msproject-mcp-bridge-cache"


class ContextCacheManager:
    """Gestiona caché explícito de contexto en Gemini con fallback seguro.

    Memoriza por modelo tanto los cachés creados (hasta poco antes de su TTL)
    como los rechazos (p. ej. capa gratuita con ``limit=0``), para no repetir
    la llamada ni el aviso en cada mensaje. ``reset()`` limpia ese estado.
    """

    _EXPIRY_MARGIN_SECONDS = 60.0

    def __init__(self, config: ContextCacheConfig | None = None) -> None:
        self.config = config or ContextCacheConfig()
        self.cached_content_name: str | None = None
        self._cache_by_model: dict[str, tuple[str, float]] = {}
        self._disabled_models: set[str] = set()

    def reset(self) -> None:
        """Limpia el estado de caché en memoria (p. ej. tras cambiar la clave API)."""
        self.cached_content_name = None
        self._cache_by_model.clear()
        self._disabled_models.clear()

    def is_disabled_for(self, model: str) -> bool:
        """Indica si el caché explícito se ha descartado para ``model``."""
        return model in self._disabled_models

    def _ttl_seconds(self) -> float:
        raw = str(self.config.ttl).strip().lower().rstrip("s")
        try:
            return max(0.0, float(raw))
        except ValueError:
            return 3600.0

    async def prepare_cache(
        self,
        client: Any,
        model: str,
        system_instruction: str,
        tools: list[types.Tool],
        static_contents: list[Any] | None = None,
    ) -> str | None:
        """Crea o reutiliza un recurso ``CachedContent`` en Gemini."""
        env_flag = os.environ.get("MSPROJECT_CONTEXT_CACHE", "").strip().lower()
        if not self.config.enabled or env_flag in ("0", "false", "no", "off"):
            self.cached_content_name = None
            return None
        if model in self._disabled_models:
            self.cached_content_name = None
            return None
        cached = self._cache_by_model.get(model)
        if cached is not None:
            name, expires_at = cached
            if time.monotonic() < expires_at:
                self.cached_content_name = name
                return name
            del self._cache_by_model[model]
            self.cached_content_name = None
        elif self.cached_content_name is not None and not self._cache_by_model:
            return self.cached_content_name

        caches_api = getattr(client, "caches", None)
        if caches_api is None:
            self.cached_content_name = None
            return None

        cache_cfg = types.CreateCachedContentConfig(
            display_name=self.config.display_name,
            system_instruction=system_instruction,
            tools=tools or None,
            contents=static_contents,
            ttl=self.config.ttl,
        )

        try:
            created = await asyncio.to_thread(
                caches_api.create,
                model=model,
                config=cache_cfg,
            )
            name = getattr(created, "name", None)
            if isinstance(name, str) and name:
                expires_at = time.monotonic() + max(
                    0.0, self._ttl_seconds() - self._EXPIRY_MARGIN_SECONDS
                )
                self._cache_by_model[model] = (name, expires_at)
                self.cached_content_name = name
                logger.info("Context Cache creado en Gemini (%s): %s", model, name)
                return name
        except Exception as exc:
            self._disabled_models.add(model)
            self.cached_content_name = None
            raw = str(exc)
            if any(
                tok in raw
                for tok in (
                    "TotalCachedContentStorageTokensPerModelFreeTier",
                    "limit=0",
                    "Too few tokens",
                    "min_total_token_count",
                )
            ):
                logger.info(
                    "Context Caching explícito omitido para %s (capa gratuita o umbral mínimo de tokens; usando modo directo inline).",
                    model,
                )
            else:
                logger.warning(
                    "Context Caching no disponible para %s (usando modo inline): %s",
                    model,
                    exc,
                )
        return None

    def build_generate_config(
        self,
        system_instruction: str,
        tools: list[types.Tool],
        temperature: float | None = None,
        model: str | None = None,
    ) -> types.GenerateContentConfig:
        """Construye ``GenerateContentConfig`` usando ``cached_content`` si está disponible."""
        kwargs: dict[str, Any] = {}
        if temperature is not None:
            kwargs["temperature"] = temperature
        thinking = resolve_thinking_config(model)
        if thinking is not None:
            kwargs["thinking_config"] = thinking
        if self.cached_content_name:
            return types.GenerateContentConfig(
                cached_content=self.cached_content_name,
                **kwargs,
            )
        return types.GenerateContentConfig(
            system_instruction=system_instruction,
            tools=tools or None,
            **kwargs,
        )


ConfirmationHandler = Callable[[dict[str, Any]], bool | Awaitable[bool]]


ProgressCallback = Callable[[dict[str, Any]], Any]


async def _notify_progress(
    callback: ProgressCallback | None,
    event: dict[str, Any],
) -> None:
    """Envía un evento de progreso a un callback síncrono o asíncrono sin propagar errores."""
    if callback is None:
        return
    try:
        outcome = callback(event)
        if inspect.isawaitable(outcome):
            await outcome
    except Exception as exc:
        logger.debug("Error ignorado en progress_callback: %s", exc)


@dataclass
class OrchestrationResult:
    """Resultado completo de una interacción con Gemini + herramientas MCP."""

    response_text: str
    tool_calls_executed: list[dict[str, Any]] = field(default_factory=list)
    cached_content_name: str | None = None
    turns: int = 0
    updated_history: list[Any] = field(default_factory=list)
    pending_confirmations: list[dict[str, Any]] = field(default_factory=list)
    model_used: str = ""
    activity_log: list[dict[str, Any]] = field(default_factory=list)
    thoughts_text: str = ""


_ENV_LOCK = threading.RLock()
_ENV_MISSING = object()


@contextmanager
def _temporary_environ(overrides: dict[str, str] | None) -> Iterator[None]:
    """Aplica temporalmente variables de entorno y restaura sus valores originales al salir."""
    if not overrides:
        yield
        return

    with _ENV_LOCK:
        previous: dict[str, Any] = {}
        for key, value in overrides.items():
            previous[key] = os.environ.get(key, _ENV_MISSING)
            os.environ[key] = value
        try:
            yield
        finally:
            for key, old_val in previous.items():
                if old_val is _ENV_MISSING:
                    os.environ.pop(key, None)
                else:
                    os.environ[key] = old_val


@asynccontextmanager
async def create_in_process_mcp_session(
    server_env: dict[str, str] | None = None,
) -> AsyncIterator[tuple[ClientSession, Any]]:
    """Abre una sesión MCP ``ClientSession`` en memoria conectada directamente a ``FastMCP``."""
    from msproject_mcp.server import mcp as fastmcp_server

    lowlevel_server = fastmcp_server._mcp_server
    try:
        with _temporary_environ(server_env):
            async with create_client_server_memory_streams() as (client_streams, server_streams):
                client_read, client_write = client_streams
                server_read, server_write = server_streams

                async with anyio.create_task_group() as tg:
                    tg.start_soon(
                        lowlevel_server.run,
                        server_read,
                        server_write,
                        lowlevel_server.create_initialization_options(),
                        False,
                    )
                    try:
                        async with ClientSession(client_read, client_write) as client_session:
                            init_res = await client_session.initialize()
                            yield client_session, init_res
                    finally:
                        tg.cancel_scope.cancel()
    except BaseException as exc:
        if hasattr(exc, "exceptions"):
            primary = extract_primary_exception(exc)
            if isinstance(primary, Exception):
                raise primary from exc
        raise


def _parse_mcp_call_tool_result(result: Any) -> dict[str, Any]:
    structured = getattr(result, "structuredContent", None)
    if isinstance(structured, dict):
        if "result" in structured and len(structured) == 1 and isinstance(structured["result"], dict):
            return structured["result"]
        return structured

    content = getattr(result, "content", None) or []
    texts: list[str] = []
    for item in content:
        txt = getattr(item, "text", None)
        if isinstance(txt, str):
            texts.append(txt)
    joined = "\n".join(texts).strip()
    if joined:
        try:
            parsed = json.loads(joined)
            if isinstance(parsed, dict):
                return parsed
            return {"result": parsed}
        except json.JSONDecodeError:
            return {"text": joined}
    return {"isError": bool(getattr(result, "isError", False))}


def _extract_function_calls(response: Any) -> list[Any]:
    direct = getattr(response, "function_calls", None)
    if direct:
        return list(direct)
    calls: list[Any] = []
    for cand in getattr(response, "candidates", None) or []:
        content = getattr(cand, "content", None)
        for part in getattr(content, "parts", None) or []:
            fc = getattr(part, "function_call", None)
            if fc is not None:
                calls.append(fc)
    return calls


def _extract_response_content(response: Any) -> types.Content | None:
    candidates = getattr(response, "candidates", None) or []
    if candidates:
        content = getattr(candidates[0], "content", None)
        if content is not None:
            return content
    return None


class MSProjectGeminiOrchestrator:
    """Orquestador de ``google-genai`` sobre sesión MCP (``stdio`` o en memoria)."""

    def __init__(
        self,
        api_key: str | None = None,
        model: str = DEFAULT_GEMINI_MODEL,
        genai_client: Any | None = None,
        quota_controller: GeminiQuotaController | None = None,
        cache_manager: ContextCacheManager | None = None,
        system_instruction: str = DEFAULT_SYSTEM_INSTRUCTION,
        server_command: str | None = None,
        server_args: list[str] | None = None,
        server_env: dict[str, str] | None = None,
        in_process: bool = False,
        allow_model_fallback: bool = True,
        heartbeat_interval_seconds: float = 2.0,
        stream_llm: bool = True,
    ) -> None:
        self.model = model
        self.system_instruction = system_instruction
        self.quota_controller = quota_controller or GeminiQuotaController()
        self.cache_manager = cache_manager or ContextCacheManager()
        self.server_command = server_command or sys.executable
        self.server_args = server_args or ["-m", "msproject_mcp.server"]
        self.server_env = server_env
        self.in_process = in_process
        self.allow_model_fallback = allow_model_fallback
        self.heartbeat_interval_seconds = float(heartbeat_interval_seconds)
        self.stream_llm = bool(stream_llm)

        if genai_client is not None:
            self._client = genai_client
        else:
            resolved_key = api_key or os.environ.get("GEMINI_API_KEY")
            if not resolved_key:
                raise ValueError(
                    "Falta la variable de entorno GEMINI_API_KEY para inicializar google-genai."
                )
            self._client = genai.Client(api_key=resolved_key)

    async def run_prompt(
        self,
        prompt: str,
        max_turns: int | None = None,
        confirmation_handler: ConfirmationHandler | None = None,
        static_cache_context: list[Any] | None = None,
        history: Sequence[Any] | None = None,
        progress_callback: ProgressCallback | None = None,
        stream_llm: bool | None = None,
    ) -> OrchestrationResult:
        """Abre una sesión MCP (en memoria o ``stdio``) contra ``msproject_mcp.server`` y ejecuta la consulta."""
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
        confirmation_handler: ConfirmationHandler | None = None,
        static_cache_context: list[Any] | None = None,
        history: Sequence[Any] | None = None,
        progress_callback: ProgressCallback | None = None,
        stream_llm: bool | None = None,
    ) -> OrchestrationResult:
        """Ejecuta el bucle de razonamiento y tool-calling sobre una ``ClientSession`` activa."""
        max_turns = (
            max(1, int(max_turns))
            if max_turns is not None
            else max(1, _safe_env_int("GEMINI_MAX_TURNS", 12))
        )
        run_t0 = time.perf_counter()
        activity_log: list[dict[str, Any]] = []
        all_thoughts: list[str] = []

        async def _emit(event: dict[str, Any]) -> None:
            payload = {**event, "ts_ms": round((time.perf_counter() - run_t0) * 1000.0, 1)}
            if payload.get("type") not in ("llm_text_delta", "llm_thought_delta"):
                activity_log.append(payload)
            await _notify_progress(progress_callback, payload)

        tools_result = await session.list_tools()
        mcp_tools = getattr(tools_result, "tools", tools_result)
        gemini_tools = mcp_tools_to_gemini_tools(mcp_tools)

        active_model = self.model
        fallback_queue = [m for m in FALLBACK_GEMINI_MODELS if m != active_model]

        cached_name = await self.cache_manager.prepare_cache(
            client=self._client,
            model=active_model,
            system_instruction=self.system_instruction,
            tools=gemini_tools,
            static_contents=static_cache_context,
        )
        gen_config = self.cache_manager.build_generate_config(
            system_instruction=self.system_instruction,
            tools=gemini_tools,
            model=active_model,
        )

        tools_count = (
            sum(len(getattr(t, "function_declarations", None) or []) for t in gemini_tools)
            or len(gemini_tools)
        )
        logger.info(
            "🔌 [Orchestrator] Sesión MCP lista (%d herramientas · modelo %s · cache=%s)",
            tools_count,
            active_model,
            "sí" if cached_name else "no",
        )
        await _emit(
            {
                "type": "session_ready",
                "model": active_model,
                "tools_count": tools_count,
                "cached": cached_name is not None,
                "message": (
                    f"Sesión MCP lista ({tools_count} herramientas · modelo {active_model}"
                    f" · cache={'sí' if cached_name else 'no'})"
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
        use_streaming = (
            self.stream_llm if stream_llm is None else bool(stream_llm)
        ) and callable(getattr(self._client.models, "generate_content_stream", None))
        _stream_sentinel = object()

        for _ in range(max_turns):
            turns += 1
            turn_t0 = time.perf_counter()
            estimated_tokens = estimate_prompt_tokens(
                contents,
                system_instruction=None if cached_name else self.system_instruction,
                tools=None if cached_name else gemini_tools,
            )
            turn_msg = f"Turno {turns}/{max_turns}: consultando a {active_model} (~{estimated_tokens} tokens)..."
            logger.info("🧠 [Gemini %d/%d] %s", turns, max_turns, turn_msg)
            await _emit(
                {
                    "type": "llm_turn_start",
                    "turn": turns,
                    "max_turns": max_turns,
                    "model": active_model,
                    "estimated_tokens": estimated_tokens,
                    "streaming": use_streaming,
                    "message": turn_msg,
                }
            )

            while True:
                attempt_thoughts: list[str] = []
                attempt_streamed = [False]

                async def _invoke_model() -> Any:
                    attempt_thoughts.clear()
                    if not use_streaming:
                        attempt_streamed[0] = False
                        return await asyncio.to_thread(
                            self._client.models.generate_content,
                            model=active_model,
                            contents=contents,
                            config=gen_config,
                        )

                    attempt_streamed[0] = True
                    stream_iter = await asyncio.to_thread(
                        self._client.models.generate_content_stream,
                        model=active_model,
                        contents=contents,
                        config=gen_config,
                    )
                    raw_parts_acc: list[Any] = []
                    text_deltas: list[str] = []
                    fc_acc: list[Any] = []

                    while True:
                        chunk = await asyncio.to_thread(next, stream_iter, _stream_sentinel)
                        if chunk is _stream_sentinel:
                            break
                        cands = getattr(chunk, "candidates", None) or []
                        cand_content = getattr(cands[0], "content", None) if cands else None
                        raw_parts = list(getattr(cand_content, "parts", None) or [])
                        if raw_parts:
                            for part in raw_parts:
                                raw_parts_acc.append(part)
                                is_thought = bool(getattr(part, "thought", False))
                                pt_text = getattr(part, "text", None)
                                if pt_text:
                                    if is_thought:
                                        attempt_thoughts.append(pt_text)
                                        await _emit(
                                            {
                                                "type": "llm_thought_delta",
                                                "turn": turns,
                                                "delta": pt_text,
                                            }
                                        )
                                    else:
                                        text_deltas.append(pt_text)
                                        await _emit(
                                            {
                                                "type": "llm_text_delta",
                                                "turn": turns,
                                                "delta": pt_text,
                                            }
                                        )
                                fc = getattr(part, "function_call", None)
                                if fc is not None:
                                    fc_acc.append(fc)
                        else:
                            chunk_text = getattr(chunk, "text", None)
                            if chunk_text:
                                text_deltas.append(chunk_text)
                                raw_parts_acc.append(types.Part.from_text(text=chunk_text))
                                await _emit(
                                    {
                                        "type": "llm_text_delta",
                                        "turn": turns,
                                        "delta": chunk_text,
                                    }
                                )
                            for fc in getattr(chunk, "function_calls", None) or []:
                                fc_acc.append(fc)

                    if raw_parts_acc:
                        if all(isinstance(p, types.Part) for p in raw_parts_acc):
                            assembled_content: Any = types.Content(
                                role="model", parts=raw_parts_acc
                            )
                        else:
                            assembled_content = SimpleNamespace(
                                role="model", parts=raw_parts_acc
                            )
                        assembled_cands = [SimpleNamespace(content=assembled_content)]
                    else:
                        assembled_cands = []

                    return SimpleNamespace(
                        candidates=assembled_cands,
                        function_calls=fc_acc,
                        text="".join(text_deltas),
                    )

                async def _heartbeat_loop() -> None:
                    interval = self.heartbeat_interval_seconds
                    if interval <= 0:
                        return
                    while True:
                        await asyncio.sleep(interval)
                        elapsed_s = round(time.perf_counter() - turn_t0, 1)
                        hb_msg = f"Esperando respuesta de {active_model} ({elapsed_s:.1f}s)..."
                        logger.info("⏳ [Gemini Turn %d] %s", turns, hb_msg)
                        await _emit(
                            {
                                "type": "llm_heartbeat",
                                "turn": turns,
                                "model": active_model,
                                "wait_seconds": elapsed_s,
                                "message": hb_msg,
                            }
                        )

                heartbeat_task = asyncio.create_task(_heartbeat_loop())
                try:
                    response = await self.quota_controller.execute_with_retry(
                        _invoke_model,
                        estimated_tokens=estimated_tokens,
                        on_wait=_emit,
                        overload_fail_fast=(
                            OVERLOAD_FAIL_FAST_ATTEMPTS
                            if self.allow_model_fallback and fallback_queue
                            else None
                        ),
                    )
                    break
                except Exception as exc:
                    overloaded = isinstance(exc, ModelOverloadedError)
                    if (
                        self.allow_model_fallback
                        and fallback_queue
                        and (overloaded or _is_model_not_found(exc))
                    ):
                        next_model = fallback_queue.pop(0)
                        reason = (
                            "está sobrecargado (503)"
                            if overloaded
                            else "no está disponible (404)"
                        )
                        fb_msg = (
                            f"El modelo Gemini {active_model!r} {reason}; "
                            f"cambiando automáticamente a {next_model!r}."
                        )
                        logger.warning(fb_msg)
                        await _emit(
                            {
                                "type": "model_fallback",
                                "turn": turns,
                                "from_model": active_model,
                                "to_model": next_model,
                                "message": fb_msg,
                            }
                        )
                        active_model = next_model
                        self.model = next_model
                        cached_name = None
                        self.cache_manager.cached_content_name = None
                        cached_name = await self.cache_manager.prepare_cache(
                            client=self._client,
                            model=next_model,
                            system_instruction=self.system_instruction,
                            tools=gemini_tools,
                            static_contents=static_cache_context,
                        )
                        gen_config = self.cache_manager.build_generate_config(
                            system_instruction=self.system_instruction,
                            tools=gemini_tools,
                            model=next_model,
                        )
                        continue
                    raise
                finally:
                    heartbeat_task.cancel()
                    with suppress(asyncio.CancelledError):
                        await heartbeat_task

            usage = getattr(response, "usage_metadata", None)
            prompt_tokens = getattr(usage, "prompt_token_count", None)
            cached_tokens = getattr(usage, "cached_content_token_count", None) or 0
            if isinstance(prompt_tokens, int):
                usage_msg = (
                    f"Tokens turno {turns}: prompt={prompt_tokens} "
                    f"(cacheados={cached_tokens}), salida="
                    f"{getattr(usage, 'candidates_token_count', None)}"
                )
                logger.info("📊 [Gemini] %s", usage_msg)
                await _emit(
                    {
                        "type": "llm_usage",
                        "turn": turns,
                        "model": active_model,
                        "prompt_tokens": prompt_tokens,
                        "cached_tokens": cached_tokens,
                        "message": usage_msg,
                    }
                )

            model_content = _extract_response_content(response)
            if model_content is not None:
                contents.append(model_content)

            function_calls = _extract_function_calls(response)
            if attempt_streamed[0]:
                all_thoughts.extend(attempt_thoughts)
            else:
                if model_content is not None:
                    for part in getattr(model_content, "parts", None) or []:
                        if bool(getattr(part, "thought", False)):
                            pt_text = getattr(part, "text", None)
                            if pt_text:
                                all_thoughts.append(pt_text)
                                await _emit(
                                    {
                                        "type": "llm_thought_delta",
                                        "turn": turns,
                                        "delta": pt_text,
                                    }
                                )
                if not function_calls:
                    non_stream_text = getattr(response, "text", None) or ""
                    if non_stream_text:
                        await _emit(
                            {
                                "type": "llm_text_delta",
                                "turn": turns,
                                "delta": non_stream_text,
                            }
                        )

            if not function_calls:
                text = getattr(response, "text", None) or ""
                total_ms = round((time.perf_counter() - run_t0) * 1000.0, 1)
                done_msg = (
                    f"Respuesta completada en {turns} turno(s) "
                    f"({len(executed_calls)} tool(s), {total_ms / 1000.0:.1f}s)"
                )
                logger.info("✔ [Orchestrator] %s", done_msg)
                await _emit(
                    {
                        "type": "llm_turn_complete",
                        "turns": turns,
                        "model": active_model,
                        "tool_calls_count": len(executed_calls),
                        "pending_confirmations_count": len(pending_confirmations),
                        "elapsed_ms": total_ms,
                        "message": done_msg,
                    }
                )
                return OrchestrationResult(
                    response_text=text,
                    tool_calls_executed=executed_calls,
                    cached_content_name=cached_name,
                    turns=turns,
                    updated_history=contents,
                    pending_confirmations=pending_confirmations,
                    model_used=active_model,
                    activity_log=activity_log,
                    thoughts_text="".join(all_thoughts),
                )

            response_parts: list[types.Part] = []
            turn_new_pending: list[dict[str, Any]] = []
            for fc in function_calls:
                tool_name = str(getattr(fc, "name", ""))
                tool_args = dict(getattr(fc, "args", None) or {})
                args_summary = summarize_tool_args(tool_args)
                logger.info("🔧 [Tool ->] %s(%s)", tool_name, args_summary)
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
                logger.info("✅ [Tool <-] %s (%.1f ms) -> %s", tool_name, tool_ms, res_summary)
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
                    {
                        "name": tool_name,
                        "args": tool_args,
                        "result": parsed_result,
                    }
                )

                # Si se dispara la compuerta Human-in-the-Loop (para cualquier herramienta de creación)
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
                            c_args_summary = summarize_tool_args(confirmed_args)
                            await _emit(
                                {
                                    "type": "tool_call_start",
                                    "turn": turns,
                                    "tool": tool_name,
                                    "args_summary": c_args_summary,
                                    "message": f"Aplicando {tool_name} confirmado en MS Project...",
                                }
                            )
                            c_t0 = time.perf_counter()
                            confirmed_raw = await session.call_tool(
                                tool_name, arguments=confirmed_args
                            )
                            parsed_result = _parse_mcp_call_tool_result(confirmed_raw)
                            c_ms = round((time.perf_counter() - c_t0) * 1000.0, 1)
                            c_res_summary = summarize_tool_result(tool_name, parsed_result)
                            await _emit(
                                {
                                    "type": "tool_call_end",
                                    "turn": turns,
                                    "tool": tool_name,
                                    "elapsed_ms": c_ms,
                                    "result_summary": c_res_summary,
                                    "message": f"{tool_name} aplicado en {c_ms:.0f} ms -> {c_res_summary}",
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
                                "message": "El usuario canceló la creación de la tarea en MS Project.",
                                "proposed_action": parsed_result.get("proposed_action"),
                            }
                    else:
                        logger.info("⏸️ [HITL] %s en espera de confirmación humana.", tool_name)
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

                live_max_chars = _safe_env_int("GEMINI_LIVE_TOOL_MAX_CHARS", 20000)
                response_for_gemini = (
                    compact_tool_payload_for_gemini(
                        parsed_result,
                        max_chars=live_max_chars,
                        max_list_items=40,
                    )
                    if isinstance(parsed_result, dict)
                    else parsed_result
                )
                response_parts.append(
                    types.Part.from_function_response(
                        name=tool_name,
                        response=response_for_gemini,
                    )
                )

            contents.append(types.Content(role="user", parts=response_parts))

            # Evitar un turno extra lento de Gemini cuando la UI ya puede mostrar la tarjeta HITL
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
                logger.info("⏸️ [Orchestrator] %s", done_msg)
                await _emit(
                    {
                        "type": "llm_turn_complete",
                        "turns": turns,
                        "model": active_model,
                        "tool_calls_count": len(executed_calls),
                        "pending_confirmations_count": len(pending_confirmations),
                        "elapsed_ms": total_ms,
                        "message": done_msg,
                    }
                )
                return OrchestrationResult(
                    response_text=hitl_reply,
                    tool_calls_executed=executed_calls,
                    cached_content_name=cached_name,
                    turns=turns,
                    updated_history=contents,
                    pending_confirmations=pending_confirmations,
                    model_used=active_model,
                    activity_log=activity_log,
                    thoughts_text="".join(all_thoughts),
                )

        total_ms = round((time.perf_counter() - run_t0) * 1000.0, 1)
        limit_msg = "Se alcanzó el límite máximo de turnos de llamadas a herramientas MCP."
        await _emit(
            {
                "type": "llm_turn_complete",
                "turns": turns,
                "model": active_model,
                "tool_calls_count": len(executed_calls),
                "pending_confirmations_count": len(pending_confirmations),
                "elapsed_ms": total_ms,
                "message": limit_msg,
            }
        )
        return OrchestrationResult(
            response_text=limit_msg,
            tool_calls_executed=executed_calls,
            cached_content_name=cached_name,
            turns=turns,
            updated_history=contents,
            pending_confirmations=pending_confirmations,
            model_used=active_model,
            activity_log=activity_log,
            thoughts_text="".join(all_thoughts),
        )


def create_llm_orchestrator(
    model: str = DEFAULT_GEMINI_MODEL,
    *,
    api_key: str | None = None,
    base_url: str | None = None,
    quota_controller: GeminiQuotaController | None = None,
    cache_manager: ContextCacheManager | None = None,
    system_instruction: str = DEFAULT_SYSTEM_INSTRUCTION,
    server_env: dict[str, str] | None = None,
    in_process: bool = False,
    stream_llm: bool = True,
    http_transport: Any | None = None,
) -> Any:
    """Instancia el orquestador adecuado según el proveedor detectado para ``model``."""
    from msproject_mcp.llm_providers import MSProjectHTTPOrchestrator, detect_provider

    provider, _clean_model = detect_provider(model, server_env)
    if provider == "gemini":
        return MSProjectGeminiOrchestrator(
            api_key=api_key,
            model=model,
            quota_controller=quota_controller,
            cache_manager=cache_manager,
            system_instruction=system_instruction,
            server_env=server_env,
            in_process=in_process,
            stream_llm=stream_llm,
        )
    return MSProjectHTTPOrchestrator(
        model=model,
        provider=provider,
        api_key=api_key,
        base_url=base_url,
        quota_controller=quota_controller,
        system_instruction=system_instruction,
        server_env=server_env,
        in_process=in_process,
        stream_llm=stream_llm,
        http_transport=http_transport,
    )


def cli_main(argv: list[str] | None = None) -> int:
    """Punto de entrada CLI para consultar el puente MCP con Gemini, OpenAI, Claude u Ollama."""
    parser = argparse.ArgumentParser(
        description="Cliente orquestador multi-LLM (Gemini / OpenAI / Claude / Ollama) para MS Project MCP."
    )
    parser.add_argument(
        "prompt",
        nargs="?",
        default=None,
        help="Instrucción en lenguaje natural (opcional si se usa --chat).",
    )
    parser.add_argument(
        "--model",
        default=DEFAULT_GEMINI_MODEL,
        help=(
            f"Modelo LLM a usar (por defecto {DEFAULT_GEMINI_MODEL}). "
            "Admite Gemini, OpenAI (gpt-4.1, o4-mini), Anthropic (claude-sonnet-4-5) "
            "y Ollama (ollama:qwen2.5:14b)."
        ),
    )
    parser.add_argument(
        "--auto-confirm",
        action="store_true",
        help="Solicita confirmación interactiva por terminal ante acciones Human-in-the-Loop.",
    )
    parser.add_argument(
        "--chat",
        action="store_true",
        help="Inicia una sesión conversacional continua en la terminal.",
    )
    parser.add_argument(
        "--quiet",
        "-q",
        action="store_true",
        help="Oculta el trazado verbalizado en vivo en stderr.",
    )
    args = parser.parse_args(argv)

    def _terminal_confirm(proposed: dict[str, Any]) -> bool:
        sys.stderr.write(
            f"\n[CONFIRMACIÓN REQUERIDA] Acción propuesta: {json.dumps(proposed, ensure_ascii=False)}\n"
            "¿Autorizas ejecutar esta modificación en MS Project? [s/N]: "
        )
        sys.stderr.flush()
        answer = input().strip().lower()
        return answer in ("s", "si", "sí", "y", "yes")

    def _cli_progress(event: dict[str, Any]) -> None:
        ev_type = event.get("type")
        if ev_type == "session_ready":
            sys.stderr.write(f"[MCP] {event.get('message', '')}\n")
        elif ev_type == "llm_turn_start":
            sys.stderr.write(f"[LLM] {event.get('message', '')}\n")
        elif ev_type == "llm_heartbeat":
            sys.stderr.write(f"[Esperando] {event.get('message', '')}\n")
        elif ev_type == "quota_wait":
            sys.stderr.write(f"[Cuota] {event.get('message', '')}\n")
        elif ev_type == "model_fallback":
            sys.stderr.write(f"[Fallback] {event.get('message', '')}\n")
        elif ev_type == "llm_thought_delta":
            delta = str(event.get("delta") or "").strip()
            if delta:
                sys.stderr.write(f"[Pensando] {delta[:180]}\n")
        elif ev_type == "tool_call_start":
            sys.stderr.write(f"[Tool ->] {event.get('tool')}({event.get('args_summary', '')})\n")
        elif ev_type == "tool_call_end":
            sys.stderr.write(
                f"[Tool <-] {event.get('tool')} ({event.get('elapsed_ms', 0)} ms) -> {event.get('result_summary', '')}\n"
            )
        elif ev_type == "hitl_pending":
            sys.stderr.write(f"[HITL] {event.get('message', '')}\n")
        elif ev_type == "llm_turn_complete":
            sys.stderr.write(f"[Listo] {event.get('message', '')}\n")
        sys.stderr.flush()

    progress_cb = None if args.quiet else _cli_progress
    orchestrator = create_llm_orchestrator(model=args.model)

    if args.chat or args.prompt is None:
        history: list[Any] = []
        sys.stdout.write(
            "Chat MSProject_Gemini_Bridge listo (escribe 'salir' para terminar).\n"
        )
        sys.stdout.flush()
        while True:
            try:
                sys.stdout.write("\nTú > ")
                sys.stdout.flush()
                user_msg = input().strip()
            except EOFError:
                break
            if not user_msg:
                continue
            if user_msg.lower() in ("salir", "exit", "quit"):
                break
            try:
                result = asyncio.run(
                    orchestrator.run_prompt(
                        prompt=user_msg,
                        history=history,
                        confirmation_handler=_terminal_confirm,
                        progress_callback=progress_cb,
                    )
                )
            except Exception as exc:
                sys.stderr.write(f"\n[Error] {format_exception_message(exc)}\n")
                sys.stderr.flush()
                continue
            history = result.updated_history
            sys.stdout.write(f"\nAsistente > {result.response_text}\n")
            sys.stdout.flush()
        return 0

    try:
        result = asyncio.run(
            orchestrator.run_prompt(
                prompt=args.prompt,
                confirmation_handler=_terminal_confirm if args.auto_confirm else None,
                progress_callback=progress_cb,
            )
        )
    except Exception as exc:
        sys.stderr.write(f"[Error] {format_exception_message(exc)}\n")
        sys.stderr.flush()
        return 1
    sys.stdout.write(result.response_text + "\n")
    sys.stdout.flush()
    return 0


if __name__ == "__main__":
    raise SystemExit(cli_main())
