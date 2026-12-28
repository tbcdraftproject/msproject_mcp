"""MSProject MCP Bridge package.

Proporciona un servidor MCP (FastMCP) que conecta Microsoft Project
con un motor de cálculo auxiliar en Excel (formualizer) y un orquestador
basado en Google Gemini.
"""

from __future__ import annotations

import json
import logging
import sys
from typing import Any

__version__ = "0.1.0"

_LOG_FORMAT = "%(asctime)s | %(levelname)s | %(name)s | %(message)s"


def configure_stderr_logging(
    level: int = logging.INFO,
    logger_name: str = "msproject_mcp",
) -> logging.Logger:
    """Configura logging dirigido exclusivamente a ``sys.stderr``.

    En servidores MCP con transporte ``stdio``, ``sys.stdout`` está reservado
    íntegramente para mensajes JSON-RPC; cualquier salida accidental a ``stdout``
    corrompería el protocolo.
    """
    if hasattr(sys.stderr, "reconfigure"):
        try:
            sys.stderr.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

    logger = logging.getLogger(logger_name)
    logger.setLevel(level)
    logger.propagate = False

    has_stderr_handler = any(
        isinstance(handler, logging.StreamHandler) and handler.stream is sys.stderr
        for handler in logger.handlers
    )
    if not has_stderr_handler:
        logger.handlers.clear()
        handler = logging.StreamHandler(sys.stderr)
        handler.setLevel(level)
        handler.setFormatter(logging.Formatter(_LOG_FORMAT))
        logger.addHandler(handler)

    return logger


def _truncate_text(text: str, max_len: int) -> str:
    """Compacta espacios y recorta texto largo conservando legibilidad."""
    compact = " ".join(str(text).split())
    if max_len <= 0 or len(compact) <= max_len:
        return compact
    if max_len <= 3:
        return compact[:max_len]
    return compact[: max_len - 3].rstrip() + "..."


def _format_compact_value(val: Any) -> str:
    """Formatea un valor arbitrario en una representación corta de log."""
    if val is None or isinstance(val, (bool, int, float)):
        return repr(val) if isinstance(val, bool) else str(val)
    if isinstance(val, str):
        return f"'{_truncate_text(val, 42)}'"
    if isinstance(val, (list, tuple)):
        if len(val) <= 3 and all(isinstance(x, (str, int, float, bool)) for x in val):
            inner = ", ".join(_format_compact_value(x) for x in val)
            return f"[{inner}]"
        return f"[{len(val)} items]"
    if isinstance(val, dict):
        return f"{{{len(val)} campos}}"
    return _truncate_text(str(val), 40)


def summarize_tool_args(
    args: dict[str, Any] | str | None,
    *,
    max_len: int = 140,
) -> str:
    """Genera un resumen compacto y seguro de los argumentos de una tool MCP."""
    if args is None:
        return "(sin args)"
    parsed: Any = args
    if isinstance(args, str):
        stripped = args.strip()
        if not stripped:
            return "(sin args)"
        try:
            parsed = json.loads(stripped)
        except Exception:
            return _truncate_text(stripped, max_len)
    if not isinstance(parsed, dict) or not parsed:
        return "(sin args)" if isinstance(parsed, dict) else _truncate_text(str(parsed), max_len)

    parts = [f"{k}={_format_compact_value(v)}" for k, v in parsed.items()]
    return _truncate_text(", ".join(parts), max_len)


def summarize_tool_result(
    tool_name: str,
    result: Any,
    *,
    max_len: int = 180,
) -> str:
    """Genera un resumen legible y específico de dominio del resultado de una tool MCP."""
    if result is None:
        return "ok (sin cuerpo)"

    parsed: Any = result
    if isinstance(result, str):
        stripped = result.strip()
        if not stripped:
            return "ok (vacío)"
        if stripped.startswith("{") or stripped.startswith("["):
            try:
                parsed = json.loads(stripped)
            except Exception:
                return _truncate_text(stripped, max_len)
        else:
            return _truncate_text(stripped, max_len)

    if isinstance(parsed, list):
        return _truncate_text(f"{len(parsed)} elementos devueltos", max_len)

    if not isinstance(parsed, dict):
        return _truncate_text(str(parsed), max_len)

    if parsed.get("status") == "pending_confirmation":
        action = parsed.get("tool") or tool_name
        return _truncate_text(f"Pendiente confirmación humana (HITL) para {action}", max_len)

    err = parsed.get("error")
    if parsed.get("ok") is False or parsed.get("status") == "error" or err:
        msg = err or parsed.get("mensaje") or parsed.get("message") or "error desconocido"
        return _truncate_text(f"Error: {msg}", max_len)

    lowered = tool_name.lower()
    highlights: list[str] = []

    if "presupuesto" in lowered or "bc3" in lowered:
        for k in (
            "total_coincidencias",
            "coincidencias_mostradas",
            "matches",
            "chapters",
            "capitulos",
            "partidas",
            "total_partidas",
        ):
            if k in parsed and isinstance(parsed[k], (int, float, list)):
                val = len(parsed[k]) if isinstance(parsed[k], list) else parsed[k]
                highlights.append(f"{k}={val}")
        for k in ("presupuesto_total", "coste_total", "total_cost"):
            if k in parsed and parsed[k] is not None:
                highlights.append(f"{k}={parsed[k]}")
    elif "diagnosticar" in lowered:
        for k in ("estado_global", "resumen", "checks"):
            if k in parsed and parsed[k] is not None:
                val = len(parsed[k]) if isinstance(parsed[k], list) else parsed[k]
                highlights.append(f"{k}={val}")
    elif "auditar_propuesta" in lowered:
        for k in (
            "propuesta_id",
            "indice_calidad_global",
            "calificacion",
            "sugerencias_aplicables",
            "hallazgos_ingenieriles",
        ):
            if k in parsed and parsed[k] is not None:
                val = len(parsed[k]) if isinstance(parsed[k], list) else parsed[k]
                highlights.append(f"{k}={val}")
    elif "planificar_recursos" in lowered:
        res_sum = parsed.get("resumen") if isinstance(parsed.get("resumen"), dict) else {}
        for k in (
            "total_recursos_activos",
            "total_asignaciones",
            "total_horas_trabajo",
            "sobreasignados_count",
        ):
            if k in res_sum and res_sum[k] is not None:
                highlights.append(f"{k}={res_sum[k]}")
        if parsed.get("propuesta_id"):
            highlights.insert(0, f"propuesta_id={parsed['propuesta_id']}")
        rcpsp_info = parsed.get("nivelacion_rcpsp")
        if isinstance(rcpsp_info, dict):
            if rcpsp_info.get("plazo_despues_dias") is not None:
                highlights.append(f"plazo_rcpsp={rcpsp_info['plazo_despues_dias']}")
            if rcpsp_info.get("impacto_plazo_dias") is not None:
                highlights.append(f"impacto_plazo_dias={rcpsp_info['impacto_plazo_dias']}")
    elif "propuesta" in lowered or "proponer_elementos" in lowered:
        for k in (
            "propuesta_id",
            "version",
            "total_elementos_ejecucion",
            "cobertura_presupuestaria_pct",
            "duracion_estimada_red_dias",
            "operational_tasks_created",
            "assignments_created",
        ):
            if k in parsed and parsed[k] is not None:
                val = len(parsed[k]) if isinstance(parsed[k], list) else parsed[k]
                highlights.append(f"{k}={val}")
    elif "condensar" in lowered or "importar" in lowered:
        for k in (
            "dry_run",
            "elementos_creados",
            "operational_tasks_created",
            "summary_tasks_created",
            "milestones_created",
            "tareas_creadas",
            "tareas_omitidas",
            "partidas_agrupadas",
            "duracion_total_dias",
        ):
            if k in parsed and parsed[k] is not None:
                val = len(parsed[k]) if isinstance(parsed[k], list) else parsed[k]
                highlights.append(f"{k}={val}")
    elif "auditar" in lowered or "calidad_cronograma" in lowered:
        for k in ("indice_calidad_global", "calificacion", "hallazgos_ingenieriles", "indicadores_dcma"):
            if k in parsed and parsed[k] is not None:
                val = len(parsed[k]) if isinstance(parsed[k], list) else parsed[k]
                highlights.append(f"{k}={val}")
    elif "estado_proyecto" in lowered or "ruta_critica" in lowered or "produccion_mensual" in lowered:
        for k in (
            "total_tasks",
            "completed_tasks",
            "critical_tasks",
            "summary_tasks",
            "milestones",
            "total_tareas",
            "tareas_criticas",
            "duracion_proyecto_dias",
            "hitos",
            "tareas_resumen",
            "monthly_series",
            "meses",
            "periodos",
            "avance_medio",
            "cbs_linked_tasks_count",
        ):
            if k in parsed and parsed[k] is not None:
                val = len(parsed[k]) if isinstance(parsed[k], list) else parsed[k]
                highlights.append(f"{k}={val}")
    elif "equipo" in lowered or "recurso" in lowered or "carga_trabajo" in lowered:
        for k in (
            "total_recursos",
            "resources",
            "recursos",
            "overallocated_resources",
            "sobreasignaciones",
            "assignments",
            "asignaciones",
            "coste_total",
            "total_cost",
        ):
            if k in parsed and parsed[k] is not None:
                val = len(parsed[k]) if isinstance(parsed[k], list) else parsed[k]
                highlights.append(f"{k}={val}")
    elif any(k in lowered for k in ("crear_", "modificar_", "vincular_", "actualizar_avance")):
        for k in ("uid", "id", "task_id", "nombre", "name", "duracion", "updated_count", "actualizadas", "links_processed", "vinculos_creados", "status"):
            if k in parsed and parsed[k] is not None:
                val = len(parsed[k]) if isinstance(parsed[k], list) else parsed[k]
                highlights.append(f"{k}={val}")

    if not highlights:
        for k, v in parsed.items():
            if len(highlights) >= 4:
                break
            if isinstance(v, (list, dict)):
                highlights.append(f"{k}=[{len(v)}]")
            elif v is not None:
                highlights.append(f"{k}={_format_compact_value(v)}")

    if highlights:
        return _truncate_text(", ".join(highlights), max_len)
    return "ok"


__all__ = [
    "__version__",
    "configure_stderr_logging",
    "summarize_tool_args",
    "summarize_tool_result",
]
