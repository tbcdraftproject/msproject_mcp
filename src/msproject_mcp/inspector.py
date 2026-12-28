"""Ventana propia de Chat en Lenguaje Natural + Inspector Web MCP en Python.

Levanta una aplicación web local con Starlette + Uvicorn (y en Windows intenta
abrirla en modo ventana de escritorio independiente ``--app=...`` con Edge/Chrome),
ofreciendo:
1. Un **Chat en Lenguaje Natural** con Google Gemini conectado mediante protocolo MCP
   (sesión en memoria sin subprocesos frágiles en Windows) a las herramientas de
   Microsoft Project y Excel (``formualizer``), con confirmaciones interactivas
   Human-in-the-Loop y configuración de ``GEMINI_API_KEY``.
2. Un **Inspector Técnico MCP** para invocar manualmente Tools y Resources.
"""

from __future__ import annotations

import argparse
import asyncio
import base64
import inspect
import io
import json
import os
import re
import shutil
import subprocess
import sys
import threading
import time
import webbrowser
import zipfile
from collections.abc import AsyncIterator, Awaitable, Callable
from contextlib import asynccontextmanager, suppress
from pathlib import Path
from typing import Any
from urllib.parse import unquote

import uvicorn
from google import genai
from google.genai import types
from mcp import ClientSession
from starlette.applications import Starlette
from starlette.requests import Request
from starlette.responses import HTMLResponse, JSONResponse, Response, StreamingResponse
from starlette.routing import Route

from msproject_mcp import configure_stderr_logging
from msproject_mcp import server as mcp_server
from msproject_mcp.bc3_parser import parse_bc3_file
from msproject_mcp.dashboard_exporter import export_proposal_dashboard_html
from msproject_mcp.diagnostics import collect_environment_diagnostics
from msproject_mcp.excel_engine import ExcelCalculationEngine
from msproject_mcp.mspdi_auditor import audit_mspdi_xml_bytes
from msproject_mcp.mspdi_exporter import export_proposal_to_mspdi_xml
from msproject_mcp.work_calendar import default_calendario_config, list_calendar_profiles
from msproject_mcp.risk_simulator import default_riesgo_config, list_risk_profiles
from msproject_mcp.gemini_client import (
    DEFAULT_GEMINI_MODEL,
    FALLBACK_GEMINI_MODELS,
    OVERLOAD_FAIL_FAST_ATTEMPTS,
    ContextCacheManager,
    GeminiQuotaController,
    ModelOverloadedError,
    _is_model_not_found,
    create_in_process_mcp_session,
    create_llm_orchestrator,
    format_exception_message,
    resolve_thinking_config,
)
from msproject_mcp.llm_providers import (
    PROVIDER_SPECS,
    detect_provider,
    discover_ollama_models,
    invoke_http_json_completion,
    normalize_provider_id,
    parse_custom_models,
)

try:
    from dotenv import load_dotenv as _load_dotenv
except ImportError:
    _load_dotenv = None

_REPO_ROOT = Path(__file__).resolve().parents[2]
_DEFAULT_DOTENV_PATH = _REPO_ROOT / ".env"

if _load_dotenv is not None:
    _load_dotenv(_DEFAULT_DOTENV_PATH, override=False)

logger = configure_stderr_logging(logger_name="msproject_mcp.inspector")

SUPPORTED_GEMINI_MODELS: list[str] = [
    "gemini-3.6-flash",
    "gemini-3.8-flash",
    "gemini-3.5-flash-lite",
    "gemini-2.5-flash-lite",
]

DEFAULT_TOOL_PRESETS: dict[str, dict[str, Any]] = {
    "calcular_parametros_tarea_excel": {
        "hoja": "PBL ",
        "parametros_entrada": {
            "codigo": "C301c1a",
            "rendimiento_diario": 10,
            "num_equipos": 1,
        },
    },
    "crear_tarea_ms_project": {
        "nombre": "Desmontaje de señal vertical",
        "duracion_dias": 13.5,
        "predecesora_id": None,
        "confirmado": False,
        "coste": 1772.55,
    },
    "generar_informe_estado_proyecto": {},
    "auditar_calidad_cronograma_ms_project": {
        "duracion_maxima_dias": 44.0,
        "holgura_maxima_dias": 44.0,
        "incluir_reglas_constructivas": True,
    },
    "analizar_ruta_critica": {
        "umbral_holgura_dias": 5.0,
        "incluir_casi_criticas": True,
        "solo_pendientes": False,
    },
    "generar_informe_evolucion_produccion_mensual": {
        "incluir_desglose_tareas": True,
        "formato_exportacion": "ninguno",
    },
    "consultar_carga_trabajo_recursos": {
        "tipo_recurso": "trabajo",
        "solo_sobreasignados": False,
        "escala_temporal": "mensual",
    },
    "consultar_detalle_asignaciones_recurso": {
        "recurso_id": 1,
        "escala_temporal": "mensual",
        "solo_tareas_pendientes": False,
    },
    "consultar_equipos_y_costes": {
        "solo_ruta_critica": False,
        "tipo_recurso": "todos",
        "incluir_detalle_por_tarea": True,
    },
    "crear_hito_ms_project": {
        "nombre": "Hito: Fin de Fase",
        "fecha": None,
        "predecesora_id": None,
        "tarea_resumen_padre_id": None,
        "confirmado": False,
    },
    "crear_tarea_resumen_ms_project": {
        "nombre": "Capítulo Nueva Fase",
        "subtareas": [
            {"nombre": "Subtarea 1", "duracion_dias": 5},
            {"nombre": "Hito de cierre", "tipo_tarea": "hito", "vincular_con_anterior": True},
        ],
        "subtareas_existentes_ids": None,
        "tarea_resumen_padre_id": None,
        "predecesora_id": None,
        "confirmado": False,
    },
    "actualizar_avance_tareas_ms_project": {
        "tarea_id": 2,
        "porcentaje_completado": 100.0,
        "inicio_real": None,
        "fin_real": None,
        "confirmado": False,
    },
    "modificar_tarea_ms_project": {
        "tarea_id": 3,
        "duracion_dias": 18.0,
        "notas": "Ajuste de rendimiento",
        "modo_notas": "anadir",
        "confirmado": False,
    },
    "vincular_tareas_ms_project": {
        "predecesora_id": 2,
        "sucesora_id": 3,
        "tipo_vinculo": "CC",
        "retardo_dias": 3.0,
        "accion": "vincular",
        "confirmado": False,
    },
    "asignar_equipos_ms_project": {
        "tarea_id": 3,
        "nombre_recurso": "Retroexcavadora CAT",
        "tipo_recurso": "trabajo",
        "unidades": 1.0,
        "grupo": "Maquinaria",
        "tarifa_estandar": 65.0,
        "crear_si_no_existe": True,
        "confirmado": False,
    },
    "buscar_presupuesto_excel": {
        "hoja": "PBL ",
        "capitulo": "01",
        "naturaleza": "todos",
        "limite": 25,
    },
    "importar_capitulo_excel_a_ms_project": {
        "hoja": "PBL ",
        "codigo_capitulo": "01.02",
        "modo_desglose": "solo_capitulos",
        "conservar_subcapitulos": True,
        "incluir_hito_fin_capitulo": True,
        "vincular_partidas_secuencialmente": True,
        "tipo_vinculo": "FC",
        "retardo_dias": 0.0,
        "produccion_diaria_eur": 5000.0,
        "num_equipos": 1.0,
        "confirmado": False,
    },
    "analizar_archivo_bc3": {
        "naturaleza": "resumen_estructura",
        "incluir_mediciones_y_apu": False,
        "limite": 50,
    },
    "condensar_elementos_ejecucion_ms_project": {
        "hoja": "PBL ",
        "codigo_capitulo": "02.02.01",
        "criterio_condensacion": "subcapitulos",
        "relacion_interna": "paralelo",
        "conservar_jerarquia_capitulos": True,
        "incluir_hito_fin": True,
        "vincular_elementos_secuencialmente": True,
        "tipo_vinculo": "FC",
        "produccion_diaria_eur": 5000.0,
        "num_equipos": 1.0,
        "confirmado": False,
    },
    "proponer_elementos_ejecucion": {
        "hoja": "PBL ",
        "criterio_condensacion": "subcapitulos_y_lotes",
        "modo_red": "constructiva",
        "aplicar_criterio_ingenieril": True,
        "relacion_interna": "paralelo",
        "produccion_diaria_eur": 5000.0,
    },
    "consultar_propuesta_elementos": {
        "limite": 50,
        "solo_cuestionables": False,
    },
    "editar_propuesta_elementos": {
        "accion": "renombrar",
        "codigo_elemento": "EE-01",
        "nuevo_nombre": "Nuevo nombre del elemento",
    },
    "volcar_propuesta_ms_project": {
        "tipo_vinculo": "FC",
        "permitir_cobertura_parcial": True,
        "asignar_recursos": True,
        "modo_coste_recursos": "conciliar_bac",
        "confirmado": False,
    },
    "planificar_recursos_propuesta": {
        "accion": "consultar",
    },
    "auditar_propuesta_elementos": {
        "holgura_maxima_dias": 44.0,
    },
    "diagnosticar_entorno_ms_project": {},
}


@asynccontextmanager
async def _mcp_session(
    server_env: dict[str, str] | None = None,
) -> AsyncIterator[tuple[ClientSession, Any]]:
    async with create_in_process_mcp_session(server_env) as (session, init_result):
        yield session, init_result


def _parse_tool_output(result: Any) -> Any:
    structured = getattr(result, "structuredContent", None)
    if isinstance(structured, dict):
        if "result" in structured and len(structured) == 1:
            return structured["result"]
        return structured

    items = getattr(result, "content", None) or []
    texts: list[str] = []
    for item in items:
        txt = getattr(item, "text", None)
        if isinstance(txt, str):
            texts.append(txt)
    joined = "\n".join(texts).strip()
    if not joined:
        return None
    try:
        return json.loads(joined)
    except json.JSONDecodeError:
        return joined


def _parse_resource_output(result: Any) -> Any:
    contents = getattr(result, "contents", None) or []
    parsed_items: list[Any] = []
    for item in contents:
        txt = getattr(item, "text", None)
        if isinstance(txt, str):
            try:
                parsed_items.append(json.loads(txt))
            except json.JSONDecodeError:
                parsed_items.append(txt)
        else:
            blob = getattr(item, "blob", None)
            parsed_items.append({"blob_length": len(blob) if blob else 0})
    if len(parsed_items) == 1:
        return parsed_items[0]
    return parsed_items


def _mask_api_key(api_key: str | None) -> str | None:
    if not api_key:
        return None
    clean = api_key.strip()
    if len(clean) <= 4:
        return "****"
    return f"****{clean[-4:]}"


def _write_dotenv_key(dotenv_path: Path, key_name: str, value: str) -> None:
    dotenv_path.parent.mkdir(parents=True, exist_ok=True)
    lines: list[str] = []
    if dotenv_path.exists():
        lines = dotenv_path.read_text(encoding="utf-8").splitlines()

    new_line = f"{key_name}={value}"
    updated = False
    out_lines: list[str] = []
    for line in lines:
        stripped = line.strip()
        if stripped.startswith(f"{key_name}="):
            out_lines.append(new_line)
            updated = True
        else:
            out_lines.append(line)
    if not updated:
        out_lines.append(new_line)

    dotenv_path.write_text("\n".join(out_lines) + "\n", encoding="utf-8")


def _find_windows_app_browser() -> str | None:
    candidates: list[str] = []
    for name in ("msedge.exe", "msedge", "chrome.exe", "chrome"):
        found = shutil.which(name)
        if found:
            candidates.append(found)

    program_files = [
        os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)"),
        os.environ.get("ProgramFiles", r"C:\Program Files"),
        os.environ.get("LocalAppData", ""),
    ]
    for base in program_files:
        if not base:
            continue
        candidates.append(str(Path(base) / "Microsoft" / "Edge" / "Application" / "msedge.exe"))
        candidates.append(str(Path(base) / "Google" / "Chrome" / "Application" / "chrome.exe"))

    for path in candidates:
        if path and Path(path).is_file():
            return path
    return None


def _open_app_window(url: str) -> None:
    """Abre la interfaz como ventana propia de escritorio (Edge/Chrome --app) en Windows."""
    if sys.platform == "win32":
        browser_exe = _find_windows_app_browser()
        if browser_exe:
            try:
                subprocess.Popen(
                    [browser_exe, f"--app={url}", "--window-size=1200,840"],
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                )
                return
            except Exception as exc:
                logger.warning("No se pudo abrir ventana --app con %s: %s", browser_exe, exc)
    webbrowser.open(url)


_INSPECTOR_HTML = r"""<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>Asistente MS Project + Excel (MSProject_Gemini_Bridge)</title>
  <style>
    :root {
      --bg: #0f172a;
      --panel: #1e293b;
      --panel-alt: #0b1220;
      --border: #334155;
      --text: #e2e8f0;
      --muted: #94a3b8;
      --accent: #38bdf8;
      --accent-dark: #0284c7;
      --ok: #22c55e;
      --err: #ef4444;
      --warn: #f59e0b;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      font-family: system-ui, -apple-system, Segoe UI, Roboto, sans-serif;
      background: var(--bg);
      color: var(--text);
      height: 100vh;
      display: flex;
      flex-direction: column;
      overflow: hidden;
    }
    header {
      padding: 10px 18px;
      border-bottom: 1px solid var(--border);
      background: var(--panel-alt);
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 12px;
      flex-wrap: wrap;
    }
    .brand {
      display: flex;
      align-items: center;
      gap: 10px;
    }
    .brand h1 {
      margin: 0;
      font-size: 1rem;
      font-weight: 600;
    }
    .tabs {
      display: flex;
      gap: 6px;
      background: var(--bg);
      padding: 4px;
      border-radius: 8px;
      border: 1px solid var(--border);
    }
    .tab-btn {
      background: transparent;
      color: var(--muted);
      border: none;
      padding: 7px 14px;
      border-radius: 6px;
      cursor: pointer;
      font-size: 0.86rem;
      font-weight: 600;
    }
    .tab-btn.active {
      background: var(--accent-dark);
      color: #fff;
    }
    .header-right {
      display: flex;
      align-items: center;
      gap: 8px;
      flex-wrap: wrap;
    }
    .badge {
      padding: 4px 10px;
      border-radius: 999px;
      font-size: 0.76rem;
      background: #1d4ed8;
      color: #fff;
    }
    .badge.warn { background: #b45309; }
    .badge.ok { background: #15803d; }

    button.primary {
      background: var(--accent-dark);
      color: #fff;
      border: none;
      padding: 9px 16px;
      border-radius: 6px;
      font-weight: 600;
      cursor: pointer;
      font-size: 0.88rem;
    }
    button.primary:hover:not(:disabled) { background: #0369a1; }
    button.primary:disabled { opacity: 0.55; cursor: not-allowed; }
    button.secondary {
      background: var(--panel);
      color: var(--text);
      border: 1px solid var(--border);
      padding: 7px 12px;
      border-radius: 6px;
      cursor: pointer;
      font-size: 0.84rem;
    }
    button.secondary:hover { border-color: var(--accent); }
    button.danger {
      background: #991b1b;
      color: #fff;
      border: none;
      padding: 8px 14px;
      border-radius: 6px;
      font-weight: 600;
      cursor: pointer;
    }
    button.approve {
      background: #16a34a;
      color: #fff;
      border: none;
      padding: 8px 14px;
      border-radius: 6px;
      font-weight: 600;
      cursor: pointer;
    }
    select, input[type="password"], input[type="text"] {
      background: var(--panel-alt);
      color: var(--text);
      border: 1px solid var(--border);
      border-radius: 6px;
      padding: 7px 10px;
      font-size: 0.85rem;
    }

    /* Vista Chat */
    #chatView {
      display: flex;
      flex-direction: column;
      flex: 1;
      min-height: 0;
    }
    .config-banner {
      background: #172554;
      border-bottom: 1px solid #1e40af;
      padding: 10px 18px;
      display: flex;
      flex-direction: column;
      gap: 8px;
      font-size: 0.85rem;
    }
    .config-banner.hidden { display: none; }
    .config-banner-top {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 10px;
      flex-wrap: wrap;
    }
    .config-form {
      display: flex;
      align-items: center;
      gap: 8px;
      flex-wrap: wrap;
    }
    .config-form select,
    .config-form input {
      background: #0f172a;
      color: var(--text);
      border: 1px solid #334155;
      border-radius: 6px;
      padding: 6px 9px;
      font-size: 0.82rem;
    }
    .config-providers-row {
      display: flex;
      align-items: center;
      gap: 6px;
      flex-wrap: wrap;
      font-size: 0.76rem;
    }
    .prov-pill {
      display: inline-flex;
      align-items: center;
      gap: 4px;
      padding: 2px 8px;
      border-radius: 999px;
      border: 1px solid #334155;
      background: #0f172a;
      color: #cbd5e1;
      cursor: pointer;
    }
    .prov-pill.ok { border-color: #16a34a; color: #bbf7d0; background: #052e16; }
    .prov-pill.active { box-shadow: 0 0 0 1px var(--accent); }
    .suggestions {
      padding: 10px 18px;
      border-bottom: 1px solid var(--border);
      background: var(--panel);
      display: flex;
      align-items: center;
      gap: 8px;
      flex-wrap: wrap;
    }
    .chip-btn {
      background: var(--panel-alt);
      color: var(--text);
      border: 1px solid var(--border);
      border-radius: 999px;
      padding: 6px 12px;
      font-size: 0.8rem;
      cursor: pointer;
    }
    .chip-btn:hover { border-color: var(--accent); color: #fff; }

    .chat-messages {
      flex: 1;
      overflow-y: auto;
      padding: 18px;
      display: flex;
      flex-direction: column;
      gap: 14px;
    }
    .msg {
      max-width: 900px;
      padding: 12px 16px;
      border-radius: 10px;
      line-height: 1.5;
      font-size: 0.92rem;
      border: 1px solid var(--border);
    }
    .msg.user {
      align-self: flex-end;
      background: #1d4ed8;
      border-color: #2563eb;
      color: #fff;
      max-width: 75%;
    }
    .msg.assistant {
      align-self: flex-start;
      background: var(--panel);
      width: 100%;
    }
    .msg.error {
      align-self: flex-start;
      background: #450a0a;
      border-color: #b91c1c;
      color: #fecaca;
      width: 100%;
    }
    .msg-meta {
      font-size: 0.74rem;
      color: var(--muted);
      margin-bottom: 6px;
    }
    .msg-body table {
      border-collapse: collapse;
      width: 100%;
      margin: 10px 0;
      font-size: 0.84rem;
    }
    .msg-body th, .msg-body td {
      border: 1px solid var(--border);
      padding: 6px 8px;
      text-align: left;
    }
    .msg-body th { background: var(--panel-alt); }
    .msg-body pre {
      background: var(--panel-alt);
      border: 1px solid var(--border);
      border-radius: 6px;
      padding: 10px;
      overflow-x: auto;
      font-size: 0.82rem;
    }
    .msg-body code {
      background: rgba(15, 23, 42, 0.7);
      padding: 1px 5px;
      border-radius: 4px;
      font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
      font-size: 0.86em;
    }
    .verbose-toggle {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      background: var(--panel-alt);
      border: 1px solid var(--border);
      color: var(--text);
      padding: 6px 10px;
      border-radius: 6px;
      font-size: 0.82rem;
      cursor: pointer;
      user-select: none;
    }
    .verbose-toggle:has(input:checked) {
      border-color: var(--accent);
      background: #0c4a6e;
    }
    .verbose-toggle input { cursor: pointer; margin: 0; }
    .live-status-row {
      display: flex;
      align-items: center;
      gap: 8px;
      padding: 6px 10px;
      margin-bottom: 8px;
      border-radius: 6px;
      background: rgba(15, 23, 42, 0.55);
      border: 1px solid var(--border);
      font-size: 0.83rem;
    }
    .live-status-row.compact-done {
      opacity: 0.75;
      padding: 4px 8px;
      font-size: 0.78rem;
    }
    .live-dot {
      width: 9px;
      height: 9px;
      border-radius: 50%;
      flex-shrink: 0;
      background: var(--accent);
    }
    .live-dot.pulsing { animation: livePulse 1.1s ease-in-out infinite; }
    .live-dot.done { background: #4ade80; }
    .live-dot.err { background: #f87171; }
    @keyframes livePulse {
      0%, 100% { opacity: 1; transform: scale(1); }
      50% { opacity: 0.4; transform: scale(1.25); }
    }
    .live-status-text { flex: 1; color: var(--text); }
    .live-timer {
      font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
      font-size: 0.78rem;
      color: var(--accent);
      font-weight: 600;
    }
    .live-feed, .live-thoughts {
      margin: 6px 0 8px;
      border: 1px solid var(--border);
      border-radius: 6px;
      background: rgba(15, 23, 42, 0.45);
      padding: 6px 10px;
      font-size: 0.8rem;
    }
    .live-feed summary, .live-thoughts summary {
      cursor: pointer;
      color: var(--muted);
      font-weight: 600;
    }
    .live-feed-list {
      margin-top: 6px;
      max-height: 170px;
      overflow-y: auto;
      display: flex;
      flex-direction: column;
      gap: 3px;
      font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
      font-size: 0.76rem;
    }
    .live-feed-item {
      display: flex;
      gap: 6px;
      align-items: baseline;
      line-height: 1.35;
    }
    .live-ts { color: var(--muted); min-width: 44px; flex-shrink: 0; }
    .live-ic { flex-shrink: 0; }
    .live-tx { word-break: break-word; }
    .live-feed-item.live-warn .live-tx { color: #fde68a; }
    .live-feed-item.live-ok .live-tx { color: #86efac; }
    .live-feed-item.live-tool .live-tx { color: #7dd3fc; }
    .live-thoughts-body {
      margin: 6px 0 0;
      max-height: 160px;
      overflow-y: auto;
      white-space: pre-wrap;
      color: #cbd5e1;
      font-size: 0.78rem;
    }
    .hitl-card {
      margin-top: 12px;
      background: #422006;
      border: 1px solid #d97706;
      border-radius: 8px;
      padding: 12px;
    }
    .hitl-card h4 {
      margin: 0 0 6px;
      color: #fde68a;
      font-size: 0.92rem;
    }
    .hitl-summary {
      margin: 0 0 10px;
      color: #fef3c7;
      font-size: 0.85rem;
      line-height: 1.4;
    }
    .hitl-actions {
      display: flex;
      gap: 10px;
      margin: 8px 0 10px;
      flex-wrap: wrap;
    }
    .hitl-details summary {
      cursor: pointer;
      color: #fcd34d;
      font-size: 0.8rem;
      font-weight: 600;
      margin-bottom: 6px;
    }
    .hitl-card pre {
      max-height: 240px;
      overflow: auto;
      margin: 6px 0 0;
    }
    details.tool-trace {
      margin-top: 10px;
      border-top: 1px solid var(--border);
      padding-top: 8px;
      font-size: 0.8rem;
    }
    details.tool-trace summary {
      cursor: pointer;
      color: var(--accent);
      font-weight: 600;
    }
    .chat-composer {
      padding: 12px 18px;
      border-top: 1px solid var(--border);
      background: var(--panel-alt);
      display: flex;
      gap: 10px;
      align-items: flex-end;
    }
    .chat-composer textarea {
      flex: 1;
      min-height: 52px;
      max-height: 160px;
      background: var(--panel);
      color: var(--text);
      border: 1px solid var(--border);
      border-radius: 8px;
      padding: 10px 12px;
      font-family: inherit;
      font-size: 0.93rem;
      resize: vertical;
    }

    /* Vista Inspector Técnico */
    #inspectorView {
      display: none;
      grid-template-columns: 290px 1fr;
      flex: 1;
      min-height: 0;
    }
    #inspectorView.active { display: grid; }
    aside {
      border-right: 1px solid var(--border);
      background: var(--panel-alt);
      padding: 14px;
      overflow-y: auto;
    }
    aside h2 {
      font-size: 0.78rem;
      text-transform: uppercase;
      letter-spacing: 0.06em;
      color: var(--muted);
      margin: 14px 0 8px;
    }
    .nav-btn {
      width: 100%;
      text-align: left;
      background: transparent;
      border: 1px solid transparent;
      color: var(--text);
      padding: 8px 10px;
      border-radius: 6px;
      cursor: pointer;
      font-size: 0.86rem;
      margin-bottom: 4px;
      word-break: break-word;
    }
    .nav-btn:hover { background: var(--panel); }
    .nav-btn.active {
      background: #1e3a5f;
      border-color: var(--accent);
      color: #fff;
    }
    .inspector-main {
      padding: 20px;
      display: flex;
      flex-direction: column;
      gap: 14px;
      overflow-y: auto;
    }
    .card {
      background: var(--panel);
      border: 1px solid var(--border);
      border-radius: 8px;
      padding: 16px;
    }
    .title-row {
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 12px;
      margin-bottom: 8px;
    }
    .title-row h2 { margin: 0; font-size: 1.05rem; }
    .desc { color: var(--muted); font-size: 0.88rem; white-space: pre-wrap; margin: 0 0 12px; }
    .inspector-main textarea {
      width: 100%;
      min-height: 145px;
      background: var(--panel-alt);
      color: #f8fafc;
      border: 1px solid var(--border);
      border-radius: 6px;
      padding: 10px;
      font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
      font-size: 0.85rem;
      resize: vertical;
    }
    .actions {
      display: flex;
      align-items: center;
      gap: 10px;
      margin-top: 10px;
      flex-wrap: wrap;
    }
    .inspector-main pre {
      margin: 0;
      background: var(--panel-alt);
      border: 1px solid var(--border);
      border-radius: 6px;
      padding: 12px;
      font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
      font-size: 0.83rem;
      overflow-x: auto;
      max-height: 410px;
      white-space: pre-wrap;
    }
    .status-line {
      display: flex;
      justify-content: space-between;
      align-items: center;
      margin-bottom: 8px;
      font-size: 0.84rem;
    }
    .pill-ok { color: var(--ok); font-weight: 600; }
    .pill-err { color: var(--err); font-weight: 600; }
    .pill-warn { color: var(--warn); font-weight: 600; }

    /* Vista Propuesta BC3 -> EE */
    #proposalView {
      display: none;
      flex-direction: column;
      flex: 1;
      min-height: 0;
      overflow: hidden;
    }
    #proposalView.active { display: flex; }
    .prop-toolbar {
      padding: 10px 16px;
      background: var(--panel);
      border-bottom: 1px solid var(--border);
      display: flex;
      gap: 8px;
      align-items: center;
      flex-wrap: wrap;
      font-size: 0.82rem;
    }
    .prop-toolbar label {
      display: inline-flex;
      align-items: center;
      gap: 4px;
      color: var(--muted);
    }
    .prop-toolbar input[type="number"] {
      background: var(--panel-alt);
      color: var(--text);
      border: 1px solid var(--border);
      border-radius: 6px;
      padding: 6px 8px;
      font-size: 0.82rem;
      width: 72px;
    }
    .prop-kpis {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(150px, 1fr));
      gap: 8px;
      padding: 10px 16px;
      background: var(--panel-alt);
      border-bottom: 1px solid var(--border);
    }
    .kpi-card {
      background: var(--panel);
      border: 1px solid var(--border);
      border-radius: 8px;
      padding: 8px 12px;
    }
    .kpi-label { font-size: 0.72rem; color: var(--muted); text-transform: uppercase; letter-spacing: 0.04em; }
    .kpi-val { font-size: 1rem; font-weight: 700; margin-top: 2px; color: var(--text); }
    .prop-alerts {
      padding: 8px 16px;
      background: #271f0f;
      border-bottom: 1px solid #78350f;
      font-size: 0.81rem;
      color: #fde68a;
    }
    .prop-alerts.hidden { display: none; }
    .prop-alerts ul { margin: 6px 0 0; padding-left: 18px; max-height: 110px; overflow-y: auto; }
    .prop-status-bar {
      padding: 6px 16px;
      background: var(--bg);
      border-bottom: 1px solid var(--border);
      font-size: 0.8rem;
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 10px;
      flex-wrap: wrap;
    }
    .prop-workspace {
      display: grid;
      grid-template-columns: minmax(420px, 1.3fr) minmax(340px, 1fr);
      flex: 1;
      min-height: 0;
      overflow: hidden;
    }
    .prop-table-pane {
      overflow: auto;
      border-right: 1px solid var(--border);
      padding: 10px 14px;
    }
    .prop-detail-pane {
      overflow: auto;
      padding: 12px 16px;
      background: var(--panel-alt);
      display: flex;
      flex-direction: column;
      gap: 10px;
    }
    table.prop-table {
      width: 100%;
      border-collapse: collapse;
      font-size: 0.79rem;
    }
    table.prop-table th, table.prop-table td {
      border-bottom: 1px solid var(--border);
      padding: 6px 6px;
      text-align: left;
      vertical-align: middle;
    }
    table.prop-table th {
      position: sticky;
      top: 0;
      background: var(--panel);
      color: var(--muted);
      font-weight: 600;
      z-index: 1;
    }
    table.prop-table tr.selected-row { background: #1e3a5f; }
    table.prop-table tr.alert-row { border-left: 3px solid var(--warn); }
    .alert-pill {
      display: inline-block;
      padding: 1px 6px;
      border-radius: 999px;
      font-size: 0.68rem;
      background: #78350f;
      color: #fde68a;
      margin-left: 3px;
    }
    .mini-btn {
      background: var(--panel);
      color: var(--text);
      border: 1px solid var(--border);
      border-radius: 5px;
      padding: 3px 7px;
      font-size: 0.74rem;
      cursor: pointer;
    }
    .mini-btn:hover { border-color: var(--accent); }
    .mini-btn.danger { background: #7f1d1d; border-color: #991b1b; color: #fee2e2; }
    .prop-form-grid {
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 8px;
      font-size: 0.8rem;
    }
    .prop-form-grid label {
      display: flex;
      flex-direction: column;
      gap: 3px;
      color: var(--muted);
    }
    .prop-form-grid input, .prop-form-grid select, .prop-form-grid textarea {
      background: var(--bg);
      color: var(--text);
      border: 1px solid var(--border);
      border-radius: 5px;
      padding: 5px 7px;
      font-size: 0.8rem;
      width: 100%;
    }
    .prop-box {
      background: var(--panel);
      border: 1px solid var(--border);
      border-radius: 8px;
      padding: 10px 12px;
    }
    .prop-box h3, .prop-box h4 { margin: 0 0 6px; font-size: 0.86rem; color: var(--accent); }
    .prop-view-bar {
      display: flex;
      align-items: center;
      gap: 6px;
      flex-wrap: wrap;
      padding: 6px 0 8px;
      border-bottom: 1px solid var(--border);
      margin-bottom: 8px;
    }
    .view-pill-group {
      display: inline-flex;
      background: var(--bg);
      border: 1px solid var(--border);
      border-radius: 7px;
      padding: 2px;
      gap: 2px;
    }
    .view-pill {
      background: transparent;
      color: var(--muted);
      border: none;
      border-radius: 5px;
      padding: 4px 9px;
      font-size: 0.76rem;
      font-weight: 600;
      cursor: pointer;
      white-space: nowrap;
    }
    .view-pill:hover { color: var(--text); background: var(--panel-alt); }
    .view-pill.active { background: var(--accent); color: #0b1220; }
    .prop-viz-controls {
      display: flex;
      align-items: center;
      gap: 6px;
      flex-wrap: wrap;
      font-size: 0.74rem;
      color: var(--muted);
    }
    .prop-viz-controls label {
      display: inline-flex;
      align-items: center;
      gap: 4px;
      cursor: pointer;
      white-space: nowrap;
    }
    .prop-viz-controls select, .prop-viz-controls input[type="date"] {
      background: var(--bg);
      color: var(--text);
      border: 1px solid var(--border);
      border-radius: 5px;
      padding: 3px 6px;
      font-size: 0.74rem;
    }
    .badge-crit {
      display: inline-block;
      padding: 1px 5px;
      border-radius: 999px;
      font-size: 0.65rem;
      font-weight: 700;
      background: rgba(239, 68, 68, 0.22);
      color: #fca5a5;
      border: 1px solid rgba(239, 68, 68, 0.45);
      margin-left: 3px;
    }
    .badge-loe {
      display: inline-block;
      padding: 1px 5px;
      border-radius: 999px;
      font-size: 0.65rem;
      font-weight: 700;
      background: rgba(124, 58, 237, 0.24);
      color: #ddd6fe;
      border: 1px dashed rgba(167, 139, 250, 0.6);
      margin-left: 3px;
    }
    .badge-slack {
      display: inline-block;
      padding: 1px 6px;
      border-radius: 999px;
      font-size: 0.68rem;
      font-weight: 600;
      background: rgba(14, 165, 233, 0.18);
      color: #bae6fd;
      border: 1px solid rgba(14, 165, 233, 0.35);
      margin-left: 4px;
    }
    .gantt-wrap {
      border: 1px solid var(--border);
      border-radius: 8px;
      background: var(--panel);
      margin-bottom: 10px;
      overflow: hidden;
    }
    .gantt-legend {
      display: flex;
      gap: 12px;
      flex-wrap: wrap;
      align-items: center;
      padding: 6px 10px;
      background: var(--panel-alt);
      border-bottom: 1px solid var(--border);
      font-size: 0.72rem;
      color: var(--muted);
    }
    .gantt-swatch {
      display: inline-block;
      width: 12px;
      height: 8px;
      border-radius: 2px;
      vertical-align: middle;
      margin-right: 4px;
    }
    .gantt-hover-banner {
      padding: 5px 10px;
      background: #0f172a;
      border-bottom: 1px solid var(--border);
      font-size: 0.74rem;
      color: #cbd5e1;
      min-height: 26px;
    }
    .gantt-scroll {
      overflow: auto;
      max-height: 520px;
    }
    .gantt-grid {
      min-width: 100%;
    }
    .gantt-header-row, .gantt-row {
      display: flex;
      align-items: stretch;
      min-width: max-content;
      border-bottom: 1px solid var(--border);
    }
    .gantt-header-row {
      position: sticky;
      top: 0;
      z-index: 4;
      background: #0f172a;
      font-size: 0.7rem;
      font-weight: 600;
      color: var(--muted);
    }
    .gantt-row {
      cursor: pointer;
      font-size: 0.74rem;
      transition: background 0.1s ease;
    }
    .gantt-row:hover { background: rgba(56, 189, 248, 0.08); }
    .gantt-row.selected { background: #1e3a5f; }
    .gantt-row.pred-rel { box-shadow: inset 3px 0 0 #f59e0b; background: rgba(245, 158, 11, 0.08); }
    .gantt-row.succ-rel { box-shadow: inset 3px 0 0 #22c55e; background: rgba(34, 197, 94, 0.08); }
    .gantt-label-col {
      position: sticky;
      left: 0;
      z-index: 3;
      width: 230px;
      min-width: 230px;
      max-width: 230px;
      padding: 5px 8px;
      background: var(--panel);
      border-right: 1px solid var(--border);
      display: flex;
      flex-direction: column;
      justify-content: center;
      gap: 1px;
    }
    .gantt-header-row .gantt-label-col {
      z-index: 5;
      background: #0f172a;
      justify-content: center;
    }
    .gantt-row.selected .gantt-label-col { background: #1e3a5f; }
    .gantt-row.pred-rel .gantt-label-col { background: #261f10; }
    .gantt-row.succ-rel .gantt-label-col { background: #102419; }
    .gantt-label-title {
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
      color: var(--text);
      font-weight: 500;
    }
    .gantt-label-meta {
      font-size: 0.67rem;
      color: var(--muted);
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
    }
    .gantt-track-col {
      position: relative;
      height: 36px;
      flex: 0 0 auto;
    }
    .gantt-header-row .gantt-track-col { height: 30px; }
    .gantt-tick {
      position: absolute;
      top: 0;
      bottom: 0;
      border-left: 1px solid rgba(148, 163, 184, 0.16);
      padding: 2px 4px;
      font-size: 0.66rem;
      color: var(--muted);
      overflow: hidden;
      white-space: nowrap;
    }
    .gantt-gridline {
      position: absolute;
      top: 0;
      bottom: 0;
      border-left: 1px dashed rgba(148, 163, 184, 0.11);
      pointer-events: none;
    }
    .gantt-bar {
      position: absolute;
      top: 9px;
      height: 18px;
      border-radius: 4px;
      display: flex;
      align-items: center;
      padding: 0 4px;
      font-size: 0.64rem;
      font-weight: 700;
      color: #fff;
      overflow: hidden;
      white-space: nowrap;
      box-shadow: 0 1px 2px rgba(0, 0, 0, 0.35);
      z-index: 2;
    }
    .gantt-bar.critical { background: linear-gradient(90deg, #dc2626, #ef4444); border: 1px solid #fca5a5; }
    .gantt-bar.normal { background: linear-gradient(90deg, #0369a1, #0ea5e9); border: 1px solid #7dd3fc; }
    .gantt-bar.loe {
      background: repeating-linear-gradient(
        -45deg,
        rgba(124, 58, 237, 0.68),
        rgba(124, 58, 237, 0.68) 6px,
        rgba(91, 33, 182, 0.55) 6px,
        rgba(91, 33, 182, 0.55) 12px
      );
      border: 1px dashed #c4b5fd;
    }
    .gantt-bar.has-alert { box-shadow: 0 0 0 1px #f59e0b, 0 1px 3px rgba(0, 0, 0, 0.4); }
    .gantt-slack {
      position: absolute;
      top: 13px;
      height: 10px;
      border-radius: 0 3px 3px 0;
      background: rgba(56, 189, 248, 0.16);
      border: 1px dashed rgba(125, 211, 252, 0.55);
      border-left: none;
      z-index: 1;
      pointer-events: none;
    }
    .gantt-row.link-src .gantt-label-col { background: #422006; border-left: 3px solid #f59e0b; }
    .gantt-row.link-src .gantt-bar { box-shadow: 0 0 0 2px #fbbf24; }
    .gantt-bar { position: absolute; }
    .gantt-resize-grip {
      position: absolute;
      top: 0;
      right: 0;
      bottom: 0;
      width: 7px;
      cursor: ew-resize;
      background: rgba(255, 255, 255, 0.25);
      border-radius: 0 4px 4px 0;
    }
    .gantt-resize-grip:hover { background: rgba(255, 255, 255, 0.65); }
    .gantt-quick-bar {
      display: flex;
      gap: 7px;
      flex-wrap: wrap;
      align-items: center;
      padding: 6px 10px;
      background: #0f172a;
      border: 1px solid var(--border);
      border-radius: 6px;
      margin-bottom: 6px;
      font-size: 0.74rem;
    }
    .gantt-quick-bar input, .gantt-quick-bar select {
      background: var(--panel);
      color: var(--text);
      border: 1px solid var(--border);
      border-radius: 4px;
      padding: 3px 6px;
      font-size: 0.74rem;
    }
    .bank-tabs { display: flex; gap: 6px; margin-bottom: 8px; flex-wrap: wrap; }
    .bank-tab {
      background: var(--panel-alt);
      color: var(--muted);
      border: 1px solid var(--border);
      border-radius: 6px;
      padding: 5px 10px;
      font-size: 0.78rem;
      cursor: pointer;
    }
    .bank-tab.active { background: #1e3a5f; color: #f1f5f9; border-color: var(--accent); }
    .scurve-wrap {
      border: 1px solid var(--border);
      border-radius: 8px;
      background: var(--panel);
      padding: 10px 12px;
      margin-bottom: 10px;
    }
    .scurve-header {
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 8px;
      flex-wrap: wrap;
      margin-bottom: 8px;
    }
    .scurve-header h4 { margin: 0; font-size: 0.85rem; color: var(--accent); }
    .scurve-kpis {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(140px, 1fr));
      gap: 6px;
      margin-bottom: 8px;
    }
    .scurve-kpi {
      background: var(--panel-alt);
      border: 1px solid var(--border);
      border-radius: 6px;
      padding: 6px 9px;
    }
    .scurve-kpi .lbl { font-size: 0.67rem; color: var(--muted); text-transform: uppercase; letter-spacing: 0.03em; }
    .scurve-kpi .val { font-size: 0.88rem; font-weight: 700; margin-top: 1px; color: var(--text); }
    .scurve-hover-banner {
      padding: 5px 9px;
      background: #0f172a;
      border: 1px solid var(--border);
      border-radius: 6px;
      font-size: 0.74rem;
      color: #cbd5e1;
      margin-bottom: 6px;
      min-height: 26px;
    }
    .scurve-chart-box {
      background: #0b1220;
      border: 1px solid var(--border);
      border-radius: 6px;
      padding: 6px;
      margin-bottom: 8px;
      overflow-x: auto;
    }
    .scurve-chart-box svg {
      width: 100%;
      min-width: 520px;
      height: auto;
      display: block;
    }
    .scurve-prog-track {
      display: inline-block;
      width: 72px;
      height: 7px;
      background: #0f172a;
      border-radius: 999px;
      overflow: hidden;
      vertical-align: middle;
      margin-left: 6px;
      border: 1px solid var(--border);
    }
    .scurve-prog-fill {
      height: 100%;
      background: linear-gradient(90deg, #0ea5e9, #10b981);
    }
    .modal-backdrop {
      position: fixed;
      inset: 0;
      background: rgba(2, 6, 23, 0.78);
      display: none;
      align-items: center;
      justify-content: center;
      z-index: 50;
      padding: 16px;
    }
    .modal-backdrop.open { display: flex; }
    .modal-card {
      background: var(--panel);
      border: 1px solid var(--border);
      border-radius: 10px;
      max-width: 680px;
      width: 100%;
      max-height: 88vh;
      overflow: auto;
      padding: 18px;
    }
    .modal-card h3 { margin: 0 0 8px; font-size: 1rem; color: #fde68a; }
    .modal-card.wide { max-width: 900px; }
    .modal-card pre { max-height: 220px; overflow: auto; background: var(--panel-alt); padding: 8px; border-radius: 6px; font-size: 0.76rem; }
    .diag-summary {
      padding: 10px 12px;
      border-radius: 8px;
      margin-bottom: 12px;
      font-size: 0.88rem;
      font-weight: 600;
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 10px;
      flex-wrap: wrap;
    }
    .diag-summary.ok { background: #052e16; border: 1px solid #16a34a; color: #bbf7d0; }
    .diag-summary.warn { background: #451a03; border: 1px solid #d97706; color: #fde68a; }
    .diag-summary.error { background: #450a0a; border: 1px solid #dc2626; color: #fecaca; }
    .diag-list { display: flex; flex-direction: column; gap: 8px; margin-bottom: 12px; }
    .diag-card {
      background: var(--panel-alt);
      border: 1px solid var(--border);
      border-left: 4px solid var(--muted);
      border-radius: 8px;
      padding: 10px 12px;
      font-size: 0.82rem;
    }
    .diag-card.ok { border-left-color: var(--ok); }
    .diag-card.warn { border-left-color: var(--warn); }
    .diag-card.error { border-left-color: var(--err); }
    .diag-card-head { display: flex; justify-content: space-between; align-items: center; gap: 8px; margin-bottom: 4px; }
    .diag-solution {
      margin-top: 6px;
      padding: 6px 9px;
      background: #172554;
      border: 1px solid #1d4ed8;
      border-radius: 6px;
      color: #dbeafe;
      font-size: 0.78rem;
    }
    .audit-kpis {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(150px, 1fr));
      gap: 8px;
      margin-bottom: 12px;
    }
    .audit-kpi {
      background: var(--panel-alt);
      border: 1px solid var(--border);
      border-radius: 8px;
      padding: 8px 10px;
    }
    .audit-kpi .kpi-label { font-size: 0.71rem; color: var(--muted); text-transform: uppercase; letter-spacing: 0.03em; }
    .audit-kpi .kpi-val { font-size: 1rem; font-weight: 700; margin-top: 2px; }
    .audit-dictamen {
      background: var(--panel-alt);
      border: 1px solid #4c1d95;
      border-radius: 8px;
      padding: 10px 12px;
      margin-bottom: 12px;
      font-size: 0.83rem;
      line-height: 1.45;
    }
    .audit-pill {
      display: inline-block;
      padding: 2px 8px;
      border-radius: 999px;
      font-size: 0.7rem;
      font-weight: 700;
      text-transform: uppercase;
    }
    .audit-pill.alta, .audit-pill.error { background: #7f1d1d; color: #fecaca; }
    .audit-pill.media, .audit-pill.warn { background: #78350f; color: #fde68a; }
    .audit-pill.baja { background: #1e3a8a; color: #bfdbfe; }
    .audit-pill.ia { background: #5b21b6; color: #ede9fe; }
    .audit-pill.det { background: #0f766e; color: #ccfbf1; }
    .audit-pill.ok { background: #14532d; color: #bbf7d0; }
    .sug-list { display: flex; flex-direction: column; gap: 8px; margin-bottom: 12px; }
    .sug-card {
      background: var(--panel-alt);
      border: 1px solid var(--border);
      border-left: 4px solid #7c3aed;
      border-radius: 8px;
      padding: 10px 12px;
      font-size: 0.81rem;
    }
    .sug-card.alta { border-left-color: var(--err); }
    .sug-card.media { border-left-color: var(--warn); }
    .sug-card.baja { border-left-color: var(--accent); }
    .sug-head { display: flex; align-items: flex-start; gap: 8px; justify-content: space-between; flex-wrap: wrap; }
    .sug-ops { margin-top: 6px; padding: 5px 8px; background: var(--bg); border-radius: 5px; font-family: ui-monospace, SFMono-Regular, Menlo, monospace; font-size: 0.72rem; color: #93c5fd; word-break: break-word; }
    .audit-apply-banner {
      padding: 8px 11px;
      border-radius: 7px;
      margin-bottom: 10px;
      font-size: 0.82rem;
    }
    .audit-apply-banner.ok { background: #052e16; border: 1px solid #16a34a; color: #bbf7d0; }
    .audit-apply-banner.err { background: #450a0a; border: 1px solid #dc2626; color: #fecaca; }
    table.dcma-table { width: 100%; border-collapse: collapse; font-size: 0.76rem; margin-top: 6px; }
    table.dcma-table th, table.dcma-table td { border-bottom: 1px solid var(--border); padding: 5px 7px; text-align: left; vertical-align: top; }
    table.dcma-table th { color: var(--muted); font-weight: 600; }
    @media (max-width: 980px) {
      .prop-workspace { grid-template-columns: 1fr; }
      .prop-table-pane { border-right: none; border-bottom: 1px solid var(--border); max-height: 46vh; }
    }
    @media (max-width: 820px) {
      #inspectorView.active { grid-template-columns: 1fr; }
      aside { border-right: none; border-bottom: 1px solid var(--border); }
    }
  </style>
</head>
<body>
  <header>
    <div class="brand">
      <h1>MSProject_Gemini_Bridge</h1>
      <div class="tabs">
        <button id="tabChatBtn" class="tab-btn active" onclick="switchTab('chat')">💬 Chat en Lenguaje Natural</button>
        <button id="tabProposalBtn" class="tab-btn" onclick="switchTab('proposal')">📋 Propuesta BC3 → EE</button>
        <button id="tabInspectorBtn" class="tab-btn" onclick="switchTab('inspector')">🛠️ Inspector Técnico MCP</button>
      </div>
    </div>
    <div class="header-right">
      <select id="modelSelect" title="Modelo LLM (Gemini, OpenAI/ChatGPT, Claude u Ollama)" onchange="onModelSelectionChange()">
        <optgroup label="Google Gemini">
          <option value="gemini-3.6-flash">gemini-3.6-flash</option>
          <option value="gemini-3.8-flash">gemini-3.8-flash</option>
          <option value="gemini-3.5-flash-lite">gemini-3.5-flash-lite</option>
          <option value="gemini-2.5-flash-lite">gemini-2.5-flash-lite</option>
        </optgroup>
        <optgroup label="OpenAI (ChatGPT)">
          <option value="gpt-4.1">gpt-4.1</option>
          <option value="gpt-4.1-mini">gpt-4.1-mini</option>
          <option value="gpt-4o">gpt-4o</option>
          <option value="o4-mini">o4-mini</option>
        </optgroup>
        <optgroup label="Anthropic (Claude)">
          <option value="claude-sonnet-4-5">claude-sonnet-4-5</option>
          <option value="claude-haiku-4-5">claude-haiku-4-5</option>
          <option value="claude-3-7-sonnet-latest">claude-3-7-sonnet-latest</option>
          <option value="claude-3-5-sonnet-latest">claude-3-5-sonnet-latest</option>
        </optgroup>
        <optgroup label="Ollama (Local)">
          <option value="ollama:qwen2.5:14b">ollama:qwen2.5:14b</option>
          <option value="ollama:llama3.3">ollama:llama3.3</option>
          <option value="ollama:mistral-small">ollama:mistral-small</option>
        </optgroup>
      </select>
      <span id="keyStatusBadge" class="badge warn">LLM: verificando...</span>
      <label class="verbose-toggle" title="Muestra en tiempo real lo que el LLM está pensando, esperando y ejecutando en MCP">
        <input type="checkbox" id="verboseToggle" checked />
        <span>🔊 Verborrear LLM</span>
      </label>
      <button id="diagHeaderBtn" class="secondary" onclick="openDiagnosticsModal()" title="Comprobar conexión COM con MS Project, claves IA, Excel y .bc3">🩺 Diagnóstico</button>
      <button class="secondary" onclick="toggleConfigBanner()">🔑 Clave API</button>
      <button class="secondary" onclick="resetChat()">Nueva conversación</button>
      <span id="serverBadge" class="badge">MCP: conectando...</span>
    </div>
  </header>

  <section id="chatView">
    <div id="configBanner" class="config-banner hidden">
      <div class="config-banner-top">
        <div id="apiProviderHelp">
          <strong>Configura tus proveedores LLM</strong> (se guardará en <code>.env</code> solo en tu PC). Consigue clave Gemini en <code>aistudio.google.com/apikey</code>.
        </div>
        <div id="configProvidersRow" class="config-providers-row"></div>
      </div>
      <div class="config-form">
        <select id="apiProviderSelect" onchange="onApiProviderChange()" title="Proveedor LLM a configurar">
          <option value="gemini">Google Gemini</option>
          <option value="openai">OpenAI (ChatGPT)</option>
          <option value="anthropic">Anthropic (Claude)</option>
          <option value="ollama">Ollama (Local)</option>
        </select>
        <input id="apiKeyInput" type="password" placeholder="Pega aquí tu clave AIza..." size="30" />
        <input id="apiBaseUrlInput" type="text" placeholder="URL base opcional" size="26" style="display:none;" title="Endpoint compatible (ej: http://127.0.0.1:11434/v1 o proxy corporativo)" />
        <input id="apiCustomModelInput" type="text" placeholder="Modelo extra opcional (ej: gpt-5)" size="24" title="Añade un modelo personalizado al selector" />
        <button id="detectOllamaBtn" class="secondary" type="button" onclick="detectOllamaModels()" style="display:none;" title="Detectar modelos instalados en Ollama local">🔍 Detectar Ollama</button>
        <button class="primary" type="button" onclick="saveApiKey()">Guardar en .env</button>
      </div>
    </div>

    <div class="suggestions">
      <span style="font-size:0.78rem;color:var(--muted);font-weight:600;">Acciones rápidas:</span>
      <button class="chip-btn" onclick="useSuggestion('Hazme un resumen ejecutivo del estado del proyecto activo y dime qué tareas están en ruta crítica.')">📊 Estado y ruta crítica</button>
      <button class="chip-btn" onclick="useSuggestion('Analiza en profundidad la ruta crítica: cadena conductora, holguras, tareas casi críticas (menos de 5 días) y desviaciones respecto a la línea base.')">⛓️ Ruta crítica y holguras</button>
      <button class="chip-btn" onclick="useSuggestion('Genera el informe de evolución de producción mensual exportándolo a xlsx y dime cuál es el mes pico.')">📈 Producción mensual + Excel</button>
      <button class="chip-btn" onclick="useSuggestion('Consulta la carga de trabajo de los recursos y dime si hay alguno sobreasignado y en qué periodos.')">👷 Carga y sobreasignaciones</button>
      <button class="chip-btn" onclick="useSuggestion('Muéstrame los equipos asociados a las tareas del proyecto y a la ruta crítica, detallando tarifas y costes de cada equipo.')">🚜 Equipos asociados y costes</button>
      <button class="chip-btn" onclick="useSuggestion('Calcula en la hoja PBL la partida C301c1a con rendimiento 15 ud/día y prepara su creación en MS Project.')">🧱 Calcular partida + crear tarea</button>
      <button class="chip-btn" onclick="useSuggestion('Crea una tarea resumen llamada Capítulo Pruebas con una tarea normal Pruebas de carga (3 días), un hito final Hito: Puesta en marcha y vincula ambas.')">🏁 Crear resumen + hito</button>
      <button class="chip-btn" onclick="useSuggestion('Marca la tarea 2 como completada al 100% y cambia el vínculo entre las tareas 2 y 3 a tipo CC con 3 días de retardo.')">✅ Actualizar avance + vínculo CC</button>
      <button class="chip-btn" onclick="useSuggestion('Crea el recurso Retroexcavadora CAT a 65 EUR/h en el grupo Maquinaria y asígnalo a la tarea 3 con 1 unidad.')">🛠️ Crear y asignar equipo</button>
      <button class="chip-btn" onclick="useSuggestion('Explora los capítulos del presupuesto Excel BC3 y vuelca el subcapítulo 01.02 Demoliciones de la hoja PBL a Microsoft Project manteniendo su estructura e hito final.')">📥 Volcar capítulo BC3 → Project</button>
      <button class="chip-btn" onclick="useSuggestion('Condensa el capítulo 02.02.01 (Puente sobre el río Dílar) de la hoja PBL en Elementos de Ejecución por subcapítulos con cálculo paralelo (max) y muestra primero la vista previa.')">🧱 Condensar CBS → Elementos de Ejecución</button>
      <button class="chip-btn" onclick="useSuggestion('Crea una propuesta editable de Elementos de Ejecución desde el presupuesto actual (criterio subcapitulos_y_lotes, red constructiva) y muéstrame las observaciones cuestionables para revisarla antes de volcar a MS Project.')">📋 Proponer y revisar EE editables</button>
    </div>

    <div id="chatMessages" class="chat-messages">
      <div class="msg assistant">
        <div class="msg-meta">Asistente MS Project + Excel</div>
        <div class="msg-body">
          Hola. Estoy conectado a tu servidor MCP local (<strong>Microsoft Project</strong> + motor de cálculo <strong>Excel formualizer</strong>).<br/>
          Abre tu archivo <code>.mpp</code> en Microsoft Project y pídeme lo que necesites en lenguaje natural: informes de producción mensual, carga de recursos, cálculos presupuestarios o creación de tareas con confirmación previa.
        </div>
      </div>
    </div>

    <div class="chat-composer">
      <textarea id="chatInput" placeholder="Escribe tu instrucción en lenguaje natural (Enter para enviar, Shift+Enter para nueva línea)..."></textarea>
      <button id="sendBtn" class="primary" onclick="sendChatMessage()">Enviar</button>
    </div>
  </section>

  <section id="proposalView">
    <div class="prop-toolbar">
      <input id="bc3FileInput" type="file" accept=".bc3,.BC3,.xlsx,.XLSX,.xlsm,.XLSM,.zip,.txt" style="position:absolute;width:1px;height:1px;opacity:0;overflow:hidden;pointer-events:none;" onchange="uploadBc3File(event)" />
      <label for="bc3FileInput" class="secondary" style="display:inline-flex;align-items:center;cursor:pointer;margin:0;color:var(--text);">📂 Subir .bc3 / Excel</label>
      <input id="propRutaBc3" type="text" placeholder="Ruta .bc3/.xlsx/.xlsm o arrastra archivo aquí" style="width:250px;" />
      <input id="propHoja" type="text" value="PBL " list="propHojaList" placeholder="Hoja Excel" style="width:105px;" title="Hoja Excel si no se indica .bc3" />
      <datalist id="propHojaList"></datalist>
      <input id="propCapitulo" type="text" placeholder="Cap. opcional" style="width:90px;" title="Ej: 02.02.01" />
      <select id="propCriterio" title="Criterio de condensación">
        <option value="subcapitulos_y_lotes" selected>subcapitulos_y_lotes</option>
        <option value="subcapitulos">subcapitulos</option>
        <option value="lotes_subcontrata">lotes_subcontrata</option>
        <option value="sistemas_constructivos">sistemas_constructivos</option>
        <option value="zonificacion">zonificacion</option>
      </select>
      <select id="propModoRed" title="Modo de red">
        <option value="constructiva" selected>constructiva</option>
        <option value="secuencial">secuencial</option>
        <option value="ninguna">ninguna</option>
      </select>
      <label>Líneas <input id="propObjLineas" type="number" min="5" placeholder="auto" /></label>
      <label>Plazo (m) <input id="propPlazoMeses" type="number" min="1" step="0.5" placeholder="auto" /></label>
      <label title="Hamacas LOE, banco de rendimientos y cuadrillas automáticas"><input id="propCriterioIng" type="checkbox" checked /> Ing.</label>
      <select id="propBancoSelect" title="Banco corporativo de rendimientos, cuadrillas y tarifas" style="max-width:165px;">
        <option value="estandar_obra_civil">Estándar Ingeniería</option>
      </select>
      <button class="secondary" onclick="openCorporateBankModal()" title="Editar, importar o exportar bancos corporativos JSON/CSV">🏦 Banco Empresa</button>
      <button class="primary" onclick="generateProposal()">⚡ Generar Propuesta</button>
      <span style="flex:1;"></span>
      <select id="propSelect" onchange="selectActiveProposal(this.value)" title="Propuesta activa" style="min-width:130px;"></select>
      <button class="secondary" onclick="refreshProposalList(true)" title="Actualizar">🔄</button>
      <button id="propUndoBtn" class="secondary" onclick="undoProposalEdit()" disabled title="Deshacer último cambio">↩️ Deshacer</button>
    </div>

    <div class="prop-kpis">
      <div class="kpi-card"><div class="kpi-label">Propuesta / Versión</div><div id="kpiPropId" class="kpi-val">—</div></div>
      <div class="kpi-card"><div class="kpi-label">Partidas → EE (Ratio)</div><div id="kpiRatio" class="kpi-val">—</div></div>
      <div class="kpi-card"><div class="kpi-label">BAC c/CI · Cobertura</div><div id="kpiBac" class="kpi-val">—</div></div>
      <div class="kpi-card"><div class="kpi-label">Plazo Red</div><div id="kpiDur" class="kpi-val">—</div></div>
      <div class="kpi-card"><div class="kpi-label">Cuestionamientos</div><div id="kpiAlerts" class="kpi-val">—</div></div>
    </div>

    <div id="propAlertsBanner" class="prop-alerts hidden">
      <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;">
        <strong id="propAlertsTitle">Observaciones cuestionables</strong>
        <button class="mini-btn" onclick="togglePropAlertsBody()">Mostrar / ocultar</button>
      </div>
      <div id="propAlertsBody"></div>
    </div>

    <div class="prop-toolbar" style="background:var(--panel-alt);">
      <input id="propFilterText" type="text" placeholder="Filtrar código, nombre o partida..." style="width:200px;" oninput="renderProposalWorkspace()" />
      <select id="propFilterCap" onchange="applyProposalServerFilter()" style="min-width:110px;">
        <option value="">Todos los cap.</option>
      </select>
      <label><input id="propFilterOnlyAlerts" type="checkbox" onchange="renderProposalWorkspace()" /> Solo cuestionables</label>
      <label><input id="propFilterOnlyCritical" type="checkbox" onchange="renderProposalWorkspace()" /> 🔥 Solo críticas</label>
      <button class="secondary" onclick="mergeSelectedElements()">🔗 Fusionar seleccionados</button>
      <button class="secondary" onclick="promptCreateElement()">➕ Nuevo EE</button>
      <button class="secondary" onclick="openZoningModal()" title="Repartir elementos, capítulo u obra en tramos/frentes/fases con decalaje automático">🗺️ Zonificar / Tramos</button>
      <button class="secondary" onclick="regenerateProposalNetwork()">🕸️ Regenerar Red</button>
      <button id="resPropBtn" class="primary" style="background:#0f766e;" onclick="openProposalResourcesModal()" title="Inspeccionar/editar tarifas, capacidades y resolver sobreasignaciones de recursos (APU .bc3 + banco ingenieril)">👷 Recursos y Tarifas</button>
      <button id="auditPropBtn" class="primary" style="background:#7c3aed;" onclick="openProposalAuditModal()" title="Ejecutar auditoría DCMA-14 + dictamen IA Gemini + cambios aplicables en 1 clic">🤖 Auditar propuesta</button>
      <input id="xmlAuditFileInput" type="file" accept=".xml,.XML" style="display:none;" onchange="handleXmlAuditFile(event)" />
      <button id="auditXmlBtn" class="secondary" onclick="openXmlAuditPicker()" title="Auditar directamente un archivo Microsoft Project XML (.xml MSPDI) sin abrir MS Project">🔍 Auditar XML (.xml)</button>
      <button id="whatIfBtn" class="primary" style="background:#0369a1;" onclick="openWhatIfModal()" title="Clonar escenarios What-If y comparar plazo, ruta crítica, Curva S y DCMA-14 lado a lado">🔀 Escenarios What-If</button>
      <button id="riskMcBtn" class="primary" style="background:#b45309;" onclick="openRiskModal()" title="Simulación cuantitativa de riesgo Monte Carlo / Beta-PERT (P50 / P80 / P90 de plazo y coste + Tornado de sensibilidad)">🎲 Riesgo Monte Carlo</button>
      <span style="flex:1;"></span>
      <button class="approve" onclick="openDumpProposalModal()">🚀 Volcar a MS Project...</button>
    </div>

    <div class="prop-status-bar">
      <span id="propStatusMsg" style="color:var(--muted);">Sube un archivo .bc3 o Excel Presto (.xlsx/.xlsm), arrastra un .xml para auditarlo o pulsa "Generar Propuesta".</span>
      <span id="propPaginationInfo" style="color:var(--muted);"></span>
    </div>

    <div class="prop-workspace">
      <div class="prop-table-pane">
        <div class="prop-view-bar">
          <div class="view-pill-group" role="tablist" aria-label="Vista de propuesta">
            <button id="viewPillTable" class="view-pill active" onclick="setProposalViewMode('table')" title="Tabla editable de Elementos de Ejecución">📋 Tabla EE</button>
            <button id="viewPillGantt" class="view-pill" onclick="setProposalViewMode('gantt')" title="Mini-Gantt CPM interactivo con ruta crítica y holguras">📊 Mini-Gantt CPM</button>
            <button id="viewPillScurve" class="view-pill" onclick="setProposalViewMode('scurve')" title="Curva S mensual e histograma de producción">📈 Curva S Mensual</button>
            <button id="viewPillSplit" class="view-pill" onclick="setProposalViewMode('split')" title="Vista combinada Mini-Gantt + Curva S">🪟 Gantt + Curva S</button>
          </div>
          <span style="flex:1;"></span>
          <div id="propVizControls" class="prop-viz-controls">
            <label id="ganttSlackWrap" style="display:none;"><input id="ganttShowSlack" type="checkbox" checked onchange="renderProposalWorkspace()" /> 📏 Holguras</label>
            <select id="ganttSortOrder" style="display:none;" onchange="renderProposalWorkspace()" title="Orden de filas del Gantt">
              <option value="orden">Orden EDT</option>
              <option value="es">Orden Inicio (ES)</option>
            </select>
            <select id="ganttZoom" style="display:none;" onchange="renderProposalWorkspace()" title="Zoom temporal del Gantt">
              <option value="1">Zoom 100%</option>
              <option value="1.6">Zoom 160%</option>
              <option value="2.4">Zoom 240%</option>
            </select>
            <label title="Fecha de inicio de referencia para estimar calendario"><span style="font-size:0.78rem;">📅</span> <input id="propRefStartDate" type="date" value="2027-01-11" onchange="onRefStartDateChange()" style="width:124px;" /></label>
            <button id="propCalBtn" class="mini-btn" onclick="openCalendarModal()" title="Configurar calendario laboral real de obra (festivos España / CCAA / convenio / verano)">🗓️ Estándar</button>
            <button class="mini-btn" onclick="exportProposalScheduleCsv()" title="Exportar cronograma CPM y Curva S mensual a CSV (Excel)">📥 CSV</button>
            <button class="mini-btn" onclick="exportProposalMspdiXml()" title="Descargar archivo XML nativo para abrir directamente en Microsoft Project">📥 MS Project (.xml)</button>
            <button class="mini-btn" onclick="exportProposalDashboardHtml()" title="Descargar informe ejecutivo HTML interactivo 100% offline">📄 Dashboard (.html)</button>
          </div>
        </div>

        <div id="propTableWrap">
          <table class="prop-table">
            <thead>
              <tr>
                <th style="width:26px;"><input id="propCheckAll" type="checkbox" onchange="toggleAllProposalRows(this.checked)" /></th>
                <th>Código</th>
                <th>Cap.</th>
                <th>Nombre</th>
                <th>Part.</th>
                <th>Rel.</th>
                <th>Dur (d)</th>
                <th>BAC (EUR)</th>
                <th>Pred.</th>
                <th>Acciones</th>
              </tr>
            </thead>
            <tbody id="propTableBody">
              <tr><td colspan="10" style="color:var(--muted);padding:18px;text-align:center;">Sin propuesta cargada todavía.</td></tr>
            </tbody>
          </table>
        </div>

        <div id="propGanttWrap" style="display:none;"></div>
        <div id="propSCurveWrap" style="display:none;"></div>
      </div>

      <div id="propDetailPane" class="prop-detail-pane">
        <div class="prop-box">
          <h3>Detalle y edición del Elemento</h3>
          <p style="margin:0;color:var(--muted);font-size:0.82rem;">Pulsa <strong>🔎 Detalle</strong> en una fila para inspeccionar su justificación ingenieril, contrafactual MAX vs SUM y editar partidas o cuadrillas.</p>
        </div>
      </div>
    </div>
  </section>

  <div id="dumpModal" class="modal-backdrop">
    <div class="modal-card">
      <h3>Confirmación HITL: Volcar propuesta a Microsoft Project</h3>
      <p id="dumpPreviewSummary" style="font-size:0.86rem;color:#fef3c7;margin:0 0 10px;"></p>
      <div class="prop-form-grid" style="margin-bottom:10px;">
        <label>Fecha inicio (ISO opcional)<input id="dumpFechaInicio" type="text" placeholder="Ej: 2027-01-11" /></label>
        <label>Tarea resumen padre ID<input id="dumpParentId" type="number" placeholder="Raíz" /></label>
        <label>Predecesora ID global<input id="dumpPredId" type="number" placeholder="Ninguna" /></label>
        <label>Tipo vínculo global<select id="dumpTipoVinculo"><option value="FC">FC</option><option value="CC">CC</option><option value="FF">FF</option><option value="CF">CF</option></select></label>
        <label style="flex-direction:row;align-items:center;gap:6px;grid-column:1 / -1;color:var(--text);">
          <input id="dumpAsignarRecursos" type="checkbox" checked style="width:auto;" />
          <span>Asignar recursos, maquinaria y cuadrillas automáticamente</span>
        </label>
        <label style="grid-column:1 / -1;">Modo de coste de recursos
          <select id="dumpModoCosteRecursos">
            <option value="conciliar_bac" selected>Conciliar 100% BAC (Tarifas + Coste Fijo residual)</option>
            <option value="solo_horas">Solo horas/unidades (Tarifa 0 €, Coste = BAC)</option>
            <option value="coste_recursos">Coste puro por tarifas (Coste Fijo = 0 €)</option>
          </select>
        </label>
      </div>
      <div style="display:flex;gap:8px;flex-wrap:wrap;margin-bottom:10px;">
        <button class="secondary" onclick="refreshDumpPreview()">🔄 Recalcular vista previa</button>
        <button id="confirmDumpBtn" class="approve" onclick="confirmDumpProposal()" disabled>✅ Confirmar y Volcar en Microsoft Project</button>
        <button class="danger" onclick="closeDumpProposalModal()">Cancelar</button>
      </div>
      <details>
        <summary style="cursor:pointer;color:var(--accent);font-size:0.8rem;">Ver JSON técnico de vista previa</summary>
        <pre id="dumpPreviewJson">{}</pre>
      </details>
      <div id="dumpResultMsg" style="margin-top:10px;font-size:0.84rem;"></div>
    </div>
  </div>

  <div id="resourcesModal" class="modal-backdrop">
    <div class="modal-card wide">
      <div style="display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:10px;">
        <h3 style="margin:0;color:#5eead4;">👷 Planificación de Recursos, Tarifas y Sobreasignaciones</h3>
        <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap;">
          <button id="resUndoBtn" class="secondary" onclick="undoFromResourcesModal()" disabled>↩️ Deshacer</button>
          <button class="danger" onclick="closeProposalResourcesModal()">Cerrar</button>
        </div>
      </div>

      <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:flex-end;background:var(--panel-alt);border:1px solid var(--border);border-radius:8px;padding:10px;margin-bottom:10px;font-size:0.78rem;">
        <label style="display:flex;flex-direction:column;gap:3px;color:var(--muted);">Modo recursos
          <select id="resModoRecursos" style="background:var(--bg);color:var(--text);border:1px solid var(--border);border-radius:5px;padding:5px 7px;">
            <option value="auto">Automático (APU .bc3 + Banco cuadrillas)</option>
            <option value="banco_cuadrillas">Banco ingenieril de cuadrillas</option>
            <option value="apu_bc3">Solo APU nativo .bc3</option>
          </select>
        </label>
        <label style="display:flex;flex-direction:column;gap:3px;color:var(--muted);">Modo coste MS Project
          <select id="resModoCoste" style="background:var(--bg);color:var(--text);border:1px solid var(--border);border-radius:5px;padding:5px 7px;">
            <option value="conciliar_bac">Conciliar 100% BAC (Tarifas + Fijo)</option>
            <option value="solo_horas">Solo horas/unidades (Tarifa 0 €)</option>
            <option value="coste_recursos">Coste puro por tarifas</option>
          </select>
        </label>
        <label style="display:inline-flex;align-items:center;gap:4px;padding-bottom:6px;cursor:pointer;"><input id="resIncMO" type="checkbox" checked /> Mano de obra</label>
        <label style="display:inline-flex;align-items:center;gap:4px;padding-bottom:6px;cursor:pointer;"><input id="resIncMaq" type="checkbox" checked /> Maquinaria</label>
        <label style="display:inline-flex;align-items:center;gap:4px;padding-bottom:6px;cursor:pointer;"><input id="resIncMat" type="checkbox" /> Materiales APU</label>
        <label style="display:flex;flex-direction:column;gap:3px;color:var(--muted);">Factor tarifa
          <input id="resFactorTarifa" type="number" step="0.05" min="0.05" value="1.0" style="width:72px;background:var(--bg);color:var(--text);border:1px solid var(--border);border-radius:5px;padding:5px 6px;" />
        </label>
        <button class="primary" onclick="applyResourceOptions()">🔄 Aplicar opciones</button>
      </div>

      <div id="resStatusBanner" class="audit-apply-banner ok" style="display:none;"></div>
      <div id="resKpisBox" class="audit-kpis"></div>

      <div id="resOverallocBox" class="diag-card error" style="display:none;margin-bottom:10px;">
        <div class="diag-card-head">
          <strong id="resOverallocTitle">⚠️ Sobreasignaciones detectadas</strong>
          <div style="display:flex;gap:6px;flex-wrap:wrap;">
            <button class="secondary" style="padding:4px 9px;font-size:0.76rem;" onclick="resolveResourceOveralloc('ajustar_capacidad_al_pico')">📈 Ajustar capacidad máxima al pico</button>
            <button class="primary" style="padding:4px 9px;font-size:0.76rem;background:#b45309;" onclick="resolveResourceOveralloc('nivelar_sobreasignaciones')">⚖️ Nivelar frentes concurrentes (FC)</button>
          </div>
        </div>
        <div id="resOverallocList" style="font-size:0.78rem;color:#fecaca;"></div>
      </div>

      <div id="resRcpspPanel" style="background:var(--panel-alt);border:1px solid var(--border);border-radius:8px;padding:10px;margin-bottom:10px;font-size:0.78rem;">
        <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:flex-end;">
          <strong style="font-size:0.82rem;color:#7dd3fc;align-self:center;margin-right:4px;">⚡ Nivelación RCPSP (límite duro)</strong>
          <label style="display:flex;flex-direction:column;gap:2px;color:var(--muted);">Regla prioridad
            <select id="resRcpspRule" style="background:var(--bg);color:var(--text);border:1px solid var(--border);border-radius:5px;padding:4px 6px;">
              <option value="auto_optima" selected>Auto óptima (5 reglas)</option>
              <option value="holgura_minima">Holgura mínima (MINSLK)</option>
              <option value="fin_temprano">Fin temprano (EFT)</option>
              <option value="mayor_trabajo">Mayor carga/trabajo (GRPW)</option>
              <option value="mayor_bac">Mayor BAC (MAXBAC)</option>
              <option value="orden_edt">Orden EDT (FCFS)</option>
            </select>
          </label>
          <label style="display:flex;flex-direction:column;gap:2px;color:var(--muted);">Esquema
            <select id="resRcpspScheme" style="background:var(--bg);color:var(--text);border:1px solid var(--border);border-radius:5px;padding:4px 6px;">
              <option value="auto" selected>Auto (SSGS + PSGS)</option>
              <option value="serial">Serial (SSGS)</option>
              <option value="paralelo">Paralelo (PSGS)</option>
            </select>
          </label>
          <label style="display:inline-flex;align-items:center;gap:4px;padding-bottom:5px;cursor:pointer;" title="Ajusta automáticamente los EEs cuya demanda individual ya supera la capacidad máxima">
            <input id="resRcpspCapCrews" type="checkbox" checked /> Ajustar EE &gt; Cap. máx.
          </label>
          <label style="display:inline-flex;align-items:center;gap:4px;padding-bottom:5px;cursor:pointer;" title="Evita serializar hamacas transversales de Seguridad y Salud / Soporte LOE">
            <input id="resRcpspExclLoe" type="checkbox" checked /> Excluir hamacas LOE
          </label>
          <span style="flex:1;"></span>
          <button class="secondary" style="padding:5px 9px;font-size:0.76rem;" onclick="runRcpspLeveling('simular_rcpsp')">🔍 Simular impacto RCPSP</button>
          <button class="primary" style="padding:5px 9px;font-size:0.76rem;background:#0369a1;" onclick="runRcpspLeveling('nivelar_rcpsp')">⚡ Nivelar RCPSP (tope duro)</button>
        </div>
      </div>
      <div id="resRcpspReportBox" style="display:none;margin-bottom:10px;"></div>

      <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:6px;">
        <strong style="font-size:0.86rem;">Hoja de Recursos editable</strong>
        <button class="approve" style="padding:6px 12px;font-size:0.8rem;" onclick="saveResourceOverrides()">💾 Guardar tarifas y capacidades</button>
      </div>
      <div style="max-height:260px;overflow:auto;border:1px solid var(--border);border-radius:7px;margin-bottom:10px;">
        <table class="dcma-table" style="margin-top:0;">
          <thead>
            <tr>
              <th>Act.</th>
              <th>Recurso</th>
              <th>Grupo / Tipo</th>
              <th>Origen</th>
              <th>Tarifa (€)</th>
              <th>Cap. Máx. (ud)</th>
              <th>Pico (ud)</th>
              <th>Horas / Cant.</th>
              <th>Coste (€)</th>
              <th>EEs</th>
            </tr>
          </thead>
          <tbody id="resCatalogBody"></tbody>
        </table>
      </div>

      <details>
        <summary style="cursor:pointer;color:var(--accent);font-size:0.82rem;">Ver conciliación Tarifas + Coste Fijo = BAC por Elemento</summary>
        <div id="resEeBreakdown" style="max-height:210px;overflow:auto;margin-top:6px;"></div>
      </details>
    </div>
  </div>

  <div id="diagModal" class="modal-backdrop">
    <div class="modal-card">
      <h3 style="color:var(--accent);">🩺 Diagnóstico de entorno Windows y runtime</h3>
      <div id="diagSummaryBox" class="diag-summary warn">Comprobando entorno...</div>
      <div id="diagChecksList" class="diag-list"></div>
      <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;">
        <button class="primary" onclick="runEnvironmentDiagnostics()">🔄 Volver a comprobar</button>
        <button class="secondary" onclick="copyDiagnosticsReport()">📋 Copiar diagnóstico</button>
        <span id="diagCopyStatus" style="font-size:0.78rem;color:var(--muted);"></span>
        <span style="flex:1;"></span>
        <button class="danger" onclick="closeDiagnosticsModal()">Cerrar</button>
      </div>
    </div>
  </div>

  <div id="auditModal" class="modal-backdrop">
    <div class="modal-card wide">
      <div style="display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:10px;">
        <h3 style="margin:0;color:#ddd6fe;">🤖 Auditoría automática de propuesta (DCMA-14 + IA)</h3>
        <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap;">
          <label style="font-size:0.8rem;color:var(--muted);display:inline-flex;align-items:center;gap:5px;cursor:pointer;">
            <input id="auditUseAiChk" type="checkbox" checked /> Incluir crítica con IA Gemini
          </label>
          <button class="secondary" onclick="runProposalAudit()">🔄 Re-auditar</button>
          <button id="auditUndoBtn" class="secondary" onclick="undoFromAuditModal()" disabled>↩️ Deshacer último cambio</button>
          <button class="danger" onclick="closeProposalAuditModal()">Cerrar</button>
        </div>
      </div>
      <div id="auditApplyResult" class="audit-apply-banner ok" style="display:none;"></div>
      <div id="auditKpisBox" class="audit-kpis"></div>
      <div id="auditDictamenBox" class="audit-dictamen">Pulsa "Re-auditar" para analizar la propuesta activa.</div>
      <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin:10px 0 8px;">
        <strong id="auditSugHeader" style="font-size:0.88rem;color:#e2e8f0;">⚡ Cambios sugeridos aplicables en 1 clic</strong>
        <button id="auditApplySelectedBtn" class="approve" onclick="applySelectedAuditSuggestions()" disabled>✅ Aplicar seleccionadas</button>
      </div>
      <div id="auditSuggestionsList" class="sug-list"></div>
      <details style="margin-top:8px;">
        <summary style="cursor:pointer;color:var(--accent);font-size:0.82rem;">Ver indicadores DCMA-14 y hallazgos constructivos</summary>
        <div id="auditDcmaDetails" style="margin-top:8px;"></div>
      </details>
    </div>
  </div>

  <div id="xmlAuditModal" class="modal-backdrop">
    <div class="modal-card wide">
      <div style="display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:10px;">
        <h3 style="margin:0;color:#7dd3fc;">🔍 Auditoría directa de MS Project XML (MSPDI sin COM)</h3>
        <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap;">
          <label style="font-size:0.8rem;color:var(--muted);display:inline-flex;align-items:center;gap:5px;cursor:pointer;">
            <input id="xmlAuditUseAiChk" type="checkbox" checked /> Incluir crítica con IA Gemini
          </label>
          <button class="secondary" onclick="triggerXmlAuditFileDialog()">📂 Elegir otro .xml</button>
          <button id="xmlAuditRerunBtn" class="secondary" onclick="rerunLastXmlAudit()" disabled>🔄 Re-auditar</button>
          <button class="danger" onclick="closeXmlAuditModal()">Cerrar</button>
        </div>
      </div>
      <div id="xmlAuditStatusBanner" class="audit-apply-banner ok" style="display:none;"></div>
      <div id="xmlAuditKpisBox" class="audit-kpis"></div>
      <div id="xmlAuditDictamenBox" class="audit-dictamen">Selecciona o arrastra un archivo <code>.xml</code> (MSPDI) para auditar su red DCMA-14, ruta crítica, recursos y Curva S sin abrir Microsoft Project.</div>
      <div id="xmlAuditSCurveBox" style="margin-top:10px;"></div>
      <details open style="margin-top:10px;">
        <summary style="cursor:pointer;color:var(--accent);font-size:0.82rem;">Indicadores DCMA-14, hallazgos y recomendaciones</summary>
        <div id="xmlAuditDcmaDetails" style="margin-top:8px;"></div>
      </details>
      <details style="margin-top:8px;">
        <summary style="cursor:pointer;color:var(--accent);font-size:0.82rem;">Ver ruta crítica y principales recursos del XML</summary>
        <div id="xmlAuditExtraDetails" style="margin-top:8px;"></div>
      </details>
    </div>
  </div>

  <div id="calendarModal" class="modal-backdrop">
    <div class="modal-card">
      <div style="display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:10px;">
        <h3 style="margin:0;color:#7dd3fc;">🗓️ Calendario laboral real de obra</h3>
        <button class="danger" onclick="closeCalendarModal()">Cerrar</button>
      </div>
      <div class="prop-form-grid" style="margin-bottom:10px;">
        <label style="grid-column:1 / -1;">Perfil de festivos (España / CCAA)
          <select id="calPerfilSelect">
            <option value="estandar_sin_festivos">Estándar L-V 8h (sin festivos)</option>
          </select>
        </label>
        <label style="grid-column:1 / -1;">Jornada de verano
          <select id="calVeranoSelect">
            <option value="ninguna">Sin jornada especial (8h partida L-V todo el año)</option>
            <option value="continua_8h">Continua 8h (1 jul – 31 ago: 08:00–16:00)</option>
            <option value="intensiva_7h">Intensiva 7h (15 jul – 31 ago: 08:00–15:00)</option>
          </select>
        </label>
        <label style="flex-direction:row;align-items:center;gap:6px;grid-column:1 / -1;color:var(--text);">
          <input id="calConvenioChk" type="checkbox" style="width:auto;" />
          <span>Incluir puentes de convenio construcción (24 dic y 31 dic)</span>
        </label>
        <label style="flex-direction:row;align-items:center;gap:6px;grid-column:1 / -1;color:var(--text);">
          <input id="calTrasladoDomChk" type="checkbox" checked style="width:auto;" />
          <span>Trasladar festivos en domingo al lunes siguiente</span>
        </label>
        <label style="grid-column:1 / -1;">Festivos locales extra (uno por línea o comas: <code>MM-DD:Nombre</code> o <code>YYYY-MM-DD:Nombre</code>)
          <textarea id="calExtrasInput" rows="3" placeholder="05-15:San Isidro&#10;2027-09-09:Fiesta local" style="background:var(--bg);color:var(--text);border:1px solid var(--border);border-radius:6px;padding:6px 8px;font-family:inherit;font-size:0.8rem;"></textarea>
        </label>
      </div>
      <div id="calPreviewBox" style="background:var(--panel-alt);border:1px solid var(--border);border-radius:8px;padding:10px;font-size:0.8rem;margin-bottom:10px;">
        Selecciona el perfil y pulsa <strong>Aplicar calendario</strong> para descontar festivos en el Mini-Gantt, Dashboard y <code>&lt;Exceptions&gt;</code> del XML MSPDI.
      </div>
      <div id="calStatusMsg" style="font-size:0.8rem;margin-bottom:8px;"></div>
      <div style="display:flex;gap:8px;flex-wrap:wrap;">
        <button class="approve" onclick="saveProposalCalendar()">✅ Aplicar calendario a la propuesta</button>
        <button class="danger" onclick="closeCalendarModal()">Cancelar</button>
      </div>
    </div>
  </div>

  <div id="whatIfModal" class="modal-backdrop">
    <div class="modal-card wide">
      <div style="display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:10px;">
        <h3 style="margin:0;color:#7dd3fc;">🔀 Escenarios What-If y Comparativa lado a lado</h3>
        <button class="danger" onclick="closeWhatIfModal()">Cerrar</button>
      </div>

      <div style="background:var(--panel-alt);border:1px solid var(--border);border-radius:8px;padding:10px;margin-bottom:10px;">
        <strong style="font-size:0.84rem;display:block;margin-bottom:6px;">1) Clonar propuesta activa como nuevo escenario</strong>
        <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:flex-end;font-size:0.78rem;">
          <label style="display:flex;flex-direction:column;gap:3px;color:var(--muted);">Preset rápido
            <select id="wiPresetSelect" onchange="applyWhatIfPreset()" style="background:var(--bg);color:var(--text);border:1px solid var(--border);border-radius:5px;padding:5px 7px;">
              <option value="copia">Copia exacta editable</option>
              <option value="eq15">Acelerado +50% cuadrillas (x1.5)</option>
              <option value="eq20">Intensivo x2 cuadrillas (x2.0)</option>
              <option value="turnos2">Doble turno (2 turnos/día)</option>
              <option value="plazo">Ajustar a plazo objetivo (meses)</option>
            </select>
          </label>
          <label style="display:flex;flex-direction:column;gap:3px;color:var(--muted);">Etiqueta
            <input id="wiEtiquetaInput" type="text" placeholder="Ej: Acelerado +50%" style="width:170px;background:var(--bg);color:var(--text);border:1px solid var(--border);border-radius:5px;padding:5px 7px;" />
          </label>
          <label style="display:flex;flex-direction:column;gap:3px;color:var(--muted);">Factor equipos
            <input id="wiFactorEqInput" type="number" step="0.1" min="0.2" value="1.0" style="width:80px;background:var(--bg);color:var(--text);border:1px solid var(--border);border-radius:5px;padding:5px 7px;" />
          </label>
          <label style="display:flex;flex-direction:column;gap:3px;color:var(--muted);">Turnos/día
            <input id="wiTurnosInput" type="number" step="0.5" min="1" max="3" placeholder="actual" style="width:74px;background:var(--bg);color:var(--text);border:1px solid var(--border);border-radius:5px;padding:5px 7px;" />
          </label>
          <label style="display:flex;flex-direction:column;gap:3px;color:var(--muted);">Plazo (m)
            <input id="wiPlazoInput" type="number" step="0.5" min="1" placeholder="auto" style="width:74px;background:var(--bg);color:var(--text);border:1px solid var(--border);border-radius:5px;padding:5px 7px;" />
          </label>
          <label style="display:flex;flex-direction:column;gap:3px;color:var(--muted);">Modo red
            <select id="wiModoRedSelect" style="background:var(--bg);color:var(--text);border:1px solid var(--border);border-radius:5px;padding:5px 7px;">
              <option value="">(sin cambio)</option>
              <option value="constructiva">constructiva</option>
              <option value="secuencial">secuencial</option>
              <option value="ninguna">ninguna</option>
            </select>
          </label>
          <button class="approve" onclick="cloneWhatIfScenario()">➕ Crear clon What-If</button>
        </div>
        <div id="wiCloneStatus" style="font-size:0.78rem;margin-top:6px;"></div>
      </div>

      <div style="background:var(--panel-alt);border:1px solid var(--border);border-radius:8px;padding:10px;margin-bottom:10px;">
        <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;font-size:0.8rem;">
          <strong>2) Comparar:</strong>
          <label>Base <select id="wiBaseSelect" style="background:var(--bg);color:var(--text);border:1px solid var(--border);border-radius:5px;padding:4px 7px;"></select></label>
          <span>vs.</span>
          <label>Comparada <select id="wiCompSelect" style="background:var(--bg);color:var(--text);border:1px solid var(--border);border-radius:5px;padding:4px 7px;"></select></label>
          <button class="primary" onclick="runWhatIfComparison()">🔄 Comparar</button>
          <button class="secondary" onclick="activateComparedScenario()">🎯 Activar comparada</button>
          <button class="secondary" onclick="exportComparativeDashboardHtml()">📄 Dashboard Comparativo (.html)</button>
        </div>
      </div>

      <div id="wiKpisBox" class="audit-kpis"></div>
      <div id="wiChartBox" class="scurve-chart-box" style="display:none;"></div>
      <div style="max-height:220px;overflow:auto;">
        <table class="prop-table">
          <thead>
            <tr>
              <th>Código</th>
              <th>Actividad</th>
              <th>Base (d)</th>
              <th>Comp. (d)</th>
              <th>Δ (d)</th>
              <th>Crítica</th>
              <th>Δ BAC (€)</th>
            </tr>
          </thead>
          <tbody id="wiDiffBody">
            <tr><td colspan="7" style="color:var(--muted);text-align:center;padding:12px;">Crea un clon o elige dos propuestas y pulsa "Comparar".</td></tr>
          </tbody>
        </table>
      </div>
    </div>
  </div>

  <div id="riskModal" class="modal-backdrop">
    <div class="modal-card wide">
      <div style="display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:10px;">
        <h3 style="margin:0;color:#fbbf24;">🎲 Simulación de Riesgo Monte Carlo / Beta-PERT (Plazo y Coste)</h3>
        <button class="danger" onclick="closeRiskModal()">Cerrar</button>
      </div>

      <div style="background:var(--panel-alt);border:1px solid var(--border);border-radius:8px;padding:10px;margin-bottom:10px;">
        <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:flex-end;font-size:0.78rem;">
          <label style="display:flex;flex-direction:column;gap:3px;color:var(--muted);">Perfil incertidumbre
            <select id="riskPerfilSelect" style="background:var(--bg);color:var(--text);border:1px solid var(--border);border-radius:5px;padding:5px 7px;">
              <option value="bajo">Bajo (definida / repetitiva)</option>
              <option value="medio" selected>Medio (obra civil estándar)</option>
              <option value="alto">Alto (subterránea / serv. afectados)</option>
              <option value="personalizado">Personalizado</option>
            </select>
          </label>
          <label style="display:flex;flex-direction:column;gap:3px;color:var(--muted);">Distribución
            <select id="riskDistSelect" style="background:var(--bg);color:var(--text);border:1px solid var(--border);border-radius:5px;padding:5px 7px;">
              <option value="pert" selected>Beta-PERT</option>
              <option value="triangular">Triangular</option>
            </select>
          </label>
          <label style="display:flex;flex-direction:column;gap:3px;color:var(--muted);">Iteraciones
            <select id="riskIterSelect" style="background:var(--bg);color:var(--text);border:1px solid var(--border);border-radius:5px;padding:5px 7px;">
              <option value="1000">1.000</option>
              <option value="2000" selected>2.000</option>
              <option value="5000">5.000</option>
            </select>
          </label>
          <label style="display:flex;flex-direction:column;gap:3px;color:var(--muted);">Elasticidad T→€
            <input id="riskElastInput" type="number" step="0.05" min="0" max="1" value="0.35" style="width:72px;background:var(--bg);color:var(--text);border:1px solid var(--border);border-radius:5px;padding:5px 6px;" />
          </label>
          <label style="display:flex;flex-direction:column;gap:3px;color:var(--muted);">CI extra (€/d)
            <input id="riskCiExtraInput" type="number" step="100" min="0" value="0" style="width:86px;background:var(--bg);color:var(--text);border:1px solid var(--border);border-radius:5px;padding:5px 6px;" />
          </label>
          <label style="display:flex;flex-direction:column;gap:3px;color:var(--muted);">Fecha objetivo
            <input id="riskFechaObjInput" type="date" style="width:128px;background:var(--bg);color:var(--text);border:1px solid var(--border);border-radius:5px;padding:4px 6px;" />
          </label>
          <label style="display:flex;flex-direction:column;gap:3px;color:var(--muted);">Presup. objetivo (€)
            <input id="riskPresObjInput" type="number" step="1000" min="0" placeholder="auto" style="width:110px;background:var(--bg);color:var(--text);border:1px solid var(--border);border-radius:5px;padding:5px 6px;" />
          </label>
        </div>
        <div style="display:flex;gap:12px;flex-wrap:wrap;align-items:center;margin-top:8px;font-size:0.78rem;">
          <label style="display:inline-flex;align-items:center;gap:4px;cursor:pointer;"><input id="riskModularChk" type="checkbox" checked /> Modular por oficio</label>
          <label style="display:inline-flex;align-items:center;gap:4px;cursor:pointer;"><input id="riskExcluirLoeChk" type="checkbox" checked /> Hamacas LOE dependientes</label>
          <span style="flex:1;"></span>
          <button class="primary" style="background:#b45309;" onclick="runRiskSimulation(false)">🎲 Simular Monte Carlo</button>
          <button class="approve" onclick="saveRiskConfigAndSimulate()">💾 Guardar config + overrides PERT</button>
          <button class="secondary" onclick="exportRiskCsv()">📥 CSV Riesgo</button>
        </div>
        <div id="riskStatusMsg" style="font-size:0.78rem;margin-top:6px;"></div>
      </div>

      <div id="riskKpisBox" class="audit-kpis"></div>

      <div style="display:flex;gap:6px;flex-wrap:wrap;margin:10px 0 6px;">
        <button id="riskTab_plazo" class="view-pill active" onclick="setRiskChartMode('plazo')">📊 Histograma + Curva S Plazo</button>
        <button id="riskTab_coste" class="view-pill" onclick="setRiskChartMode('coste')">💶 Histograma + Curva S Coste</button>
        <button id="riskTab_tornado" class="view-pill" onclick="setRiskChartMode('tornado')">🌪️ Tornado Sensibilidad</button>
      </div>
      <div id="riskChartBox" class="scurve-chart-box" style="margin-bottom:10px;"></div>

      <div id="riskRecsBox" style="background:var(--panel-alt);border:1px solid var(--border);border-radius:8px;padding:10px;font-size:0.79rem;margin-bottom:10px;"></div>

      <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:6px;">
        <strong style="font-size:0.84rem;">Estimaciones PERT de 3 puntos por Elemento (días laborables)</strong>
        <button class="secondary" style="padding:4px 9px;font-size:0.76rem;" onclick="clearRiskOverrides()">🧹 Limpiar overrides</button>
      </div>
      <div style="max-height:230px;overflow:auto;border:1px solid var(--border);border-radius:7px;">
        <table class="prop-table">
          <thead>
            <tr>
              <th>Código</th>
              <th>Elemento</th>
              <th style="text-align:right;">Base (d)</th>
              <th>Opt (d)</th>
              <th>M.Prob (d)</th>
              <th>Pes (d)</th>
              <th style="text-align:right;">CI %</th>
              <th style="text-align:right;">ρ Plazo</th>
              <th style="text-align:right;">ρ Coste</th>
              <th>Tipo</th>
            </tr>
          </thead>
          <tbody id="riskPertBody">
            <tr><td colspan="10" style="color:var(--muted);text-align:center;padding:12px;">Pulsa "Simular Monte Carlo" para calcular percentiles y Tornado.</td></tr>
          </tbody>
        </table>
      </div>
    </div>
  </div>

  <div id="corporateBankModal" class="modal-backdrop">
    <div class="modal-card wide">
      <div style="display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:10px;">
        <h3 style="margin:0;color:#7dd3fc;">🏦 Banco Corporativo de Rendimientos, Cuadrillas y Tarifas</h3>
        <button class="danger" onclick="closeCorporateBankModal()">Cerrar</button>
      </div>
      <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;background:var(--panel-alt);border:1px solid var(--border);border-radius:8px;padding:10px;margin-bottom:10px;font-size:0.78rem;">
        <select id="bankModalSelect" onchange="loadCorporateBankDetail(this.value)" style="background:var(--bg);color:var(--text);border:1px solid var(--border);border-radius:5px;padding:5px 8px;min-width:220px;"></select>
        <button class="secondary" onclick="setActiveDefaultCorporateBank()">⭐ Fijar por defecto</button>
        <button class="primary" onclick="applyCorporateBankToActiveProposal()">⚡ Aplicar a propuesta activa</button>
        <button class="secondary" onclick="exportCorporateBank('json')">📥 JSON</button>
        <button class="secondary" onclick="exportCorporateBank('csv')">📥 CSV</button>
        <input id="bankImportFileInput" type="file" accept=".json,.csv,.txt" style="display:none;" onchange="handleImportCorporateBankFile(event)" />
        <button class="secondary" onclick="document.getElementById('bankImportFileInput').click()">📂 Importar</button>
        <button id="bankDeleteBtn" class="danger" onclick="deleteSelectedCorporateBank()" disabled>🗑️ Eliminar</button>
      </div>
      <div class="prop-form-grid" style="margin-bottom:10px;">
        <label>Nombre de plantilla<input id="bankNameInput" type="text" placeholder="Ej: Obra Hidráulica Empresa" /></label>
        <label>Identificador opcional (slug)<input id="bankIdInput" type="text" placeholder="auto desde nombre" /></label>
        <label style="grid-column:1 / -1;">Descripción<input id="bankDescInput" type="text" placeholder="Ratios históricos de obra / convenio empresa..." /></label>
      </div>
      <div class="bank-tabs">
        <button id="bankTabLotes" class="bank-tab active" onclick="switchBankTab('lotes')">Lotes de Oficio (€/día y máx. eq.)</button>
        <button id="bankTabYields" class="bank-tab" onclick="switchBankTab('yields')">Rendimientos Físicos (ud/día)</button>
        <button id="bankTabCrews" class="bank-tab" onclick="switchBankTab('crews')">Tarifas y Capacidades (€/h)</button>
      </div>
      <div id="bankPaneLotes" style="max-height:260px;overflow:auto;margin-bottom:10px;">
        <table class="prop-table">
          <thead><tr><th>Lote</th><th>Cuadrilla tipo</th><th>Prod. diaria (€/d)</th><th>Máx. eq./frente</th></tr></thead>
          <tbody id="bankLotesBody"></tbody>
        </table>
      </div>
      <div id="bankPaneYields" style="display:none;max-height:260px;overflow:auto;margin-bottom:10px;">
        <div style="margin-bottom:6px;"><button class="mini-btn" onclick="addBankYieldRow()">➕ Añadir regla de rendimiento</button></div>
        <table class="prop-table">
          <thead><tr><th>Lote</th><th>Unidad</th><th>Palabras clave (coma)</th><th>Rend. (ud/d)</th><th>Forzar</th><th></th></tr></thead>
          <tbody id="bankYieldsBody"></tbody>
        </table>
      </div>
      <div id="bankPaneCrews" style="display:none;max-height:260px;overflow:auto;margin-bottom:10px;">
        <table class="prop-table">
          <thead><tr><th>Lote</th><th>Código</th><th>Nombre recurso</th><th>Subtipo</th><th>Tarifa (€/h)</th><th>Cap. máx. (ud)</th></tr></thead>
          <tbody id="bankCrewsBody"></tbody>
        </table>
      </div>
      <div id="bankStatusMsg" style="font-size:0.8rem;margin-bottom:8px;"></div>
      <div style="display:flex;gap:8px;flex-wrap:wrap;">
        <button class="approve" onclick="saveCorporateBank()">💾 Guardar como plantilla de empresa</button>
        <button class="danger" onclick="closeCorporateBankModal()">Cerrar</button>
      </div>
    </div>
  </div>

  <div id="zoningModal" class="modal-backdrop">
    <div class="modal-card wide">
      <div style="display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:10px;">
        <h3 style="margin:0;color:#7dd3fc;">🗺️ Asistente Visual de Zonificación / Tramos / Fases</h3>
        <button class="danger" onclick="closeZoningModal()">Cerrar</button>
      </div>
      <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:flex-end;background:var(--panel-alt);border:1px solid var(--border);border-radius:8px;padding:10px;margin-bottom:10px;font-size:0.78rem;">
        <label style="display:flex;flex-direction:column;gap:3px;color:var(--muted);">Alcance
          <select id="zoneAlcanceSelect" onchange="updateZoningScopeUi()" style="background:var(--bg);color:var(--text);border:1px solid var(--border);border-radius:5px;padding:5px 7px;">
            <option value="seleccion">Elementos seleccionados (☑)</option>
            <option value="capitulo">Capítulo completo</option>
            <option value="todos_productivos">Toda la obra productiva (conserva LOE)</option>
          </select>
        </label>
        <label id="zoneCapWrap" style="display:none;flex-direction:column;gap:3px;color:var(--muted);">Capítulo
          <select id="zoneCapSelect" onchange="updateZoningPreview()" style="background:var(--bg);color:var(--text);border:1px solid var(--border);border-radius:5px;padding:5px 7px;"></select>
        </label>
        <label style="display:flex;flex-direction:column;gap:3px;color:var(--muted);">Vínculo entre tramos
          <select id="zoneLinkSelect" onchange="onZoningLinkChange()" style="background:var(--bg);color:var(--text);border:1px solid var(--border);border-radius:5px;padding:5px 7px;">
            <option value="CC">CC — Solapado / escalonado</option>
            <option value="FC">FC — Secuencial (misma cuadrilla)</option>
            <option value="paralelo">Paralelo — Simultáneo independiente</option>
          </select>
        </label>
        <label style="display:flex;flex-direction:column;gap:3px;color:var(--muted);">Decalaje (d)
          <input id="zoneLagInput" type="number" step="1" value="5" style="width:68px;background:var(--bg);color:var(--text);border:1px solid var(--border);border-radius:5px;padding:5px 7px;" />
        </label>
        <span style="flex:1;"></span>
        <button class="mini-btn" onclick="applyZoningPreset(2, [50,50], 'Tramo')">2 Tramos 50/50</button>
        <button class="mini-btn" onclick="applyZoningPreset(3, [33,33,34], 'Tramo')">3 Tramos 33/33/34</button>
        <button class="mini-btn" onclick="applyZoningPreset(2, [40,60], 'Fase')">2 Fases 40/60</button>
        <button class="mini-btn" onclick="applyZoningPreset(4, [25,25,25,25], 'Sector')">4 Sectores 25%</button>
      </div>
      <div style="margin-bottom:8px;">
        <button class="mini-btn" onclick="addZoningRow()">➕ Añadir tramo / frente</button>
        <span id="zonePreviewInfo" style="margin-left:10px;font-size:0.78rem;color:var(--muted);"></span>
      </div>
      <div style="max-height:220px;overflow:auto;margin-bottom:10px;">
        <table class="prop-table">
          <thead><tr><th>Código</th><th>Nombre del frente / tramo</th><th>Peso (%)</th><th></th></tr></thead>
          <tbody id="zoneRowsBody"></tbody>
        </table>
      </div>
      <div id="zoneStatusMsg" style="font-size:0.8rem;margin-bottom:8px;"></div>
      <div style="display:flex;gap:8px;flex-wrap:wrap;">
        <button class="approve" onclick="applyZoningAssistant()">✅ Aplicar zonificación y recalcular</button>
        <button class="danger" onclick="closeZoningModal()">Cancelar</button>
      </div>
    </div>
  </div>

  <section id="inspectorView">
    <aside>
      <h2>Herramientas (Tools)</h2>
      <div id="toolsList"></div>
      <h2>Recursos (Resources)</h2>
      <div id="resourcesList"></div>
    </aside>
    <div class="inspector-main">
      <div class="card">
        <div class="title-row">
          <h2 id="itemTitle">Selecciona una herramienta o recurso</h2>
          <span id="itemKind" class="badge" style="background:#334155;">-</span>
        </div>
        <p id="itemDesc" class="desc">Cargando definición desde el servidor MCP por transporte stdio...</p>
        <div id="argsBox">
          <label for="argsInput" style="display:block;font-size:0.82rem;color:var(--muted);margin-bottom:6px;">
            Argumentos JSON
          </label>
          <textarea id="argsInput" spellcheck="false">{}</textarea>
        </div>
        <div class="actions">
          <button id="runBtn" class="primary" onclick="runSelected()">Ejecutar</button>
          <button id="presetBtn" class="secondary" onclick="resetPreset()">Restaurar ejemplo</button>
        </div>
        <details style="margin-top:12px;">
          <summary style="cursor:pointer;color:var(--accent);font-size:0.85rem;">Ver inputSchema / metadatos</summary>
          <pre id="schemaPreview">{}</pre>
        </details>
      </div>

      <div class="card">
        <div class="status-line">
          <strong>Respuesta MCP</strong>
          <span id="respMeta" class="muted">Sin ejecutar todavía</span>
        </div>
        <pre id="respOutput">{}</pre>
      </div>
    </div>
  </section>

  <script>
    let schemaData = { tools: [], resources: [], presets: {} };
    let selected = null;
    const sessionId = "desktop-" + Math.random().toString(36).slice(2, 10);

    function switchTab(tab) {
      const chatView = document.getElementById("chatView");
      const propView = document.getElementById("proposalView");
      const inspView = document.getElementById("inspectorView");
      const tabChatBtn = document.getElementById("tabChatBtn");
      const tabPropBtn = document.getElementById("tabProposalBtn");
      const tabInspBtn = document.getElementById("tabInspectorBtn");
      chatView.style.display = tab === "chat" ? "flex" : "none";
      propView.classList.toggle("active", tab === "proposal");
      inspView.classList.toggle("active", tab === "inspector");
      tabChatBtn.classList.toggle("active", tab === "chat");
      tabPropBtn.classList.toggle("active", tab === "proposal");
      tabInspBtn.classList.toggle("active", tab === "inspector");
      if (tab === "proposal") {
        refreshProposalList(false);
      }
    }

    function escapeHtml(str) {
      return String(str)
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&#39;");
    }

    function renderSimpleMarkdown(text) {
      let safe = escapeHtml(text || "");
      // Bloques de código ```
      safe = safe.replace(/```([a-zA-Z0-9_-]*)\n([\s\S]*?)```/g, (_, lang, code) => {
        return `<pre><code>${code}</code></pre>`;
      });
      // Código inline
      safe = safe.replace(/`([^`]+)`/g, "<code>$1</code>");
      // Negritas
      safe = safe.replace(/\*\*([^*]+)\*\*/g, "<strong>$1</strong>");

      // Tablas markdown simples
      const lines = safe.split("\n");
      const out = [];
      let inTable = false;
      for (let i = 0; i < lines.length; i++) {
        const line = lines[i].trim();
        if (line.startsWith("|") && line.endsWith("|")) {
          const cells = line.slice(1, -1).split("|").map(c => c.trim());
          const isSep = cells.every(c => /^:?-{2,}:?$/.test(c));
          if (isSep) continue;
          if (!inTable) {
            out.push("<table><thead><tr>" + cells.map(c => `<th>${c}</th>`).join("") + "</tr></thead><tbody>");
            inTable = true;
          } else {
            out.push("<tr>" + cells.map(c => `<td>${c}</td>`).join("") + "</tr>");
          }
        } else {
          if (inTable) {
            out.push("</tbody></table>");
            inTable = false;
          }
          out.push(lines[i]);
        }
      }
      if (inTable) out.push("</tbody></table>");
      return out.join("<br/>");
    }

    function toggleConfigBanner(forceShow) {
      const banner = document.getElementById("configBanner");
      if (forceShow === true) banner.classList.remove("hidden");
      else if (forceShow === false) banner.classList.add("hidden");
      else banner.classList.toggle("hidden");
    }

    let llmConfigState = {
      providers: {},
      custom_models: [],
      default_model: "gemini-3.6-flash",
      ollama_discovered: [],
    };

    function providerIdForModel(modelName) {
      const raw = String(modelName || "").trim();
      const lower = raw.toLowerCase();
      if (lower.startsWith("ollama:")) return "ollama";
      if (lower.startsWith("claude:") || lower.startsWith("anthropic:") || lower.startsWith("claude-")) return "anthropic";
      if (lower.startsWith("openai:") || lower.startsWith("gpt-") || lower.startsWith("chatgpt-") || /^o[134](?:[-_]|$)/i.test(raw)) return "openai";
      if (lower.startsWith("gemini:") || lower.startsWith("gemini-") || lower.startsWith("models/gemini-")) return "gemini";
      return "gemini";
    }

    function providerLabelForModel(modelName) {
      const pid = providerIdForModel(modelName);
      if (pid === "openai") return "OpenAI";
      if (pid === "anthropic") return "Claude";
      if (pid === "ollama") return "Ollama";
      return "Gemini";
    }

    function renderModelSelectOptions(selectedModel) {
      const sel = document.getElementById("modelSelect");
      if (!sel) return;
      const prev = selectedModel || sel.value || llmConfigState.default_model || "gemini-3.6-flash";
      sel.innerHTML = "";
      const providers = llmConfigState.providers || {};
      const order = ["gemini", "openai", "anthropic", "ollama"];
      const seen = new Set();
      for (const pid of order) {
        const spec = providers[pid];
        if (!spec) continue;
        const models = Array.isArray(spec.models) ? spec.models.slice() : [];
        if (pid === "ollama" && Array.isArray(llmConfigState.ollama_discovered)) {
          for (const om of llmConfigState.ollama_discovered) {
            if (!models.includes(om)) models.push(om);
          }
        }
        if (!models.length) continue;
        const grp = document.createElement("optgroup");
        grp.label = spec.label || pid;
        for (const m of models) {
          if (seen.has(m)) continue;
          seen.add(m);
          const opt = document.createElement("option");
          opt.value = m;
          opt.textContent = m;
          if (m === prev) opt.selected = true;
          grp.appendChild(opt);
        }
        sel.appendChild(grp);
      }
      const customs = Array.isArray(llmConfigState.custom_models) ? llmConfigState.custom_models : [];
      const extraCustoms = customs.filter(m => !seen.has(m));
      if (extraCustoms.length) {
        const grp = document.createElement("optgroup");
        grp.label = "Modelos personalizados";
        for (const m of extraCustoms) {
          seen.add(m);
          const opt = document.createElement("option");
          opt.value = m;
          opt.textContent = m;
          if (m === prev) opt.selected = true;
          grp.appendChild(opt);
        }
        sel.appendChild(grp);
      }
      if (prev && Array.from(sel.options).some(o => o.value === prev)) {
        sel.value = prev;
      }
    }

    function renderConfigProvidersRow() {
      const row = document.getElementById("configProvidersRow");
      if (!row) return;
      const activePid = document.getElementById("apiProviderSelect") ? document.getElementById("apiProviderSelect").value : "gemini";
      const providers = llmConfigState.providers || {};
      const order = ["gemini", "openai", "anthropic", "ollama"];
      row.innerHTML = "";
      for (const pid of order) {
        const p = providers[pid];
        if (!p) continue;
        const pill = document.createElement("button");
        pill.type = "button";
        const ok = pid === "ollama" ? true : Boolean(p.has_api_key);
        pill.className = "prov-pill" + (ok ? " ok" : "") + (pid === activePid ? " active" : "");
        const lbl = providerLabelForModel(pid === "anthropic" ? "claude-" : (pid === "openai" ? "gpt-" : (pid === "ollama" ? "ollama:" : "gemini-")));
        pill.textContent = pid === "ollama" ? "Ollama: local" : (p.has_api_key ? `${lbl}: OK` : `${lbl}: sin clave`);
        pill.onclick = () => {
          const ps = document.getElementById("apiProviderSelect");
          if (ps) {
            ps.value = pid;
            onApiProviderChange();
          }
        };
        row.appendChild(pill);
      }
    }

    function updateKeyStatusBadge() {
      const badge = document.getElementById("keyStatusBadge");
      const sel = document.getElementById("modelSelect");
      if (!badge || !sel) return;
      const pid = providerIdForModel(sel.value);
      const spec = (llmConfigState.providers || {})[pid] || {};
      const shortName = providerLabelForModel(sel.value);
      if (pid === "ollama") {
        badge.className = "badge ok";
        badge.textContent = "Ollama local";
        return;
      }
      if (spec.has_api_key) {
        badge.className = "badge ok";
        badge.textContent = `${shortName} lista (${spec.masked_key || "****"})`;
      } else {
        badge.className = "badge warn";
        badge.textContent = `Falta clave ${shortName}`;
      }
    }

    function onModelSelectionChange() {
      updateKeyStatusBadge();
      const sel = document.getElementById("modelSelect");
      const pid = sel ? providerIdForModel(sel.value) : "gemini";
      const ps = document.getElementById("apiProviderSelect");
      if (ps) {
        ps.value = pid;
        onApiProviderChange();
      }
    }

    function onApiProviderChange() {
      const ps = document.getElementById("apiProviderSelect");
      const keyInput = document.getElementById("apiKeyInput");
      const baseInput = document.getElementById("apiBaseUrlInput");
      const helpEl = document.getElementById("apiProviderHelp");
      const detectBtn = document.getElementById("detectOllamaBtn");
      const customInput = document.getElementById("apiCustomModelInput");
      if (!ps) return;
      const pid = ps.value || "gemini";
      const spec = (llmConfigState.providers || {})[pid] || {};
      if (keyInput) {
        keyInput.placeholder = spec.placeholder || "Pega tu clave API...";
        keyInput.style.display = pid === "ollama" && !spec.has_api_key ? "" : "";
        keyInput.title = pid === "ollama" ? "Opcional: solo si tu servidor Ollama exige Bearer token" : `Clave ${spec.env_key || ""}`;
      }
      if (baseInput) {
        const showBase = pid !== "gemini";
        baseInput.style.display = showBase ? "" : "none";
        baseInput.value = spec.base_url || "";
        baseInput.placeholder = pid === "ollama" ? "http://127.0.0.1:11434/v1" : (pid === "openai" ? "https://api.openai.com/v1" : "https://api.anthropic.com/v1");
      }
      if (detectBtn) {
        detectBtn.style.display = pid === "ollama" ? "" : "none";
      }
      if (customInput) {
        customInput.placeholder = pid === "ollama" ? "Modelo extra (ej: ollama:deepseek-r1:14b)" : (pid === "openai" ? "Modelo extra (ej: gpt-5)" : (pid === "anthropic" ? "Modelo extra (ej: claude-opus-4-1)" : "Modelo extra (ej: gemini-3.8-flash)"));
      }
      if (helpEl) {
        const helpUrl = spec.help_url || "";
        const envKey = spec.env_key || "";
        const statusTxt = spec.has_api_key ? ` · activa (${escapeHtml(spec.masked_key || "****")})` : "";
        if (pid === "ollama") {
          helpEl.innerHTML = `<strong>Ollama (Local)</strong>${statusTxt}: sin clave API obligatoria. Inicia <code>ollama serve</code> y pulsa <code>Detectar Ollama</code>.`;
        } else {
          helpEl.innerHTML = `<strong>Configura ${escapeHtml(spec.label || pid)}</strong> (<code>${escapeHtml(envKey)}</code>${statusTxt}) en <code>.env</code> solo en tu PC. Consíguela en <code>${escapeHtml(helpUrl)}</code>.`;
        }
      }
      renderConfigProvidersRow();
    }

    async function detectOllamaModels() {
      const baseInput = document.getElementById("apiBaseUrlInput");
      const baseVal = baseInput ? baseInput.value.trim() : "";
      const qs = baseVal ? `?base_url=${encodeURIComponent(baseVal)}` : "";
      try {
        const res = await fetch(`/api/config/ollama-models${qs}`);
        const data = await res.json();
        if (data.status === "ok" && Array.isArray(data.models) && data.models.length > 0) {
          llmConfigState.ollama_discovered = data.models;
          renderModelSelectOptions(data.models[0]);
          updateKeyStatusBadge();
          appendMessage("assistant", `Ollama detectado: ${data.models.map(m => "`" + m + "`").join(", ")}.`, "Sistema");
        } else {
          appendMessage("assistant", "No se encontraron modelos descargados en Ollama. Ejecuta `ollama serve` y `ollama pull qwen2.5:14b`.", "Sistema");
        }
      } catch (err) {
        appendMessage("error", `No se pudo consultar Ollama local: ${err}`, "Error");
      }
    }

    async function loadConfig(preferredModel) {
      const badge = document.getElementById("keyStatusBadge");
      try {
        const res = await fetch("/api/config");
        const data = await res.json();
        llmConfigState.providers = data.providers || {};
        llmConfigState.custom_models = Array.isArray(data.custom_models) ? data.custom_models : [];
        llmConfigState.default_model = data.default_model || "gemini-3.6-flash";
        renderModelSelectOptions(preferredModel || data.default_model);
        updateKeyStatusBadge();
        const sel = document.getElementById("modelSelect");
        const ps = document.getElementById("apiProviderSelect");
        if (ps && sel) ps.value = providerIdForModel(sel.value);
        onApiProviderChange();
        if (data.has_api_key) {
          toggleConfigBanner(false);
        } else {
          toggleConfigBanner(true);
        }
      } catch (err) {
        badge.className = "badge warn";
        badge.textContent = "Config no disponible";
      }
    }

    async function saveApiKey() {
      const ps = document.getElementById("apiProviderSelect");
      const pid = ps ? ps.value : "gemini";
      const input = document.getElementById("apiKeyInput");
      const baseInput = document.getElementById("apiBaseUrlInput");
      const customInput = document.getElementById("apiCustomModelInput");
      const key = input ? input.value.trim() : "";
      const baseUrl = baseInput ? baseInput.value.trim() : "";
      const customModel = customInput ? customInput.value.trim() : "";
      if (pid !== "ollama" && !key && !customModel && !baseUrl) return;
      const res = await fetch("/api/config/api-key", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          provider: pid,
          api_key: key,
          base_url: baseUrl || undefined,
          custom_model: customModel || undefined,
          set_default: Boolean(customModel),
          persist: true,
        }),
      });
      const data = await res.json();
      if (data.status === "ok") {
        if (input) input.value = "";
        if (customInput) customInput.value = "";
        await loadConfig(customModel || undefined);
        const spec = (data.providers || {})[pid] || {};
        const envKey = spec.env_key || "GEMINI_API_KEY";
        appendMessage(
          "assistant",
          pid === "ollama"
            ? `Configuración de Ollama guardada en \`.env\`${customModel ? " (modelo `" + customModel + "`)" : ""}. Ya puedes escribir tus instrucciones abajo.`
            : `Clave \`${envKey}\` guardada en \`.env\`. Ya puedes escribir tus instrucciones abajo.`,
          "Sistema"
        );
      } else {
        appendMessage("error", data.message || "Error guardando la configuración.", "Error");
      }
    }

    function appendMessage(role, text, metaText, extraNode) {
      const container = document.getElementById("chatMessages");
      const box = document.createElement("div");
      box.className = "msg " + role;

      const meta = document.createElement("div");
      meta.className = "msg-meta";
      meta.textContent = metaText || (role === "user" ? "Tú" : "Asistente");
      box.appendChild(meta);

      const body = document.createElement("div");
      body.className = "msg-body";
      body.innerHTML = role === "user" ? escapeHtml(text).replace(/\n/g, "<br/>") : renderSimpleMarkdown(text);
      box.appendChild(body);

      if (extraNode) box.appendChild(extraNode);

      container.appendChild(box);
      container.scrollTop = container.scrollHeight;
      return box;
    }

    function buildToolTraceAndHitl(toolCalls, pendingConfirmations) {
      const frag = document.createDocumentFragment();
      if (Array.isArray(pendingConfirmations) && pendingConfirmations.length > 0) {
        for (const item of pendingConfirmations) {
          const card = document.createElement("div");
          card.className = "hitl-card";
          const title = document.createElement("h4");
          title.textContent = "Confirmación requerida antes de modificar Microsoft Project";
          card.appendChild(title);

          const summaryText = item.message || (item.proposed_action && item.proposed_action.message) || `Acción pendiente en ${item.tool || "MS Project"}.`;
          const summaryEl = document.createElement("p");
          summaryEl.className = "hitl-summary";
          summaryEl.textContent = summaryText;
          card.appendChild(summaryEl);

          const actions = document.createElement("div");
          actions.className = "hitl-actions";
          const approveBtn = document.createElement("button");
          approveBtn.className = "approve";
          approveBtn.textContent = "Confirmar y aplicar en MS Project";
          const cancelBtn = document.createElement("button");
          cancelBtn.className = "danger";
          cancelBtn.textContent = "Cancelar";

          approveBtn.onclick = async () => {
            approveBtn.disabled = true;
            cancelBtn.disabled = true;
            await submitHitlDecision("approve", item, card);
          };
          cancelBtn.onclick = async () => {
            approveBtn.disabled = true;
            cancelBtn.disabled = true;
            await submitHitlDecision("cancel", item, card);
          };

          actions.appendChild(approveBtn);
          actions.appendChild(cancelBtn);
          card.appendChild(actions);

          const detailsEl = document.createElement("details");
          detailsEl.className = "hitl-details";
          const detSum = document.createElement("summary");
          detSum.textContent = `Ver detalle técnico propuesto (${item.tool || "JSON"})`;
          detailsEl.appendChild(detSum);
          const pre = document.createElement("pre");
          pre.textContent = JSON.stringify(item.proposed_action || item.confirmed_arguments, null, 2);
          detailsEl.appendChild(pre);
          card.appendChild(detailsEl);

          frag.appendChild(card);
        }
      }

      if (Array.isArray(toolCalls) && toolCalls.length > 0) {
        const det = document.createElement("details");
        det.className = "tool-trace";
        const sum = document.createElement("summary");
        sum.textContent = `Herramientas MCP invocadas (${toolCalls.length})`;
        det.appendChild(sum);
        const pre = document.createElement("pre");
        pre.textContent = JSON.stringify(toolCalls, null, 2);
        det.appendChild(pre);
        frag.appendChild(det);
      }
      return frag;
    }

    async function submitHitlDecision(decision, item, cardEl) {
      Array.from(cardEl.querySelectorAll("button")).forEach(b => { b.disabled = true; });
      const startedAt = performance.now();
      const actionLabel = decision === "approve"
        ? `Aplicando ${item.tool || "acción"} en Microsoft Project...`
        : "Cancelando operación pendiente...";
      const progressRow = document.createElement("div");
      progressRow.className = "live-status-row";
      progressRow.style.marginTop = "8px";
      progressRow.innerHTML = `<span class="live-dot pulsing"></span><span class="live-status-text">${escapeHtml(actionLabel)}</span><span class="live-timer">0.0s</span>`;
      cardEl.appendChild(progressRow);
      const timerSpan = progressRow.querySelector(".live-timer");
      const hitlTimerId = setInterval(() => {
        if (timerSpan) {
          timerSpan.textContent = `${((performance.now() - startedAt) / 1000.0).toFixed(1)}s`;
        }
      }, 200);

      let data;
      try {
        const res = await fetch("/api/chat/confirm", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            session_id: sessionId,
            decision: decision,
            tool: item.tool || "crear_tarea_ms_project",
            arguments: item.confirmed_arguments || {},
          }),
        });
        data = await res.json();
      } catch (err) {
        clearInterval(hitlTimerId);
        cardEl.innerHTML = `<strong style="color:#f87171;">Error de conexión al confirmar: ${escapeHtml(String(err))}</strong>`;
        return;
      } finally {
        clearInterval(hitlTimerId);
      }

      if (data.status === "ok" && data.decision === "approved") {
        const out = data.output || {};
        if (out.status === "ok") {
          let summaryText = "";
          if (Array.isArray(out.updated_tasks)) {
            summaryText = `Avance actualizado en ${out.updated_count ?? out.updated_tasks.length} tarea(s) de MS Project`;
          } else if (Array.isArray(out.changes_applied)) {
            summaryText = `Tarea modificada en MS Project (ID ${out.task_id}): ${out.name || ""} [${out.changes_applied.join(", ")}]`;
          } else if (typeof out.links_processed === "number") {
            summaryText = `Vínculos procesados en MS Project: ${out.links_processed} operación(es)`;
          } else if (typeof out.operational_tasks_created === "number") {
            const cond = out.cbs_condensation_plan || out.propuesta_volcada;
            const ratioTxt = cond
              ? ` | Condensación: ${cond.total_partidas_alcance_origen} partidas → ${cond.total_elementos_ejecucion} EE (${cond.ratio_condensacion}x)`
              : "";
            const propTxt = cond && cond.propuesta_id ? ` [Propuesta ${cond.propuesta_id} v${cond.version || 1}]` : "";
            summaryText = `Volcado CBS/WBS completado en MS Project (ID ${out.root_task_id}): ${out.root_name || ""} [${out.summary_tasks_created ?? 0} resumen(es), ${out.operational_tasks_created} operativa(s), ${out.milestones_created ?? 0} hito(s)]${ratioTxt}${propTxt}`;
          } else if (Array.isArray(out.assignments) || Array.isArray(out.resources)) {
            const resNew = out.resources_created_count ?? 0;
            const asgNew = out.assignments_created_count ?? 0;
            const asgUpd = out.assignments_updated_count ?? 0;
            if (asgNew === 0 && asgUpd === 0) {
              summaryText = `Recurso(s) gestionado(s) SOLO en el catálogo / Hoja de Recursos (${resNew} nuevo(s), 0 asignados a tareas — faltaba tarea_id/tareas_ids/nombre_tarea).`;
            } else {
              summaryText = `Equipos aplicados en MS Project (${resNew} recurso(s) nuevo(s), ${asgNew} asignación(es) nueva(s), ${asgUpd} actualizada(s))`;
            }
          } else {
            let label = "Tarea creada en MS Project";
            if (out.is_milestone || out.task_type === "hito") {
              label = "Hito creado en MS Project";
            } else if (out.is_summary || out.task_type === "resumen") {
              const subCount = Array.isArray(out.created_subtasks) ? out.created_subtasks.length : 0;
              const grpCount = Array.isArray(out.grouped_existing_task_ids) ? out.grouped_existing_task_ids.length : 0;
              const parts = [];
              if (subCount > 0) parts.push(`${subCount} subtarea(s)`);
              if (grpCount > 0) parts.push(`${grpCount} existente(s) agrupada(s)`);
              label = parts.length > 0
                ? `Tarea resumen creada en MS Project (${parts.join(", ")})`
                : "Tarea resumen creada en MS Project";
            }
            summaryText = `${label} (ID ${out.task_id}): ${out.name || ""}`;
          }
          cardEl.innerHTML = `<strong style="color:#4ade80;">${escapeHtml(summaryText)}</strong>`;
        } else {
          cardEl.innerHTML = `<strong style="color:#f87171;">Error al aplicar acción: ${escapeHtml(out.message || JSON.stringify(out))}</strong>`;
        }
      } else {
        cardEl.innerHTML = `<span style="color:#fde68a;">Acción cancelada por el usuario (no se modificó Microsoft Project).</span>`;
      }
    }

    function useSuggestion(promptText) {
      const input = document.getElementById("chatInput");
      input.value = promptText;
      input.focus();
    }

    async function sendChatMessage() {
      const input = document.getElementById("chatInput");
      const btn = document.getElementById("sendBtn");
      const verboseToggle = document.getElementById("verboseToggle");
      const verboseOn = verboseToggle ? Boolean(verboseToggle.checked) : true;
      const message = input.value.trim();
      if (!message) return;

      input.value = "";
      appendMessage("user", message, "Tú");
      btn.disabled = true;

      const model = document.getElementById("modelSelect").value;
      const provLabel = providerLabelForModel(model);
      const container = document.getElementById("chatMessages");
      const assistantEl = document.createElement("div");
      assistantEl.className = "msg assistant";

      const metaEl = document.createElement("div");
      metaEl.className = "msg-meta";
      metaEl.textContent = `${provLabel} (${model}) · procesando`;
      assistantEl.appendChild(metaEl);

      const statusRow = document.createElement("div");
      statusRow.className = "live-status-row";
      const dotEl = document.createElement("span");
      dotEl.className = "live-dot pulsing";
      const statusTextEl = document.createElement("span");
      statusTextEl.className = "live-status-text";
      statusTextEl.textContent = verboseOn
        ? `Conectando con ${provLabel} (${model}) y Microsoft Project...`
        : `Consultando a ${provLabel} y Microsoft Project...`;
      const timerEl = document.createElement("span");
      timerEl.className = "live-timer";
      timerEl.textContent = "0.0s";
      statusRow.appendChild(dotEl);
      statusRow.appendChild(statusTextEl);
      statusRow.appendChild(timerEl);
      assistantEl.appendChild(statusRow);

      const feedDetails = document.createElement("details");
      feedDetails.className = "live-feed" + (verboseOn ? "" : " hidden");
      feedDetails.open = true;
      const feedSummary = document.createElement("summary");
      feedSummary.textContent = "Actividad en vivo (LLM + MCP)";
      const feedList = document.createElement("div");
      feedList.className = "live-feed-list";
      feedDetails.appendChild(feedSummary);
      feedDetails.appendChild(feedList);
      assistantEl.appendChild(feedDetails);

      const thoughtsDetails = document.createElement("details");
      thoughtsDetails.className = "live-thoughts hidden";
      thoughtsDetails.open = true;
      const thoughtsSummary = document.createElement("summary");
      thoughtsSummary.textContent = `Razonamiento interno de ${provLabel}`;
      const thoughtsPre = document.createElement("pre");
      thoughtsPre.className = "live-thoughts-body";
      thoughtsDetails.appendChild(thoughtsSummary);
      thoughtsDetails.appendChild(thoughtsPre);
      assistantEl.appendChild(thoughtsDetails);

      const bodyEl = document.createElement("div");
      bodyEl.className = "msg-body";
      assistantEl.appendChild(bodyEl);
      container.appendChild(assistantEl);
      container.scrollTop = container.scrollHeight;

      const startedAt = performance.now();
      const timerId = setInterval(() => {
        const secs = ((performance.now() - startedAt) / 1000.0).toFixed(1);
        timerEl.textContent = `${secs}s`;
      }, 200);

      function pushFeedItem(icon, text, kind = "info") {
        if (!verboseOn) return;
        const item = document.createElement("div");
        item.className = `live-feed-item live-${kind}`;
        const elapsedSec = ((performance.now() - startedAt) / 1000.0).toFixed(1);
        item.innerHTML = `<span class="live-ts">+${elapsedSec}s</span><span class="live-ic">${icon}</span><span class="live-tx">${escapeHtml(text)}</span>`;
        feedList.appendChild(item);
        feedList.scrollTop = feedList.scrollHeight;
        container.scrollTop = container.scrollHeight;
      }

      let streamedText = "";
      let finalPayload = null;

      function handleStreamEvent(ev) {
        if (!ev || typeof ev !== "object") return;
        switch (ev.type) {
          case "chat_started":
          case "session_ready":
            statusTextEl.textContent = ev.message || "Sesión MCP lista";
            pushFeedItem("🔌", ev.message || "Sesión MCP lista", "mcp");
            break;
          case "llm_turn_start":
            statusTextEl.textContent = ev.message || `Pensando (turno ${ev.turn || 1})...`;
            pushFeedItem("🧠", ev.message || `Turno ${ev.turn || 1}`, "llm");
            break;
          case "llm_heartbeat":
            statusTextEl.textContent = ev.message || `Esperando respuesta de ${provLabel}...`;
            pushFeedItem("⏳", ev.message || "Esperando respuesta...", "wait");
            break;
          case "llm_usage":
            pushFeedItem("📊", ev.message || "Tokens", "llm");
            break;
          case "quota_wait":
            statusTextEl.textContent = ev.message || `Esperando cuota ${provLabel}...`;
            pushFeedItem("🚦", ev.message || `Límite de cuota ${provLabel}`, "warn");
            break;
          case "model_fallback":
            statusTextEl.textContent = ev.message || `Cambiando modelo a ${ev.to_model || ""}`;
            pushFeedItem("🔁", ev.message || `Fallback a ${ev.to_model || ""}`, "warn");
            break;
          case "llm_thought_delta":
            if (ev.delta) {
              if (verboseOn) {
                thoughtsDetails.classList.remove("hidden");
              }
              thoughtsPre.textContent += ev.delta;
              statusTextEl.textContent = `${provLabel} razonando...`;
            }
            break;
          case "llm_text_delta":
            if (ev.delta) {
              streamedText += ev.delta;
              bodyEl.innerHTML = renderSimpleMarkdown(streamedText);
              statusTextEl.textContent = "Escribiendo respuesta...";
              container.scrollTop = container.scrollHeight;
            }
            break;
          case "tool_call_start":
            statusTextEl.textContent = `Ejecutando ${ev.tool || "herramienta"}...`;
            pushFeedItem("🔧", `${ev.tool || "tool"}(${ev.args_summary || ""})`, "tool");
            break;
          case "tool_call_end": {
            const msTxt = ev.elapsed_ms != null ? `${Math.round(ev.elapsed_ms)} ms` : "";
            pushFeedItem(
              "✅",
              `${ev.tool || "tool"} (${msTxt}) → ${ev.result_summary || "ok"}`,
              "ok"
            );
            break;
          }
          case "hitl_pending":
            statusTextEl.textContent = ev.message || "Pendiente confirmación humana (HITL)";
            pushFeedItem("⏸️", ev.message || `Confirmación requerida: ${ev.tool || ""}`, "warn");
            break;
          case "llm_turn_complete":
            pushFeedItem("🏁", ev.message || "Completado", "ok");
            break;
          case "final":
            finalPayload = ev;
            break;
          case "error": {
            const err = new Error(ev.message || "Error consultando a Gemini.");
            if (ev.error_code) err.error_code = ev.error_code;
            throw err;
          }
          default:
            break;
        }
      }

      try {
        const res = await fetch("/api/chat/stream", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            message,
            session_id: sessionId,
            model,
            verbose: verboseOn,
          }),
        });

        const ct = res.headers.get("content-type") || "";
        if (!res.ok || ct.includes("application/json")) {
          const errData = await res.json();
          if (errData.error_code === "missing_api_key") {
            toggleConfigBanner(true);
          }
          const err = new Error(errData.message || "Error consultando a Gemini.");
          err.error_code = errData.error_code;
          throw err;
        }

        if (!res.body) {
          throw new Error("El navegador no recibió cuerpo de streaming.");
        }

        const reader = res.body.getReader();
        const decoder = new TextDecoder();
        let buffer = "";
        while (true) {
          const { value, done } = await reader.read();
          if (done) break;
          buffer += decoder.decode(value, { stream: true });
          let nlIdx;
          while ((nlIdx = buffer.indexOf("\n")) !== -1) {
            const line = buffer.slice(0, nlIdx).trim();
            buffer = buffer.slice(nlIdx + 1);
            if (line) {
              handleStreamEvent(JSON.parse(line));
            }
          }
        }
        buffer += decoder.decode();
        if (buffer.trim()) {
          handleStreamEvent(JSON.parse(buffer.trim()));
        }

        const data = finalPayload || {
          status: "ok",
          reply: streamedText,
          model_used: model,
          tool_calls: [],
          pending_confirmations: [],
          turns: 1,
          elapsed_ms: Math.round(performance.now() - startedAt),
        };
        const usedModel = data.model_used || model;
        const sel = document.getElementById("modelSelect");
        if (usedModel && Array.from(sel.options).some(o => o.value === usedModel)) {
          sel.value = usedModel;
          updateKeyStatusBadge();
        }
        dotEl.classList.remove("pulsing");
        dotEl.classList.add("done");
        const finalSecs = ((data.elapsed_ms ?? (performance.now() - startedAt)) / 1000.0).toFixed(1);
        timerEl.textContent = `${finalSecs}s`;
        const toolCount = Array.isArray(data.tool_calls) ? data.tool_calls.length : 0;
        statusTextEl.textContent = `Completado · ${data.turns ?? 1} turno(s) · ${toolCount} herramienta(s)`;
        metaEl.textContent = `${providerLabelForModel(usedModel)} (${usedModel}) · ${data.elapsed_ms ?? 0} ms`;
        if (!verboseOn) {
          statusRow.classList.add("compact-done");
        }
        thoughtsDetails.open = false;
        bodyEl.innerHTML = renderSimpleMarkdown(data.reply || streamedText || "(Sin respuesta textual)");
        const extra = buildToolTraceAndHitl(data.tool_calls, data.pending_confirmations);
        assistantEl.appendChild(extra);
        container.scrollTop = container.scrollHeight;
      } catch (err) {
        dotEl.classList.remove("pulsing");
        dotEl.classList.add("err");
        statusTextEl.textContent = "Error durante la ejecución";
        assistantEl.className = "msg error";
        metaEl.textContent = "Error";
        bodyEl.innerHTML = renderSimpleMarkdown(String(err && err.message ? err.message : err));
      } finally {
        clearInterval(timerId);
        btn.disabled = false;
        input.focus();
      }
    }

    async function resetChat() {
      await fetch("/api/chat/reset", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ session_id: sessionId }),
      });
      const container = document.getElementById("chatMessages");
      container.innerHTML = "";
      appendMessage("assistant", "Conversación reiniciada. ¿Qué deseas consultar o modificar en Microsoft Project / Excel?", "Sistema");
    }

    document.getElementById("chatInput").addEventListener("keydown", (ev) => {
      if (ev.key === "Enter" && !ev.shiftKey) {
        ev.preventDefault();
        sendChatMessage();
      }
    });

    /* Inspector Técnico MCP */
    async function loadSchema() {
      const badge = document.getElementById("serverBadge");
      badge.textContent = "MCP: conectando...";
      try {
        const res = await fetch("/api/schema");
        const data = await res.json();
        if (data.status !== "ok") {
          badge.textContent = "MCP: error";
          document.getElementById("respOutput").textContent = JSON.stringify(data, null, 2);
          return;
        }
        schemaData = data;
        badge.textContent = `MCP listo (${data.tools.length} tools · ${data.resources.length} res)`;
        renderSidebar();
        if (!selected && data.tools.length > 0) {
          selectTool(data.tools[0].name);
        }
      } catch (err) {
        badge.textContent = "MCP: error de red";
        document.getElementById("respOutput").textContent = String(err);
      }
    }

    function renderSidebar() {
      const toolsDiv = document.getElementById("toolsList");
      toolsDiv.innerHTML = "";
      for (const t of schemaData.tools) {
        const btn = document.createElement("button");
        btn.className = "nav-btn" + (selected && selected.kind === "tool" && selected.name === t.name ? " active" : "");
        btn.textContent = t.name;
        btn.onclick = () => selectTool(t.name);
        toolsDiv.appendChild(btn);
      }

      const resDiv = document.getElementById("resourcesList");
      resDiv.innerHTML = "";
      for (const r of schemaData.resources) {
        const btn = document.createElement("button");
        btn.className = "nav-btn" + (selected && selected.kind === "resource" && selected.uri === r.uri ? " active" : "");
        btn.textContent = r.uri;
        btn.onclick = () => selectResource(r.uri);
        resDiv.appendChild(btn);
      }
    }

    function selectTool(name) {
      const t = schemaData.tools.find(x => x.name === name);
      if (!t) return;
      selected = { kind: "tool", name: t.name };
      renderSidebar();
      document.getElementById("itemTitle").textContent = t.name;
      document.getElementById("itemKind").textContent = "Tool";
      document.getElementById("itemDesc").textContent = t.description || "Sin descripción";
      document.getElementById("argsBox").style.display = "block";
      document.getElementById("presetBtn").style.display = "inline-block";
      document.getElementById("runBtn").textContent = "Ejecutar Herramienta";
      document.getElementById("schemaPreview").textContent = JSON.stringify(t.inputSchema || {}, null, 2);
      resetPreset();
    }

    function selectResource(uri) {
      const r = schemaData.resources.find(x => x.uri === uri);
      if (!r) return;
      selected = { kind: "resource", uri: r.uri };
      renderSidebar();
      document.getElementById("itemTitle").textContent = r.uri;
      document.getElementById("itemKind").textContent = "Resource";
      document.getElementById("itemDesc").textContent = r.description || r.name || "Recurso de solo lectura";
      document.getElementById("argsBox").style.display = "none";
      document.getElementById("presetBtn").style.display = "none";
      document.getElementById("runBtn").textContent = "Leer Recurso";
      document.getElementById("schemaPreview").textContent = JSON.stringify(r, null, 2);
    }

    function resetPreset() {
      if (!selected || selected.kind !== "tool") return;
      const preset = (schemaData.presets && schemaData.presets[selected.name]) || {};
      document.getElementById("argsInput").value = JSON.stringify(preset, null, 2);
    }

    async function runSelected() {
      if (!selected) return;
      const meta = document.getElementById("respMeta");
      const out = document.getElementById("respOutput");
      meta.className = "muted";
      meta.textContent = "Ejecutando por transporte stdio...";
      try {
        let res;
        if (selected.kind === "tool") {
          let parsedArgs = {};
          const rawTxt = document.getElementById("argsInput").value.trim();
          if (rawTxt) {
            parsedArgs = JSON.parse(rawTxt);
          }
          res = await fetch("/api/call-tool", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ name: selected.name, arguments: parsedArgs }),
          });
        } else {
          res = await fetch("/api/read-resource", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ uri: selected.uri }),
          });
        }
        const payload = await res.json();
        const inner = payload.output || payload;
        const innerStatus = inner && typeof inner === "object" ? inner.status : null;
        if (payload.status !== "ok" || payload.is_error || innerStatus === "error") {
          meta.className = "pill-err";
        } else if (innerStatus === "pending_confirmation") {
          meta.className = "pill-warn";
        } else {
          meta.className = "pill-ok";
        }
        meta.textContent = `${payload.elapsed_ms ?? 0} ms · status=${innerStatus || payload.status}`;
        out.textContent = JSON.stringify(payload.output !== undefined ? payload.output : payload, null, 2);
      } catch (err) {
        meta.className = "pill-err";
        meta.textContent = "Error de formato o red";
        out.textContent = String(err);
      }
    }

    /* === Flujo Interactivo: Propuesta BC3 -> Elementos de Ejecución === */
    let propState = {
      activeId: null,
      summary: null,
      elements: [],
      selectedCode: null,
      selectedDetail: null,
      checkedCodes: new Set(),
      alertsOpen: true,
      viewMode: "table",
      ganttByCode: {},
      scurveByMonth: {},
      ganttLinkMode: false,
      ganttLinkSrc: null,
      ganttJustDragged: false,
    };

    function setPropStatus(msg, kind) {
      const el = document.getElementById("propStatusMsg");
      if (!el) return;
      el.textContent = msg;
      el.style.color = kind === "err" ? "#f87171" : (kind === "ok" ? "#4ade80" : (kind === "warn" ? "#fde68a" : "#94a3b8"));
    }

    async function callMcpTool(name, args) {
      const res = await fetch("/api/call-tool", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ name, arguments: args || {} }),
      });
      const payload = await res.json();
      if (payload.status !== "ok") {
        return { status: "error", message: payload.message || "Error HTTP llamando a tool MCP." };
      }
      return payload.output !== undefined ? payload.output : payload;
    }

    async function uploadBc3FileObject(file) {
      if (!file) return;
      const lowerName = String(file.name || "").toLowerCase();
      if (lowerName.endsWith(".xml")) {
        await auditUploadedXmlFileObject(file);
        return;
      }
      if (lowerName.endsWith(".xlsx") || lowerName.endsWith(".xlsm")) {
        setPropStatus(`Subiendo y analizando Excel ${file.name}...`, "info");
        try {
          const buf = await file.arrayBuffer();
          const res = await fetch(`/api/propuesta/upload-excel?filename=${encodeURIComponent(file.name)}`, {
            method: "POST",
            headers: { "Content-Type": "application/octet-stream" },
            body: buf,
          });
          const data = await res.json();
          if (!res.ok || data.status !== "ok") {
            setPropStatus(`Error subiendo Excel: ${data.message || "archivo inválido"}`, "err");
            return;
          }
          document.getElementById("propRutaBc3").value = data.ruta_excel;
          const dl = document.getElementById("propHojaList");
          if (dl) {
            dl.innerHTML = (data.hojas || [])
              .map(h => `<option value="${escapeHtml(h.nombre)}">${h.es_presupuesto ? `${h.total_partidas} part. · ${Number(h.total_con_ci || 0).toLocaleString("es-ES", { maximumFractionDigits: 0 })} €` : "no presupuestaria"}</option>`)
              .join("");
          }
          if (data.hoja_recomendada) {
            document.getElementById("propHoja").value = data.hoja_recomendada;
          }
          const rec = (data.hojas || []).find(h => h.nombre === data.hoja_recomendada) || {};
          const ciTag = rec.ci_embebido ? ` · CI embebido ×${rec.coef_ci}` : (rec.coef_ci ? ` · CI ×${rec.coef_ci}` : "");
          setPropStatus(
            `Excel validado: ${data.source_name} · hoja '${data.hoja_recomendada || ""}' (${rec.total_capitulos || 0} cap., ${rec.total_partidas || 0} partidas, ${Number(rec.total_con_ci || 0).toLocaleString("es-ES", { minimumFractionDigits: 2 })} EUR c/CI${ciTag}). Pulsa "Generar Propuesta".`,
            "ok"
          );
        } catch (err) {
          setPropStatus(`Error de red subiendo Excel: ${String(err)}`, "err");
        }
        return;
      }
      setPropStatus(`Subiendo y validando ${file.name}...`, "info");
      try {
        const buf = await file.arrayBuffer();
        const res = await fetch(`/api/propuesta/upload-bc3?filename=${encodeURIComponent(file.name)}`, {
          method: "POST",
          headers: { "Content-Type": "application/octet-stream" },
          body: buf,
        });
        const data = await res.json();
        if (!res.ok || data.status !== "ok") {
          setPropStatus(`Error subiendo archivo: ${data.message || "archivo inválido"}`, "err");
          return;
        }
        document.getElementById("propRutaBc3").value = data.ruta_bc3;
        setPropStatus(`BC3 validado: ${data.source_name} (${data.total_capitulos} cap., ${data.total_partidas} partidas, ${Number(data.total_con_ci || 0).toLocaleString("es-ES", { minimumFractionDigits: 2 })} EUR c/CI). Pulsa "Generar Propuesta".`, "ok");
      } catch (err) {
        setPropStatus(`Error de red subiendo .bc3: ${String(err)}`, "err");
      }
    }

    async function uploadBc3File(ev) {
      const file = ev && ev.target && ev.target.files ? ev.target.files[0] : null;
      if (!file) return;
      try {
        await uploadBc3FileObject(file);
      } finally {
        ev.target.value = "";
      }
    }

    (function wireProposalDragAndDrop() {
      const pv = document.getElementById("proposalView");
      if (!pv) return;
      pv.addEventListener("dragover", (ev) => {
        ev.preventDefault();
        pv.style.outline = "2px dashed #38bdf8";
      });
      pv.addEventListener("dragleave", (ev) => {
        if (ev.target === pv) pv.style.outline = "";
      });
      pv.addEventListener("drop", async (ev) => {
        ev.preventDefault();
        pv.style.outline = "";
        const file = ev.dataTransfer && ev.dataTransfer.files ? ev.dataTransfer.files[0] : null;
        if (file) await uploadBc3FileObject(file);
      });
    })();

    async function generateProposal() {
      const rutaInput = document.getElementById("propRutaBc3").value.trim().replace(/^["']+|["']+$/g, "");
      const hoja = document.getElementById("propHoja").value.trim();
      const cap = document.getElementById("propCapitulo").value.trim();
      const crit = document.getElementById("propCriterio").value;
      const modoRed = document.getElementById("propModoRed").value;
      const objLineasRaw = document.getElementById("propObjLineas").value.trim();
      const plazoRaw = document.getElementById("propPlazoMeses").value.trim();
      const ing = document.getElementById("propCriterioIng").checked;

      const args = {
        criterio_condensacion: crit,
        modo_red: modoRed,
        aplicar_criterio_ingenieril: ing,
      };
      const lowerRuta = rutaInput.toLowerCase();
      if (lowerRuta.endsWith(".xlsx") || lowerRuta.endsWith(".xlsm")) {
        args.ruta_excel = rutaInput;
        if (hoja) args.hoja = hoja;
      } else if (rutaInput) {
        args.ruta_bc3 = rutaInput;
      } else if (hoja) {
        args.hoja = hoja;
      }
      if (cap) args.codigo_capitulo = cap;
      if (objLineasRaw) args.objetivo_lineas = parseInt(objLineasRaw, 10);
      if (plazoRaw) args.plazo_objetivo_meses = parseFloat(plazoRaw);
      const bankSel = document.getElementById("propBancoSelect");
      if (bankSel && bankSel.value) args.banco_id = bankSel.value;

      setPropStatus("Generando propuesta determinista en formualizer...", "info");
      const out = await callMcpTool("proponer_elementos_ejecucion", args);
      if (out.status !== "ok") {
        setPropStatus(`Error generando propuesta: ${out.message || out.mensaje || JSON.stringify(out)}`, "err");
        return;
      }
      propState.activeId = out.propuesta_id;
      propState.selectedCode = null;
      propState.selectedDetail = null;
      propState.checkedCodes.clear();
      setPropStatus(`Propuesta ${out.propuesta_id} v${out.version} generada (${out.total_elementos_ejecucion} EE, ${out.cobertura_presupuestaria_pct}% cobertura).`, "ok");
      await refreshProposalList(false, out.propuesta_id);
      await loadProposalSummary(out.propuesta_id);
    }

    async function refreshProposalList(reloadActive, forceId) {
      refreshCorporateBanksDropdown(false);
      const out = await callMcpTool("consultar_propuesta_elementos", { listar_propuestas: true });
      if (out.status !== "ok") {
        return;
      }
      const sel = document.getElementById("propSelect");
      sel.innerHTML = "";
      const list = Array.isArray(out.propuestas) ? out.propuestas : [];
      if (list.length === 0) {
        const opt = document.createElement("option");
        opt.value = "";
        opt.textContent = "(Sin propuestas)";
        sel.appendChild(opt);
        return;
      }
      const targetId = forceId || propState.activeId || out.propuesta_activa_id || list[list.length - 1].propuesta_id;
      propState.proposalsList = list;
      for (const p of list) {
        const opt = document.createElement("option");
        opt.value = p.propuesta_id;
        const scTag = p.escenario_etiqueta ? ` [${p.escenario_etiqueta}]` : "";
        opt.textContent = `${p.propuesta_id} (v${p.version} · ${p.total_elementos_ejecucion} EE)${scTag}`;
        if (p.propuesta_id === targetId) opt.selected = true;
        sel.appendChild(opt);
      }
      propState.activeId = targetId;
      if (reloadActive || !propState.summary || propState.summary.propuesta_id !== targetId) {
        await loadProposalSummary(targetId);
      }
    }

    async function selectActiveProposal(pid) {
      if (!pid) return;
      propState.activeId = pid;
      propState.selectedCode = null;
      propState.selectedDetail = null;
      propState.checkedCodes.clear();
      await loadProposalSummary(pid);
    }

    async function applyProposalServerFilter() {
      if (!propState.activeId) return;
      await loadProposalSummary(propState.activeId);
    }

    async function loadProposalSummary(pid) {
      const cap = document.getElementById("propFilterCap").value || null;
      const args = { propuesta_id: pid, limite: 500 };
      if (cap) args.capitulo = cap;
      const out = await callMcpTool("consultar_propuesta_elementos", args);
      if (out.status !== "ok") {
        setPropStatus(`Error consultando propuesta: ${out.message || JSON.stringify(out)}`, "err");
        return;
      }
      applyProposalSummary(out);
    }

    function applyProposalSummary(out) {
      propState.summary = out;
      propState.activeId = out.propuesta_id;
      propState.elements = Array.isArray(out.elementos_vista_previa) ? out.elementos_vista_previa : [];
      document.getElementById("kpiPropId").textContent = `${out.propuesta_id} · v${out.version}`;
      document.getElementById("kpiRatio").textContent = `${out.total_partidas_alcance_origen} → ${out.total_elementos_ejecucion} (${out.ratio_condensacion}x)`;
      const cov = Number(out.cobertura_presupuestaria_pct ?? 0);
      const bacStr = Number(out.bac_total_con_ci || 0).toLocaleString("es-ES", { maximumFractionDigits: 0 });
      const kpiBac = document.getElementById("kpiBac");
      kpiBac.textContent = `${bacStr} € · ${cov.toFixed(1)}%`;
      kpiBac.style.color = cov >= 99.9 ? "#4ade80" : "#fbbf24";
      const cal = out.calendario || null;
      const calSuffix = (cal && cal.personalizado)
        ? ` · Fin ${cal.fecha_fin_estimada} (${cal.festivos_en_plazo_count} fest.)`
        : "";
      const kpiDur = document.getElementById("kpiDur");
      kpiDur.textContent = `${out.duracion_estimada_red_dias} d (${out.duracion_estimada_meses} m) · 🔥 ${out.total_elementos_criticos ?? 0} crít.${calSuffix}`;
      if (cal && cal.fecha_inicio_laboral) {
        kpiDur.title = `Inicio: ${cal.fecha_inicio_laboral} → Fin: ${cal.fecha_fin_estimada} (${cal.dias_naturales} días nat., ${cal.festivos_en_plazo_count} fest.)`;
      }
      const calBtn = document.getElementById("propCalBtn");
      if (calBtn && cal) {
        if (cal.personalizado) {
          calBtn.textContent = `🗓️ ${cal.perfil_nombre_corto || "Custom"} (${cal.festivos_en_plazo_count} fest.)`;
        } else {
          calBtn.textContent = "🗓️ Estándar";
        }
      }
      document.getElementById("kpiAlerts").textContent = `${out.total_observaciones_cuestionables ?? 0} alerta(s) · ${out.partidas_sin_asignar_count ?? 0} s/a`;
      document.getElementById("propUndoBtn").disabled = !out.puede_deshacer;
      document.getElementById("propPaginationInfo").textContent = `Mostrando ${propState.elements.length} de ${out.total_filtrados ?? propState.elements.length} EE`;

      const selCap = document.getElementById("propFilterCap");
      const prevCap = selCap.value;
      const caps = Array.isArray(out.capitulos_disponibles) ? out.capitulos_disponibles : [];
      selCap.innerHTML = "<option value=''>Todos los cap.</option>";
      for (const c of caps) {
        const opt = document.createElement("option");
        opt.value = c;
        opt.textContent = c;
        if (c === prevCap) opt.selected = true;
        selCap.appendChild(opt);
      }

      renderProposalAlerts(out);
      renderProposalWorkspace();
    }

    function togglePropAlertsBody() {
      propState.alertsOpen = !propState.alertsOpen;
      document.getElementById("propAlertsBody").style.display = propState.alertsOpen ? "block" : "none";
    }

    function renderProposalAlerts(out) {
      const banner = document.getElementById("propAlertsBanner");
      const title = document.getElementById("propAlertsTitle");
      const body = document.getElementById("propAlertsBody");
      const obs = Array.isArray(out.observaciones_cuestionables) ? out.observaciones_cuestionables : [];
      const unas = Array.isArray(out.partidas_sin_asignar_vista_previa) ? out.partidas_sin_asignar_vista_previa : [];
      if (obs.length === 0 && unas.length === 0) {
        banner.classList.add("hidden");
        return;
      }
      banner.classList.remove("hidden");
      title.textContent = `Cuestionamientos detectados (${out.total_observaciones_cuestionables ?? obs.length}) · Partidas sin asignar (${out.partidas_sin_asignar_count ?? unas.length})`;
      let html = "<ul>";
      for (const o of obs.slice(0, 12)) {
        const btn = o.codigo_elemento
          ? ` <button class='mini-btn' onclick="inspectElement('${escapeHtml(o.codigo_elemento)}')">Ver</button> <button class='mini-btn' onclick="questionElementInChat('${escapeHtml(o.codigo_elemento)}')">💬 Cuestionar</button>`
          : "";
        html += `<li><strong>[${escapeHtml(o.severidad || "info")}]</strong> ${escapeHtml(o.mensaje || "")}${btn}</li>`;
      }
      if (unas.length > 0) {
        html += `<li><strong>Partidas pendientes:</strong> ${unas.slice(0, 6).map(u => `${escapeHtml(u.codigo)} (#${u.orden}, ${Math.round((u.factor_pendiente || 0) * 100)}%)`).join(", ")}${unas.length > 6 ? "…" : ""}</li>`;
      }
      html += "</ul>";
      body.innerHTML = html;
      body.style.display = propState.alertsOpen ? "block" : "none";
    }

    function toggleAllProposalRows(checked) {
      propState.checkedCodes.clear();
      if (checked) {
        for (const el of getFilteredProposalElements()) {
          propState.checkedCodes.add(el.codigo_elemento);
        }
      }
      renderProposalTable();
    }

    function toggleProposalRow(code, checked) {
      if (checked) propState.checkedCodes.add(code);
      else propState.checkedCodes.delete(code);
    }

    function getFilteredProposalElements() {
      const q = (document.getElementById("propFilterText").value || "").trim().toLowerCase();
      const onlyAlerts = document.getElementById("propFilterOnlyAlerts").checked;
      const critEl = document.getElementById("propFilterOnlyCritical");
      const onlyCrit = !!(critEl && critEl.checked);
      return propState.elements.filter(el => {
        if (onlyAlerts && (!el.alertas || el.alertas.length === 0)) return false;
        if (onlyCrit && (!el.critica || el.es_loe)) return false;
        if (!q) return true;
        const hay = `${el.codigo_elemento || ""} ${el.nombre_tarea || ""} ${el.subcontrata_o_lote || ""} ${el.partida_conductora_codigo || ""}`.toLowerCase();
        return hay.includes(q);
      });
    }

    function setProposalViewMode(mode) {
      const allowed = ["table", "gantt", "scurve", "split"];
      propState.viewMode = allowed.includes(mode) ? mode : "table";
      const pillMap = {
        table: "viewPillTable",
        gantt: "viewPillGantt",
        scurve: "viewPillScurve",
        split: "viewPillSplit",
      };
      for (const [k, id] of Object.entries(pillMap)) {
        const el = document.getElementById(id);
        if (el) el.classList.toggle("active", k === propState.viewMode);
      }
      renderProposalWorkspace();
    }

    function renderProposalWorkspace() {
      const mode = propState.viewMode || "table";
      const showTable = mode === "table";
      const showGantt = mode === "gantt" || mode === "split";
      const showScurve = mode === "scurve" || mode === "split";

      const tblWrap = document.getElementById("propTableWrap");
      const gWrap = document.getElementById("propGanttWrap");
      const sWrap = document.getElementById("propSCurveWrap");
      if (tblWrap) tblWrap.style.display = showTable ? "block" : "none";
      if (gWrap) gWrap.style.display = showGantt ? "block" : "none";
      if (sWrap) sWrap.style.display = showScurve ? "block" : "none";

      const slackWrap = document.getElementById("ganttSlackWrap");
      const sortSel = document.getElementById("ganttSortOrder");
      const zoomSel = document.getElementById("ganttZoom");
      if (slackWrap) slackWrap.style.display = showGantt ? "inline-flex" : "none";
      if (sortSel) sortSel.style.display = showGantt ? "inline-block" : "none";
      if (zoomSel) zoomSel.style.display = showGantt ? "inline-block" : "none";

      if (showTable) renderProposalTable();
      if (showGantt) renderProposalGantt();
      if (showScurve) renderProposalSCurve();
    }

    function _getProposalDm() {
      const cs = propState.summary && propState.summary.curva_s;
      const raw = cs && cs.dias_laborables_mes ? Number(cs.dias_laborables_mes) : 22.0;
      return raw > 0 ? raw : 22.0;
    }

    function _parseRefDateIso() {
      const inp = document.getElementById("propRefStartDate");
      const raw = inp ? String(inp.value || "").trim() : "";
      if (!/^\d{4}-\d{2}-\d{2}$/.test(raw)) return null;
      const dt = new Date(`${raw}T00:00:00`);
      return Number.isNaN(dt.getTime()) ? null : dt;
    }

    function _isoLocalDate(dt) {
      const y = dt.getFullYear();
      const m = String(dt.getMonth() + 1).padStart(2, "0");
      const d = String(dt.getDate()).padStart(2, "0");
      return `${y}-${m}-${d}`;
    }

    function formatLaborDayAsDate(laborDay, dm) {
      const ref = _parseRefDateIso();
      if (!ref) return `d${Number(laborDay || 0).toFixed(1).replace(/\.0$/, "")}`;
      const cal = propState.summary && propState.summary.calendario;
      if (cal && cal.personalizado) {
        const festSet = new Set(Array.isArray(cal.festivos_fechas) ? cal.festivos_fechas : []);
        const summerMode = cal.jornada_verano || "ninguna";
        const isNonWork = (dt) => {
          const wd = dt.getDay();
          return wd === 0 || wd === 6 || festSet.has(_isoLocalDate(dt));
        };
        const d = new Date(ref.getTime());
        while (isNonWork(d)) d.setDate(d.getDate() + 1);
        let rem = Math.max(0, Number(laborDay || 0));
        let guard = 0;
        while (rem > 1e-6 && guard < 15000) {
          guard++;
          if (!isNonWork(d)) {
            const md = (d.getMonth() + 1) * 100 + d.getDate();
            const cap = (summerMode === "intensiva_7h" && md >= 715 && md <= 831) ? (420 / 480) : 1.0;
            if (rem <= cap + 1e-6) break;
            rem -= cap;
          }
          d.setDate(d.getDate() + 1);
        }
        while (isNonWork(d)) d.setDate(d.getDate() + 1);
        return d.toLocaleDateString("es-ES", { day: "2-digit", month: "2-digit", year: "2-digit" });
      }
      const scale = 30.4 / (dm > 0 ? dm : 22.0);
      const offsetCal = Math.round(Number(laborDay || 0) * scale);
      const d = new Date(ref.getTime());
      d.setDate(d.getDate() + offsetCal);
      return d.toLocaleDateString("es-ES", { day: "2-digit", month: "2-digit", year: "2-digit" });
    }

    function formatMonthLabel(monthIndex1, dm) {
      const ref = _parseRefDateIso();
      if (!ref) return `M${monthIndex1}`;
      const offsetCal = Math.round((monthIndex1 - 1) * 30.4);
      const d = new Date(ref.getTime());
      d.setDate(d.getDate() + offsetCal);
      const mStr = d.toLocaleDateString("es-ES", { month: "short" }).replace(".", "");
      const yStr = String(d.getFullYear()).slice(-2);
      return `M${monthIndex1} (${mStr} ${yStr})`;
    }

    function _extractPredBaseCode(rawSpec, knownCodesLower) {
      const tok = String(rawSpec || "").trim();
      if (!tok) return "";
      const tokLow = tok.toLowerCase();
      if (knownCodesLower.has(tokLow)) return knownCodesLower.get(tokLow);
      const base = tok.split(":")[0].trim().toLowerCase();
      if (knownCodesLower.has(base)) return knownCodesLower.get(base);
      return tok.split(":")[0].trim();
    }

    function renderProposalTable() {
      const tbody = document.getElementById("propTableBody");
      if (!tbody) return;
      const rows = getFilteredProposalElements();
      if (rows.length === 0) {
        tbody.innerHTML = "<tr><td colspan='10' style='color:var(--muted);padding:16px;text-align:center;'>No hay elementos que coincidan con el filtro.</td></tr>";
        return;
      }
      let html = "";
      for (const el of rows) {
        const c = el.codigo_elemento || "";
        const cEsc = escapeHtml(c);
        const isSel = propState.selectedCode === c;
        const hasAlert = Array.isArray(el.alertas) && el.alertas.length > 0;
        const cls = (isSel ? "selected-row " : "") + (hasAlert ? "alert-row" : "");
        const chk = propState.checkedCodes.has(c) ? "checked" : "";
        const relLbl = el.relacion_interna === "secuencial" ? "SUM" : "MAX";
        const alertsHtml = hasAlert ? `<span class='alert-pill'>${el.alertas.length}</span>` : "";
        const critHtml = (el.critica && !el.es_loe) ? "<span class='badge-crit' title='Ruta crítica (holgura 0d)'>🔥</span>" : "";
        const loeHtml = el.es_loe ? "<span class='badge-loe' title='Hamaca LOE / transversal'>LOE</span>" : "";
        const preds = (el.predecesoras_internas || []).join(", ");
        html += `<tr class='${cls}'>
          <td><input type='checkbox' ${chk} onchange="toggleProposalRow('${cEsc}', this.checked)" /></td>
          <td><strong>${cEsc}</strong>${critHtml}${loeHtml}${alertsHtml}</td>
          <td>${escapeHtml(el.capitulo_origen_wbs || el.capitulo_padre_wbs || "")}</td>
          <td>${escapeHtml(el.nombre_tarea || "")}</td>
          <td>${el.num_partidas_condensadas ?? 0}<br/><span style='color:var(--muted);font-size:0.7rem;'>${escapeHtml(el.partida_conductora_codigo || "")}</span></td>
          <td>${relLbl}</td>
          <td>${el.duracion_dias ?? 0}</td>
          <td>${Number(el.bac_coste_con_ci || 0).toLocaleString("es-ES", { maximumFractionDigits: 0 })}</td>
          <td style='font-size:0.72rem;color:var(--muted);max-width:110px;word-break:break-word;'>${escapeHtml(preds)}</td>
          <td style='white-space:nowrap;'>
            <button class='mini-btn' onclick="inspectElement('${cEsc}')" title='Inspeccionar y editar'>🔎</button>
            <button class='mini-btn' onclick="questionElementInChat('${cEsc}')" title='Cuestionar en Chat Gemini'>💬</button>
            <button class='mini-btn danger' onclick="deleteProposalElement('${cEsc}')" title='Eliminar EE'>🗑️</button>
          </td>
        </tr>`;
      }
      tbody.innerHTML = html;
    }

    function updateGanttHover(code) {
      const banner = document.getElementById("ganttHoverBanner");
      if (!banner) return;
      const el = propState.ganttByCode[code];
      if (!el) return;
      const dm = _getProposalDm();
      const es = Number(el.es_dias || 0);
      const ef = Number(el.ef_dias ?? (es + Number(el.duracion_dias || 0)));
      const slack = Number(el.holgura_total_dias || 0);
      const estado = el.es_loe ? "LOE (hamaca)" : (el.critica ? "🔥 Ruta Crítica" : `No crítica (holgura +${slack} d)`);
      const preds = (el.predecesoras_internas || []).join(", ") || "Ninguna";
      const gov = el.partida_conductora_codigo || "—";
      const bacStr = Number(el.bac_coste_con_ci || 0).toLocaleString("es-ES", { maximumFractionDigits: 0 });
      const dIni = formatLaborDayAsDate(es, dm);
      const dFin = formatLaborDayAsDate(ef, dm);
      banner.innerHTML = `<strong>${escapeHtml(el.codigo_elemento || "")}</strong> · ${escapeHtml((el.nombre_tarea || "").slice(0, 56))} — `
        + `<span>ES d${es} (${escapeHtml(dIni)}) → EF d${ef} (${escapeHtml(dFin)})</span> · `
        + `<strong>${el.duracion_dias ?? 0} d</strong> · <span>${escapeHtml(estado)}</span> · `
        + `<span>${bacStr} €</span> · <span>Cond: ${escapeHtml(gov)}</span> · <span>Pred: ${escapeHtml(preds)}</span>`;
    }

    function renderProposalGantt() {
      const wrap = document.getElementById("propGanttWrap");
      if (!wrap) return;
      if (!propState.summary || propState.elements.length === 0) {
        wrap.innerHTML = "<div class='gantt-wrap' style='padding:18px;text-align:center;color:var(--muted);font-size:0.82rem;'>Sin propuesta cargada. Genera o selecciona una propuesta para ver el Mini-Gantt CPM.</div>";
        return;
      }
      const rows = getFilteredProposalElements().slice();
      if (rows.length === 0) {
        wrap.innerHTML = "<div class='gantt-wrap' style='padding:18px;text-align:center;color:var(--muted);font-size:0.82rem;'>Ningún Elemento de Ejecución coincide con los filtros actuales.</div>";
        return;
      }
      const sortMode = (document.getElementById("ganttSortOrder") || {}).value || "orden";
      if (sortMode === "es") {
        rows.sort((a, b) => (Number(a.es_dias || 0) - Number(b.es_dias || 0)) || (Number(a.orden || 0) - Number(b.orden || 0)));
      } else {
        rows.sort((a, b) => Number(a.orden || 0) - Number(b.orden || 0));
      }

      const showSlack = !!(document.getElementById("ganttShowSlack") && document.getElementById("ganttShowSlack").checked);
      const zoom = Number((document.getElementById("ganttZoom") || {}).value || 1) || 1;
      const dm = _getProposalDm();

      const knownLower = new Map();
      const predSetByCode = new Map();
      const succSetByCode = new Map();
      propState.ganttByCode = {};
      for (const el of propState.elements) {
        const cc = String(el.codigo_elemento || "");
        knownLower.set(cc.toLowerCase(), cc);
        propState.ganttByCode[cc] = el;
      }
      for (const el of propState.elements) {
        const cc = String(el.codigo_elemento || "");
        const pSet = new Set();
        for (const rawP of (el.predecesoras_internas || [])) {
          const base = _extractPredBaseCode(rawP, knownLower);
          if (base && base !== cc) {
            pSet.add(base);
            if (!succSetByCode.has(base)) succSetByCode.set(base, new Set());
            succSetByCode.get(base).add(cc);
          }
        }
        predSetByCode.set(cc, pSet);
      }

      const selCode = propState.selectedCode || "";
      const selEl = selCode ? propState.ganttByCode[selCode] : null;
      const selPreds = selCode ? (predSetByCode.get(selCode) || new Set()) : new Set();
      const selSuccs = selCode ? (succSetByCode.get(selCode) || new Set()) : new Set();
      const linkSrcCode = propState.ganttLinkMode ? (propState.ganttLinkSrc || "") : "";

      let maxDay = Number(propState.summary.duracion_estimada_red_dias || 0);
      for (const el of rows) {
        const ef = Number(el.ef_dias ?? (Number(el.es_dias || 0) + Number(el.duracion_dias || 0)));
        const lf = showSlack ? ef + Math.max(0, Number(el.holgura_total_dias || 0)) : ef;
        if (ef > maxDay) maxDay = ef;
        if (lf > maxDay) maxDay = lf;
      }
      const totalDur = Math.max(dm, maxDay);
      const nMonths = Math.max(1, Math.ceil(totalDur / dm));
      const trackPx = Math.round(Math.max(580, nMonths * 66) * zoom);
      const pxPerDay = trackPx / totalDur;

      let tickHtml = "";
      let gridlineHtml = "";
      const stepMonths = (trackPx / nMonths) < 52 ? Math.ceil(52 / (trackPx / nMonths)) : 1;
      for (let m = 0; m < nMonths; m++) {
        const x = Math.round(m * dm * pxPerDay);
        gridlineHtml += `<div class='gantt-gridline' style='left:${x}px;'></div>`;
        if (m % stepMonths === 0) {
          const lbl = formatMonthLabel(m + 1, dm);
          tickHtml += `<div class='gantt-tick' style='left:${x}px;'>${escapeHtml(lbl)}<br/><span style='opacity:0.65;'>d${Math.round(m * dm)}</span></div>`;
        }
      }

      let rowsHtml = "";
      for (const el of rows) {
        const c = String(el.codigo_elemento || "");
        const cEsc = escapeHtml(c);
        const es = Math.max(0, Number(el.es_dias || 0));
        const dur = Math.max(0, Number(el.duracion_dias || 0));
        const ef = Math.max(es, Number(el.ef_dias ?? (es + dur)));
        const slack = Math.max(0, Number(el.holgura_total_dias || 0));
        const hasAlert = Array.isArray(el.alertas) && el.alertas.length > 0;
        const barLeft = Math.round(es * pxPerDay);
        const barWidth = Math.max(6, Math.round((ef - es) * pxPerDay));
        const barCls = (el.es_loe ? "loe" : (el.critica ? "critical" : "normal")) + (hasAlert ? " has-alert" : "");
        const rowCls = (c === selCode ? " selected" : "")
          + (c === linkSrcCode ? " link-src" : "")
          + (selPreds.has(c) ? " pred-rel" : "")
          + (selSuccs.has(c) ? " succ-rel" : "");
        let slackHtml = "";
        if (showSlack && !el.es_loe && !el.critica && slack > 0.05) {
          const slLeft = barLeft + barWidth;
          const slWidth = Math.max(3, Math.round(slack * pxPerDay));
          slackHtml = `<div class='gantt-slack' style='left:${slLeft}px;width:${slWidth}px;' title='Holgura total: +${slack} d'></div>`;
        }
        const barLabel = barWidth >= 34 ? `${dur}d` : (el.es_loe && barWidth >= 22 ? "LOE" : "");
        const badge = el.es_loe ? "<span class='badge-loe'>LOE</span>" : (el.critica ? "<span class='badge-crit'>🔥</span>" : "");
        const alertDot = hasAlert ? `<span class='alert-pill'>${el.alertas.length}</span>` : "";
        const gripHtml = (!el.es_loe && !propState.ganttLinkMode)
          ? `<span class='gantt-resize-grip' title='Arrastra para ajustar duración fija (d)' onmousedown="startGanttBarResize(event, '${cEsc}', ${pxPerDay}, ${dur})"></span>`
          : "";
        rowsHtml += `<div class='gantt-row${rowCls}' onclick="onGanttRowClick('${cEsc}')" onmouseenter="updateGanttHover('${cEsc}')">
          <div class='gantt-label-col' title='${cEsc} — ${escapeHtml(el.nombre_tarea || "")}'>
            <div class='gantt-label-title'><strong>${cEsc}</strong>${badge}${alertDot} ${escapeHtml(el.nombre_tarea || "")}</div>
            <div class='gantt-label-meta'>${dur} d · ES d${es} → EF d${ef}${slack > 0 && !el.es_loe ? ` · H+${slack}d` : ""}</div>
          </div>
          <div class='gantt-track-col' style='width:${trackPx}px;'>
            ${gridlineHtml}
            ${slackHtml}
            <div id='gbar-${cEsc}' class='gantt-bar ${barCls}' style='left:${barLeft}px;width:${barWidth}px;'>${escapeHtml(barLabel)}${gripHtml}</div>
          </div>
        </div>`;
      }

      const initHint = propState.ganttLinkMode
        ? (linkSrcCode
            ? `🔗 Origen fijado: <strong>${escapeHtml(linkSrcCode)}</strong>. Pulsa ahora la barra <strong>destino</strong> para crear el vínculo.`
            : "🔗 Modo enlace activo: pulsa primero la barra <strong>predecesora (origen)</strong> y luego la <strong>sucesora (destino)</strong>.")
        : (selCode && propState.ganttByCode[selCode]
            ? `Seleccionado: <strong>${escapeHtml(selCode)}</strong> (borde ámbar = predecesoras, borde verde = sucesoras). Arrastra el borde derecho de una barra para ajustar duración.`
            : "Pasa el ratón por una barra para ver fechas/holguras CPM, arrastra su borde derecho para redimensionar o pulsa para editar.");

      const linkBtnCls = propState.ganttLinkMode ? "mini-btn" : "mini-btn";
      const linkBtnStyle = propState.ganttLinkMode ? "background:#b45309;color:#fef3c7;border-color:#f59e0b;" : "";
      const selDurVal = selEl ? Number(selEl.duracion_dias || 0) : "";
      const selRelVal = selEl ? (selEl.relacion_interna === "secuencial" ? "secuencial" : "paralelo") : "paralelo";
      const selPredsStr = selEl ? (Array.isArray(selEl.predecesoras_internas) ? selEl.predecesoras_internas.join(", ") : "") : "";
      const prevLinkType = (document.getElementById("ganttLinkType") || {}).value || "FC";
      const prevLinkLag = (document.getElementById("ganttLinkLag") || {}).value || "0";

      const quickEditorHtml = selEl && !propState.ganttLinkMode
        ? `<div id='ganttQuickEditor' class='gantt-quick-bar' style='border-color:#0284c7;'>
            <strong style='color:#7dd3fc;'>✏️ ${escapeHtml(selCode)}</strong>
            <label>Dur (d) <input id='gqDurInput' type='number' step='0.5' min='0.5' value='${selDurVal}' style='width:62px;' /></label>
            <button class='mini-btn' onclick='clearGanttQuickDur()' title='Volver a duración automática'>Auto</button>
            <label>Eq. <input id='gqEqInput' type='number' step='0.5' min='0.25' placeholder='auto' style='width:58px;' /></label>
            <label>Rel. <select id='gqRelSelect'><option value='paralelo'${selRelVal === "paralelo" ? " selected" : ""}>MAX</option><option value='secuencial'${selRelVal === "secuencial" ? " selected" : ""}>SUM</option></select></label>
            <label style='flex:1;min-width:140px;'>Pred. <input id='gqPredInput' type='text' value='${escapeHtml(selPredsStr)}' style='width:calc(100% - 42px);' /></label>
            <button class='mini-btn' style='background:#059669;color:#fff;border-color:#10b981;' onclick='saveGanttQuickEdit()'>💾 Guardar</button>
            <button class='mini-btn' onclick="openZoningModalForCode('${escapeHtml(selCode)}')">🗺️ Dividir en tramos</button>
          </div>`
        : "";

      wrap.innerHTML = `<div class='gantt-wrap'>
        <div class='gantt-quick-bar'>
          <button class='${linkBtnCls}' style='${linkBtnStyle}' onclick='toggleGanttLinkMode()'>${propState.ganttLinkMode ? "✖️ Salir enlace" : "🔗 Vincular barras"}</button>
          <label>Tipo <select id='ganttLinkType'><option value='FC'${prevLinkType === "FC" ? " selected" : ""}>FC</option><option value='CC'${prevLinkType === "CC" ? " selected" : ""}>CC</option><option value='FF'${prevLinkType === "FF" ? " selected" : ""}>FF</option><option value='CF'${prevLinkType === "CF" ? " selected" : ""}>CF</option></select></label>
          <label>Retardo <input id='ganttLinkLag' type='number' step='1' value='${escapeHtml(prevLinkLag)}' style='width:50px;' /> d</label>
          <span style='flex:1;'></span>
          <span style='color:var(--muted);'>Banco: <strong>${escapeHtml((propState.summary && propState.summary.banco_nombre) || "Estándar")}</strong></span>
        </div>
        ${quickEditorHtml}
        <div class='gantt-legend'>
          <span><i class='gantt-swatch' style='background:#ef4444;'></i>Ruta crítica</span>
          <span><i class='gantt-swatch' style='background:#0ea5e9;'></i>Con holgura</span>
          <span><i class='gantt-swatch' style='background:rgba(56,189,248,0.22);border:1px dashed #7dd3fc;'></i>Holgura total</span>
          <span><i class='gantt-swatch' style='background:#7c3aed;border:1px dashed #c4b5fd;'></i>LOE / Hamaca</span>
          <span><i class='gantt-swatch' style='background:#f59e0b;'></i>Predecesora / origen</span>
          <span><i class='gantt-swatch' style='background:#22c55e;'></i>Sucesora directa</span>
          <span style='flex:1;'></span>
          <span><strong>${rows.length}</strong> EE · Horizonte ${Math.round(totalDur * 10) / 10} d (${nMonths} meses)</span>
        </div>
        <div id='ganttHoverBanner' class='gantt-hover-banner'>${initHint}</div>
        <div class='gantt-scroll'>
          <div class='gantt-grid'>
            <div class='gantt-header-row'>
              <div class='gantt-label-col'>Elemento de Ejecución (clic edita / arrastra)</div>
              <div class='gantt-track-col' style='width:${trackPx}px;'>${tickHtml}</div>
            </div>
            ${rowsHtml}
          </div>
        </div>
      </div>`;
      if (selCode && propState.ganttByCode[selCode] && !propState.ganttLinkMode) {
        updateGanttHover(selCode);
      }
    }

    function toggleScurveFilterScope(checked) {
      propState.scurveFilterScope = !!checked;
      renderProposalSCurve();
    }

    function _computeClientSCurve(elements, dm) {
      if (!elements || elements.length === 0) {
        return { dias_laborables_mes: dm, total_meses: 0, bac_total_con_ci: 0, coste_promedio_mensual: 0, mes_pico: 0, coste_pico_mensual: 0, ratio_pico_promedio: 0, alerta_concentracion_flujo: false, aviso_flujo_caja: null, serie_mensual: [] };
      }
      let maxEf = 0;
      for (const el of elements) {
        const es = Math.max(0, Number(el.es_dias || 0));
        const ef = Math.max(es, Number(el.ef_dias ?? (es + Number(el.duracion_dias || 0))));
        if (ef > maxEf) maxEf = ef;
      }
      const nM = Math.max(1, Math.ceil(Math.max(maxEf, 0.01) / dm));
      const bBac = new Array(nM).fill(0);
      const bLoe = new Array(nM).fill(0);
      const bAct = new Array(nM).fill(0);
      let totBac = 0;
      for (const el of elements) {
        const es = Math.max(0, Number(el.es_dias || 0));
        const ef = Math.max(es, Number(el.ef_dias ?? (es + Number(el.duracion_dias || 0))));
        const span = Math.max(0, ef - es);
        const bac = Number(el.bac_coste_con_ci || 0);
        const isLoe = !!el.es_loe;
        totBac += bac;
        if (span <= 1e-9) {
          const idx = Math.min(nM - 1, Math.max(0, Math.floor(es / dm)));
          bBac[idx] += bac;
          if (isLoe) bLoe[idx] += bac;
          bAct[idx] += 1;
          continue;
        }
        for (let m = 0; m < nM; m++) {
          const lo = m * dm;
          const hi = (m + 1) * dm;
          const ov = Math.max(0, Math.min(hi, ef) - Math.max(lo, es));
          if (ov > 1e-9) {
            const frac = ov / span;
            bBac[m] += bac * frac;
            if (isLoe) bLoe[m] += bac * frac;
            bAct[m] += 1;
          }
        }
      }
      const avgB = nM > 0 ? totBac / nM : 0;
      let peakIdx = 0;
      for (let m = 1; m < nM; m++) {
        if (bBac[m] > bBac[peakIdx]) peakIdx = m;
      }
      const peakCost = bBac[peakIdx] || 0;
      const ratio = avgB > 0 ? Math.round((peakCost / avgB) * 100) / 100 : 0;
      const alerta = nM >= 6 && ratio > 2.5;
      let acc = 0;
      const serie = [];
      for (let m = 0; m < nM; m++) {
        acc += bBac[m];
        const mNum = m + 1;
        serie.push({
          mes: mNum,
          dia_inicio: Math.round(m * dm * 10) / 10,
          dia_fin: Math.round(Math.min(Math.max(maxEf, 0), (m + 1) * dm) * 10) / 10,
          coste_mensual: Math.round(bBac[m] * 100) / 100,
          coste_productivo_mensual: Math.round(Math.max(0, bBac[m] - bLoe[m]) * 100) / 100,
          coste_loe_mensual: Math.round(bLoe[m] * 100) / 100,
          porcentaje_mensual: totBac > 0 ? Math.round((100 * bBac[m] / totBac) * 100) / 100 : 0,
          coste_acumulado: Math.round((mNum === nM ? totBac : acc) * 100) / 100,
          acumulado_pct: totBac > 0 ? (mNum === nM ? 100.0 : Math.round((100 * acc / totBac) * 100) / 100) : 0,
          elementos_activos: bAct[m],
        });
      }
      return {
        dias_laborables_mes: dm,
        total_meses: nM,
        duracion_red_dias: Math.round(maxEf * 100) / 100,
        bac_total_con_ci: Math.round(totBac * 100) / 100,
        coste_promedio_mensual: Math.round(avgB * 100) / 100,
        mes_pico: peakIdx + 1,
        coste_pico_mensual: Math.round(peakCost * 100) / 100,
        ratio_pico_promedio: ratio,
        alerta_concentracion_flujo: alerta,
        aviso_flujo_caja: alerta ? `Pico mensual en Mes ${peakIdx + 1} (${ratio.toFixed(2)}x el promedio): revisar escalonado de frentes.` : null,
        serie_mensual: serie,
      };
    }

    function _getActiveSCurveData() {
      const dm = _getProposalDm();
      const useFiltered = !!propState.scurveFilterScope;
      if (useFiltered) {
        return { data: _computeClientSCurve(getFilteredProposalElements(), dm), filtered: true };
      }
      const auth = propState.summary && propState.summary.curva_s;
      if (auth && Array.isArray(auth.serie_mensual)) {
        return { data: auth, filtered: false };
      }
      return { data: _computeClientSCurve(propState.elements, dm), filtered: false };
    }

    function updateScurveHover(mesNum) {
      const banner = document.getElementById("scurveHoverBanner");
      if (!banner) return;
      const m = propState.scurveByMonth[String(mesNum)];
      if (!m) return;
      const dm = _getProposalDm();
      const lbl = formatMonthLabel(m.mes, dm);
      const eurM = Number(m.coste_mensual || 0).toLocaleString("es-ES", { maximumFractionDigits: 0 });
      const eurAcc = Number(m.coste_acumulado || 0).toLocaleString("es-ES", { maximumFractionDigits: 0 });
      const loeTxt = Number(m.coste_loe_mensual || 0) > 0
        ? ` (incl. LOE: ${Number(m.coste_loe_mensual).toLocaleString("es-ES", { maximumFractionDigits: 0 })} €)`
        : "";
      banner.innerHTML = `<strong>${escapeHtml(lbl)}</strong> · d${m.dia_inicio}–d${m.dia_fin} — `
        + `Producción: <strong>${eurM} €</strong> (${Number(m.porcentaje_mensual || 0).toFixed(1)}%)${escapeHtml(loeTxt)} · `
        + `Acumulado: <strong>${eurAcc} € (${Number(m.acumulado_pct || 0).toFixed(1)}%)</strong> · `
        + `<strong>${m.elementos_activos ?? 0}</strong> EE activos`;
    }

    function renderProposalSCurve() {
      const wrap = document.getElementById("propSCurveWrap");
      if (!wrap) return;
      if (!propState.summary || propState.elements.length === 0) {
        wrap.innerHTML = "<div class='scurve-wrap' style='padding:18px;text-align:center;color:var(--muted);font-size:0.82rem;'>Sin propuesta cargada. Genera o selecciona una propuesta para ver la Curva S mensual.</div>";
        return;
      }
      const { data: cs, filtered } = _getActiveSCurveData();
      const serie = Array.isArray(cs.serie_mensual) ? cs.serie_mensual : [];
      if (serie.length === 0) {
        wrap.innerHTML = "<div class='scurve-wrap' style='padding:18px;text-align:center;color:var(--muted);font-size:0.82rem;'>No hay elementos visibles para calcular la Curva S.</div>";
        return;
      }
      const dm = Number(cs.dias_laborables_mes || _getProposalDm());
      propState.scurveByMonth = {};
      for (const s of serie) propState.scurveByMonth[String(s.mes)] = s;

      const W = 760, H = 290, ML = 68, MR = 52, MT = 22, MB = 42;
      const PW = W - ML - MR;
      const PH = H - MT - MB;
      const maxMonthCost = Math.max(1, ...serie.map(s => Number(s.coste_mensual || 0)), Number(cs.coste_promedio_mensual || 0));
      const yScaleMax = maxMonthCost * 1.15;
      const nM = serie.length;
      const slotW = PW / nM;
      const barW = Math.max(4, Math.min(44, slotW * 0.66));

      let gridSvg = "";
      for (let i = 0; i <= 4; i++) {
        const frac = i / 4;
        const y = MT + PH - frac * PH;
        const valLeft = (yScaleMax * frac);
        const leftLbl = valLeft >= 1e6 ? `${(valLeft / 1e6).toFixed(1)}M` : (valLeft >= 1e3 ? `${Math.round(valLeft / 1e3)}k` : `${Math.round(valLeft)}`);
        const rightLbl = `${Math.round(frac * 100)}%`;
        gridSvg += `<line x1='${ML}' y1='${y.toFixed(1)}' x2='${W - MR}' y2='${y.toFixed(1)}' stroke='rgba(148,163,184,0.16)' stroke-width='1' />`;
        gridSvg += `<text x='${ML - 8}' y='${(y + 3.5).toFixed(1)}' fill='#94a3b8' font-size='10' text-anchor='end'>${leftLbl} €</text>`;
        gridSvg += `<text x='${W - MR + 8}' y='${(y + 3.5).toFixed(1)}' fill='#6ee7b7' font-size='10' text-anchor='start'>${rightLbl}</text>`;
      }

      const avgVal = Number(cs.coste_promedio_mensual || 0);
      const yAvg = MT + PH - (avgVal / yScaleMax) * PH;
      const avgLineSvg = avgVal > 0
        ? `<line x1='${ML}' y1='${yAvg.toFixed(1)}' x2='${W - MR}' y2='${yAvg.toFixed(1)}' stroke='#38bdf8' stroke-width='1.2' stroke-dasharray='5,4' opacity='0.85' />
           <text x='${ML + 4}' y='${Math.max(MT + 10, yAvg - 4).toFixed(1)}' fill='#7dd3fc' font-size='9.5'>Media: ${Math.round(avgVal).toLocaleString("es-ES")} €/mes</text>`
        : "";

      let barsSvg = "";
      let labelsSvg = "";
      const pts = [];
      const xStepLbl = nM > 14 ? Math.ceil(nM / 12) : 1;

      for (let i = 0; i < nM; i++) {
        const s = serie[i];
        const cx = ML + (i + 0.5) * slotW;
        const bx = cx - barW / 2;
        const costTot = Number(s.coste_mensual || 0);
        const costLoe = Math.min(costTot, Number(s.coste_loe_mensual || 0));
        const costProd = Math.max(0, costTot - costLoe);
        const hTot = (costTot / yScaleMax) * PH;
        const hLoe = (costLoe / yScaleMax) * PH;
        const hProd = Math.max(0, hTot - hLoe);
        const yTopProd = MT + PH - hProd;
        const yTopLoe = MT + PH - hTot;
        const isPeak = s.mes === cs.mes_pico;
        const prodColor = isPeak ? "#f59e0b" : "#0ea5e9";

        barsSvg += `<rect x='${bx.toFixed(1)}' y='${yTopProd.toFixed(1)}' width='${barW.toFixed(1)}' height='${hProd.toFixed(1)}' rx='2' fill='${prodColor}' opacity='0.88' onmouseenter='updateScurveHover(${s.mes})' style='cursor:pointer;' />`;
        if (costLoe > 0 && hLoe >= 0.8) {
          barsSvg += `<rect x='${bx.toFixed(1)}' y='${yTopLoe.toFixed(1)}' width='${barW.toFixed(1)}' height='${hLoe.toFixed(1)}' rx='1' fill='#8b5cf6' opacity='0.9' onmouseenter='updateScurveHover(${s.mes})' style='cursor:pointer;' />`;
        }
        // Área interactiva transparente por mes
        barsSvg += `<rect x='${(ML + i * slotW).toFixed(1)}' y='${MT}' width='${slotW.toFixed(1)}' height='${PH}' fill='transparent' onmouseenter='updateScurveHover(${s.mes})' style='cursor:pointer;' />`;

        const pctAcc = Math.max(0, Math.min(100, Number(s.acumulado_pct || 0)));
        const py = MT + PH - (pctAcc / 100) * PH;
        pts.push({ x: cx, y: py, mes: s.mes });

        if (i % xStepLbl === 0 || i === nM - 1) {
          labelsSvg += `<text x='${cx.toFixed(1)}' y='${H - MB + 16}' fill='#94a3b8' font-size='9.5' text-anchor='middle'>M${s.mes}</text>`;
        }
      }

      const linePoints = pts.map(p => `${p.x.toFixed(1)},${p.y.toFixed(1)}`).join(" ");
      const areaPath = pts.length > 0
        ? `M ${pts[0].x.toFixed(1)},${(MT + PH).toFixed(1)} L ${pts.map(p => `${p.x.toFixed(1)},${p.y.toFixed(1)}`).join(" L ")} L ${pts[pts.length - 1].x.toFixed(1)},${(MT + PH).toFixed(1)} Z`
        : "";
      const dotsSvg = pts.map(p => `<circle cx='${p.x.toFixed(1)}' cy='${p.y.toFixed(1)}' r='3.5' fill='#10b981' stroke='#0b1220' stroke-width='1.5' onmouseenter='updateScurveHover(${p.mes})' style='cursor:pointer;' />`).join("");

      const ratioVal = Number(cs.ratio_pico_promedio || 0);
      const ratioColor = cs.alerta_concentracion_flujo ? "#fbbf24" : "#4ade80";
      const ratioHint = cs.alerta_concentracion_flujo ? "⚠️ Pico alto (>2,5×)" : "OK";
      const avisoHtml = cs.aviso_flujo_caja
        ? `<div style='padding:5px 9px;background:#271f0f;border:1px solid #78350f;border-radius:6px;font-size:0.74rem;color:#fde68a;margin-bottom:8px;'>⚠️ ${escapeHtml(cs.aviso_flujo_caja)}</div>`
        : "";

      const tblRows = serie.map(s => {
        const lbl = formatMonthLabel(s.mes, dm);
        const peakMark = s.mes === cs.mes_pico ? " <span class='alert-pill'>PICO</span>" : "";
        const pctAcc = Math.max(0, Math.min(100, Number(s.acumulado_pct || 0)));
        return `<tr onmouseenter='updateScurveHover(${s.mes})'>
          <td><strong>${escapeHtml(lbl)}</strong>${peakMark}</td>
          <td style='color:var(--muted);'>d${s.dia_inicio}–${s.dia_fin}</td>
          <td>${s.elementos_activos ?? 0}</td>
          <td>${Number(s.coste_mensual || 0).toLocaleString("es-ES", { maximumFractionDigits: 0 })} €</td>
          <td>${Number(s.porcentaje_mensual || 0).toFixed(1)}%</td>
          <td>${Number(s.coste_acumulado || 0).toLocaleString("es-ES", { maximumFractionDigits: 0 })} €</td>
          <td style='white-space:nowrap;'>${pctAcc.toFixed(1)}%<span class='scurve-prog-track'><div class='scurve-prog-fill' style='width:${pctAcc.toFixed(1)}%;'></div></span></td>
        </tr>`;
      }).join("");

      const scopeChk = propState.scurveFilterScope ? "checked" : "";
      wrap.innerHTML = `<div class='scurve-wrap'>
        <div class='scurve-header'>
          <h4>📈 Curva S Mensual e Histograma de Producción (${filtered ? "subconjunto filtrado" : "propuesta completa"})</h4>
          <label style='font-size:0.74rem;color:var(--muted);display:inline-flex;align-items:center;gap:4px;cursor:pointer;'>
            <input id='scurveFilterScope' type='checkbox' ${scopeChk} onchange='toggleScurveFilterScope(this.checked)' /> Aplicar filtros actuales a Curva S
          </label>
        </div>
        <div class='scurve-kpis'>
          <div class='scurve-kpi'><div class='lbl'>Horizonte</div><div class='val'>${cs.total_meses} meses (${cs.duracion_red_dias ?? 0} d)</div></div>
          <div class='scurve-kpi'><div class='lbl'>BAC Planificado</div><div class='val'>${Number(cs.bac_total_con_ci || 0).toLocaleString("es-ES", { maximumFractionDigits: 0 })} €</div></div>
          <div class='scurve-kpi'><div class='lbl'>Media Mensual</div><div class='val'>${Number(cs.coste_promedio_mensual || 0).toLocaleString("es-ES", { maximumFractionDigits: 0 })} €/mes</div></div>
          <div class='scurve-kpi'><div class='lbl'>Mes Pico · Ratio</div><div class='val' style='color:${ratioColor};'>M${cs.mes_pico}: ${Number(cs.coste_pico_mensual || 0).toLocaleString("es-ES", { maximumFractionDigits: 0 })} € · ${ratioVal.toFixed(2)}× (${ratioHint})</div></div>
        </div>
        ${avisoHtml}
        <div id='scurveHoverBanner' class='scurve-hover-banner'>Pasa el ratón por cualquier mes del gráfico o de la tabla para ver el desglose de producción y acumulado.</div>
        <div class='scurve-chart-box'>
          <svg viewBox='0 0 ${W} ${H}' role='img' aria-label='Curva S mensual e histograma'>
            ${gridSvg}
            <path d='${areaPath}' fill='rgba(16,185,129,0.12)' />
            ${barsSvg}
            ${avgLineSvg}
            <polyline fill='none' stroke='#10b981' stroke-width='2.4' points='${linePoints}' />
            ${dotsSvg}
            ${labelsSvg}
            <text x='${ML}' y='13' fill='#94a3b8' font-size='9.5'>Barras: EUR/mes (ámbar = pico, violeta = LOE) · Línea: % acumulado Curva S</text>
          </svg>
        </div>
        <div style='max-height:240px;overflow:auto;'>
          <table class='prop-table'>
            <thead><tr><th>Mes</th><th>Días lab.</th><th>EE activos</th><th>Producción</th><th>% mes</th><th>Acumulado</th><th>% Acum.</th></tr></thead>
            <tbody>${tblRows}</tbody>
          </table>
        </div>
      </div>`;
    }

    function exportProposalScheduleCsv() {
      if (!propState.summary || propState.elements.length === 0) {
        setPropStatus("No hay propuesta cargada para exportar.", "warn");
        return;
      }
      const csvCell = (val) => {
        const s = String(val ?? "").replace(/"/g, '""');
        return `"${s}"`;
      };
      const csvNum = (val) => {
        const n = Number(val ?? 0);
        return Number.isNaN(n) ? "" : String(n).replace(".", ",");
      };
      const dm = _getProposalDm();
      const lines = [];
      lines.push(csvCell(`PROPUESTA ${propState.summary.propuesta_id} v${propState.summary.version} - CRONOGRAMA CPM`));
      lines.push(["Codigo", "Capitulo", "Nombre", "Relacion", "Duracion_d", "ES_d", "EF_d", "Inicio_est", "Fin_est", "Holgura_d", "Critica", "LOE", "BAC_EUR", "Predecesoras"].map(csvCell).join(";"));
      for (const el of propState.elements) {
        const es = Number(el.es_dias || 0);
        const ef = Number(el.ef_dias ?? (es + Number(el.duracion_dias || 0)));
        lines.push([
          csvCell(el.codigo_elemento || ""),
          csvCell(el.capitulo_origen_wbs || el.capitulo_padre_wbs || ""),
          csvCell(el.nombre_tarea || ""),
          csvCell(el.relacion_interna || ""),
          csvNum(el.duracion_dias || 0),
          csvNum(es),
          csvNum(ef),
          csvCell(formatLaborDayAsDate(es, dm)),
          csvCell(formatLaborDayAsDate(ef, dm)),
          csvNum(el.holgura_total_dias || 0),
          csvCell(el.critica && !el.es_loe ? "SI" : "NO"),
          csvCell(el.es_loe ? "SI" : "NO"),
          csvNum(el.bac_coste_con_ci || 0),
          csvCell((el.predecesoras_internas || []).join(", ")),
        ].join(";"));
      }
      lines.push("");
      lines.push(csvCell("CURVA S MENSUAL"));
      lines.push(["Mes", "Etiqueta", "Dia_Inicio", "Dia_Fin", "EE_Activos", "Produccion_Mensual_EUR", "LOE_EUR", "Pct_Mensual", "Acumulado_EUR", "Pct_Acumulado"].map(csvCell).join(";"));
      const cs = _getActiveSCurveData().data;
      for (const s of (cs.serie_mensual || [])) {
        lines.push([
          String(s.mes),
          csvCell(formatMonthLabel(s.mes, dm)),
          csvNum(s.dia_inicio),
          csvNum(s.dia_fin),
          String(s.elementos_activos ?? 0),
          csvNum(s.coste_mensual),
          csvNum(s.coste_loe_mensual || 0),
          csvNum(s.porcentaje_mensual),
          csvNum(s.coste_acumulado),
          csvNum(s.acumulado_pct),
        ].join(";"));
      }
      const blob = new Blob(["\uFEFF" + lines.join("\r\n")], { type: "text/csv;charset=utf-8;" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = `${propState.summary.propuesta_id || "propuesta"}_v${propState.summary.version || 1}_cronograma_curva_s.csv`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      setTimeout(() => URL.revokeObjectURL(url), 1000);
      setPropStatus("CSV exportado con cronograma CPM y Curva S mensual.", "ok");
    }

    function exportProposalMspdiXml() {
      if (!propState.summary || !propState.activeId) {
        setPropStatus("No hay propuesta cargada para exportar a MS Project (.xml).", "warn");
        return;
      }
      const refEl = document.getElementById("propRefStartDate");
      const fi = (refEl && refEl.value) ? refEl.value.trim() : "2027-01-11";
      const url = `/api/propuesta/exportar-mspdi?propuesta_id=${encodeURIComponent(propState.activeId)}&fecha_inicio=${encodeURIComponent(fi)}`;
      const a = document.createElement("a");
      a.href = url;
      a.download = `${propState.summary.propuesta_id}_v${propState.summary.version || 1}_msproject.xml`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      setPropStatus("Descargando XML nativo para Microsoft Project (MSPDI)...", "ok");
    }

    function exportProposalDashboardHtml(compararConId) {
      if (!propState.summary || !propState.activeId) {
        setPropStatus("No hay propuesta cargada para exportar a Dashboard (.html).", "warn");
        return;
      }
      const refEl = document.getElementById("propRefStartDate");
      const fi = (refEl && refEl.value) ? refEl.value.trim() : "2027-01-11";
      let url = `/api/propuesta/exportar-dashboard?propuesta_id=${encodeURIComponent(propState.activeId)}&fecha_inicio=${encodeURIComponent(fi)}`;
      if (compararConId) {
        url += `&comparar_con=${encodeURIComponent(compararConId)}`;
      }
      const a = document.createElement("a");
      a.href = url;
      a.download = `${propState.summary.propuesta_id}_v${propState.summary.version || 1}_dashboard.html`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      setPropStatus("Descargando Dashboard ejecutivo HTML 100% offline...", "ok");
    }

    async function onRefStartDateChange() {
      const refEl = document.getElementById("propRefStartDate");
      const fi = (refEl && refEl.value) ? refEl.value.trim() : "";
      renderProposalWorkspace();
      if (propState.activeId && /^\d{4}-\d{2}-\d{2}$/.test(fi)) {
        try {
          const res = await fetch("/api/propuesta/calendario", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ propuesta_id: propState.activeId, fecha_inicio: fi }),
          });
          const data = await res.json();
          if (res.ok && data.status === "ok") {
            applyProposalSummary(data);
          }
        } catch (_err) {
          // Mantener render local si falla la sincronización
        }
      }
    }

    let _calProfilesLoaded = false;

    async function _ensureCalendarProfilesLoaded() {
      if (_calProfilesLoaded) return;
      try {
        const res = await fetch("/api/propuesta/calendarios");
        const data = await res.json();
        if (res.ok && data.status === "ok" && Array.isArray(data.perfiles)) {
          const sel = document.getElementById("calPerfilSelect");
          sel.innerHTML = data.perfiles.map(p =>
            `<option value="${escapeHtml(p.id)}">${escapeHtml(p.nombre)}${p.festivos_base_aprox ? ` (~${p.festivos_base_aprox} fest.)` : ""}</option>`
          ).join("");
          _calProfilesLoaded = true;
        }
      } catch (_err) {
        // Fallback al option estándar
      }
    }

    function _renderCalPreviewBox(cal) {
      const box = document.getElementById("calPreviewBox");
      if (!box || !cal) return;
      const hols = Array.isArray(cal.festivos_en_plazo) ? cal.festivos_en_plazo : [];
      const holTags = hols.slice(0, 12).map(h => `<span class="badge" style="margin:2px;">${escapeHtml(h.fecha)} ${escapeHtml(h.nombre)}</span>`).join(" ");
      const more = hols.length > 12 ? ` <span style="color:var(--muted);">+${hols.length - 12} más</span>` : "";
      box.innerHTML =
        `<div><strong>${escapeHtml(cal.perfil_nombre || "Estándar")}</strong> · Inicio: <strong>${escapeHtml(cal.fecha_inicio_laboral || "-")}</strong> → Fin: <strong>${escapeHtml(cal.fecha_fin_estimada || "-")}</strong> (${cal.dias_naturales || 0} d nat., <strong>${cal.festivos_en_plazo_count || 0}</strong> fest. descontados)</div>` +
        (hols.length ? `<div style="margin-top:6px;">${holTags}${more}</div>` : `<div style="margin-top:4px;color:var(--muted);">Sin festivos descontados en este intervalo.</div>`);
    }

    async function openCalendarModal() {
      if (!propState.activeId || !propState.summary) {
        setPropStatus("Genera o selecciona primero una propuesta para configurar su calendario.", "warn");
        return;
      }
      await _ensureCalendarProfilesLoaded();
      const cal = propState.summary.calendario || {};
      const cfg = cal.config || {};
      document.getElementById("calPerfilSelect").value = cfg.perfil || "estandar_sin_festivos";
      document.getElementById("calVeranoSelect").value = cfg.jornada_verano || "ninguna";
      document.getElementById("calConvenioChk").checked = Boolean(cfg.incluir_puentes_convenio);
      document.getElementById("calTrasladoDomChk").checked = cfg.trasladar_domingos !== false;
      document.getElementById("calExtrasInput").value = Array.isArray(cfg.festivos_extra) ? cfg.festivos_extra.join("\n") : "";
      document.getElementById("calStatusMsg").textContent = "";
      _renderCalPreviewBox(cal);
      document.getElementById("calendarModal").classList.add("open");
    }

    function closeCalendarModal() {
      document.getElementById("calendarModal").classList.remove("open");
    }

    async function saveProposalCalendar() {
      if (!propState.activeId) return;
      const statusEl = document.getElementById("calStatusMsg");
      statusEl.style.color = "var(--muted)";
      statusEl.textContent = "Aplicando calendario laboral...";
      const extrasRaw = (document.getElementById("calExtrasInput").value || "").trim();
      const refEl = document.getElementById("propRefStartDate");
      const fi = (refEl && refEl.value) ? refEl.value.trim() : "2027-01-11";
      const payload = {
        propuesta_id: propState.activeId,
        fecha_inicio: fi,
        calendario_config: {
          perfil: document.getElementById("calPerfilSelect").value,
          jornada_verano: document.getElementById("calVeranoSelect").value,
          incluir_puentes_convenio: document.getElementById("calConvenioChk").checked,
          trasladar_domingos: document.getElementById("calTrasladoDomChk").checked,
          festivos_extra: extrasRaw ? extrasRaw.split(/[\r\n,;]+/).map(s => s.trim()).filter(Boolean) : [],
        },
      };
      try {
        const res = await fetch("/api/propuesta/calendario", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(payload),
        });
        const data = await res.json();
        if (!res.ok || data.status !== "ok") {
          statusEl.style.color = "#f87171";
          statusEl.textContent = data.message || "No se pudo guardar el calendario.";
          return;
        }
        applyProposalSummary(data);
        _renderCalPreviewBox(data.calendario);
        statusEl.style.color = "#4ade80";
        statusEl.textContent = "Calendario aplicado. Fechas del Gantt, Dashboard y XML MSPDI actualizadas.";
        setPropStatus(`Calendario actualizado: ${data.calendario.perfil_nombre} (${data.calendario.festivos_en_plazo_count} fest.).`, "ok");
      } catch (err) {
        statusEl.style.color = "#f87171";
        statusEl.textContent = `Error de red: ${err.message || err}`;
      }
    }

    function applyWhatIfPreset() {
      const p = document.getElementById("wiPresetSelect").value;
      const lbl = document.getElementById("wiEtiquetaInput");
      const feq = document.getElementById("wiFactorEqInput");
      const trn = document.getElementById("wiTurnosInput");
      const plz = document.getElementById("wiPlazoInput");
      if (p === "copia") { lbl.value = "Copia editable"; feq.value = "1.0"; trn.value = ""; plz.value = ""; }
      else if (p === "eq15") { lbl.value = "Acelerado +50% cuadrillas"; feq.value = "1.5"; trn.value = ""; plz.value = ""; }
      else if (p === "eq20") { lbl.value = "Intensivo x2 cuadrillas"; feq.value = "2.0"; trn.value = ""; plz.value = ""; }
      else if (p === "turnos2") { lbl.value = "Doble turno (2t/día)"; feq.value = "1.0"; trn.value = "2"; plz.value = ""; }
      else if (p === "plazo") { lbl.value = "Plazo objetivo"; feq.value = "1.0"; trn.value = ""; plz.focus(); }
    }

    function _populateWhatIfSelects(preferBase, preferComp) {
      const list = Array.isArray(propState.proposalsList) ? propState.proposalsList : [];
      const bSel = document.getElementById("wiBaseSelect");
      const cSel = document.getElementById("wiCompSelect");
      const opts = list.map(p => {
        const tag = p.escenario_etiqueta ? ` [${p.escenario_etiqueta}]` : "";
        return `<option value="${escapeHtml(p.propuesta_id)}">${escapeHtml(p.propuesta_id)} v${p.version}${escapeHtml(tag)}</option>`;
      }).join("");
      bSel.innerHTML = opts;
      cSel.innerHTML = opts;
      if (list.length) {
        const baseVal = preferBase || list[0].propuesta_id;
        const compVal = preferComp || propState.activeId || list[list.length - 1].propuesta_id;
        bSel.value = baseVal;
        cSel.value = compVal;
      }
    }

    async function openWhatIfModal() {
      if (!propState.activeId) {
        setPropStatus("Genera o selecciona primero una propuesta para usar escenarios What-If.", "warn");
        return;
      }
      await refreshProposalList(false, propState.activeId);
      const src = propState.summary && propState.summary.clonado_de ? propState.summary.clonado_de : null;
      _populateWhatIfSelects(src || propState.activeId, propState.activeId);
      document.getElementById("wiCloneStatus").textContent = "";
      document.getElementById("whatIfModal").classList.add("open");
      const bVal = document.getElementById("wiBaseSelect").value;
      const cVal = document.getElementById("wiCompSelect").value;
      if (bVal && cVal && bVal !== cVal) {
        await runWhatIfComparison();
      }
    }

    function closeWhatIfModal() {
      document.getElementById("whatIfModal").classList.remove("open");
    }

    async function cloneWhatIfScenario() {
      if (!propState.activeId) return;
      const srcId = propState.activeId;
      const statusEl = document.getElementById("wiCloneStatus");
      statusEl.style.color = "var(--muted)";
      statusEl.textContent = "Clonando y recalculando escenario con formualizer...";
      const feqRaw = parseFloat(document.getElementById("wiFactorEqInput").value);
      const trnRaw = document.getElementById("wiTurnosInput").value.trim();
      const plzRaw = document.getElementById("wiPlazoInput").value.trim();
      const mrVal = document.getElementById("wiModoRedSelect").value;
      const body = {
        propuesta_id: srcId,
        etiqueta_escenario: (document.getElementById("wiEtiquetaInput").value || "").trim() || null,
        activar: true,
        factor_equipos: Number.isFinite(feqRaw) && feqRaw > 0 ? feqRaw : null,
        turnos_por_dia: trnRaw ? parseFloat(trnRaw) : null,
        plazo_objetivo_meses: plzRaw ? parseFloat(plzRaw) : null,
        modo_red: mrVal || null,
      };
      try {
        const res = await fetch("/api/propuesta/clonar", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(body),
        });
        const data = await res.json();
        if (!res.ok || data.status !== "ok") {
          statusEl.style.color = "#f87171";
          statusEl.textContent = data.message || "Error clonando escenario.";
          return;
        }
        statusEl.style.color = "#4ade80";
        statusEl.textContent = `Escenario creado: ${data.propuesta_id} (${data.escenario_etiqueta}) · Plazo ${data.duracion_estimada_red_dias} d.`;
        await refreshProposalList(false, data.propuesta_id);
        applyProposalSummary(data);
        _populateWhatIfSelects(srcId, data.propuesta_id);
        await runWhatIfComparison();
      } catch (err) {
        statusEl.style.color = "#f87171";
        statusEl.textContent = `Error de red: ${err.message || err}`;
      }
    }

    async function runWhatIfComparison() {
      const baseId = document.getElementById("wiBaseSelect").value;
      const compId = document.getElementById("wiCompSelect").value;
      if (!baseId || !compId) return;
      const refEl = document.getElementById("propRefStartDate");
      const fi = (refEl && refEl.value) ? refEl.value.trim() : "2027-01-11";
      const kpiBox = document.getElementById("wiKpisBox");
      kpiBox.innerHTML = "<div class='audit-kpi'><div class='kpi-label'>Calculando...</div></div>";
      try {
        const res = await fetch(`/api/propuesta/comparar?base_id=${encodeURIComponent(baseId)}&comp_id=${encodeURIComponent(compId)}&fecha_inicio=${encodeURIComponent(fi)}`);
        const data = await res.json();
        if (!res.ok || data.status !== "ok") {
          kpiBox.innerHTML = `<div class='audit-kpi'><div class='kpi-label'>Error</div><div class='kpi-val' style='color:#f87171;font-size:0.85rem;'>${escapeHtml(data.message || "No se pudo comparar")}</div></div>`;
          return;
        }
        const b = data.base, c = data.comparada, d = data.deltas;
        const dCol = v => v < 0 ? "#4ade80" : (v > 0 ? "#f87171" : "var(--text)");
        const fmtS = v => `${v > 0 ? "+" : ""}${Number(v || 0).toLocaleString("es-ES", { maximumFractionDigits: 2 })}`;
        const fmtE = v => `${Number(v || 0).toLocaleString("es-ES", { minimumFractionDigits: 2, maximumFractionDigits: 2 })} €`;
        kpiBox.innerHTML = [
          `<div class="audit-kpi"><div class="kpi-label">Plazo Laborable</div><div class="kpi-val" style="color:${dCol(d.duracion_dias)}">${c.duracion_dias} d (${fmtS(d.duracion_dias)} d)</div><div style="font-size:0.71rem;color:var(--muted);">Base: ${b.duracion_dias} d · ${fmtS(d.duracion_dias_pct)}%</div></div>`,
          `<div class="audit-kpi"><div class="kpi-label">Fin Estimado</div><div class="kpi-val" style="font-size:0.9rem;color:${dCol(d.dias_naturales)}">${escapeHtml(c.fecha_fin_estimada)}</div><div style="font-size:0.71rem;color:var(--muted);">Base: ${escapeHtml(b.fecha_fin_estimada)} (${d.dias_naturales > 0 ? "+" : ""}${d.dias_naturales} d nat.)</div></div>`,
          `<div class="audit-kpi"><div class="kpi-label">BAC (c/CI)</div><div class="kpi-val" style="font-size:0.9rem;">${fmtE(c.bac_total_con_ci)}</div><div style="font-size:0.71rem;color:var(--muted);">Δ ${fmtE(d.bac_total_con_ci)}</div></div>`,
          `<div class="audit-kpi"><div class="kpi-label">Pico Curva S</div><div class="kpi-val" style="color:${dCol(d.ratio_pico_promedio)}">${c.ratio_pico_promedio}x</div><div style="font-size:0.71rem;color:var(--muted);">Base: ${b.ratio_pico_promedio}x · Δ ${fmtE(d.coste_pico_mensual)}</div></div>`,
          `<div class="audit-kpi"><div class="kpi-label">DCMA-14</div><div class="kpi-val" style="color:${d.dcma_score > 0 ? "#4ade80" : (d.dcma_score < 0 ? "#f87171" : "var(--text)")}">${c.dcma_score} / 100</div><div style="font-size:0.71rem;color:var(--muted);">Base: ${b.dcma_score} (${fmtS(d.dcma_score)})</div></div>`,
          `<div class="audit-kpi"><div class="kpi-label">Horas / Sobreasig.</div><div class="kpi-val" style="font-size:0.9rem;">${Number(c.total_horas_trabajo || 0).toLocaleString("es-ES")} h</div><div style="font-size:0.71rem;color:var(--muted);">Δ ${fmtS(d.total_horas_trabajo)} h · ${c.sobreasignados_count} sobre.</div></div>`,
        ].join("");

        const serie = Array.isArray(data.curva_s_comparada) ? data.curva_s_comparada : [];
        const chartBox = document.getElementById("wiChartBox");
        if (serie.length) {
          const W = 780, H = 210, pL = 50, pR = 42, pT = 20, pB = 28;
          const cW = W - pL - pR, cH = H - pT - pB;
          const maxV = Math.max(1, ...serie.map(s => Math.max(s.base_mensual, s.comp_mensual)));
          const step = cW / serie.length;
          const bw = Math.max(3, step * 0.36);
          let bars = "", pBLine = [], pCLine = [], lbls = "";
          serie.forEach((s, i) => {
            const cx = pL + i * step + step / 2;
            const hB = (s.base_mensual / maxV) * cH;
            const hC = (s.comp_mensual / maxV) * cH;
            bars += `<rect x="${cx - bw - 1}" y="${pT + cH - hB}" width="${bw}" height="${hB}" fill="#64748b" opacity="0.65"></rect>`;
            bars += `<rect x="${cx + 1}" y="${pT + cH - hC}" width="${bw}" height="${hC}" fill="#0ea5e9" opacity="0.85"></rect>`;
            pBLine.push(`${cx.toFixed(1)},${(pT + cH - (s.base_acum_pct / 100) * cH).toFixed(1)}`);
            pCLine.push(`${cx.toFixed(1)},${(pT + cH - (s.comp_acum_pct / 100) * cH).toFixed(1)}`);
            if (serie.length <= 24 || i % 2 === 0 || i === serie.length - 1) {
              lbls += `<text x="${cx}" y="${H - 8}" text-anchor="middle" fill="#94a3b8" font-size="9">${escapeHtml(s.etiqueta)}</text>`;
            }
          });
          chartBox.style.display = "block";
          chartBox.innerHTML = `<svg viewBox="0 0 ${W} ${H}"><text x="${pL}" y="13" fill="#94a3b8" font-size="10">■ Base (${escapeHtml(b.propuesta_id)})</text><text x="${pL + 130}" y="13" fill="#0ea5e9" font-size="10">■ Comparada (${escapeHtml(c.propuesta_id)})</text><line x1="${pL}" y1="${pT + cH}" x2="${W - pR}" y2="${pT + cH}" stroke="#334155" />${bars}<polyline fill="none" stroke="#94a3b8" stroke-width="2" stroke-dasharray="5,4" points="${pBLine.join(" ")}" /><polyline fill="none" stroke="#10b981" stroke-width="2.2" points="${pCLine.join(" ")}" />${lbls}</svg>`;
        } else {
          chartBox.style.display = "none";
        }

        const diffs = Array.isArray(data.diferencias_elementos) ? data.diferencias_elementos.slice(0, 60) : [];
        document.getElementById("wiDiffBody").innerHTML = diffs.length
          ? diffs.map(r =>
              `<tr><td><code>${escapeHtml(r.codigo_elemento)}</code></td><td>${escapeHtml(r.nombre_tarea)}</td><td>${r.dur_base}</td><td>${r.dur_comp}</td><td style="color:${dCol(r.delta_duracion_dias)}">${fmtS(r.delta_duracion_dias)}</td><td>${r.cambio_critica ? (r.critica_comp ? "⚠️ Nueva" : "✅ Sale") : (r.critica_comp ? "🔥 Sí" : "—")}</td><td>${fmtE(r.delta_bac)}</td></tr>`
            ).join("")
          : `<tr><td colspan="7" style="color:var(--muted);text-align:center;padding:12px;">Sin diferencias entre ambos escenarios.</td></tr>`;
      } catch (err) {
        kpiBox.innerHTML = `<div class='audit-kpi'><div class='kpi-label'>Error</div><div class='kpi-val' style='color:#f87171;font-size:0.85rem;'>${escapeHtml(err.message || err)}</div></div>`;
      }
    }

    async function activateComparedScenario() {
      const compId = document.getElementById("wiCompSelect").value;
      if (!compId) return;
      await selectActiveProposal(compId);
      await refreshProposalList(false, compId);
      closeWhatIfModal();
      setPropStatus(`Escenario ${compId} activado.`, "ok");
    }

    function exportComparativeDashboardHtml() {
      const baseId = document.getElementById("wiBaseSelect").value;
      const compId = document.getElementById("wiCompSelect").value;
      if (!baseId || !compId) {
        setPropStatus("Selecciona dos escenarios para exportar el Dashboard comparativo.", "warn");
        return;
      }
      const refEl = document.getElementById("propRefStartDate");
      const fi = (refEl && refEl.value) ? refEl.value.trim() : "2027-01-11";
      const url = `/api/propuesta/exportar-dashboard?propuesta_id=${encodeURIComponent(compId)}&comparar_con=${encodeURIComponent(baseId)}&fecha_inicio=${encodeURIComponent(fi)}`;
      const a = document.createElement("a");
      a.href = url;
      a.download = `${baseId}_vs_${compId}_dashboard.html`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      setPropStatus(`Descargando Dashboard comparativo (${baseId} vs ${compId})...`, "ok");
    }

    /* === Simulación de Riesgo Monte Carlo / Beta-PERT === */
    let _riskLastData = null;
    let _riskChartMode = "plazo";

    function _riskFmtEur(val) {
      const n = Number(val || 0);
      return n.toLocaleString("es-ES", { minimumFractionDigits: 0, maximumFractionDigits: 0 }) + " €";
    }

    function _riskFmtNum(val, dec) {
      const n = Number(val || 0);
      const d = (typeof dec === "number") ? dec : 1;
      return n.toLocaleString("es-ES", { minimumFractionDigits: d, maximumFractionDigits: d });
    }

    function _populateRiskFormFromConfig(cfg) {
      const c = cfg || {};
      document.getElementById("riskPerfilSelect").value = c.perfil_incertidumbre || "medio";
      document.getElementById("riskDistSelect").value = c.distribucion || "pert";
      document.getElementById("riskIterSelect").value = String(c.iteraciones || 2000);
      document.getElementById("riskElastInput").value = (c.elasticidad_plazo_coste !== undefined && c.elasticidad_plazo_coste !== null) ? String(c.elasticidad_plazo_coste) : "0.35";
      document.getElementById("riskCiExtraInput").value = String(c.coste_indirecto_diario_extra_eur || 0);
      document.getElementById("riskFechaObjInput").value = c.fecha_objetivo || "";
      document.getElementById("riskPresObjInput").value = (c.presupuesto_objetivo_eur !== undefined && c.presupuesto_objetivo_eur !== null) ? String(c.presupuesto_objetivo_eur) : "";
      document.getElementById("riskModularChk").checked = c.modular_por_oficio !== false;
      document.getElementById("riskExcluirLoeChk").checked = c.excluir_hamacas_loe !== false;
    }

    function _collectRiskFormConfig(includeOverrides) {
      const fObj = (document.getElementById("riskFechaObjInput").value || "").trim();
      const pObjRaw = (document.getElementById("riskPresObjInput").value || "").trim();
      const elastRaw = parseFloat(document.getElementById("riskElastInput").value);
      const ciRaw = parseFloat(document.getElementById("riskCiExtraInput").value);
      const cfg = {
        perfil_incertidumbre: document.getElementById("riskPerfilSelect").value || "medio",
        distribucion: document.getElementById("riskDistSelect").value || "pert",
        iteraciones: parseInt(document.getElementById("riskIterSelect").value, 10) || 2000,
        elasticidad_plazo_coste: Number.isFinite(elastRaw) ? elastRaw : 0.35,
        coste_indirecto_diario_extra_eur: Number.isFinite(ciRaw) && ciRaw >= 0 ? ciRaw : 0,
        fecha_objetivo: fObj || null,
        presupuesto_objetivo_eur: pObjRaw ? parseFloat(pObjRaw) : null,
        modular_por_oficio: document.getElementById("riskModularChk").checked,
        excluir_hamacas_loe: document.getElementById("riskExcluirLoeChk").checked,
      };
      if (includeOverrides) {
        const ovs = {};
        document.querySelectorAll("#riskPertBody tr[data-risk-code]").forEach(tr => {
          const code = tr.getAttribute("data-risk-code");
          if (!code) return;
          const oVal = tr.querySelector(".risk-ov-opt").value.trim();
          const mVal = tr.querySelector(".risk-ov-ml").value.trim();
          const pVal = tr.querySelector(".risk-ov-pess").value.trim();
          const dirty = tr.getAttribute("data-risk-dirty") === "1";
          if (!dirty) return;
          if (!oVal && !mVal && !pVal) {
            ovs[code] = { limpiar: true };
          } else {
            const entry = {};
            if (oVal !== "") entry.optimista_dias = parseFloat(oVal);
            if (mVal !== "") entry.mas_probable_dias = parseFloat(mVal);
            if (pVal !== "") entry.pesimista_dias = parseFloat(pVal);
            ovs[code] = entry;
          }
        });
        if (Object.keys(ovs).length) {
          cfg.overrides_elementos = ovs;
        }
      }
      return cfg;
    }

    async function openRiskModal() {
      if (!propState.activeId) {
        setPropStatus("Genera o selecciona primero una propuesta para simular riesgo Monte Carlo.", "warn");
        return;
      }
      const cfg = (propState.summary && propState.summary.riesgo_config) ? propState.summary.riesgo_config : {};
      _populateRiskFormFromConfig(cfg);
      document.getElementById("riskStatusMsg").textContent = "";
      document.getElementById("riskModal").classList.add("open");
      await runRiskSimulation(true);
    }

    function closeRiskModal() {
      document.getElementById("riskModal").classList.remove("open");
    }

    function setRiskChartMode(mode) {
      _riskChartMode = mode || "plazo";
      ["plazo", "coste", "tornado"].forEach(m => {
        const btn = document.getElementById("riskTab_" + m);
        if (btn) btn.classList.toggle("active", m === _riskChartMode);
      });
      renderRiskChart();
    }

    async function runRiskSimulation(useSavedConfig) {
      if (!propState.activeId) return;
      const st = document.getElementById("riskStatusMsg");
      st.style.color = "var(--muted)";
      st.textContent = "Ejecutando simulación Monte Carlo integrada (plazo + coste)...";
      const refEl = document.getElementById("propRefStartDate");
      const fi = (refEl && refEl.value) ? refEl.value.trim() : "2027-01-11";
      const body = {
        propuesta_id: propState.activeId,
        fecha_inicio: fi,
        persistir: Boolean(useSavedConfig),
      };
      if (!useSavedConfig) {
        body.riesgo_config = _collectRiskFormConfig(true);
      }
      try {
        const res = await fetch("/api/propuesta/riesgo/simular", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(body),
        });
        const data = await res.json();
        if (!res.ok || data.status !== "ok") {
          st.style.color = "#f87171";
          st.textContent = data.message || "Error ejecutando simulación Monte Carlo.";
          return;
        }
        _riskLastData = data;
        if (data.config_aplicada) _populateRiskFormFromConfig(data.config_aplicada);
        st.style.color = "#4ade80";
        st.textContent = `Simulación completada: ${data.config_aplicada.iteraciones} iteraciones (${data.config_aplicada.distribucion.toUpperCase()}) en ${data.tiempo_calculo_ms} ms.`;
        renderRiskResults(data);
      } catch (err) {
        st.style.color = "#f87171";
        st.textContent = `Error de red: ${err.message || err}`;
      }
    }

    async function saveRiskConfigAndSimulate() {
      if (!propState.activeId) return;
      const st = document.getElementById("riskStatusMsg");
      st.style.color = "var(--muted)";
      st.textContent = "Guardando configuración de riesgo y overrides PERT...";
      const cfg = _collectRiskFormConfig(true);
      try {
        const res = await fetch("/api/propuesta/riesgo/configurar", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ propuesta_id: propState.activeId, riesgo_config: cfg }),
        });
        const saved = await res.json();
        if (!res.ok || saved.status !== "ok") {
          st.style.color = "#f87171";
          st.textContent = saved.message || "Error guardando configuración de riesgo.";
          return;
        }
        if (propState.summary) {
          propState.summary.riesgo_config = saved.riesgo_config;
          propState.summary.version = saved.version;
          propState.summary.puede_deshacer = true;
        }
        await runRiskSimulation(true);
      } catch (err) {
        st.style.color = "#f87171";
        st.textContent = `Error de red: ${err.message || err}`;
      }
    }

    async function clearRiskOverrides() {
      if (!propState.activeId) return;
      const st = document.getElementById("riskStatusMsg");
      st.style.color = "var(--muted)";
      st.textContent = "Limpiando overrides PERT por elemento...";
      try {
        const res = await fetch("/api/propuesta/riesgo/configurar", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            propuesta_id: propState.activeId,
            riesgo_config: { limpiar_overrides: true },
          }),
        });
        const saved = await res.json();
        if (!res.ok || saved.status !== "ok") {
          st.style.color = "#f87171";
          st.textContent = saved.message || "Error limpiando overrides.";
          return;
        }
        if (propState.summary) {
          propState.summary.riesgo_config = saved.riesgo_config;
          propState.summary.version = saved.version;
        }
        await runRiskSimulation(true);
      } catch (err) {
        st.style.color = "#f87171";
        st.textContent = `Error de red: ${err.message || err}`;
      }
    }

    function renderRiskResults(data) {
      const p = data.plazo || {};
      const c = data.coste || {};
      const j = data.acoplamiento_jcl || {};
      const amz = data.amenazas_subcriticas || [];
      const kpis = [
        {
          lbl: "Plazo Det. vs P50",
          val: `${_riskFmtNum(p.determinista_dias, 1)} → ${_riskFmtNum(p.p50_dias, 1)} d`,
          sub: `P50: ${p.fecha_fin_p50 || "—"} (Prob. det: ${_riskFmtNum(p.probabilidad_cumplir_determinista_pct, 1)}%)`,
        },
        {
          lbl: "Plazo P80 / P90",
          val: `${_riskFmtNum(p.p80_dias, 1)} / ${_riskFmtNum(p.p90_dias, 1)} d`,
          sub: `P80: ${p.fecha_fin_p80 || "—"} · Colchón ${_riskFmtNum(p.contingencia_p80_dias, 1)} d`,
        },
        {
          lbl: "Coste BAC vs P50 / P80",
          val: `${_riskFmtEur(c.p80_eur)}`,
          sub: `BAC ${_riskFmtEur(c.bac_determinista_eur)} · Cont. P80: ${_riskFmtNum(c.contingencia_p80_pct, 1)}% (${_riskFmtEur(c.contingencia_p80_eur)})`,
        },
        {
          lbl: "Coste P90 y Prob. BAC",
          val: `${_riskFmtEur(c.p90_eur)}`,
          sub: `Prob. cumplir BAC: ${_riskFmtNum(c.probabilidad_cumplir_bac_pct, 1)}% · ρ(T,C)=${_riskFmtNum(j.correlacion_plazo_coste, 2)}`,
        },
        {
          lbl: "Confianza Conjunta JCL",
          val: `P80: ${_riskFmtNum(j.probabilidad_conjunta_p80_pct, 1)}%`,
          sub: `Det: ${_riskFmtNum(j.probabilidad_conjunta_determinista_pct, 1)}% · P50: ${_riskFmtNum(j.probabilidad_conjunta_p50_pct, 1)}%`,
        },
        {
          lbl: "Amenazas Subcríticas",
          val: `${amz.length} tarea(s)`,
          sub: amz.length ? `Top: ${amz[0].codigo_elemento} (CI ${_riskFmtNum(amz[0].indice_criticidad_pct, 0)}%)` : "Sin alertas de merge bias ≥20%",
        },
      ];
      document.getElementById("riskKpisBox").innerHTML = kpis.map(k =>
        `<div class="audit-kpi"><div class="kpi-label">${escapeHtml(k.lbl)}</div><div class="kpi-val">${escapeHtml(k.val)}</div><div style="font-size:0.71rem;color:var(--muted);margin-top:2px;">${escapeHtml(k.sub)}</div></div>`
      ).join("");

      const recs = data.recomendaciones_riesgo || [];
      document.getElementById("riskRecsBox").innerHTML = recs.length
        ? `<ul style="margin:0;padding-left:18px;display:flex;flex-direction:column;gap:4px;">${recs.map(r => `<li>${escapeHtml(r)}</li>`).join("")}</ul>`
        : "Sin recomendaciones.";

      renderRiskChart();

      const els = data.elementos_riesgo || [];
      const ovs = (data.config_aplicada && data.config_aplicada.overrides_elementos) || {};
      document.getElementById("riskPertBody").innerHTML = els.map(e => {
        const ov = ovs[e.codigo_elemento] || {};
        const oVal = (ov.optimista_dias !== undefined && ov.optimista_dias !== null) ? ov.optimista_dias : "";
        const mVal = (ov.mas_probable_dias !== undefined && ov.mas_probable_dias !== null) ? ov.mas_probable_dias : "";
        const pVal = (ov.pesimista_dias !== undefined && ov.pesimista_dias !== null) ? ov.pesimista_dias : "";
        const tag = e.es_hamaca_loe
          ? `<span style="color:#fbbf24;font-weight:700;">LOE</span>`
          : (e.amenaza_subcritica
              ? `<span style="color:#f97316;font-weight:700;">⚠️ Subcrít.</span>`
              : (e.critica_determinista ? `<span style="color:#f87171;">Crítica</span>` : `<span style="color:var(--muted);">Normal</span>`));
        const dis = e.es_hamaca_loe ? "placeholder='LOE'" : `placeholder="${_riskFmtNum(e.optimista_dias, 1)}"`;
        return `<tr data-risk-code="${escapeHtml(e.codigo_elemento)}" data-risk-dirty="0">
          <td><code>${escapeHtml(e.codigo_elemento)}</code></td>
          <td style="max-width:210px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;" title="${escapeHtml(e.nombre_tarea)}">${escapeHtml(e.nombre_tarea)}</td>
          <td style="text-align:right;">${_riskFmtNum(e.duracion_base_dias, 1)}</td>
          <td><input class="risk-ov-opt" type="number" step="0.5" min="0" value="${escapeHtml(String(oVal))}" ${dis} oninput="this.closest('tr').setAttribute('data-risk-dirty','1')" style="width:62px;background:var(--bg);color:var(--text);border:1px solid var(--border);border-radius:4px;padding:2px 4px;" /></td>
          <td><input class="risk-ov-ml" type="number" step="0.5" min="0" value="${escapeHtml(String(mVal))}" placeholder="${_riskFmtNum(e.mas_probable_dias, 1)}" oninput="this.closest('tr').setAttribute('data-risk-dirty','1')" style="width:62px;background:var(--bg);color:var(--text);border:1px solid var(--border);border-radius:4px;padding:2px 4px;" /></td>
          <td><input class="risk-ov-pess" type="number" step="0.5" min="0" value="${escapeHtml(String(pVal))}" placeholder="${_riskFmtNum(e.pesimista_dias, 1)}" oninput="this.closest('tr').setAttribute('data-risk-dirty','1')" style="width:62px;background:var(--bg);color:var(--text);border:1px solid var(--border);border-radius:4px;padding:2px 4px;" /></td>
          <td style="text-align:right;">${_riskFmtNum(e.indice_criticidad_pct, 1)}%</td>
          <td style="text-align:right;">${_riskFmtNum(e.correlacion_plazo, 2)}</td>
          <td style="text-align:right;">${_riskFmtNum(e.correlacion_coste, 2)}</td>
          <td>${tag}</td>
        </tr>`;
      }).join("") || `<tr><td colspan="10" style="color:var(--muted);text-align:center;padding:12px;">Sin elementos simulables.</td></tr>`;
    }

    function _renderRiskHistSvg(hist, markers, title, isEur) {
      if (!hist || !hist.length) {
        return `<div style="padding:18px;text-align:center;color:var(--muted);">Sin datos de histograma.</div>`;
      }
      const W = 820, H = 260, pL = 56, pR = 50, pT = 26, pB = 38;
      const cW = W - pL - pR, cH = H - pT - pB;
      const vMin = Number(hist[0].bin_inicio || 0);
      const vMax = Number(hist[hist.length - 1].bin_fin || vMin + 1);
      const span = Math.max(1e-6, vMax - vMin);
      const maxFreq = Math.max(1, ...hist.map(b => Number(b.frecuencia || 0)));
      const xOf = v => pL + ((v - vMin) / span) * cW;
      const bw = Math.max(4, cW / hist.length - 2);
      const bars = hist.map((b, i) => {
        const cx = pL + (i + 0.5) * (cW / hist.length);
        const bh = (Number(b.frecuencia || 0) / maxFreq) * cH;
        const lbl = isEur ? `${_riskFmtEur(b.bin_inicio)}–${_riskFmtEur(b.bin_fin)}` : `${_riskFmtNum(b.bin_inicio, 1)}–${_riskFmtNum(b.bin_fin, 1)} d`;
        return `<rect x="${(cx - bw / 2).toFixed(1)}" y="${(pT + cH - bh).toFixed(1)}" width="${bw.toFixed(1)}" height="${bh.toFixed(1)}" fill="#0ea5e9" opacity="0.72"><title>${escapeHtml(lbl)}: ${b.frecuencia} (${_riskFmtNum(b.porcentaje, 1)}% | acum. ${_riskFmtNum(b.acumulado_pct, 1)}%)</title></rect>`;
      }).join("");
      const pts = hist.map((b, i) => {
        const cx = pL + (i + 0.5) * (cW / hist.length);
        const y = pT + cH - (Number(b.acumulado_pct || 0) / 100) * cH;
        return `${cx.toFixed(1)},${y.toFixed(1)}`;
      }).join(" ");
      const grid = [0, 0.5, 1].map(f => {
        const y = pT + cH - f * cH;
        return `<line x1="${pL}" y1="${y.toFixed(1)}" x2="${W - pR}" y2="${y.toFixed(1)}" stroke="rgba(148,163,184,0.22)" />` +
          `<text x="${W - pR + 6}" y="${(y + 3).toFixed(1)}" fill="#10b981" font-size="10">${Math.round(f * 100)}%</text>`;
      }).join("");
      const vLines = (markers || []).map(mk => {
        const x = Math.min(W - pR, Math.max(pL, xOf(Number(mk.val || 0))));
        return `<line x1="${x.toFixed(1)}" y1="${pT}" x2="${x.toFixed(1)}" y2="${pT + cH}" stroke="${mk.color}" stroke-width="2" stroke-dasharray="4,3" />` +
          `<text x="${x.toFixed(1)}" y="${pT - 6}" text-anchor="middle" fill="${mk.color}" font-size="10" font-weight="700">${escapeHtml(mk.label)}</text>`;
      }).join("");
      const xTicks = [0, 0.25, 0.5, 0.75, 1].map(f => {
        const v = vMin + f * span;
        const x = pL + f * cW;
        const txt = isEur ? _riskFmtEur(v) : `${_riskFmtNum(v, 0)}d`;
        return `<text x="${x.toFixed(1)}" y="${H - 12}" text-anchor="middle" fill="#94a3b8" font-size="10">${escapeHtml(txt)}</text>`;
      }).join("");
      return `<div style="font-size:0.78rem;color:var(--muted);margin-bottom:4px;">${escapeHtml(title)}</div>` +
        `<svg viewBox="0 0 ${W} ${H}" style="width:100%;height:auto;display:block;">${grid}${bars}<polyline fill="none" stroke="#10b981" stroke-width="2.4" points="${pts}" />${vLines}${xTicks}</svg>`;
    }

    function _renderRiskTornadoSvg(items, corrKey, swingKey, title, isEur) {
      const top = (items || []).slice(0, 10);
      if (!top.length) {
        return `<div style="padding:14px;text-align:center;color:var(--muted);font-size:0.8rem;">Sin impulsores estocásticos para ${escapeHtml(title)}.</div>`;
      }
      const rowH = 22, pL = 190, pR = 130, pT = 26, pB = 14;
      const W = 820, H = pT + pB + top.length * rowH;
      const cW = W - pL - pR;
      const midX = pL + cW * 0.12;
      const barMaxW = cW * 0.88;
      const maxAbs = Math.max(0.1, ...top.map(it => Math.abs(Number(it[corrKey] || 0))));
      const rows = top.map((it, idx) => {
        const r = Number(it[corrKey] || 0);
        const y = pT + idx * rowH;
        const bw = (Math.abs(r) / maxAbs) * barMaxW;
        const col = r >= 0 ? "#f59e0b" : "#38bdf8";
        const bx = r >= 0 ? midX : Math.max(pL, midX - Math.min(bw, midX - pL));
        const sw = Number(it[swingKey] || 0);
        const swTxt = isEur ? _riskFmtEur(sw) : `${_riskFmtNum(sw, 1)} d`;
        const shortNm = (it.codigo_elemento + " " + (it.nombre_tarea || "")).slice(0, 28);
        return `<text x="${pL - 6}" y="${y + 15}" text-anchor="end" fill="#e2e8f0" font-size="10">${escapeHtml(shortNm)}</text>` +
          `<rect x="${bx.toFixed(1)}" y="${y + 4}" width="${Math.max(2, bw).toFixed(1)}" height="14" rx="2" fill="${col}" opacity="0.88"><title>${escapeHtml(it.codigo_elemento)}: ρ=${_riskFmtNum(r, 3)} | CI=${_riskFmtNum(it.indice_criticidad_pct, 1)}% | Swing=${escapeHtml(swTxt)}</title></rect>` +
          `<text x="${(W - pR + 6).toFixed(1)}" y="${y + 15}" fill="#cbd5e1" font-size="10">ρ=${_riskFmtNum(r, 2)} · ${escapeHtml(swTxt)}</text>`;
      }).join("");
      return `<div style="font-size:0.78rem;font-weight:700;color:var(--text);margin:6px 0 2px;">${escapeHtml(title)}</div>` +
        `<svg viewBox="0 0 ${W} ${H}" style="width:100%;height:auto;display:block;"><line x1="${midX.toFixed(1)}" y1="${pT}" x2="${midX.toFixed(1)}" y2="${H - pB}" stroke="rgba(148,163,184,0.45)" />${rows}</svg>`;
    }

    function renderRiskChart() {
      const box = document.getElementById("riskChartBox");
      if (!_riskLastData) {
        box.innerHTML = "";
        return;
      }
      const p = _riskLastData.plazo || {};
      const c = _riskLastData.coste || {};
      if (_riskChartMode === "coste") {
        box.innerHTML = _renderRiskHistSvg(
          c.histograma || [],
          [
            { val: c.bac_determinista_eur, label: "BAC", color: "#94a3b8" },
            { val: c.p50_eur, label: "P50", color: "#38bdf8" },
            { val: c.p80_eur, label: "P80", color: "#f59e0b" },
            { val: c.p90_eur, label: "P90", color: "#ef4444" },
          ],
          "Distribución de Coste Total (EUR) y Curva S Acumulada",
          true
        );
      } else if (_riskChartMode === "tornado") {
        box.innerHTML =
          _renderRiskTornadoSvg(_riskLastData.tornado_plazo || [], "correlacion_plazo", "impacto_swing_dias", "Tornado de Sensibilidad — Plazo (Spearman ρ y swing P10–P90)", false) +
          _renderRiskTornadoSvg(_riskLastData.tornado_coste || [], "correlacion_coste", "impacto_swing_eur", "Tornado de Sensibilidad — Coste (Spearman ρ y swing P10–P90)", true);
      } else {
        box.innerHTML = _renderRiskHistSvg(
          p.histograma || [],
          [
            { val: p.determinista_dias, label: "Det.", color: "#94a3b8" },
            { val: p.p50_dias, label: "P50", color: "#38bdf8" },
            { val: p.p80_dias, label: "P80", color: "#f59e0b" },
            { val: p.p90_dias, label: "P90", color: "#ef4444" },
          ],
          "Distribución de Plazo Total (días laborables) y Curva S Acumulada",
          false
        );
      }
    }

    function exportRiskCsv() {
      if (!_riskLastData || !(_riskLastData.elementos_riesgo || []).length) {
        setPropStatus("Ejecuta primero la simulación Monte Carlo para exportar el CSV.", "warn");
        return;
      }
      const sep = ";";
      const header = ["Codigo", "Nombre", "Capitulo", "Lote", "Dur_Base_d", "Opt_d", "ML_d", "Pes_d", "Media_PERT_d", "BAC_EUR", "LOE", "Critica_Det", "CI_Pct", "Spearman_Plazo", "Spearman_Coste", "SSI", "Swing_d", "Swing_EUR", "Amenaza_Subcritica"];
      const lines = [header.join(sep)];
      const q = v => `"${String(v === undefined || v === null ? "" : v).replace(/"/g, '""')}"`;
      (_riskLastData.elementos_riesgo || []).forEach(e => {
        lines.push([
          q(e.codigo_elemento), q(e.nombre_tarea), q(e.capitulo), q(e.lote),
          e.duracion_base_dias, e.optimista_dias, e.mas_probable_dias, e.pesimista_dias, e.media_pert_dias,
          e.bac_eur, e.es_hamaca_loe ? 1 : 0, e.critica_determinista ? 1 : 0,
          e.indice_criticidad_pct, e.correlacion_plazo, e.correlacion_coste,
          e.indice_sensibilidad_ssi, e.impacto_swing_dias, e.impacto_swing_eur,
          e.amenaza_subcritica ? 1 : 0
        ].join(sep));
      });
      const blob = new Blob(["\uFEFF" + lines.join("\n")], { type: "text/csv;charset=utf-8;" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = `${_riskLastData.propuesta_id || "propuesta"}_riesgo_montecarlo.csv`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    }

    /* === Edición Directa en Mini-Gantt CPM === */
    function toggleGanttLinkMode() {
      propState.ganttLinkMode = !propState.ganttLinkMode;
      propState.ganttLinkSrc = null;
      renderProposalGantt();
    }

    async function onGanttRowClick(code) {
      if (propState.ganttJustDragged) {
        propState.ganttJustDragged = false;
        return;
      }
      if (!propState.ganttLinkMode) {
        await inspectElement(code);
        return;
      }
      if (!propState.ganttLinkSrc) {
        propState.ganttLinkSrc = code;
        renderProposalGantt();
        return;
      }
      if (propState.ganttLinkSrc === code) {
        propState.ganttLinkSrc = null;
        renderProposalGantt();
        return;
      }
      const srcCode = propState.ganttLinkSrc;
      const linkType = (document.getElementById("ganttLinkType") || {}).value || "FC";
      const lagNum = parseFloat((document.getElementById("ganttLinkLag") || {}).value || "0");
      const lagStr = (Number.isFinite(lagNum) && lagNum !== 0)
        ? (lagNum > 0 ? `+${lagNum}d` : `${lagNum}d`)
        : "";
      const newTok = `${srcCode}:${linkType}${lagStr}`;
      const tgtEl = (propState.ganttByCode || {})[code];
      const existing = (tgtEl && Array.isArray(tgtEl.predecesoras_internas)) ? tgtEl.predecesoras_internas.slice() : [];
      if (!existing.some(p => String(p).toLowerCase().startsWith(srcCode.toLowerCase() + ":") || String(p).toLowerCase() === srcCode.toLowerCase())) {
        existing.push(newTok);
      }
      setPropStatus(`Creando vínculo ${newTok} → ${code}...`, "info");
      const out = await callMcpTool("editar_propuesta_elementos", {
        propuesta_id: propState.activeId,
        accion: "modificar_elemento",
        codigo_elemento: code,
        predecesoras_internas: existing,
      });
      propState.ganttLinkSrc = null;
      if (out.status !== "ok") {
        setPropStatus(`No se pudo crear el vínculo: ${out.message || JSON.stringify(out)}`, "err");
        renderProposalGantt();
        return;
      }
      applyProposalSummary(out);
      setPropStatus(`Vínculo creado en Gantt: ${srcCode} → ${code} (${linkType}${lagStr}).`, "ok");
    }

    async function saveGanttQuickEdit() {
      const code = propState.selectedCode;
      if (!propState.activeId || !code) return;
      const selEl = (propState.ganttByCode || {})[code] || {};
      const args = {
        propuesta_id: propState.activeId,
        accion: "modificar_elemento",
        codigo_elemento: code,
      };
      const durRaw = (document.getElementById("gqDurInput") || {}).value;
      const durNum = parseFloat(durRaw);
      if (Number.isFinite(durNum) && durNum > 0 && Math.abs(durNum - Number(selEl.duracion_dias || 0)) >= 0.01) {
        args.duracion_fija_dias = durNum;
      }
      const eqRaw = String((document.getElementById("gqEqInput") || {}).value || "").trim();
      if (eqRaw) {
        const eqNum = parseFloat(eqRaw);
        if (Number.isFinite(eqNum) && eqNum > 0) args.num_equipos = eqNum;
      }
      const relVal = (document.getElementById("gqRelSelect") || {}).value;
      if (relVal) args.relacion_interna = relVal;
      const predRaw = String((document.getElementById("gqPredInput") || {}).value || "").trim();
      args.predecesoras_internas = predRaw ? predRaw.split(/[,;]+/).map(s => s.trim()).filter(Boolean) : [];
      setPropStatus(`Guardando cambios rápidos en ${code}...`, "info");
      const out = await callMcpTool("editar_propuesta_elementos", args);
      if (out.status !== "ok") {
        setPropStatus(`Error editando ${code}: ${out.message || JSON.stringify(out)}`, "err");
        return;
      }
      applyProposalSummary(out);
      setPropStatus(`Elemento ${code} actualizado directamente desde Mini-Gantt.`, "ok");
    }

    async function clearGanttQuickDur() {
      const code = propState.selectedCode;
      if (!propState.activeId || !code) return;
      const out = await callMcpTool("editar_propuesta_elementos", {
        propuesta_id: propState.activeId,
        accion: "modificar_elemento",
        codigo_elemento: code,
        limpiar_duracion_fija: true,
      });
      if (out.status !== "ok") {
        setPropStatus(`Error restaurando duración automática: ${out.message || JSON.stringify(out)}`, "err");
        return;
      }
      applyProposalSummary(out);
      setPropStatus(`Duración automática restaurada para ${code}.`, "ok");
    }

    function startGanttBarResize(ev, code, pxPerDay, origDur) {
      ev.stopPropagation();
      ev.preventDefault();
      const barEl = document.getElementById(`gbar-${code}`);
      if (!barEl) return;
      const startX = ev.clientX;
      const startW = barEl.getBoundingClientRect().width;
      const safePx = Math.max(0.2, Number(pxPerDay || 1));
      let newDur = Number(origDur || 1);

      const onMove = (mEv) => {
        const dx = mEv.clientX - startX;
        const rawW = Math.max(6, startW + dx);
        barEl.style.width = `${Math.round(rawW)}px`;
        newDur = Math.max(0.5, Math.round((rawW / safePx) * 2) / 2);
        const textNode = barEl.firstChild;
        if (textNode && textNode.nodeType === 3) {
          textNode.nodeValue = rawW >= 34 ? `${newDur}d` : "";
        }
      };

      const onUp = async () => {
        window.removeEventListener("mousemove", onMove);
        window.removeEventListener("mouseup", onUp);
        if (Math.abs(newDur - Number(origDur || 0)) >= 0.25 && propState.activeId) {
          propState.ganttJustDragged = true;
          setTimeout(() => { propState.ganttJustDragged = false; }, 250);
          setPropStatus(`Ajustando duración fija de ${code} a ${newDur} d...`, "info");
          const out = await callMcpTool("editar_propuesta_elementos", {
            propuesta_id: propState.activeId,
            accion: "modificar_elemento",
            codigo_elemento: code,
            duracion_fija_dias: newDur,
          });
          if (out.status !== "ok") {
            setPropStatus(`Error redimensionando ${code}: ${out.message || JSON.stringify(out)}`, "err");
            renderProposalGantt();
            return;
          }
          applyProposalSummary(out);
          setPropStatus(`Duración de ${code} fijada en ${newDur} d desde Mini-Gantt.`, "ok");
        }
      };

      window.addEventListener("mousemove", onMove);
      window.addEventListener("mouseup", onUp);
    }

    /* === Banco Corporativo de Rendimientos, Cuadrillas y Tarifas === */
    let _currentBankData = null;

    async function refreshCorporateBanksDropdown(forceSelectActive) {
      try {
        const res = await fetch("/api/bancos");
        const data = await res.json();
        if (!res.ok || data.status !== "ok") return;
        const list = Array.isArray(data.bancos) ? data.bancos : [];
        const activeId = data.active_bank_id || "estandar_obra_civil";
        const topSel = document.getElementById("propBancoSelect");
        const modSel = document.getElementById("bankModalSelect");
        if (topSel) {
          const prevTop = topSel.value;
          topSel.innerHTML = list.map(b =>
            `<option value="${escapeHtml(b.bank_id)}">${escapeHtml(b.nombre)}${b.es_predefinido ? "" : " ★"}</option>`
          ).join("");
          topSel.value = (!forceSelectActive && prevTop && list.some(b => b.bank_id === prevTop)) ? prevTop : activeId;
        }
        if (modSel) {
          const prevMod = modSel.value;
          modSel.innerHTML = list.map(b =>
            `<option value="${escapeHtml(b.bank_id)}">${escapeHtml(b.nombre)}${b.es_predefinido ? " (Base)" : " (Empresa)"}${b.bank_id === activeId ? " · Defecto" : ""}</option>`
          ).join("");
          modSel.value = (!forceSelectActive && prevMod && list.some(b => b.bank_id === prevMod)) ? prevMod : activeId;
        }
      } catch (_err) {
        // Ignorar fallo transitorio al cargar bancos
      }
    }

    function switchBankTab(tab) {
      ["lotes", "yields", "crews"].forEach(k => {
        const pane = document.getElementById("bankPane" + k.charAt(0).toUpperCase() + k.slice(1));
        const btn = document.getElementById("bankTab" + k.charAt(0).toUpperCase() + k.slice(1));
        if (pane) pane.style.display = (k === tab) ? "block" : "none";
        if (btn) btn.classList.toggle("active", k === tab);
      });
    }

    function _renderBankTables(bank) {
      const lotesBody = document.getElementById("bankLotesBody");
      const lotesObj = bank.lotes_oficio || {};
      lotesBody.innerHTML = Object.keys(lotesObj).sort().map(lc => {
        const info = lotesObj[lc] || {};
        return `<tr data-lote="${escapeHtml(lc)}">
          <td><code>${escapeHtml(lc)}</code></td>
          <td><input class="bk-desc" type="text" value="${escapeHtml(info.cuadrilla_tipo || "")}" style="width:100%;" /></td>
          <td><input class="bk-prod" type="number" step="100" min="1" value="${Number(info.prod_diaria_eur || 5000)}" style="width:100px;" /></td>
          <td><input class="bk-maxeq" type="number" step="1" min="1" value="${Number(info.max_equipos_frente || 2)}" style="width:70px;" /></td>
        </tr>`;
      }).join("");

      const yBody = document.getElementById("bankYieldsBody");
      const yields = Array.isArray(bank.rendimientos_fisicos) ? bank.rendimientos_fisicos : [];
      yBody.innerHTML = yields.map(y =>
        `<tr>
          <td><input class="by-lote" type="text" value="${escapeHtml(y.lote || "LOTE-TIE")}" style="width:92px;" /></td>
          <td><input class="by-unit" type="text" value="${escapeHtml(y.unidad || "")}" style="width:58px;" /></td>
          <td><input class="by-kws" type="text" value="${escapeHtml((y.palabras_clave || []).join(", "))}" style="width:100%;" /></td>
          <td><input class="by-rend" type="number" step="0.5" min="0.1" value="${Number(y.rendimiento_diario || 1)}" style="width:82px;" /></td>
          <td style="text-align:center;"><input class="by-force" type="checkbox"${y.forzar ? " checked" : ""} /></td>
          <td><button class="mini-btn" onclick="this.closest('tr').remove()">✕</button></td>
        </tr>`
      ).join("");

      const cBody = document.getElementById("bankCrewsBody");
      const crews = Array.isArray(bank.recursos_cuadrillas) ? bank.recursos_cuadrillas : [];
      cBody.innerHTML = crews.map(c =>
        `<tr>
          <td><input class="bc-lote" type="text" value="${escapeHtml(c.lote || "LOTE-URB")}" style="width:90px;" /></td>
          <td><input class="bc-cod" type="text" value="${escapeHtml(c.codigo_recurso || "")}" style="width:84px;" /></td>
          <td><input class="bc-nom" type="text" value="${escapeHtml(c.nombre_recurso || "")}" style="width:100%;" /></td>
          <td><select class="bc-sub"><option value="mano_obra"${c.subtipo !== "maquinaria" ? " selected" : ""}>MO</option><option value="maquinaria"${c.subtipo === "maquinaria" ? " selected" : ""}>Maq</option></select></td>
          <td><input class="bc-tar" type="number" step="1" min="0" value="${Number(c.tarifa_estandar || 0)}" style="width:74px;" /></td>
          <td><input class="bc-maxu" type="number" step="0.5" min="0.1" value="${Number(c.unidades_maximas || 1)}" style="width:70px;" /></td>
        </tr>`
      ).join("");
    }

    function addBankYieldRow() {
      const yBody = document.getElementById("bankYieldsBody");
      const tr = document.createElement("tr");
      tr.innerHTML = `<td><input class="by-lote" type="text" value="LOTE-DRE" style="width:92px;" /></td>
        <td><input class="by-unit" type="text" value="m" style="width:58px;" /></td>
        <td><input class="by-kws" type="text" value="colector" style="width:100%;" /></td>
        <td><input class="by-rend" type="number" step="0.5" min="0.1" value="35" style="width:82px;" /></td>
        <td style="text-align:center;"><input class="by-force" type="checkbox" /></td>
        <td><button class="mini-btn" onclick="this.closest('tr').remove()">✕</button></td>`;
      yBody.appendChild(tr);
    }

    async function loadCorporateBankDetail(bankId) {
      if (!bankId) return;
      try {
        const res = await fetch(`/api/bancos/detalle?bank_id=${encodeURIComponent(bankId)}`);
        const data = await res.json();
        if (!res.ok || data.status !== "ok") return;
        const b = data.banco;
        _currentBankData = b;
        document.getElementById("bankNameInput").value = b.nombre || "";
        document.getElementById("bankIdInput").value = b.es_predefinido ? "" : (b.bank_id || "");
        document.getElementById("bankDescInput").value = b.descripcion || "";
        document.getElementById("bankDeleteBtn").disabled = Boolean(b.es_predefinido);
        _renderBankTables(b);
      } catch (_err) {
        // Ignorar
      }
    }

    async function openCorporateBankModal() {
      await refreshCorporateBanksDropdown(false);
      const sel = document.getElementById("bankModalSelect");
      const topSel = document.getElementById("propBancoSelect");
      if (topSel && topSel.value && sel) sel.value = topSel.value;
      document.getElementById("bankStatusMsg").textContent = "";
      document.getElementById("corporateBankModal").classList.add("open");
      await loadCorporateBankDetail(sel.value || "estandar_obra_civil");
    }

    function closeCorporateBankModal() {
      document.getElementById("corporateBankModal").classList.remove("open");
    }

    function _collectBankFormPayload() {
      const lotes_oficio = {};
      document.querySelectorAll("#bankLotesBody tr").forEach(tr => {
        const lc = tr.getAttribute("data-lote");
        if (!lc) return;
        lotes_oficio[lc] = {
          cuadrilla_tipo: tr.querySelector(".bk-desc").value.trim(),
          prod_diaria_eur: parseFloat(tr.querySelector(".bk-prod").value) || 5000,
          max_equipos_frente: parseInt(tr.querySelector(".bk-maxeq").value, 10) || 2,
        };
      });
      const rendimientos_fisicos = [];
      document.querySelectorAll("#bankYieldsBody tr").forEach(tr => {
        const lote = tr.querySelector(".by-lote").value.trim().toUpperCase();
        const unidad = tr.querySelector(".by-unit").value.trim();
        const rend = parseFloat(tr.querySelector(".by-rend").value);
        if (!lote || !unidad || !Number.isFinite(rend) || rend <= 0) return;
        const kwsRaw = tr.querySelector(".by-kws").value.trim();
        rendimientos_fisicos.push({
          lote,
          unidad,
          palabras_clave: kwsRaw ? kwsRaw.split(/[,|/]+/).map(s => s.trim()).filter(Boolean) : [],
          rendimiento_diario: rend,
          forzar: tr.querySelector(".by-force").checked,
        });
      });
      const recursos_cuadrillas = [];
      document.querySelectorAll("#bankCrewsBody tr").forEach(tr => {
        const lote = tr.querySelector(".bc-lote").value.trim().toUpperCase();
        const cod = tr.querySelector(".bc-cod").value.trim().toUpperCase();
        const nom = tr.querySelector(".bc-nom").value.trim();
        if (!cod || !nom) return;
        const sub = tr.querySelector(".bc-sub").value;
        recursos_cuadrillas.push({
          lote,
          codigo_recurso: cod,
          nombre_recurso: nom,
          grupo: sub === "maquinaria" ? "Maquinaria" : "Mano de Obra",
          subtipo: sub,
          tarifa_estandar: parseFloat(tr.querySelector(".bc-tar").value) || 0,
          unidades_maximas: parseFloat(tr.querySelector(".bc-maxu").value) || 1,
        });
      });
      return {
        bank_id: document.getElementById("bankIdInput").value.trim(),
        nombre: document.getElementById("bankNameInput").value.trim() || "Plantilla Empresa",
        descripcion: document.getElementById("bankDescInput").value.trim(),
        lotes_oficio,
        rendimientos_fisicos,
        recursos_cuadrillas,
      };
    }

    async function saveCorporateBank() {
      const msg = document.getElementById("bankStatusMsg");
      msg.style.color = "var(--muted)";
      msg.textContent = "Guardando plantilla corporativa...";
      try {
        const payload = _collectBankFormPayload();
        const res = await fetch("/api/bancos", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(payload),
        });
        const data = await res.json();
        if (!res.ok || data.status !== "ok") {
          msg.style.color = "#f87171";
          msg.textContent = data.message || "Error guardando banco corporativo.";
          return;
        }
        await refreshCorporateBanksDropdown(false);
        document.getElementById("bankModalSelect").value = data.banco.bank_id;
        document.getElementById("propBancoSelect").value = data.banco.bank_id;
        await loadCorporateBankDetail(data.banco.bank_id);
        msg.style.color = "#4ade80";
        msg.textContent = `Plantilla guardada: ${data.banco.nombre} (${data.banco.bank_id}).`;
      } catch (err) {
        msg.style.color = "#f87171";
        msg.textContent = `Error de red: ${err.message || err}`;
      }
    }

    async function setActiveDefaultCorporateBank() {
      const bid = document.getElementById("bankModalSelect").value;
      const msg = document.getElementById("bankStatusMsg");
      const res = await fetch("/api/bancos", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ solo_activar: true, bank_id: bid }),
      });
      const data = await res.json();
      if (!res.ok || data.status !== "ok") {
        msg.style.color = "#f87171";
        msg.textContent = data.message || "No se pudo fijar el banco por defecto.";
        return;
      }
      await refreshCorporateBanksDropdown(true);
      msg.style.color = "#4ade80";
      msg.textContent = `Banco por defecto actualizado: ${data.banco.nombre}.`;
    }

    async function applyCorporateBankToActiveProposal() {
      if (!propState.activeId) {
        document.getElementById("bankStatusMsg").textContent = "Genera o selecciona primero una propuesta activa.";
        return;
      }
      const bid = document.getElementById("bankModalSelect").value;
      const msg = document.getElementById("bankStatusMsg");
      msg.style.color = "var(--muted)";
      msg.textContent = "Recalculando propuesta con el banco seleccionado...";
      const res = await fetch("/api/propuesta/banco", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ propuesta_id: propState.activeId, banco_id: bid }),
      });
      const data = await res.json();
      if (!res.ok || data.status !== "ok") {
        msg.style.color = "#f87171";
        msg.textContent = data.message || "Error aplicando banco corporativo.";
        return;
      }
      applyProposalSummary(data);
      msg.style.color = "#4ade80";
      msg.textContent = `Banco aplicado a ${data.propuesta_id} v${data.version}: ${data.banco_nombre}.`;
      setPropStatus(`Banco aplicado: ${data.banco_nombre} (plazo ${data.duracion_estimada_red_dias} d).`, "ok");
    }

    async function deleteSelectedCorporateBank() {
      const bid = document.getElementById("bankModalSelect").value;
      const msg = document.getElementById("bankStatusMsg");
      const res = await fetch(`/api/bancos?bank_id=${encodeURIComponent(bid)}`, { method: "DELETE" });
      const data = await res.json();
      if (!res.ok || data.status !== "ok") {
        msg.style.color = "#f87171";
        msg.textContent = data.message || "No se pudo eliminar.";
        return;
      }
      await refreshCorporateBanksDropdown(true);
      await loadCorporateBankDetail(document.getElementById("bankModalSelect").value);
      msg.style.color = "#4ade80";
      msg.textContent = `Plantilla personalizada '${bid}' eliminada.`;
    }

    function exportCorporateBank(fmt) {
      const bid = document.getElementById("bankModalSelect").value || "estandar_obra_civil";
      const a = document.createElement("a");
      a.href = `/api/bancos/exportar?bank_id=${encodeURIComponent(bid)}&formato=${encodeURIComponent(fmt)}`;
      a.download = `${bid}.${fmt}`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
    }

    async function handleImportCorporateBankFile(ev) {
      const file = ev.target && ev.target.files ? ev.target.files[0] : null;
      if (!file) return;
      const msg = document.getElementById("bankStatusMsg");
      try {
        const text = await file.text();
        const baseName = file.name.replace(/\.(json|csv|txt)$/i, "");
        const res = await fetch("/api/bancos/importar", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ contenido: text, formato: "auto", nombre: baseName }),
        });
        const data = await res.json();
        if (!res.ok || data.status !== "ok") {
          msg.style.color = "#f87171";
          msg.textContent = data.message || "Error importando archivo.";
          return;
        }
        await refreshCorporateBanksDropdown(false);
        document.getElementById("bankModalSelect").value = data.banco.bank_id;
        await loadCorporateBankDetail(data.banco.bank_id);
        msg.style.color = "#4ade80";
        msg.textContent = `Importado correctamente: ${data.banco.nombre} (${data.banco.bank_id}).`;
      } catch (err) {
        msg.style.color = "#f87171";
        msg.textContent = `Error leyendo archivo: ${err.message || err}`;
      } finally {
        ev.target.value = "";
      }
    }

    /* === Asistente Visual de Zonificación / Tramos / Fases === */
    let _zoningSingleTargetCode = null;

    function _renderZoningRows(rows) {
      const body = document.getElementById("zoneRowsBody");
      body.innerHTML = rows.map(r =>
        `<tr>
          <td><input class="zn-cod" type="text" value="${escapeHtml(r.codigo)}" style="width:76px;" oninput="updateZoningPreview()" /></td>
          <td><input class="zn-nom" type="text" value="${escapeHtml(r.nombre)}" style="width:100%;" /></td>
          <td><input class="zn-peso" type="number" step="1" min="1" value="${Number(r.peso)}" style="width:76px;" oninput="updateZoningPreview()" /></td>
          <td><button class="mini-btn" onclick="this.closest('tr').remove(); updateZoningPreview();">✕</button></td>
        </tr>`
      ).join("");
      updateZoningPreview();
    }

    function applyZoningPreset(n, weights, prefix) {
      const rows = [];
      for (let i = 0; i < n; i++) {
        const shortPref = prefix.charAt(0).toUpperCase();
        rows.push({ codigo: `${shortPref}${i + 1}`, nombre: `${prefix} ${i + 1}`, peso: weights[i] });
      }
      _renderZoningRows(rows);
    }

    function addZoningRow() {
      const body = document.getElementById("zoneRowsBody");
      const idx = body.querySelectorAll("tr").length + 1;
      const tr = document.createElement("tr");
      tr.innerHTML = `<td><input class="zn-cod" type="text" value="T${idx}" style="width:76px;" oninput="updateZoningPreview()" /></td>
        <td><input class="zn-nom" type="text" value="Tramo ${idx}" style="width:100%;" /></td>
        <td><input class="zn-peso" type="number" step="1" min="1" value="25" style="width:76px;" oninput="updateZoningPreview()" /></td>
        <td><button class="mini-btn" onclick="this.closest('tr').remove(); updateZoningPreview();">✕</button></td>`;
      body.appendChild(tr);
      updateZoningPreview();
    }

    function onZoningLinkChange() {
      const lk = document.getElementById("zoneLinkSelect").value;
      const lag = document.getElementById("zoneLagInput");
      if (lk === "CC") lag.value = "5";
      else lag.value = "0";
      lag.disabled = (lk === "paralelo");
    }

    function updateZoningScopeUi() {
      const alc = document.getElementById("zoneAlcanceSelect").value;
      document.getElementById("zoneCapWrap").style.display = alc === "capitulo" ? "flex" : "none";
      updateZoningPreview();
    }

    function updateZoningPreview() {
      const rows = Array.from(document.querySelectorAll("#zoneRowsBody tr"));
      let sumW = 0;
      rows.forEach(tr => { sumW += Math.max(0, parseFloat(tr.querySelector(".zn-peso").value) || 0); });
      const alc = document.getElementById("zoneAlcanceSelect").value;
      let targetDesc = "";
      if (alc === "seleccion") {
        const cnt = _zoningSingleTargetCode ? 1 : propState.checkedCodes.size;
        targetDesc = _zoningSingleTargetCode ? `${_zoningSingleTargetCode}` : `${cnt} EE marcados`;
      } else if (alc === "capitulo") {
        targetDesc = `cap. ${document.getElementById("zoneCapSelect").value || "-"}`;
      } else {
        const prod = propState.elements.filter(e => !e.es_loe).length;
        targetDesc = `${prod} EE productivos`;
      }
      document.getElementById("zonePreviewInfo").textContent = `${rows.length} tramo(s) · Suma pesos: ${sumW.toFixed(0)}% (se normaliza al 100%) · Alcance: ${targetDesc}`;
    }

    function openZoningModalForCode(code) {
      _zoningSingleTargetCode = code || null;
      openZoningModal(true);
    }

    function openZoningModal(keepSingle) {
      if (!propState.activeId || !propState.summary) {
        setPropStatus("Genera o selecciona primero una propuesta para zonificar.", "warn");
        return;
      }
      if (!keepSingle) _zoningSingleTargetCode = null;
      const capSel = document.getElementById("zoneCapSelect");
      const caps = Array.isArray(propState.summary.capitulos_disponibles) ? propState.summary.capitulos_disponibles : [];
      capSel.innerHTML = caps.map(c => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("");
      const alcSel = document.getElementById("zoneAlcanceSelect");
      if (_zoningSingleTargetCode || propState.checkedCodes.size > 0) alcSel.value = "seleccion";
      else alcSel.value = "todos_productivos";
      if (!document.querySelectorAll("#zoneRowsBody tr").length) {
        applyZoningPreset(2, [50, 50], "Tramo");
      }
      document.getElementById("zoneStatusMsg").textContent = "";
      updateZoningScopeUi();
      onZoningLinkChange();
      document.getElementById("zoningModal").classList.add("open");
    }

    function closeZoningModal() {
      document.getElementById("zoningModal").classList.remove("open");
    }

    async function applyZoningAssistant() {
      if (!propState.activeId) return;
      const msg = document.getElementById("zoneStatusMsg");
      const tramos = [];
      document.querySelectorAll("#zoneRowsBody tr").forEach((tr, i) => {
        const codigo = tr.querySelector(".zn-cod").value.trim() || `T${i + 1}`;
        const nombre = tr.querySelector(".zn-nom").value.trim() || `Tramo ${i + 1}`;
        const peso = parseFloat(tr.querySelector(".zn-peso").value) || 0;
        if (peso > 0) tramos.push({ codigo, nombre, peso });
      });
      if (tramos.length < 2) {
        msg.style.color = "#f87171";
        msg.textContent = "Define al menos 2 tramos con peso > 0.";
        return;
      }
      const alcance = document.getElementById("zoneAlcanceSelect").value;
      const codigos = _zoningSingleTargetCode ? [_zoningSingleTargetCode] : Array.from(propState.checkedCodes);
      if (alcance === "seleccion" && codigos.length === 0) {
        msg.style.color = "#f87171";
        msg.textContent = "Marca al menos un EE con ☑ o cambia el alcance a Capítulo / Toda la obra.";
        return;
      }
      msg.style.color = "var(--muted)";
      msg.textContent = "Zonificando y recalculando red CPM con formualizer...";
      const payload = {
        propuesta_id: propState.activeId,
        tramos,
        alcance,
        codigos_elementos: alcance === "seleccion" ? codigos : null,
        capitulo: alcance === "capitulo" ? document.getElementById("zoneCapSelect").value : null,
        vinculo_entre_tramos: document.getElementById("zoneLinkSelect").value,
        decalaje_dias: parseFloat(document.getElementById("zoneLagInput").value) || 0,
      };
      const res = await fetch("/api/propuesta/zonificar", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payload),
      });
      const data = await res.json();
      if (!res.ok || data.status !== "ok") {
        msg.style.color = "#f87171";
        msg.textContent = data.message || "Error aplicando zonificación.";
        return;
      }
      _zoningSingleTargetCode = null;
      propState.checkedCodes.clear();
      propState.selectedCode = null;
      applyProposalSummary(data);
      closeZoningModal();
      const zInfo = data.zonificacion_aplicada || {};
      setPropStatus(`Zonificación aplicada: ${zInfo.elementos_origen || 0} EE → ${zInfo.elementos_generados || 0} sub-elementos en ${zInfo.tramos || tramos.length} tramos (100% BAC conservado).`, "ok");
    }

    async function inspectElement(code) {
      if (!propState.activeId) return;
      propState.selectedCode = code;
      renderProposalWorkspace();
      const out = await callMcpTool("consultar_propuesta_elementos", {
        propuesta_id: propState.activeId,
        codigo_elemento: code,
      });
      if (out.status !== "ok") {
        setPropStatus(`Error inspeccionando ${code}: ${out.message || JSON.stringify(out)}`, "err");
        return;
      }
      propState.selectedDetail = out;
      renderElementDetailPane(out);
    }

    function renderElementDetailPane(data) {
      const pane = document.getElementById("propDetailPane");
      const el = data.elemento || {};
      const ov = data.overrides_usuario || {};
      const just = data.justificacion_ingenieril || {};
      const code = el.codigo_elemento || "";
      const cEsc = escapeHtml(code);
      const dets = Array.isArray(el.partidas_detalle) ? el.partidas_detalle : [];
      const otherOptions = propState.elements
        .filter(x => x.codigo_elemento !== code)
        .map(x => `<option value='${escapeHtml(x.codigo_elemento)}'>${escapeHtml(x.codigo_elemento)} — ${escapeHtml((x.nombre_tarea || "").slice(0, 36))}</option>`)
        .join("");

      const predsStr = (el.predecesoras_internas || []).join(", ");
      const succsStr = (just.sucesoras_internas || []).join(", ") || "Ninguna";
      const cpm = data.cpm || {};
      const dm = _getProposalDm();
      const cpmEs = Number(cpm.es_dias ?? 0);
      const cpmEf = Number(cpm.ef_dias ?? (cpmEs + Number(el.duracion_dias || 0)));
      const cpmSlack = Number(cpm.holgura_total_dias ?? 0);
      const cpmBadge = cpm.es_loe
        ? "<span class='badge-loe'>LOE</span>"
        : (cpm.critica
            ? "<span class='badge-crit'>🔥 Ruta Crítica</span>"
            : `<span class='badge-slack'>Holgura +${cpmSlack} d</span>`);
      const asigsByOrd = {};
      for (const a of (ov.asignaciones_partidas || [])) {
        if (a.orden != null) asigsByOrd[String(a.orden)] = a;
      }

      let partRows = "";
      for (const d of dets) {
        const ordVal = d.orden_origen != null ? String(d.orden_origen) : "";
        const asigOv = ordVal ? asigsByOrd[ordVal] : null;
        const rVal = asigOv && asigOv.rendimiento != null ? asigOv.rendimiento : "";
        const eVal = asigOv && asigOv.num_equipos != null ? asigOv.num_equipos : "";
        const keyTok = ordVal ? `#${ordVal}` : d.codigo;
        partRows += `<tr>
          <td><input type='checkbox' class='part-chk' data-orden='${escapeHtml(ordVal)}' data-code='${escapeHtml(d.codigo)}' /></td>
          <td><strong>${escapeHtml(d.codigo)}</strong><br/><span style='color:var(--muted);font-size:0.68rem;'>#${escapeHtml(ordVal)} · ${escapeHtml(d.unidad || "")}</span></td>
          <td style='font-size:0.74rem;'>${escapeHtml((d.resumen || "").slice(0, 56))}</td>
          <td>${Math.round((d.factor_asignado || 1) * 100)}%</td>
          <td>${d.duracion_individual_dias ?? 0}d<br/><span style='color:var(--muted);font-size:0.68rem;'>${escapeHtml(d.modo_duracion_componente || "")}</span></td>
          <td><input type='number' step='0.1' class='part-rend' data-key='${escapeHtml(keyTok)}' value='${rVal}' placeholder='${d.rendimiento_aplicado ?? ""}' style='width:58px;' /></td>
          <td><input type='number' step='0.5' class='part-eq' data-key='${escapeHtml(keyTok)}' value='${eVal}' placeholder='${d.num_equipos ?? 1}' style='width:48px;' /></td>
        </tr>`;
      }

      pane.innerHTML = `
        <div class='prop-box'>
          <div style='display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;'>
            <h3>${cEsc} · ${escapeHtml(el.nombre_tarea || "")}${cpmBadge}</h3>
            <button class='mini-btn' onclick="questionElementInChat('${cEsc}')">💬 Cuestionar en Chat</button>
          </div>
          <p style='font-size:0.79rem;color:#cbd5e1;margin:4px 0;'>${escapeHtml(just.justificacion_texto || "")}</p>
          <p style='font-size:0.75rem;color:var(--muted);margin:2px 0 0;'>
            Contrafactual → <strong>Paralelo (MAX):</strong> ${just.duracion_si_paralelo_dias ?? 0}d ·
            <strong>Secuencial (SUM):</strong> ${just.duracion_si_secuencial_dias ?? 0}d ·
            <strong>Sucesoras:</strong> ${escapeHtml(succsStr)}
          </p>
          <p style='font-size:0.75rem;color:#93c5fd;margin:3px 0 0;'>
            CPM → ES d${cpmEs} (${escapeHtml(formatLaborDayAsDate(cpmEs, dm))}) → EF d${cpmEf} (${escapeHtml(formatLaborDayAsDate(cpmEf, dm))})
          </p>
        </div>

        <div class='prop-box'>
          <h4>Editar Elemento de Ejecución</h4>
          <div class='prop-form-grid'>
            <label style='grid-column:1 / -1;'>Nombre tarea<input id='editElName' type='text' value='${escapeHtml(el.nombre_tarea || "")}' /></label>
            <label>Relación interna
              <select id='editElRel'>
                <option value='paralelo' ${el.relacion_interna === "paralelo" ? "selected" : ""}>paralelo (MAX)</option>
                <option value='secuencial' ${el.relacion_interna === "secuencial" ? "selected" : ""}>secuencial (SUM)</option>
              </select>
            </label>
            <label>Predecesoras (comas)<input id='editElPreds' type='text' value='${escapeHtml(predsStr)}' placeholder='EE-01:FC, EE-02:CC+3d' /></label>
            <label>Equipos EE (override)<input id='editElEq' type='number' step='0.5' value='${ov.num_equipos ?? ""}' placeholder='auto' /></label>
            <label>Duración fija (d)<input id='editElFixDur' type='number' step='0.5' value='${ov.duracion_fija_dias ?? ""}' placeholder='calculada' /></label>
            <label style='grid-column:1 / -1;'>Notas de usuario (se vuelcan a MS Project)<input id='editElNotes' type='text' value='${escapeHtml(ov.notas_usuario || "")}' /></label>
          </div>
          <div style='margin-top:8px;display:flex;gap:8px;flex-wrap:wrap;'>
            <button class='primary' onclick="saveElementEdits('${cEsc}')">Guardar cambios EE</button>
            <button class='secondary' onclick="clearFixedDuration('${cEsc}')">Quitar duración fija</button>
          </div>
        </div>

        <div class='prop-box'>
          <h4>Dividir Elemento (${cEsc})</h4>
          <div style='display:flex;gap:6px;flex-wrap:wrap;align-items:center;font-size:0.78rem;'>
            <input id='splitNewName' type='text' placeholder='Nombre parte 2' style='flex:1;min-width:130px;' />
            <input id='splitFactor' type='number' step='0.05' min='0.05' max='0.95' value='0.5' style='width:62px;' title='Fracción si no marcas partidas' />
            <select id='splitLink'>
              <option value='FC'>FC</option>
              <option value='CC'>CC</option>
              <option value='paralelo'>paralelo</option>
            </select>
            <button class='secondary' onclick="splitCurrentElement('${cEsc}')">✂️ Dividir</button>
          </div>
          <div style='color:var(--muted);font-size:0.72rem;margin-top:4px;'>Si marcas partidas abajo, divide por selección; si no, divide proporcionalmente por el factor.</div>
        </div>

        <div class='prop-box'>
          <h4>Partidas asignadas (${dets.length})</h4>
          <div style='display:flex;gap:6px;flex-wrap:wrap;align-items:center;margin-bottom:6px;font-size:0.78rem;'>
            <select id='moveTargetSel' style='max-width:210px;'>${otherOptions || "<option value=''>Sin destino</option>"}</select>
            <input id='moveFactorInput' type='number' step='0.05' min='0.05' max='1' placeholder='100%' style='width:64px;' title='Factor (0..1), vacío = todo' />
            <button class='secondary' onclick="moveCheckedPartidas('${cEsc}')">Mover marcadas</button>
            <button class='primary' onclick="applyPartidaOverrides('${cEsc}')">Aplicar rend./eq.</button>
          </div>
          <div style='max-height:240px;overflow:auto;'>
            <table class='prop-table'>
              <thead><tr><th></th><th>Código</th><th>Resumen</th><th>Fac.</th><th>Dur.</th><th>Rend.</th><th>Eq.</th></tr></thead>
              <tbody>${partRows}</tbody>
            </table>
          </div>
        </div>
        ${renderElementResourcesMiniBox(data.recursos_previstos)}
      `;
    }

    function renderElementResourcesMiniBox(rp) {
      if (!rp || !Array.isArray(rp.recursos) || !rp.recursos.length) {
        return `<div class='prop-box'>
          <div style='display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;'>
            <h4>👷 Recursos previstos</h4>
            <button class='mini-btn' onclick='openProposalResourcesModal()'>Abrir Hoja de Recursos</button>
          </div>
          <p style='margin:0;color:var(--muted);font-size:0.78rem;'>Sin recursos activos asignados para este EE.</p>
        </div>`;
      }
      const rows = rp.recursos.map(r => `<tr>
        <td>${escapeHtml(r.nombre_recurso || "")}</td>
        <td>${r.unidades ?? 0}</td>
        <td>${r.horas_o_cantidad ?? 0} ${escapeHtml(r.unidad_etiqueta || "h")}</td>
        <td>${Number(r.coste_estimado || 0).toLocaleString("es-ES", { maximumFractionDigits: 0 })} €</td>
      </tr>`).join("");
      return `<div class='prop-box'>
        <div style='display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:4px;'>
          <h4 style='margin:0;'>👷 Recursos previstos (${rp.recursos.length})</h4>
          <button class='mini-btn' onclick='openProposalResourcesModal()'>Editar tarifas / nivelar</button>
        </div>
        <div style='font-size:0.74rem;color:var(--muted);margin-bottom:4px;'>
          Tarifas: <strong>${Number(rp.coste_recursos_ee || 0).toLocaleString("es-ES", { maximumFractionDigits: 0 })} €</strong> ·
          Fijo residual: <strong>${Number(rp.coste_fijo_residual_ee || 0).toLocaleString("es-ES", { maximumFractionDigits: 0 })} €</strong> ·
          Trabajo: <strong>${rp.horas_trabajo_ee ?? 0} h</strong>
        </div>
        <table class='prop-table'>
          <thead><tr><th>Recurso</th><th>Ud.</th><th>Cant.</th><th>Coste</th></tr></thead>
          <tbody>${rows}</tbody>
        </table>
      </div>`;
    }

    async function saveElementEdits(code) {
      const args = {
        propuesta_id: propState.activeId,
        accion: "modificar_elemento",
        codigo_elemento: code,
        nuevo_nombre: document.getElementById("editElName").value.trim(),
        relacion_interna: document.getElementById("editElRel").value,
        predecesoras_internas: document.getElementById("editElPreds").value.split(",").map(x => x.trim()).filter(Boolean),
        notas_usuario: document.getElementById("editElNotes").value.trim(),
      };
      const eqRaw = document.getElementById("editElEq").value.trim();
      const fixRaw = document.getElementById("editElFixDur").value.trim();
      if (eqRaw) args.num_equipos = parseFloat(eqRaw);
      if (fixRaw) args.duracion_fija_dias = parseFloat(fixRaw);
      const out = await callMcpTool("editar_propuesta_elementos", args);
      if (out.status !== "ok") {
        setPropStatus(`Error editando ${code}: ${out.message || out.mensaje || JSON.stringify(out)}`, "err");
        return;
      }
      setPropStatus(`Guardado ${code}: ${(out.cambio_aplicado && out.cambio_aplicado.operaciones || []).join(" | ")}`, "ok");
      await loadProposalSummary(propState.activeId);
      await inspectElement(code);
    }

    async function clearFixedDuration(code) {
      const out = await callMcpTool("editar_propuesta_elementos", {
        propuesta_id: propState.activeId,
        accion: "modificar_elemento",
        codigo_elemento: code,
        limpiar_duracion_fija: true,
      });
      if (out.status !== "ok") {
        setPropStatus(`Error: ${out.message || out.mensaje}`, "err");
        return;
      }
      await loadProposalSummary(propState.activeId);
      await inspectElement(code);
    }

    async function splitCurrentElement(code) {
      const checked = Array.from(document.querySelectorAll(".part-chk:checked"));
      const ordenes = checked.map(c => parseInt(c.dataset.orden, 10)).filter(n => !Number.isNaN(n));
      const newName = document.getElementById("splitNewName").value.trim();
      const linkType = document.getElementById("splitLink").value;
      const args = {
        propuesta_id: propState.activeId,
        accion: "dividir",
        codigo_elemento: code,
        vinculo_division: linkType,
      };
      if (newName) args.nuevo_nombre = newName;
      if (ordenes.length > 0) {
        args.ordenes_partidas = ordenes;
      } else {
        args.factor_division = parseFloat(document.getElementById("splitFactor").value || "0.5");
      }
      const out = await callMcpTool("editar_propuesta_elementos", args);
      if (out.status !== "ok") {
        setPropStatus(`Error dividiendo ${code}: ${out.message || out.mensaje}`, "err");
        return;
      }
      setPropStatus(`División aplicada: ${(out.cambio_aplicado && out.cambio_aplicado.operaciones || []).join(" | ")}`, "ok");
      await loadProposalSummary(propState.activeId);
      await inspectElement(code);
    }

    async function moveCheckedPartidas(srcCode) {
      const destCode = document.getElementById("moveTargetSel").value;
      if (!destCode) {
        setPropStatus("Selecciona un Elemento de Ejecución destino.", "warn");
        return;
      }
      const checked = Array.from(document.querySelectorAll(".part-chk:checked"));
      const ordenes = checked.map(c => parseInt(c.dataset.orden, 10)).filter(n => !Number.isNaN(n));
      const codes = ordenes.length === 0 ? checked.map(c => c.dataset.code).filter(Boolean) : [];
      if (ordenes.length === 0 && codes.length === 0) {
        setPropStatus("Marca al menos una partida para mover.", "warn");
        return;
      }
      const args = {
        propuesta_id: propState.activeId,
        accion: "mover_partidas",
        origen_codigo_elemento: srcCode,
        destino_codigo_elemento: destCode,
      };
      if (ordenes.length > 0) args.ordenes_partidas = ordenes;
      else args.codigos_partidas = codes;
      const facRaw = document.getElementById("moveFactorInput").value.trim();
      if (facRaw) args.factor = parseFloat(facRaw);
      const out = await callMcpTool("editar_propuesta_elementos", args);
      if (out.status !== "ok") {
        setPropStatus(`Error moviendo partidas: ${out.message || out.mensaje}`, "err");
        return;
      }
      setPropStatus(`Partidas movidas: ${(out.cambio_aplicado && out.cambio_aplicado.operaciones || []).join(" | ")}`, "ok");
      await loadProposalSummary(propState.activeId);
      const stillExists = propState.elements.some(e => e.codigo_elemento === srcCode);
      if (stillExists) await inspectElement(srcCode);
      else await inspectElement(destCode);
    }

    async function applyPartidaOverrides(code) {
      const rends = {};
      const eqs = {};
      document.querySelectorAll(".part-rend").forEach(inp => {
        const v = inp.value.trim();
        if (v) rends[inp.dataset.key] = parseFloat(v);
      });
      document.querySelectorAll(".part-eq").forEach(inp => {
        const v = inp.value.trim();
        if (v) eqs[inp.dataset.key] = parseFloat(v);
      });
      if (Object.keys(rends).length === 0 && Object.keys(eqs).length === 0) {
        setPropStatus("Introduce al menos un rendimiento o número de equipos.", "warn");
        return;
      }
      const args = {
        propuesta_id: propState.activeId,
        accion: "ajustar_partidas",
        codigo_elemento: code,
      };
      if (Object.keys(rends).length > 0) args.rendimientos_por_partida = rends;
      if (Object.keys(eqs).length > 0) args.equipos_por_partida = eqs;
      const out = await callMcpTool("editar_propuesta_elementos", args);
      if (out.status !== "ok") {
        setPropStatus(`Error ajustando partidas: ${out.message || out.mensaje}`, "err");
        return;
      }
      setPropStatus(`Ajustes aplicados en ${code}.`, "ok");
      await loadProposalSummary(propState.activeId);
      await inspectElement(code);
    }

    async function mergeSelectedElements() {
      const codes = Array.from(propState.checkedCodes);
      if (codes.length < 2) {
        setPropStatus("Marca al menos 2 Elementos de Ejecución para fusionar.", "warn");
        return;
      }
      const out = await callMcpTool("editar_propuesta_elementos", {
        propuesta_id: propState.activeId,
        accion: "fusionar",
        codigos_elementos: codes,
      });
      if (out.status !== "ok") {
        setPropStatus(`Error fusionando: ${out.message || out.mensaje}`, "err");
        return;
      }
      propState.checkedCodes.clear();
      setPropStatus(`Fusión completada: ${(out.cambio_aplicado && out.cambio_aplicado.operaciones || []).join(" | ")}`, "ok");
      await loadProposalSummary(propState.activeId);
    }

    async function deleteProposalElement(code) {
      if (!confirm(`¿Eliminar el Elemento de Ejecución ${code} de la propuesta? Sus partidas pasarán a "sin asignar" (puedes deshacer).`)) return;
      const out = await callMcpTool("editar_propuesta_elementos", {
        propuesta_id: propState.activeId,
        accion: "eliminar_elemento",
        codigo_elemento: code,
      });
      if (out.status !== "ok") {
        setPropStatus(`Error eliminando ${code}: ${out.message || out.mensaje}`, "err");
        return;
      }
      propState.checkedCodes.delete(code);
      if (propState.selectedCode === code) {
        propState.selectedCode = null;
        document.getElementById("propDetailPane").innerHTML = "<div class='prop-box'><h3>Elemento eliminado</h3><p style='color:var(--muted);font-size:0.82rem;margin:0;'>Usa 'Deshacer' o reasigna sus partidas pendientes.</p></div>";
      }
      setPropStatus(`Eliminado ${code}. Cobertura actual: ${out.cobertura_presupuestaria_pct}%.`, "warn");
      await loadProposalSummary(propState.activeId);
    }

    async function promptCreateElement() {
      if (!propState.activeId) return;
      const name = prompt("Nombre del nuevo Elemento de Ejecución:");
      if (!name || !name.trim()) return;
      const codesRaw = prompt("Códigos de partidas o #orden separados por comas (ej: P001, #5):");
      if (!codesRaw || !codesRaw.trim()) return;
      const tokens = codesRaw.split(",").map(x => x.trim()).filter(Boolean);
      const ordenes = [];
      const codigos = [];
      for (const t of tokens) {
        if (t.startsWith("#") && /^\d+$/.test(t.slice(1))) ordenes.push(parseInt(t.slice(1), 10));
        else codigos.push(t);
      }
      const args = {
        propuesta_id: propState.activeId,
        accion: "crear_elemento",
        nuevo_nombre: name.trim(),
      };
      if (ordenes.length > 0) args.ordenes_partidas = ordenes;
      if (codigos.length > 0) args.codigos_partidas = codigos;
      const out = await callMcpTool("editar_propuesta_elementos", args);
      if (out.status !== "ok") {
        setPropStatus(`Error creando EE: ${out.message || out.mensaje}`, "err");
        return;
      }
      setPropStatus(`Nuevo EE creado: ${(out.cambio_aplicado && out.cambio_aplicado.operaciones || []).join(" | ")}`, "ok");
      await loadProposalSummary(propState.activeId);
    }

    async function regenerateProposalNetwork() {
      if (!propState.activeId) return;
      const out = await callMcpTool("editar_propuesta_elementos", {
        propuesta_id: propState.activeId,
        accion: "ajustar_parametros",
        modo_red: document.getElementById("propModoRed").value,
        regenerar_red: true,
      });
      if (out.status !== "ok") {
        setPropStatus(`Error regenerando red: ${out.message || out.mensaje}`, "err");
        return;
      }
      setPropStatus(`Red regenerada (${out.duracion_estimada_red_dias} d).`, "ok");
      await loadProposalSummary(propState.activeId);
    }

    async function undoProposalEdit() {
      if (!propState.activeId) return;
      const out = await callMcpTool("editar_propuesta_elementos", {
        propuesta_id: propState.activeId,
        accion: "deshacer",
      });
      if (out.status !== "ok") {
        setPropStatus(`Error al deshacer: ${out.message || out.mensaje}`, "err");
        return;
      }
      setPropStatus(`Cambio deshecho (ahora v${out.version}).`, "ok");
      await loadProposalSummary(propState.activeId);
      if (propState.selectedCode && propState.elements.some(e => e.codigo_elemento === propState.selectedCode)) {
        await inspectElement(propState.selectedCode);
      }
    }

    function questionElementInChat(code) {
      const pid = propState.activeId || "";
      switchTab("chat");
      useSuggestion(`Revisa y cuestiona el Elemento de Ejecución ${code} de la propuesta ${pid}: explícame por qué tiene esa duración, qué partida la gobierna, qué pasaría en paralelo vs secuencial y proponme mejoras si ves algo mejorable.`);
    }

    function buildDumpArgs(confirmado) {
      const args = {
        propuesta_id: propState.activeId,
        tipo_vinculo: document.getElementById("dumpTipoVinculo").value,
        permitir_cobertura_parcial: true,
        asignar_recursos: Boolean(document.getElementById("dumpAsignarRecursos").checked),
        modo_coste_recursos: document.getElementById("dumpModoCosteRecursos").value,
        confirmado: Boolean(confirmado),
      };
      const fi = document.getElementById("dumpFechaInicio").value.trim();
      const pid = document.getElementById("dumpParentId").value.trim();
      const pred = document.getElementById("dumpPredId").value.trim();
      if (fi) args.fecha_inicio = fi;
      if (pid) args.tarea_resumen_padre_id = parseInt(pid, 10);
      if (pred) args.predecesora_id = parseInt(pred, 10);
      return args;
    }

    async function openDumpProposalModal() {
      if (!propState.activeId) {
        setPropStatus("Genera primero una propuesta antes de volcar a MS Project.", "warn");
        return;
      }
      const dumpDateEl = document.getElementById("dumpFechaInicio");
      const refDateEl = document.getElementById("propRefStartDate");
      if (dumpDateEl && !dumpDateEl.value.trim() && refDateEl && /^\d{4}-\d{2}-\d{2}$/.test(String(refDateEl.value || "").trim())) {
        dumpDateEl.value = refDateEl.value.trim();
      }
      document.getElementById("dumpResultMsg").innerHTML = "";
      document.getElementById("dumpModal").classList.add("open");
      await refreshDumpPreview();
    }

    function closeDumpProposalModal() {
      document.getElementById("dumpModal").classList.remove("open");
    }

    async function refreshDumpPreview() {
      const btn = document.getElementById("confirmDumpBtn");
      const sumEl = document.getElementById("dumpPreviewSummary");
      const pre = document.getElementById("dumpPreviewJson");
      btn.disabled = true;
      sumEl.textContent = "Calculando vista previa HITL...";
      const out = await callMcpTool("volcar_propuesta_ms_project", buildDumpArgs(false));
      pre.textContent = JSON.stringify(out, null, 2);
      if (out.status === "pending_confirmation") {
        sumEl.textContent = out.message || "Vista previa lista.";
        btn.disabled = false;
      } else {
        sumEl.textContent = `Error en vista previa: ${out.message || JSON.stringify(out)}`;
      }
    }

    async function confirmDumpProposal() {
      const btn = document.getElementById("confirmDumpBtn");
      const resEl = document.getElementById("dumpResultMsg");
      btn.disabled = true;
      resEl.innerHTML = "<span style='color:#fde68a;'>Volcando propuesta y recursos en Microsoft Project...</span>";
      const out = await callMcpTool("volcar_propuesta_ms_project", buildDumpArgs(true));
      if (out.status === "ok") {
        const resTxt = (out.assignments_created || 0) > 0
          ? ` | ${out.resources_created ?? 0} recurso(s) nuevo(s), ${out.assignments_created ?? 0} asignación(es) (modo ${escapeHtml(out.cost_reconciliation_mode || "conciliar_bac")})`
          : "";
        const overList = Array.isArray(out.overallocated_resources) ? out.overallocated_resources : [];
        const overTxt = overList.length
          ? `<div style='color:#fbbf24;margin-top:4px;'>⚠️ Sobreasignados en MS Project: ${escapeHtml(overList.join(", "))}</div>`
          : "";
        resEl.innerHTML = `<strong style='color:#4ade80;'>Volcado completado (ID raíz ${out.root_task_id}): ${out.summary_tasks_created ?? 0} resúmenes, ${out.operational_tasks_created ?? 0} operativas, ${out.milestones_created ?? 0} hitos${resTxt}.</strong>${overTxt}`;
        await loadProposalSummary(propState.activeId);
      } else {
        resEl.innerHTML = `<strong style='color:#f87171;'>Error al volcar: ${escapeHtml(out.message || JSON.stringify(out))}</strong>`;
        btn.disabled = false;
      }
    }

    let resState = { data: null, catalog: [] };

    function showResBanner(msg, kind) {
      const el = document.getElementById("resStatusBanner");
      el.className = `audit-apply-banner ${kind === "err" ? "err" : "ok"}`;
      el.textContent = msg;
      el.style.display = "block";
    }

    async function openProposalResourcesModal() {
      if (!propState.activeId) {
        setPropStatus("Genera primero una propuesta antes de gestionar recursos.", "warn");
        return;
      }
      document.getElementById("resStatusBanner").style.display = "none";
      const rcpspBox = document.getElementById("resRcpspReportBox");
      if (rcpspBox) { rcpspBox.style.display = "none"; rcpspBox.innerHTML = ""; }
      document.getElementById("resourcesModal").classList.add("open");
      await loadProposalResources();
    }

    function closeProposalResourcesModal() {
      document.getElementById("resourcesModal").classList.remove("open");
    }

    async function loadProposalResources() {
      if (!propState.activeId) return;
      document.getElementById("resCatalogBody").innerHTML = "<tr><td colspan='10' style='color:var(--muted);text-align:center;padding:12px;'>Calculando catálogo de recursos y sobreasignaciones CPM...</td></tr>";
      const out = await callMcpTool("planificar_recursos_propuesta", {
        propuesta_id: propState.activeId,
        accion: "consultar",
      });
      if (out.status !== "ok") {
        showResBanner(`Error cargando recursos: ${out.message || JSON.stringify(out)}`, "err");
        return;
      }
      renderProposalResources(out);
    }

    function renderProposalResources(data) {
      resState.data = data;
      resState.catalog = Array.isArray(data.catalogo_recursos) ? data.catalogo_recursos : [];
      const cfg = data.recursos_config || {};
      const sum = data.resumen || {};

      document.getElementById("resModoRecursos").value = cfg.modo_recursos || "auto";
      document.getElementById("resModoCoste").value = cfg.modo_coste_recursos || "conciliar_bac";
      document.getElementById("resIncMO").checked = cfg.incluir_mano_obra !== false;
      document.getElementById("resIncMaq").checked = cfg.incluir_maquinaria !== false;
      document.getElementById("resIncMat").checked = Boolean(cfg.incluir_materiales_apu);
      document.getElementById("resFactorTarifa").value = cfg.factor_tarifa ?? 1.0;
      document.getElementById("resUndoBtn").disabled = !data.puede_deshacer;

      const overCnt = Number(sum.sobreasignados_count || 0);
      const overColor = overCnt > 0 ? "#f87171" : "#4ade80";
      document.getElementById("resKpisBox").innerHTML = `
        <div class="audit-kpi"><div class="kpi-label">Recursos Activos</div><div class="kpi-val">${sum.total_recursos_activos ?? 0} / ${sum.total_recursos_catalogo ?? 0} (${sum.total_asignaciones ?? 0} asig.)</div></div>
        <div class="audit-kpi"><div class="kpi-label">Trabajo Total</div><div class="kpi-val">${Number(sum.total_horas_trabajo || 0).toLocaleString("es-ES", { maximumFractionDigits: 1 })} h</div></div>
        <div class="audit-kpi"><div class="kpi-label">Tarifas / Fijo Residual</div><div class="kpi-val" style="font-size:0.86rem;">${Number(sum.coste_recursos_estimado || 0).toLocaleString("es-ES", { maximumFractionDigits: 0 })} € / ${Number(sum.coste_fijo_residual_total || 0).toLocaleString("es-ES", { maximumFractionDigits: 0 })} €</div></div>
        <div class="audit-kpi"><div class="kpi-label">Sobreasignaciones</div><div class="kpi-val" style="color:${overColor};">${overCnt} recurso(s)</div></div>
      `;

      const overBox = document.getElementById("resOverallocBox");
      const overs = Array.isArray(data.sobreasignaciones) ? data.sobreasignaciones : [];
      if (overs.length > 0) {
        overBox.style.display = "block";
        document.getElementById("resOverallocTitle").textContent = `⚠️ ${overs.length} recurso(s) sobreasignado(s) en la red actual`;
        document.getElementById("resOverallocList").innerHTML = overs.map(o => {
          const win = o.ventana_pico || {};
          const ees = Array.isArray(win.elementos_concurrentes) ? win.elementos_concurrentes.join(", ") : "";
          return `<div style="margin-top:3px;"><strong>${escapeHtml(o.nombre_recurso)}</strong>: pico ${o.pico_unidades} ud vs máx. ${o.unidades_maximas} ud (+${o.exceso_unidades} ud durante ${o.dias_sobreasignado} d${ees ? ` · concurrentes: ${escapeHtml(ees)}` : ""})</div>`;
        }).join("");
      } else {
        overBox.style.display = "none";
      }

      if (data.nivelacion_rcpsp) {
        renderRcpspReport(data.nivelacion_rcpsp, Boolean(data.simulacion_sin_aplicar));
      }

      const tbody = document.getElementById("resCatalogBody");
      if (!resState.catalog.length) {
        tbody.innerHTML = "<tr><td colspan='10' style='color:var(--muted);text-align:center;padding:12px;'>No hay recursos generados con los filtros actuales.</td></tr>";
      } else {
        let rows = "";
        for (const r of resState.catalog) {
          const rk = escapeHtml(r.res_key || "");
          const isWork = r.tipo_recurso === "trabajo";
          const peakBadge = isWork
            ? `<span class="audit-pill ${r.sobreasignado ? "error" : "ok"}">${r.pico_unidades} ud</span>`
            : `<span style="color:var(--muted);">n/a</span>`;
          const capInput = isWork
            ? `<input type="number" step="0.5" min="0.1" class="res-cap-inp" data-key="${rk}" value="${r.unidades_maximas ?? 1}" style="width:62px;background:var(--bg);color:var(--text);border:1px solid var(--border);border-radius:4px;padding:3px 5px;" />`
            : `<span style="color:var(--muted);">—</span>`;
          const origBadge = r.origen === "apu_bc3"
            ? `<span class="audit-pill ia">APU .bc3</span>`
            : `<span class="audit-pill det">Banco</span>`;
          const unitLbl = r.tipo_recurso === "material" ? (r.etiqueta_material || "ud") : "h";
          rows += `<tr>
            <td><input type="checkbox" class="res-act-chk" data-key="${rk}" ${r.activo ? "checked" : ""} /></td>
            <td><strong>${escapeHtml(r.nombre_recurso || "")}</strong><br/><span style="color:var(--muted);font-size:0.68rem;">${escapeHtml(r.codigo_recurso || "")}</span></td>
            <td>${escapeHtml(r.grupo || "")}<br/><span style="color:var(--muted);font-size:0.68rem;">${escapeHtml(r.tipo_recurso || "")}</span></td>
            <td>${origBadge}</td>
            <td><input type="number" step="0.5" min="0" class="res-rate-inp" data-key="${rk}" value="${r.tarifa_estandar ?? 0}" style="width:68px;background:var(--bg);color:var(--text);border:1px solid var(--border);border-radius:4px;padding:3px 5px;" /></td>
            <td>${capInput}</td>
            <td>${peakBadge}</td>
            <td>${Number(r.total_horas_o_cantidad || 0).toLocaleString("es-ES", { maximumFractionDigits: 1 })} ${escapeHtml(unitLbl)}</td>
            <td>${Number(r.total_coste_estimado || 0).toLocaleString("es-ES", { maximumFractionDigits: 0 })} €</td>
            <td>${r.elementos_asignados ?? 0}</td>
          </tr>`;
        }
        tbody.innerHTML = rows;
      }

      const eeList = Array.isArray(data.asignaciones_por_elemento) ? data.asignaciones_por_elemento : [];
      const eeRows = eeList.slice(0, 60).map(e => {
        const excBadge = e.exceso_tarifa_sobre_bac ? ` <span class="audit-pill warn">&gt; BAC</span>` : "";
        return `<tr>
          <td><strong>${escapeHtml(e.codigo_elemento || "")}</strong></td>
          <td>${escapeHtml((e.nombre_tarea || "").slice(0, 40))}</td>
          <td>${e.horas_trabajo_ee ?? 0} h</td>
          <td>${Number(e.coste_recursos_ee || 0).toLocaleString("es-ES", { maximumFractionDigits: 0 })} €${excBadge}</td>
          <td>${Number(e.coste_fijo_residual_ee || 0).toLocaleString("es-ES", { maximumFractionDigits: 0 })} €</td>
          <td>${Number(e.bac_coste_con_ci || 0).toLocaleString("es-ES", { maximumFractionDigits: 0 })} €</td>
        </tr>`;
      }).join("");
      document.getElementById("resEeBreakdown").innerHTML = `<table class="dcma-table"><thead><tr><th>EE</th><th>Nombre</th><th>Horas</th><th>Tarifas</th><th>Fijo Res.</th><th>BAC</th></tr></thead><tbody>${eeRows}</tbody></table>`;
    }

    function _collectResourceOverridesFromTable() {
      const overrides = {};
      document.querySelectorAll(".res-act-chk").forEach(chk => {
        const k = chk.dataset.key;
        overrides[k] = overrides[k] || {};
        overrides[k].activo = Boolean(chk.checked);
      });
      document.querySelectorAll(".res-rate-inp").forEach(inp => {
        const k = inp.dataset.key;
        const v = inp.value.trim();
        if (v !== "") {
          const parsed = parseFloat(v);
          if (Number.isFinite(parsed) && parsed >= 0) {
            overrides[k] = overrides[k] || {};
            overrides[k].tarifa_estandar = parsed;
          }
        }
      });
      document.querySelectorAll(".res-cap-inp").forEach(inp => {
        const k = inp.dataset.key;
        const v = inp.value.trim();
        if (v !== "") {
          const parsed = parseFloat(v);
          if (Number.isFinite(parsed) && parsed > 0) {
            overrides[k] = overrides[k] || {};
            overrides[k].unidades_maximas = parsed;
          }
        }
      });
      return overrides;
    }

    function renderRcpspReport(rcpsp, isSim) {
      const box = document.getElementById("resRcpspReportBox");
      if (!box || !rcpsp) return;
      const fmtN = (v, d = 1) => Number(v || 0).toLocaleString("es-ES", { minimumFractionDigits: 0, maximumFractionDigits: d });
      const badge = isSim
        ? `<span class="audit-pill warn">Simulación (sin aplicar)</span>`
        : `<span class="audit-pill ok">Aplicado</span>`;
      const impD = Number(rcpsp.impacto_plazo_dias || 0);
      const impP = Number(rcpsp.impacto_plazo_pct || 0);
      const links = Array.isArray(rcpsp.vinculos_fc_anadidos) ? rcpsp.vinculos_fc_anadidos : [];
      const caps = Array.isArray(rcpsp.ajustes_cuadrillas_individuales) ? rcpsp.ajustes_cuadrillas_individuales : [];
      const comp = Array.isArray(rcpsp.comparativa_reglas) ? rcpsp.comparativa_reglas : [];
      const bn = Array.isArray(rcpsp.recursos_cuello_botella) ? rcpsp.recursos_cuello_botella : [];
      const excInd = Array.isArray(rcpsp.elementos_exceden_capacidad_individual) ? rcpsp.elementos_exceden_capacidad_individual : [];

      if (excInd.length && !comp.length) {
        box.style.display = "block";
        box.innerHTML = `<div class="diag-card warn">
          <div class="diag-card-head"><strong>⚠️ Excesos individuales sobre capacidad máxima</strong>${badge}</div>
          <div style="font-size:0.78rem;">${excInd.map(e => `<div><code>${escapeHtml(e.codigo_elemento)}</code> (${escapeHtml(e.recurso_limitante)}): ${e.unidades_antes} ud &gt; máx. ${e.capacidad_maxima} ud</div>`).join("")}</div>
        </div>`;
        return;
      }

      const compRows = comp.map(r => {
        const mark = r.seleccionada ? `style="background:rgba(16,185,129,0.14);font-weight:700;"` : "";
        const dSign = Number(r.impacto_plazo_dias || 0) >= 0 ? "+" : "";
        return `<tr ${mark}>
          <td>${escapeHtml(r.regla_etiqueta || r.regla)}${r.seleccionada ? " ⭐" : ""}</td>
          <td>${escapeHtml(r.esquema)}</td>
          <td style="text-align:right;">${fmtN(r.plazo_despues_dias, 2)} d</td>
          <td style="text-align:right;">${dSign}${fmtN(r.impacto_plazo_dias, 2)} d</td>
          <td style="text-align:right;">${r.tareas_desplazadas_count ?? 0}</td>
          <td style="text-align:right;">${r.vinculos_fc_anadidos_count ?? 0}</td>
        </tr>`;
      }).join("");

      const bnHtml = bn.length
        ? `<div style="margin-top:6px;font-size:0.76rem;color:var(--muted);"><strong>Cuellos de botella:</strong> ` +
          bn.map(b => `${escapeHtml(b.nombre_recurso)} (${b.pico_antes} → ${b.pico_despues} / máx. ${b.unidades_maximas} ud · util. ${fmtN(b.utilizacion_media_despues_pct, 0)}%)`).join(" · ") +
          `</div>`
        : "";
      const linkHtml = links.length
        ? `<div style="margin-top:4px;font-size:0.75rem;color:var(--muted);"><strong>Vínculos FC añadidos (${links.length}):</strong> ${links.slice(0, 12).map(l => `<code>${escapeHtml(l.hacia)} ← ${escapeHtml(l.vinculo)}</code>`).join(", ")}${links.length > 12 ? "…" : ""}</div>`
        : "";

      box.style.display = "block";
      box.innerHTML = `<div class="diag-card ok" style="padding:10px;">
        <div class="diag-card-head">
          <strong>⚡ Informe RCPSP — ${escapeHtml(rcpsp.regla_etiqueta || rcpsp.regla_seleccionada || "")} (${escapeHtml(rcpsp.esquema_seleccionado || "auto")})</strong>
          ${badge}
        </div>
        <div class="audit-kpis" style="margin:6px 0;">
          <div class="audit-kpi"><div class="kpi-label">Plazo antes → después</div><div class="kpi-val">${fmtN(rcpsp.plazo_antes_dias, 1)} → ${fmtN(rcpsp.plazo_despues_dias, 1)} d</div><div style="font-size:0.7rem;color:var(--muted);">${impD >= 0 ? "+" : ""}${fmtN(impD, 1)} d (${impP >= 0 ? "+" : ""}${fmtN(impP, 1)}%)</div></div>
          <div class="audit-kpi"><div class="kpi-label">Fechas fin calendario</div><div class="kpi-val" style="font-size:0.84rem;">${escapeHtml(rcpsp.fecha_fin_antes || "—")} → ${escapeHtml(rcpsp.fecha_fin_despues || "—")}</div></div>
          <div class="audit-kpi"><div class="kpi-label">Vínculos FC / Ajustes EE</div><div class="kpi-val">${links.length} FC / ${caps.length} EE</div></div>
          <div class="audit-kpi"><div class="kpi-label">Sobreasignaciones</div><div class="kpi-val">${rcpsp.sobreasignados_antes_count ?? 0} → ${rcpsp.sobreasignados_despues_count ?? 0}</div></div>
        </div>
        ${compRows ? `<table class="dcma-table" style="margin-top:4px;font-size:0.75rem;"><thead><tr><th>Regla heurística</th><th>Esquema</th><th style="text-align:right;">Plazo (d)</th><th style="text-align:right;">Δ Plazo</th><th style="text-align:right;">Tareas despl.</th><th style="text-align:right;">Vínc. FC</th></tr></thead><tbody>${compRows}</tbody></table>` : ""}
        ${bnHtml}
        ${linkHtml}
      </div>`;
    }

    async function runRcpspLeveling(accion) {
      if (!propState.activeId) return;
      const overrides = _collectResourceOverridesFromTable();
      const ruleVal = (document.getElementById("resRcpspRule") || {}).value || "auto_optima";
      const schemeVal = (document.getElementById("resRcpspScheme") || {}).value || "auto";
      const capChk = document.getElementById("resRcpspCapCrews");
      const loeChk = document.getElementById("resRcpspExclLoe");
      const payload = {
        propuesta_id: propState.activeId,
        accion: accion,
        regla_prioridad: ruleVal,
        esquema_sgs: schemeVal,
        ajustar_cuadrillas_a_capacidad: capChk ? Boolean(capChk.checked) : true,
        excluir_recursos_loe: loeChk ? Boolean(loeChk.checked) : true,
      };
      if (Object.keys(overrides).length) {
        payload.overrides_recursos = overrides;
      }
      showResBanner(accion === "simular_rcpsp" ? "Calculando simulación RCPSP multi-heurística..." : "Aplicando nivelación RCPSP con tope duro...", "ok");
      const out = await callMcpTool("planificar_recursos_propuesta", payload);
      if (out.status !== "ok") {
        showResBanner(`Error RCPSP: ${out.message || JSON.stringify(out)}`, "err");
        return;
      }
      if (accion === "simular_rcpsp") {
        if (out.nivelacion_rcpsp) {
          renderRcpspReport(out.nivelacion_rcpsp, true);
        }
        const msg = out.aviso
          ? out.aviso
          : `${out.cambio_aplicado || "Simulación RCPSP lista."} (vista previa sin aplicar cambios).`;
        showResBanner(msg, out.aviso ? "err" : "ok");
      } else {
        renderProposalResources(out);
        const msg = out.aviso
          ? out.aviso
          : (out.cambio_aplicado || `Nivelación RCPSP aplicada (v${out.version}).`);
        showResBanner(msg, out.aviso ? "err" : "ok");
        await loadProposalSummary(propState.activeId);
        if (propState.selectedCode) await inspectElement(propState.selectedCode);
      }
    }

    async function applyResourceOptions() {
      if (!propState.activeId) return;
      const out = await callMcpTool("planificar_recursos_propuesta", {
        propuesta_id: propState.activeId,
        accion: "configurar",
        modo_recursos: document.getElementById("resModoRecursos").value,
        modo_coste_recursos: document.getElementById("resModoCoste").value,
        incluir_mano_obra: Boolean(document.getElementById("resIncMO").checked),
        incluir_maquinaria: Boolean(document.getElementById("resIncMaq").checked),
        incluir_materiales_apu: Boolean(document.getElementById("resIncMat").checked),
        factor_tarifa: parseFloat(document.getElementById("resFactorTarifa").value || "1.0"),
      });
      if (out.status !== "ok") {
        showResBanner(`Error aplicando opciones: ${out.message || JSON.stringify(out)}`, "err");
        return;
      }
      renderProposalResources(out);
      showResBanner(`Opciones aplicadas (v${out.version}): ${out.cambio_aplicado || "OK"}.`, "ok");
      await loadProposalSummary(propState.activeId);
    }

    async function saveResourceOverrides() {
      if (!propState.activeId) return;
      const overrides = _collectResourceOverridesFromTable();
      const out = await callMcpTool("planificar_recursos_propuesta", {
        propuesta_id: propState.activeId,
        accion: "configurar",
        overrides_recursos: overrides,
      });
      if (out.status !== "ok") {
        showResBanner(`Error guardando tarifas/capacidades: ${out.message || JSON.stringify(out)}`, "err");
        return;
      }
      renderProposalResources(out);
      showResBanner(`Tarifas y capacidades guardadas (v${out.version}).`, "ok");
      await loadProposalSummary(propState.activeId);
      if (propState.selectedCode) await inspectElement(propState.selectedCode);
    }

    async function resolveResourceOveralloc(accion) {
      if (!propState.activeId) return;
      const out = await callMcpTool("planificar_recursos_propuesta", {
        propuesta_id: propState.activeId,
        accion: accion,
      });
      if (out.status !== "ok") {
        showResBanner(`Error resolviendo sobreasignaciones: ${out.message || JSON.stringify(out)}`, "err");
        return;
      }
      renderProposalResources(out);
      const msg = out.aviso
        ? out.aviso
        : (typeof out.cambio_aplicado === "string"
          ? out.cambio_aplicado
          : `Nivelación aplicada (v${out.version}). Sobreasignaciones restantes: ${(out.resumen || {}).sobreasignados_count ?? 0}.`);
      showResBanner(msg, out.aviso ? "err" : "ok");
      await loadProposalSummary(propState.activeId);
      if (propState.selectedCode) await inspectElement(propState.selectedCode);
    }

    async function undoFromResourcesModal() {
      if (!propState.activeId) return;
      const out = await callMcpTool("editar_propuesta_elementos", {
        propuesta_id: propState.activeId,
        accion: "deshacer",
      });
      if (out.status !== "ok") {
        showResBanner(`Error al deshacer: ${out.message || out.mensaje}`, "err");
        return;
      }
      const rcpspBox = document.getElementById("resRcpspReportBox");
      if (rcpspBox) { rcpspBox.style.display = "none"; rcpspBox.innerHTML = ""; }
      await loadProposalResources();
      await loadProposalSummary(propState.activeId);
      showResBanner(`Cambio deshecho (ahora v${out.version}).`, "ok");
    }

    let lastDiagReport = null;
    const auditState = {
      data: null,
      suggestions: [],
      selectedIds: new Set(),
    };

    function diagIcon(estado) {
      if (estado === "ok") return "✅";
      if (estado === "error") return "❌";
      return "⚠️";
    }

    async function openDiagnosticsModal() {
      document.getElementById("diagCopyStatus").textContent = "";
      document.getElementById("diagModal").classList.add("open");
      await runEnvironmentDiagnostics();
    }

    function closeDiagnosticsModal() {
      document.getElementById("diagModal").classList.remove("open");
    }

    async function runEnvironmentDiagnostics() {
      const box = document.getElementById("diagSummaryBox");
      const list = document.getElementById("diagChecksList");
      box.className = "diag-summary warn";
      box.textContent = "Comprobando MS Project COM, Gemini API, Excel, .bc3 y Python...";
      list.innerHTML = "";
      try {
        const res = await fetch("/api/diagnostics");
        const data = await res.json();
        if (!res.ok || data.status !== "ok") {
          box.className = "diag-summary error";
          box.textContent = `Error ejecutando diagnóstico: ${data.message || res.statusText}`;
          return;
        }
        lastDiagReport = data;
        const gState = data.estado_global || "warn";
        box.className = `diag-summary ${gState}`;
        box.innerHTML = `<span>${diagIcon(gState)} ${escapeHtml(data.resumen || "Diagnóstico completado.")}</span><span style="font-size:0.75rem;font-weight:400;">${escapeHtml(data.plataforma || "")} · Python ${escapeHtml(data.python_version || "")}</span>`;
        const checks = Array.isArray(data.checks) ? data.checks : [];
        let html = "";
        for (const ch of checks) {
          const st = ch.estado || "warn";
          const solHtml = ch.solucion
            ? `<div class="diag-solution">💡 <strong>Solución:</strong> ${escapeHtml(ch.solucion)}</div>`
            : "";
          html += `<div class="diag-card ${escapeHtml(st)}">
            <div class="diag-card-head">
              <strong>${diagIcon(st)} ${escapeHtml(ch.titulo || ch.id || "")}</strong>
              <span class="audit-pill ${escapeHtml(st)}">${escapeHtml(st)}</span>
            </div>
            <div style="color:#cbd5e1;">${escapeHtml(ch.detalle || "")}</div>
            ${solHtml}
          </div>`;
        }
        list.innerHTML = html || "<div style='color:var(--muted);'>Sin resultados.</div>";
      } catch (err) {
        box.className = "diag-summary error";
        box.textContent = `Error de red al diagnosticar: ${err.message || err}`;
      }
    }

    async function copyDiagnosticsReport() {
      const st = document.getElementById("diagCopyStatus");
      if (!lastDiagReport) {
        st.textContent = "Primero ejecuta el diagnóstico.";
        return;
      }
      const txt = JSON.stringify(lastDiagReport, null, 2);
      try {
        if (navigator.clipboard && navigator.clipboard.writeText) {
          await navigator.clipboard.writeText(txt);
        } else {
          const ta = document.createElement("textarea");
          ta.value = txt;
          document.body.appendChild(ta);
          ta.select();
          document.execCommand("copy");
          document.body.removeChild(ta);
        }
        st.textContent = "Informe JSON copiado al portapapeles.";
      } catch (err) {
        st.textContent = `No se pudo copiar: ${err.message || err}`;
      }
    }

    function showAuditBanner(msg, kind) {
      const el = document.getElementById("auditApplyResult");
      el.className = `audit-apply-banner ${kind === "err" ? "err" : "ok"}`;
      el.textContent = msg;
      el.style.display = "block";
    }

    async function openProposalAuditModal() {
      if (!propState.activeId) {
        setPropStatus("Genera primero una propuesta antes de auditar.", "warn");
        return;
      }
      document.getElementById("auditApplyResult").style.display = "none";
      document.getElementById("auditModal").classList.add("open");
      await runProposalAudit();
    }

    function closeProposalAuditModal() {
      document.getElementById("auditModal").classList.remove("open");
    }

    async function runProposalAudit() {
      if (!propState.activeId) return;
      const useAi = Boolean(document.getElementById("auditUseAiChk").checked);
      const model = document.getElementById("modelSelect").value;
      const dictEl = document.getElementById("auditDictamenBox");
      const kpiEl = document.getElementById("auditKpisBox");
      const listEl = document.getElementById("auditSuggestionsList");
      const applySelBtn = document.getElementById("auditApplySelectedBtn");
      dictEl.innerHTML = useAi
        ? "Analizando red DCMA-14, CPM, Curva S y consultando dictamen ingenieril con Gemini..."
        : "Analizando red DCMA-14, CPM y Curva S de forma determinista...";
      kpiEl.innerHTML = "";
      listEl.innerHTML = "";
      applySelBtn.disabled = true;

      try {
        const res = await fetch("/api/propuesta/auditar", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            propuesta_id: propState.activeId,
            usar_ia: useAi,
            model: model,
          }),
        });
        const data = await res.json();
        if (!res.ok || data.status !== "ok") {
          dictEl.innerHTML = `<span style="color:#fca5a5;">Error auditando propuesta: ${escapeHtml(data.message || res.statusText)}</span>`;
          return;
        }
        renderProposalAuditResult(data);
      } catch (err) {
        dictEl.innerHTML = `<span style="color:#fca5a5;">Error de red: ${escapeHtml(err.message || String(err))}</span>`;
      }
    }

    function renderProposalAuditResult(data) {
      auditState.data = data;
      auditState.suggestions = Array.isArray(data.sugerencias_aplicables) ? data.sugerencias_aplicables : [];
      auditState.selectedIds = new Set(
        auditState.suggestions
          .filter(s => s.severidad === "alta" || s.severidad === "media")
          .map(s => s.id)
      );

      document.getElementById("auditUndoBtn").disabled = !data.puede_deshacer;
      const score = Number(data.indice_calidad_global || 0);
      const scoreColor = score >= 85 ? "#4ade80" : (score >= 65 ? "#fbbf24" : "#f87171");
      document.getElementById("auditKpisBox").innerHTML = `
        <div class="audit-kpi"><div class="kpi-label">Índice Calidad DCMA-14</div><div class="kpi-val" style="color:${scoreColor};">${score} / 100 · ${escapeHtml(data.calificacion || "")}</div></div>
        <div class="audit-kpi"><div class="kpi-label">Plazo Red · EEs Críticos</div><div class="kpi-val">${data.duracion_estimada_red_dias ?? 0} d · ${data.elementos_criticos_count ?? 0} críticos</div></div>
        <div class="audit-kpi"><div class="kpi-label">Cobertura BAC</div><div class="kpi-val">${data.cobertura_presupuestaria_pct ?? 0}% (${data.partidas_sin_asignar_count ?? 0} pend.)</div></div>
        <div class="audit-kpi"><div class="kpi-label">Ratio Pico/Prom. Curva S</div><div class="kpi-val">${data.ratio_pico_promedio != null ? data.ratio_pico_promedio + "×" : "—"}</div></div>
      `;

      const dict = data.dictamen_ia || {};
      const isIaDict = String(dict.fuente || "").startsWith("ia_");
      const srcBadge = isIaDict
        ? `<span class="audit-pill ia">🤖 IA ${escapeHtml(providerLabelForModel(dict.modelo_usado || ""))} (${escapeHtml(dict.modelo_usado || "")})</span>`
        : `<span class="audit-pill det">⚙️ Motor Determinista</span>`;
      const warnHtml = data.aviso_ia
        ? `<div style="margin-top:6px;padding:5px 8px;border-radius:6px;background:#451a03;color:#fde68a;font-size:0.78rem;">ℹ️ ${escapeHtml(data.aviso_ia)}</div>`
        : "";
      const strengths = Array.isArray(dict.puntos_fuertes) && dict.puntos_fuertes.length
        ? `<div style="margin-top:6px;"><strong style="color:#86efac;">Puntos fuertes:</strong> ${dict.puntos_fuertes.map(x => escapeHtml(x)).join(" · ")}</div>`
        : "";
      const risks = Array.isArray(dict.riesgos_clave) && dict.riesgos_clave.length
        ? `<div style="margin-top:4px;"><strong style="color:#fca5a5;">Riesgos clave:</strong> ${dict.riesgos_clave.map(x => escapeHtml(x)).join(" · ")}</div>`
        : "";
      const discHtml = data.sugerencias_ia_descartadas
        ? `<div style="margin-top:4px;font-size:0.73rem;color:var(--muted);">(${data.sugerencias_ia_descartadas} sugerencia(s) IA descartada(s) por validación determinista de códigos/reglas.)</div>`
        : "";
      document.getElementById("auditDictamenBox").innerHTML = `
        <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:5px;">
          <strong>Dictamen de Ingeniería · ${escapeHtml(data.propuesta_id || "")} v${data.version ?? 1}</strong>
          ${srcBadge}
        </div>
        <div>${escapeHtml(dict.resumen_ejecutivo || "")}</div>
        ${strengths}${risks}${warnHtml}${discHtml}
      `;

      renderAuditSuggestions();
      renderAuditDcmaDetails(data);
    }

    function renderAuditSuggestions() {
      const listEl = document.getElementById("auditSuggestionsList");
      const hdrEl = document.getElementById("auditSugHeader");
      const sugs = auditState.suggestions;
      hdrEl.textContent = `⚡ Cambios sugeridos aplicables en 1 clic (${sugs.length})`;
      if (!sugs.length) {
        listEl.innerHTML = `<div class="diag-card ok">✅ No se detectan ajustes automáticos pendientes. La propuesta está lista para revisar y volcar.</div>`;
        document.getElementById("auditApplySelectedBtn").disabled = true;
        return;
      }
      let html = "";
      sugs.forEach((s, idx) => {
        const sev = s.severidad || "media";
        const isIa = String(s.origen || "").startsWith("ia_");
        const srcTag = isIa
          ? `<span class="audit-pill ia">🤖 IA</span>`
          : `<span class="audit-pill det">⚙️ Regla</span>`;
        const checked = auditState.selectedIds.has(s.id) ? "checked" : "";
        const opsPreview = JSON.stringify(s.operaciones || []);
        html += `<div class="sug-card ${escapeHtml(sev)}">
          <div class="sug-head">
            <label style="display:flex;align-items:flex-start;gap:8px;cursor:pointer;flex:1;min-width:220px;">
              <input type="checkbox" ${checked} onchange="toggleAuditSuggestion('${escapeHtml(s.id)}', this.checked)" style="margin-top:3px;" />
              <div>
                <div style="display:flex;gap:6px;align-items:center;flex-wrap:wrap;margin-bottom:2px;">
                  <strong>${escapeHtml(s.titulo || "Sugerencia")}</strong>
                  <span class="audit-pill ${escapeHtml(sev)}">${escapeHtml(sev)}</span>
                  ${srcTag}
                </div>
                <div style="color:#cbd5e1;">${escapeHtml(s.motivo || "")}</div>
                ${s.impacto_estimado ? `<div style="color:#86efac;font-size:0.76rem;margin-top:2px;">Impacto: ${escapeHtml(s.impacto_estimado)}</div>` : ""}
              </div>
            </label>
            <button class="primary" style="padding:6px 11px;font-size:0.78rem;white-space:nowrap;" onclick="applyAuditSuggestionAt(${idx})">⚡ Aplicar en 1 clic</button>
          </div>
          <div class="sug-ops">${escapeHtml(opsPreview)}</div>
        </div>`;
      });
      listEl.innerHTML = html;
      updateApplySelectedBtn();
    }

    function toggleAuditSuggestion(id, checked) {
      if (checked) auditState.selectedIds.add(id);
      else auditState.selectedIds.delete(id);
      updateApplySelectedBtn();
    }

    function updateApplySelectedBtn() {
      const btn = document.getElementById("auditApplySelectedBtn");
      const n = auditState.selectedIds.size;
      btn.disabled = n === 0;
      btn.textContent = n > 0 ? `✅ Aplicar seleccionadas (${n})` : "✅ Aplicar seleccionadas";
    }

    function renderAuditDcmaDetails(data) {
      const box = document.getElementById("auditDcmaDetails");
      const inds = Array.isArray(data.indicadores_dcma) ? data.indicadores_dcma : [];
      const findings = Array.isArray(data.hallazgos_ingenieriles) ? data.hallazgos_ingenieriles : [];
      let fHtml = "";
      if (findings.length) {
        fHtml = "<div style='margin-bottom:8px;'><strong>Hallazgos constructivos / presupuestarios:</strong>";
        for (const f of findings) {
          fHtml += `<div style="margin-top:4px;font-size:0.77rem;"><span class="audit-pill ${escapeHtml(f.severidad || "media")}">${escapeHtml(f.severidad || "")}</span> <strong>${escapeHtml(f.codigo || "")}</strong>: ${escapeHtml(f.descripcion || "")}</div>`;
        }
        fHtml += "</div>";
      }
      let rows = "";
      for (const ind of inds) {
        const icon = ind.cumple ? "✅" : "⚠️";
        const unit = ind.unidad === "%" ? "%" : ` ${escapeHtml(ind.unidad || "")}`;
        rows += `<tr>
          <td><strong>${escapeHtml(ind.id || "")}</strong></td>
          <td>${escapeHtml(ind.nombre || "")}</td>
          <td>${icon} ${ind.valor}${unit}</td>
          <td>${ind.umbral}${unit}</td>
          <td>${ind.tareas_afectadas ?? 0}</td>
        </tr>`;
      }
      box.innerHTML = `${fHtml}<table class="dcma-table"><thead><tr><th>ID</th><th>Indicador</th><th>Valor</th><th>Umbral</th><th>Afectadas</th></tr></thead><tbody>${rows}</tbody></table>`;
    }

    async function applyAuditOperations(ops, label) {
      if (!propState.activeId || !Array.isArray(ops) || !ops.length) return;
      const out = await callMcpTool("editar_propuesta_elementos", {
        propuesta_id: propState.activeId,
        operaciones: ops,
      });
      if (out.status !== "ok") {
        showAuditBanner(`No se pudo aplicar (${label}): ${out.message || out.mensaje || JSON.stringify(out)}`, "err");
        return;
      }
      const ch = out.cambio_aplicado || {};
      const deltaDur = ch.delta_duracion_dias != null ? `${ch.delta_duracion_dias >= 0 ? "+" : ""}${ch.delta_duracion_dias} d` : "—";
      const deltaEl = ch.delta_elementos != null ? `${ch.delta_elementos >= 0 ? "+" : ""}${ch.delta_elementos} EE` : "—";
      showAuditBanner(
        `Aplicado: ${label} (ahora v${out.version} | Δ duración: ${deltaDur} | Δ elementos: ${deltaEl} | cobertura: ${out.cobertura_presupuestaria_pct}%). Puedes revertirlo con '↩️ Deshacer último cambio'.`,
        "ok"
      );
      await loadProposalSummary(propState.activeId);
      await runProposalAudit();
    }

    async function applyAuditSuggestionAt(idx) {
      const sug = auditState.suggestions[idx];
      if (!sug) return;
      await applyAuditOperations(sug.operaciones || [], sug.titulo || sug.id);
    }

    async function applySelectedAuditSuggestions() {
      const chosen = auditState.suggestions.filter(s => auditState.selectedIds.has(s.id));
      if (!chosen.length) return;
      const mergedOps = [];
      for (const s of chosen) {
        for (const op of (s.operaciones || [])) mergedOps.push(op);
      }
      await applyAuditOperations(mergedOps, `${chosen.length} sugerencia(s) seleccionada(s)`);
    }

    async function undoFromAuditModal() {
      if (!propState.activeId) return;
      const out = await callMcpTool("editar_propuesta_elementos", {
        propuesta_id: propState.activeId,
        accion: "deshacer",
      });
      if (out.status !== "ok") {
        showAuditBanner(`Error al deshacer: ${out.message || out.mensaje}`, "err");
        return;
      }
      showAuditBanner(`Cambio deshecho (ahora v${out.version}).`, "ok");
      await loadProposalSummary(propState.activeId);
      await runProposalAudit();
    }

    const xmlAuditState = {
      lastFile: null,
      data: null,
    };

    function openXmlAuditPicker() {
      if (xmlAuditState.data) {
        document.getElementById("xmlAuditModal").classList.add("open");
        return;
      }
      triggerXmlAuditFileDialog();
    }

    function triggerXmlAuditFileDialog() {
      const inp = document.getElementById("xmlAuditFileInput");
      if (inp) inp.click();
    }

    function closeXmlAuditModal() {
      document.getElementById("xmlAuditModal").classList.remove("open");
    }

    async function handleXmlAuditFile(ev) {
      const file = ev && ev.target && ev.target.files ? ev.target.files[0] : null;
      if (!file) return;
      try {
        await auditUploadedXmlFileObject(file);
      } finally {
        ev.target.value = "";
      }
    }

    async function rerunLastXmlAudit() {
      if (!xmlAuditState.lastFile) {
        triggerXmlAuditFileDialog();
        return;
      }
      await auditUploadedXmlFileObject(xmlAuditState.lastFile);
    }

    async function auditUploadedXmlFileObject(file) {
      if (!file) return;
      xmlAuditState.lastFile = file;
      const useAi = Boolean(document.getElementById("xmlAuditUseAiChk").checked);
      const model = document.getElementById("modelSelect").value;
      const modal = document.getElementById("xmlAuditModal");
      modal.classList.add("open");
      document.getElementById("xmlAuditRerunBtn").disabled = false;
      document.getElementById("xmlAuditStatusBanner").style.display = "none";
      document.getElementById("xmlAuditKpisBox").innerHTML = "";
      document.getElementById("xmlAuditSCurveBox").innerHTML = "";
      document.getElementById("xmlAuditDcmaDetails").innerHTML = "";
      document.getElementById("xmlAuditExtraDetails").innerHTML = "";
      document.getElementById("xmlAuditDictamenBox").innerHTML = useAi
        ? `Auditando <strong>${escapeHtml(file.name)}</strong> (DCMA-14, Curva S y dictamen IA Gemini)...`
        : `Auditando <strong>${escapeHtml(file.name)}</strong> (DCMA-14 y Curva S determinista)...`;
      setPropStatus(`Auditando archivo XML ${file.name}...`, "info");

      try {
        const buf = await file.arrayBuffer();
        const url = `/api/propuesta/auditar-xml?filename=${encodeURIComponent(file.name)}&usar_ia=${useAi ? "1" : "0"}&model=${encodeURIComponent(model || "")}`;
        const res = await fetch(url, {
          method: "POST",
          headers: { "Content-Type": "application/octet-stream" },
          body: buf,
        });
        const data = await res.json();
        if (!res.ok || data.status !== "ok") {
          document.getElementById("xmlAuditDictamenBox").innerHTML =
            `<span style="color:#fca5a5;">Error auditando XML: ${escapeHtml(data.message || res.statusText)}</span>`;
          setPropStatus(`Error auditando XML: ${data.message || "archivo inválido"}`, "err");
          return;
        }
        renderXmlAuditResult(data);
        setPropStatus(`XML auditado: ${data.source_name} · DCMA-14 ${data.indice_calidad_global}/100 (${data.calificacion}).`, "ok");
      } catch (err) {
        document.getElementById("xmlAuditDictamenBox").innerHTML =
          `<span style="color:#fca5a5;">Error de red: ${escapeHtml(String(err))}</span>`;
        setPropStatus(`Error de red auditando XML: ${String(err)}`, "err");
      }
    }

    function renderXmlAuditSCurveSvg(curvaS, sym) {
      const serie = Array.isArray(curvaS && curvaS.serie_mensual) ? curvaS.serie_mensual : [];
      if (!serie.length) return `<div style="color:var(--muted);font-size:0.8rem;">Sin importes suficientes en el XML para generar Curva S mensual.</div>`;
      const W = 760, H = 200, padL = 56, padR = 44, padT = 16, padB = 30;
      const cw = W - padL - padR, ch = H - padT - padB;
      const maxM = Math.max(1, ...serie.map(s => Number(s.coste_mensual || 0)));
      const step = cw / serie.length;
      let parts = `<svg viewBox="0 0 ${W} ${H}" style="width:100%;height:auto;background:var(--panel-alt);border:1px solid var(--border);border-radius:8px;">`;
      for (let i = 0; i <= 4; i++) {
        const y = padT + ch - (i / 4) * ch;
        const val = Math.round(((i / 4) * maxM) / 1000);
        parts += `<line x1="${padL}" y1="${y.toFixed(1)}" x2="${padL + cw}" y2="${y.toFixed(1)}" stroke="rgba(148,163,184,0.2)" stroke-width="1" />`;
        parts += `<text x="${padL - 6}" y="${(y + 4).toFixed(1)}" font-size="10" fill="#94a3b8" text-anchor="end">${val}k</text>`;
        parts += `<text x="${padL + cw + 6}" y="${(y + 4).toFixed(1)}" font-size="10" fill="#34d399" text-anchor="start">${i * 25}%</text>`;
      }
      let pathD = "";
      let dots = "";
      const labelEvery = Math.max(1, Math.ceil(serie.length / 12));
      serie.forEach((s, i) => {
        const bx = padL + i * step + 2;
        const bw = Math.max(3, step - 4);
        const bh = (Number(s.coste_mensual || 0) / maxM) * ch;
        const by = padT + ch - bh;
        const cx = padL + i * step + step / 2;
        const cy = padT + ch - (Number(s.acumulado_pct || 0) / 100) * ch;
        const isPeak = s.etiqueta === curvaS.mes_pico;
        pathD += (i === 0 ? "M" : "L") + `${cx.toFixed(1)},${cy.toFixed(1)} `;
        dots += `<circle cx="${cx.toFixed(1)}" cy="${cy.toFixed(1)}" r="2.5" fill="#34d399" />`;
        parts += `<rect x="${bx.toFixed(1)}" y="${by.toFixed(1)}" width="${bw.toFixed(1)}" height="${bh.toFixed(1)}" rx="2" fill="${isPeak ? "#f59e0b" : "#38bdf8"}" opacity="0.82"><title>${escapeHtml(s.etiqueta)}: ${Number(s.coste_mensual || 0).toLocaleString("es-ES", { minimumFractionDigits: 2 })} ${escapeHtml(sym)} (${s.acumulado_pct}% acum.)</title></rect>`;
        if (i % labelEvery === 0 || i === serie.length - 1) {
          parts += `<text x="${cx.toFixed(1)}" y="${padT + ch + 16}" font-size="9.5" fill="#94a3b8" text-anchor="middle">${escapeHtml(String(s.etiqueta || "").replace(/^20/, ""))}</text>`;
        }
      });
      parts += `<path d="${pathD}" fill="none" stroke="#34d399" stroke-width="2" />${dots}</svg>`;
      return parts;
    }

    function renderXmlAuditResult(data) {
      xmlAuditState.data = data;
      const sym = data.simbolo_moneda || "€";
      const score = Number(data.indice_calidad_global || 0);
      const scoreColor = score >= 85 ? "#4ade80" : (score >= 65 ? "#fbbf24" : "#f87171");
      const cs = data.curva_s || {};
      const datesLabel = (data.fecha_inicio && data.fecha_fin) ? `${data.fecha_inicio} → ${data.fecha_fin}` : "sin fechas explícitas";
      document.getElementById("xmlAuditKpisBox").innerHTML = `
        <div class="audit-kpi"><div class="kpi-label">Índice Calidad DCMA-14</div><div class="kpi-val" style="color:${scoreColor};">${score} / 100 · ${escapeHtml(data.calificacion || "")}</div></div>
        <div class="audit-kpi"><div class="kpi-label">Plazo y Ventana</div><div class="kpi-val">${data.duracion_total_dias ?? 0} d (${data.duracion_total_meses ?? 0} m)<div style="font-size:0.72rem;color:var(--muted);font-weight:400;">${escapeHtml(datesLabel)}</div></div></div>
        <div class="audit-kpi"><div class="kpi-label">Coste · Tareas / Críticas</div><div class="kpi-val">${Number(data.coste_total || 0).toLocaleString("es-ES", { minimumFractionDigits: 2 })} ${escapeHtml(sym)}<div style="font-size:0.72rem;color:var(--muted);font-weight:400;">${data.total_tareas_hoja ?? 0} hojas · ${data.total_hitos ?? 0} hitos · ${data.elementos_criticos_count ?? 0} crít.</div></div></div>
        <div class="audit-kpi"><div class="kpi-label">Curva S Pico / Prom.</div><div class="kpi-val">${cs.ratio_pico_promedio != null ? cs.ratio_pico_promedio + "×" : "—"}<div style="font-size:0.72rem;color:var(--muted);font-weight:400;">${cs.mes_pico ? `Pico ${escapeHtml(cs.mes_pico)}: ${Number(cs.coste_pico_mensual || 0).toLocaleString("es-ES", { maximumFractionDigits: 0 })} ${escapeHtml(sym)}` : "—"}</div></div></div>
      `;

      const dict = data.dictamen_ia || {};
      const isIaXmlDict = String(dict.fuente || "").startsWith("ia_");
      const srcBadge = isIaXmlDict
        ? `<span class="audit-pill ia">🤖 IA ${escapeHtml(providerLabelForModel(dict.modelo_usado || ""))} (${escapeHtml(dict.modelo_usado || "")})</span>`
        : `<span class="audit-pill det">⚙️ Motor Determinista</span>`;
      const warnHtml = data.aviso_ia
        ? `<div style="margin-top:6px;padding:5px 8px;border-radius:6px;background:#451a03;color:#fde68a;font-size:0.78rem;">ℹ️ ${escapeHtml(data.aviso_ia)}</div>`
        : "";
      const strengths = Array.isArray(dict.puntos_fuertes) && dict.puntos_fuertes.length
        ? `<div style="margin-top:6px;"><strong style="color:#86efac;">Puntos fuertes:</strong> ${dict.puntos_fuertes.map(x => escapeHtml(x)).join(" · ")}</div>`
        : "";
      const risks = Array.isArray(dict.riesgos_clave) && dict.riesgos_clave.length
        ? `<div style="margin-top:4px;"><strong style="color:#fca5a5;">Riesgos clave:</strong> ${dict.riesgos_clave.map(x => escapeHtml(x)).join(" · ")}</div>`
        : "";
      document.getElementById("xmlAuditDictamenBox").innerHTML = `
        <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:5px;">
          <strong>${escapeHtml(data.project_name || data.source_name || "")} <span style="color:var(--muted);font-weight:400;">(${escapeHtml(data.source_name || "")})</span></strong>
          ${srcBadge}
        </div>
        <div>${escapeHtml(dict.resumen_ejecutivo || "")}</div>
        ${strengths}${risks}${warnHtml}
      `;

      document.getElementById("xmlAuditSCurveBox").innerHTML =
        `<div style="font-size:0.8rem;color:var(--muted);margin-bottom:4px;"><strong>Curva S mensual</strong> (${cs.total_meses || 0} meses · media ${Number(cs.coste_promedio_mensual || 0).toLocaleString("es-ES", { maximumFractionDigits: 0 })} ${escapeHtml(sym)}/mes)</div>` +
        renderXmlAuditSCurveSvg(cs, sym);

      const inds = Array.isArray(data.indicadores_dcma) ? data.indicadores_dcma : [];
      let dcmaHtml = `<table class="dcma-table"><thead><tr><th>ID</th><th>Indicador</th><th>Valor</th><th>Umbral</th><th>Estado</th><th>Ejemplos</th></tr></thead><tbody>`;
      for (const ind of inds) {
        dcmaHtml += `<tr>
          <td><code>${escapeHtml(ind.id || "")}</code></td>
          <td>${escapeHtml(ind.nombre || "")}</td>
          <td>${ind.valor}${escapeHtml(ind.unidad || "")}</td>
          <td>${ind.umbral}${escapeHtml(ind.unidad || "")}</td>
          <td style="color:${ind.cumple ? "#86efac" : "#fca5a5"};">${ind.cumple ? "OK" : "FALLA"}</td>
          <td style="font-size:0.74rem;color:var(--muted);">${escapeHtml((ind.ejemplos || []).slice(0, 3).join(" | "))}</td>
        </tr>`;
      }
      dcmaHtml += `</tbody></table>`;
      const findings = Array.isArray(data.hallazgos_ingenieriles) ? data.hallazgos_ingenieriles : [];
      if (findings.length) {
        dcmaHtml += `<div style="margin-top:8px;"><strong>Hallazgos ingenieriles (${findings.length}):</strong><ul style="margin:4px 0 0 18px;padding:0;">` +
          findings.map(f => `<li style="margin-bottom:3px;"><span class="audit-pill ${escapeHtml(f.severidad || "media")}">${escapeHtml(f.severidad || "")}</span> <strong>${escapeHtml(f.codigo || "")}</strong>: ${escapeHtml(f.descripcion || "")}</li>`).join("") +
          `</ul></div>`;
      }
      document.getElementById("xmlAuditDcmaDetails").innerHTML = dcmaHtml;

      const crits = Array.isArray(data.tareas_criticas) ? data.tareas_criticas : [];
      const recs = Array.isArray(data.top_recursos) ? data.top_recursos : [];
      let extraHtml = `<div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(300px,1fr));gap:10px;">`;
      extraHtml += `<div><strong style="font-size:0.82rem;">Ruta crítica (top ${crits.length})</strong><table class="dcma-table"><thead><tr><th>WBS</th><th>Tarea</th><th>Dur</th><th>Coste</th></tr></thead><tbody>`;
      for (const t of crits.slice(0, 20)) {
        extraHtml += `<tr><td><code>${escapeHtml(t.wbs || String(t.task_id))}</code></td><td>${escapeHtml(t.nombre || "")}</td><td>${t.duracion_dias}d</td><td>${Number(t.coste || 0).toLocaleString("es-ES", { maximumFractionDigits: 0 })} ${escapeHtml(sym)}</td></tr>`;
      }
      if (!crits.length) extraHtml += `<tr><td colspan="4" style="color:var(--muted);">Sin tareas críticas detectadas.</td></tr>`;
      extraHtml += `</tbody></table></div>`;
      extraHtml += `<div><strong style="font-size:0.82rem;">Principales recursos (${data.total_recursos || 0} total · ${data.total_asignaciones || 0} asig.)</strong><table class="dcma-table"><thead><tr><th>Recurso</th><th>Grupo</th><th>Horas</th><th>Coste</th></tr></thead><tbody>`;
      for (const r of recs) {
        extraHtml += `<tr><td>${escapeHtml(r.nombre_recurso || "")}</td><td style="color:var(--muted);">${escapeHtml(r.grupo || r.tipo_recurso || "")}</td><td>${Number(r.horas_trabajo || 0).toLocaleString("es-ES", { maximumFractionDigits: 0 })}h</td><td>${Number(r.coste_total || 0).toLocaleString("es-ES", { maximumFractionDigits: 0 })} ${escapeHtml(sym)}</td></tr>`;
      }
      if (!recs.length) extraHtml += `<tr><td colspan="4" style="color:var(--muted);">Sin recursos asignados en el XML.</td></tr>`;
      extraHtml += `</tbody></table></div></div>`;
      document.getElementById("xmlAuditExtraDetails").innerHTML = extraHtml;
    }

    loadConfig();
    loadSchema();
  </script>
</body>
</html>
"""


def create_inspector_app(
    server_env: dict[str, str] | None = None,
    orchestrator_factory: Callable[[str], Any] | None = None,
    dotenv_path: Path | None = None,
    bc3_upload_dir: Path | None = None,
    excel_upload_dir: Path | None = None,
    ai_proposal_auditor: Callable[[dict[str, Any], str], Awaitable[dict[str, Any]]] | None = None,
    http_transport: Any | None = None,
) -> Starlette:
    """Crea la aplicación ASGI de Chat en lenguaje natural + Inspector Técnico MCP."""
    target_env_file = dotenv_path or _DEFAULT_DOTENV_PATH
    target_bc3_dir = bc3_upload_dir or (_REPO_ROOT / "data" / "bc3_imports")
    target_excel_dir = excel_upload_dir or (_REPO_ROOT / "data" / "excel_imports")
    quota_controller = GeminiQuotaController()
    cache_manager = ContextCacheManager()
    chat_sessions: dict[str, list[Any]] = {}
    saved_env_overrides: dict[str, str] = {}
    is_global_env = dotenv_path is None
    if not is_global_env and target_env_file.is_file():
        for raw_line in target_env_file.read_text(encoding="utf-8").splitlines():
            stripped = raw_line.strip()
            if not stripped or stripped.startswith("#") or "=" not in stripped:
                continue
            k, v = stripped.split("=", 1)
            k = k.strip()
            if k:
                saved_env_overrides[k] = v.strip()

    def _get_env_val(name: str, default: str = "") -> str:
        if name in saved_env_overrides:
            return saved_env_overrides[name].strip()
        if server_env and name in server_env:
            return str(server_env[name] or "").strip()
        return os.environ.get(name, default).strip()

    def _provider_key(provider_id: str) -> str:
        spec = PROVIDER_SPECS[provider_id]
        return _get_env_val(spec.env_key)

    def _provider_base_url(provider_id: str) -> str:
        spec = PROVIDER_SPECS[provider_id]
        if not spec.base_url_env:
            return ""
        return _get_env_val(spec.base_url_env) or (spec.default_base_url or "")

    def _current_api_key() -> str:
        return _provider_key("gemini")

    def _custom_models_list() -> list[str]:
        return parse_custom_models(_get_env_val("CUSTOM_LLM_MODELS"))

    def _provider_status_map() -> dict[str, dict[str, Any]]:
        customs = _custom_models_list()
        out: dict[str, dict[str, Any]] = {}
        for pid, spec in PROVIDER_SPECS.items():
            pkey = _provider_key(pid)
            models = list(spec.models)
            for cm in customs:
                cm_pid, _ = detect_provider(cm, server_env)
                if cm_pid == pid and cm not in models:
                    models.append(cm)
            if pid == "ollama":
                ollama_env_model = _get_env_val("OLLAMA_MODEL")
                if ollama_env_model:
                    tagged = (
                        ollama_env_model
                        if ollama_env_model.lower().startswith("ollama:")
                        else f"ollama:{ollama_env_model}"
                    )
                    if tagged not in models:
                        models.insert(0, tagged)
            out[pid] = {
                "id": pid,
                "label": spec.label,
                "env_key": spec.env_key,
                "requires_api_key": spec.requires_api_key,
                "has_api_key": bool(pkey) if spec.requires_api_key else bool(pkey or True),
                "has_explicit_key": bool(pkey),
                "masked_key": _mask_api_key(pkey),
                "base_url": _provider_base_url(pid) if spec.base_url_env else "",
                "placeholder": spec.placeholder,
                "help_url": spec.help_url,
                "models": models,
            }
        # Mantener has_api_key honesto para proveedores que requieren clave
        for pid in ("gemini", "openai", "anthropic"):
            out[pid]["has_api_key"] = bool(_provider_key(pid))
        out["ollama"]["has_api_key"] = bool(_provider_key("ollama"))
        return out

    def _resolve_default_model() -> str:
        explicit = _get_env_val("LLM_DEFAULT_MODEL")
        if explicit:
            return explicit
        if _provider_key("gemini"):
            return DEFAULT_GEMINI_MODEL
        if _provider_key("openai"):
            return _get_env_val("OPENAI_MODEL") or "gpt-4.1"
        if _provider_key("anthropic"):
            return _get_env_val("ANTHROPIC_MODEL") or "claude-sonnet-4-5"
        return DEFAULT_GEMINI_MODEL

    def _all_models_flat(providers_map: dict[str, dict[str, Any]]) -> list[str]:
        flat: list[str] = []
        seen: set[str] = set()
        for pid in ("gemini", "openai", "anthropic", "ollama"):
            for m in providers_map.get(pid, {}).get("models") or []:
                if m not in seen:
                    seen.add(m)
                    flat.append(m)
        for cm in _custom_models_list():
            if cm not in seen:
                seen.add(cm)
                flat.append(cm)
        return flat

    def _missing_key_message(provider_id: str) -> str:
        if provider_id == "gemini":
            return "Falta configurar GEMINI_API_KEY. Pégala en el panel superior y guárdala en .env."
        spec = PROVIDER_SPECS[provider_id]
        return (
            f"Falta configurar {spec.env_key} para usar {spec.label}. "
            "Pulsa '🔑 Clave API' arriba y guárdala en .env."
        )

    async def index(_request: Request) -> HTMLResponse:
        return HTMLResponse(_INSPECTOR_HTML)

    async def api_config(_request: Request) -> JSONResponse:
        gemini_key = _provider_key("gemini")
        openai_key = _provider_key("openai")
        anthropic_key = _provider_key("anthropic")
        primary_key = gemini_key or openai_key or anthropic_key
        providers_map = _provider_status_map()
        return JSONResponse(
            {
                "status": "ok",
                "has_api_key": bool(primary_key),
                "masked_key": _mask_api_key(primary_key),
                "default_model": _resolve_default_model(),
                "models": _all_models_flat(providers_map),
                "providers": providers_map,
                "custom_models": _custom_models_list(),
            }
        )

    async def api_save_api_key(request: Request) -> JSONResponse:
        try:
            body = await request.json()
        except Exception:
            return JSONResponse(
                {"status": "error", "message": "Cuerpo JSON inválido."},
                status_code=400,
            )

        if not isinstance(body, dict):
            return JSONResponse(
                {"status": "error", "message": "Se esperaba un objeto JSON."},
                status_code=400,
            )

        raw_provider = body.get("provider")
        provider = normalize_provider_id(str(raw_provider)) if raw_provider else "gemini"
        if not provider or provider not in PROVIDER_SPECS:
            return JSONResponse(
                {"status": "error", "message": f"Proveedor LLM no soportado: {raw_provider!r}."},
                status_code=400,
            )
        spec = PROVIDER_SPECS[provider]

        raw_key = body.get("api_key")
        clean_key = raw_key.strip() if isinstance(raw_key, str) else ""
        raw_base = body.get("base_url")
        clean_base = raw_base.strip().rstrip("/") if isinstance(raw_base, str) else ""
        raw_custom = body.get("custom_model")
        clean_custom = raw_custom.strip() if isinstance(raw_custom, str) else ""
        set_default = bool(body.get("set_default", False))
        persist = bool(body.get("persist", True))

        if spec.requires_api_key and not clean_key and not clean_base and not clean_custom:
            return JSONResponse(
                {"status": "error", "message": f"Debe especificarse una clave {spec.env_key} válida."},
                status_code=400,
            )

        if clean_key:
            saved_env_overrides[spec.env_key] = clean_key
            if is_global_env:
                os.environ[spec.env_key] = clean_key
            if provider == "gemini":
                cache_manager.reset()
            if persist:
                _write_dotenv_key(target_env_file, spec.env_key, clean_key)

        if clean_base and spec.base_url_env:
            saved_env_overrides[spec.base_url_env] = clean_base
            if is_global_env:
                os.environ[spec.base_url_env] = clean_base
            if persist:
                _write_dotenv_key(target_env_file, spec.base_url_env, clean_base)

        if clean_custom:
            customs = _custom_models_list()
            if clean_custom not in customs:
                customs.append(clean_custom)
                joined = ",".join(customs)
                saved_env_overrides["CUSTOM_LLM_MODELS"] = joined
                if is_global_env:
                    os.environ["CUSTOM_LLM_MODELS"] = joined
                if persist:
                    _write_dotenv_key(target_env_file, "CUSTOM_LLM_MODELS", joined)
            if provider == "ollama":
                ollama_clean = (
                    clean_custom[7:] if clean_custom.lower().startswith("ollama:") else clean_custom
                )
                saved_env_overrides["OLLAMA_MODEL"] = ollama_clean
                if is_global_env:
                    os.environ["OLLAMA_MODEL"] = ollama_clean
                if persist:
                    _write_dotenv_key(target_env_file, "OLLAMA_MODEL", ollama_clean)
            if set_default:
                saved_env_overrides["LLM_DEFAULT_MODEL"] = clean_custom
                if is_global_env:
                    os.environ["LLM_DEFAULT_MODEL"] = clean_custom
                if persist:
                    _write_dotenv_key(target_env_file, "LLM_DEFAULT_MODEL", clean_custom)

        effective_key = _provider_key(provider)
        return JSONResponse(
            {
                "status": "ok",
                "provider": provider,
                "has_api_key": bool(effective_key) if spec.requires_api_key else True,
                "masked_key": _mask_api_key(effective_key),
                "persisted": persist,
                "providers": _provider_status_map(),
                "custom_models": _custom_models_list(),
            }
        )

    async def api_ollama_models(request: Request) -> JSONResponse:
        qp_base = (request.query_params.get("base_url") or "").strip()
        target_base = qp_base or _provider_base_url("ollama")
        try:
            models = await discover_ollama_models(
                base_url=target_base,
                http_transport=http_transport,
            )
            return JSONResponse(
                {
                    "status": "ok",
                    "base_url": target_base,
                    "models": models,
                }
            )
        except Exception as exc:
            return JSONResponse(
                {
                    "status": "ok",
                    "base_url": target_base,
                    "models": [],
                    "warning": format_exception_message(exc),
                }
            )

    async def api_chat(request: Request) -> JSONResponse:
        try:
            body = await request.json()
        except Exception:
            return JSONResponse(
                {"status": "error", "message": "Cuerpo JSON inválido."},
                status_code=400,
            )

        if not isinstance(body, dict) or not isinstance(body.get("message"), str) or not body["message"].strip():
            return JSONResponse(
                {"status": "error", "message": "El campo 'message' no puede estar vacío."},
                status_code=400,
            )

        message = body["message"].strip()
        session_id = str(body.get("session_id") or "default").strip() or "default"
        default_model = _resolve_default_model()
        model = str(body.get("model") or default_model).strip() or default_model
        provider, _clean_model = detect_provider(model, server_env)
        spec = PROVIDER_SPECS[provider]
        prov_key = _provider_key(provider)
        prov_base_url = _provider_base_url(provider) or None

        if orchestrator_factory is None and spec.requires_api_key and not prov_key:
            return JSONResponse(
                {
                    "status": "error",
                    "error_code": "missing_api_key",
                    "provider": provider,
                    "message": _missing_key_message(provider),
                },
                status_code=400,
            )

        t0 = time.perf_counter()
        try:
            orchestrator = (
                orchestrator_factory(model)
                if orchestrator_factory is not None
                else create_llm_orchestrator(
                    model=model,
                    api_key=prov_key,
                    base_url=prov_base_url,
                    quota_controller=quota_controller if provider == "gemini" else None,
                    cache_manager=cache_manager,
                    server_env=server_env,
                    in_process=True,
                    http_transport=http_transport,
                )
            )
            history = chat_sessions.get(session_id, [])
            result = await orchestrator.run_prompt(prompt=message, history=history)
            chat_sessions[session_id] = list(result.updated_history)
            elapsed_ms = round((time.perf_counter() - t0) * 1000.0, 2)
            return JSONResponse(
                {
                    "status": "ok",
                    "session_id": session_id,
                    "reply": result.response_text,
                    "model_used": result.model_used or orchestrator.model,
                    "tool_calls": result.tool_calls_executed,
                    "pending_confirmations": result.pending_confirmations,
                    "turns": result.turns,
                    "elapsed_ms": elapsed_ms,
                }
            )
        except Exception as exc:
            logger.exception("Error ejecutando turno de chat con %s", provider)
            return JSONResponse(
                {"status": "error", "message": format_exception_message(exc)},
                status_code=500,
            )

    async def api_chat_stream(request: Request) -> StreamingResponse | JSONResponse:
        try:
            body = await request.json()
        except Exception:
            return JSONResponse(
                {"status": "error", "message": "Cuerpo JSON inválido."},
                status_code=400,
            )

        if not isinstance(body, dict) or not isinstance(body.get("message"), str) or not body["message"].strip():
            return JSONResponse(
                {"status": "error", "message": "El campo 'message' no puede estar vacío."},
                status_code=400,
            )

        message = body["message"].strip()
        session_id = str(body.get("session_id") or "default").strip() or "default"
        default_model = _resolve_default_model()
        model = str(body.get("model") or default_model).strip() or default_model
        provider, _clean_model = detect_provider(model, server_env)
        spec = PROVIDER_SPECS[provider]
        prov_key = _provider_key(provider)
        prov_base_url = _provider_base_url(provider) or None

        if orchestrator_factory is None and spec.requires_api_key and not prov_key:
            return JSONResponse(
                {
                    "status": "error",
                    "error_code": "missing_api_key",
                    "provider": provider,
                    "message": _missing_key_message(provider),
                },
                status_code=400,
            )

        queue: asyncio.Queue[dict[str, Any] | None] = asyncio.Queue()

        async def _push_event(event: dict[str, Any]) -> None:
            await queue.put(event)

        async def _run_orchestration() -> None:
            t0 = time.perf_counter()
            try:
                await queue.put(
                    {
                        "type": "chat_started",
                        "session_id": session_id,
                        "model": model,
                        "provider": provider,
                        "message": f"Conectando con servidor MCP y preparando {spec.short_label} ({model})...",
                    }
                )
                orchestrator = (
                    orchestrator_factory(model)
                    if orchestrator_factory is not None
                    else create_llm_orchestrator(
                        model=model,
                        api_key=prov_key,
                        base_url=prov_base_url,
                        quota_controller=quota_controller if provider == "gemini" else None,
                        cache_manager=cache_manager,
                        server_env=server_env,
                        in_process=True,
                        http_transport=http_transport,
                    )
                )
                history = chat_sessions.get(session_id, [])
                run_kwargs: dict[str, Any] = {"prompt": message, "history": history}
                try:
                    sig = inspect.signature(orchestrator.run_prompt)
                    params = sig.parameters
                    accepts_kwargs = any(
                        p.kind == inspect.Parameter.VAR_KEYWORD
                        for p in params.values()
                    )
                    if accepts_kwargs or "progress_callback" in params:
                        run_kwargs["progress_callback"] = _push_event
                except (TypeError, ValueError):
                    pass

                result = await orchestrator.run_prompt(**run_kwargs)
                chat_sessions[session_id] = list(result.updated_history)
                elapsed_ms = round((time.perf_counter() - t0) * 1000.0, 2)
                await queue.put(
                    {
                        "type": "final",
                        "status": "ok",
                        "session_id": session_id,
                        "reply": result.response_text,
                        "model_used": getattr(result, "model_used", "")
                        or getattr(orchestrator, "model", model),
                        "tool_calls": getattr(result, "tool_calls_executed", []),
                        "pending_confirmations": getattr(
                            result, "pending_confirmations", []
                        ),
                        "turns": getattr(result, "turns", 0),
                        "activity_log": getattr(result, "activity_log", []),
                        "thoughts_text": getattr(result, "thoughts_text", ""),
                        "elapsed_ms": elapsed_ms,
                    }
                )
            except Exception as exc:
                logger.exception("Error ejecutando turno de chat en streaming con Gemini")
                await queue.put(
                    {
                        "type": "error",
                        "status": "error",
                        "message": format_exception_message(exc),
                    }
                )
            finally:
                await queue.put(None)

        async def _ndjson_generator() -> AsyncIterator[bytes]:
            worker = asyncio.create_task(_run_orchestration())
            try:
                while True:
                    item = await queue.get()
                    if item is None:
                        break
                    line = json.dumps(item, ensure_ascii=False, default=str) + "\n"
                    yield line.encode("utf-8")
            finally:
                if not worker.done():
                    worker.cancel()
                    with suppress(asyncio.CancelledError):
                        await worker

        return StreamingResponse(
            _ndjson_generator(),
            media_type="application/x-ndjson",
            headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"},
        )

    async def api_chat_confirm(request: Request) -> JSONResponse:
        try:
            body = await request.json()
        except Exception:
            return JSONResponse(
                {"status": "error", "message": "Cuerpo JSON inválido."},
                status_code=400,
            )

        if not isinstance(body, dict):
            return JSONResponse(
                {"status": "error", "message": "Se esperaba un objeto JSON."},
                status_code=400,
            )

        session_id = str(body.get("session_id") or "default").strip() or "default"
        decision = str(body.get("decision") or "").strip().lower()
        tool_name = str(body.get("tool") or "crear_tarea_ms_project").strip()
        arguments = dict(body.get("arguments") or {})

        if decision not in ("approve", "cancel"):
            return JSONResponse(
                {"status": "error", "message": "El campo 'decision' debe ser 'approve' o 'cancel'."},
                status_code=400,
            )

        if decision == "cancel":
            chat_sessions.setdefault(session_id, []).extend(
                [
                    types.Content(
                        role="user",
                        parts=[
                            types.Part.from_text(
                                text=f"El usuario canceló la ejecución pendiente de {tool_name}."
                            )
                        ],
                    ),
                    types.Content(
                        role="model",
                        parts=[
                            types.Part.from_text(
                                text="Entendido, operación cancelada sin modificar Microsoft Project."
                            )
                        ],
                    ),
                ]
            )
            return JSONResponse({"status": "ok", "decision": "cancelled"})

        arguments["confirmado"] = True
        try:
            async with _mcp_session(server_env) as (session, _init_res):
                result = await session.call_tool(tool_name, arguments=arguments)
            parsed = _parse_tool_output(result)
            chat_sessions.setdefault(session_id, []).extend(
                [
                    types.Content(
                        role="user",
                        parts=[
                            types.Part.from_text(
                                text=f"El usuario confirmó ejecutar {tool_name} con {json.dumps(arguments, ensure_ascii=False)}."
                            )
                        ],
                    ),
                    types.Content(
                        role="model",
                        parts=[
                            types.Part.from_text(
                                text=f"Resultado confirmado de {tool_name}: {json.dumps(parsed, ensure_ascii=False)}"
                            )
                        ],
                    ),
                ]
            )
            return JSONResponse(
                {
                    "status": "ok",
                    "decision": "approved",
                    "is_error": bool(getattr(result, "isError", False)),
                    "output": parsed,
                }
            )
        except Exception as exc:
            logger.exception("Error confirmando acción HITL en %s", tool_name)
            return JSONResponse(
                {"status": "error", "message": format_exception_message(exc)},
                status_code=500,
            )

    async def api_chat_reset(request: Request) -> JSONResponse:
        session_id = "default"
        try:
            body = await request.json()
            if isinstance(body, dict) and body.get("session_id"):
                session_id = str(body["session_id"]).strip() or "default"
        except Exception:
            pass
        chat_sessions.pop(session_id, None)
        return JSONResponse({"status": "ok", "session_id": session_id})

    async def api_schema(_request: Request) -> JSONResponse:
        try:
            async with _mcp_session(server_env) as (session, init_res):
                tools_res = await session.list_tools()
                resources_res = await session.list_resources()
                tools_payload = [
                    {
                        "name": t.name,
                        "description": t.description or "",
                        "inputSchema": t.inputSchema,
                    }
                    for t in tools_res.tools
                ]
                resources_payload = [
                    {
                        "uri": str(r.uri),
                        "name": r.name or "",
                        "description": r.description or "",
                        "mimeType": r.mimeType or "application/json",
                    }
                    for r in resources_res.resources
                ]
                server_info = getattr(init_res, "serverInfo", None)
                return JSONResponse(
                    {
                        "status": "ok",
                        "server_name": getattr(server_info, "name", "MSProject_Gemini_Bridge"),
                        "server_version": getattr(server_info, "version", ""),
                        "tools": tools_payload,
                        "resources": resources_payload,
                        "presets": DEFAULT_TOOL_PRESETS,
                    }
                )
        except Exception as exc:
            logger.exception("Error consultando esquema MCP en el inspector")
            return JSONResponse(
                {"status": "error", "message": format_exception_message(exc)},
                status_code=500,
            )

    async def api_call_tool(request: Request) -> JSONResponse:
        try:
            body = await request.json()
        except Exception:
            return JSONResponse(
                {"status": "error", "message": "Cuerpo JSON inválido."},
                status_code=400,
            )

        if not isinstance(body, dict) or not isinstance(body.get("name"), str) or not body["name"].strip():
            return JSONResponse(
                {"status": "error", "message": "Debe especificarse el campo 'name' (str)."},
                status_code=400,
            )

        tool_name = body["name"].strip()
        arguments = body.get("arguments", {})
        if arguments is None:
            arguments = {}
        if not isinstance(arguments, dict):
            return JSONResponse(
                {"status": "error", "message": "El campo 'arguments' debe ser un objeto JSON."},
                status_code=400,
            )

        t0 = time.perf_counter()
        try:
            async with _mcp_session(server_env) as (session, _init_res):
                result = await session.call_tool(tool_name, arguments=arguments)
            elapsed_ms = round((time.perf_counter() - t0) * 1000.0, 2)
            return JSONResponse(
                {
                    "status": "ok",
                    "tool": tool_name,
                    "is_error": bool(getattr(result, "isError", False)),
                    "elapsed_ms": elapsed_ms,
                    "output": _parse_tool_output(result),
                }
            )
        except Exception as exc:
            logger.exception("Error ejecutando tool %s en el inspector", tool_name)
            return JSONResponse(
                {
                    "status": "error",
                    "tool": tool_name,
                    "message": format_exception_message(exc),
                },
                status_code=500,
            )

    async def api_read_resource(request: Request) -> JSONResponse:
        try:
            body = await request.json()
        except Exception:
            return JSONResponse(
                {"status": "error", "message": "Cuerpo JSON inválido."},
                status_code=400,
            )

        if not isinstance(body, dict) or not isinstance(body.get("uri"), str) or not body["uri"].strip():
            return JSONResponse(
                {"status": "error", "message": "Debe especificarse el campo 'uri' (str)."},
                status_code=400,
            )

        uri = body["uri"].strip()
        t0 = time.perf_counter()
        try:
            async with _mcp_session(server_env) as (session, _init_res):
                result = await session.read_resource(uri)
            elapsed_ms = round((time.perf_counter() - t0) * 1000.0, 2)
            return JSONResponse(
                {
                    "status": "ok",
                    "uri": uri,
                    "elapsed_ms": elapsed_ms,
                    "output": _parse_resource_output(result),
                }
            )
        except Exception as exc:
            logger.exception("Error leyendo recurso %s en el inspector", uri)
            return JSONResponse(
                {
                    "status": "error",
                    "uri": uri,
                    "message": format_exception_message(exc),
                },
                status_code=500,
            )

    async def api_upload_bc3(request: Request) -> JSONResponse:
        ct = (request.headers.get("content-type") or "").lower()
        raw_filename = (
            request.query_params.get("filename")
            or request.headers.get("x-filename")
            or "presupuesto.bc3"
        )
        raw_bytes = b""
        try:
            if "application/json" in ct:
                body = await request.json()
                if not isinstance(body, dict):
                    return JSONResponse(
                        {"status": "error", "message": "Se esperaba un objeto JSON."},
                        status_code=400,
                    )
                if isinstance(body.get("filename"), str) and body["filename"].strip():
                    raw_filename = body["filename"].strip()
                b64 = body.get("content_base64")
                if not isinstance(b64, str) or not b64.strip():
                    return JSONResponse(
                        {"status": "error", "message": "Falta 'content_base64'."},
                        status_code=400,
                    )
                raw_bytes = base64.b64decode(b64.strip(), validate=True)
            else:
                raw_bytes = await request.body()
        except Exception as exc:
            return JSONResponse(
                {"status": "error", "message": f"Error leyendo archivo subido: {exc}"},
                status_code=400,
            )

        if not raw_bytes:
            return JSONResponse(
                {"status": "error", "message": "El archivo .bc3 está vacío."},
                status_code=400,
            )

        raw_filename = unquote(str(raw_filename))

        # Soportar archivos .zip que contengan un .bc3 en su interior
        if raw_bytes[:4] == b"PK\x03\x04" and zipfile.is_zipfile(io.BytesIO(raw_bytes)):
            try:
                with zipfile.ZipFile(io.BytesIO(raw_bytes)) as zf:
                    bc3_members = [
                        info
                        for info in zf.infolist()
                        if not info.is_dir()
                        and "__MACOSX/" not in info.filename
                        and info.filename.lower().endswith(".bc3")
                    ]
                    if not bc3_members:
                        return JSONResponse(
                            {
                                "status": "error",
                                "message": "El archivo .zip no contiene ningún fichero .bc3.",
                            },
                            status_code=400,
                        )
                    target_member = bc3_members[0]
                    raw_bytes = zf.read(target_member)
                    raw_filename = Path(target_member.filename).name
            except Exception as exc:
                return JSONResponse(
                    {"status": "error", "message": f"Error abriendo archivo .zip: {exc}"},
                    status_code=400,
                )

        base_name = Path(str(raw_filename)).name
        if base_name.lower().endswith(".bc3.txt"):
            base_name = base_name[:-4]
        safe_name = re.sub(r"[^A-Za-z0-9._-]+", "_", base_name).strip("._") or "presupuesto.bc3"
        if not safe_name.lower().endswith(".bc3"):
            safe_name += ".bc3"

        target_bc3_dir.mkdir(parents=True, exist_ok=True)
        saved_path = (target_bc3_dir / safe_name).resolve()
        saved_path.write_bytes(raw_bytes)
        try:
            doc = parse_bc3_file(saved_path)
        except Exception as exc:
            with suppress(OSError):
                saved_path.unlink()
            return JSONResponse(
                {"status": "error", "error_code": "bc3_parse_error", "message": str(exc)},
                status_code=400,
            )

        return JSONResponse(
            {
                "status": "ok",
                "ruta_bc3": str(saved_path),
                "source_name": doc.source_name,
                "root_title": doc.root_title,
                "total_capitulos": doc.total_capitulos,
                "total_partidas": doc.total_partidas,
                "total_con_ci": doc.total_con_ci,
                "zonas_detectadas": doc.zonas_detectadas,
            }
        )

    def _parse_ai_json_payload(raw_text: str) -> dict[str, Any]:
        cleaned = str(raw_text or "").strip()
        if cleaned.startswith("```"):
            cleaned = re.sub(r"^```(?:json)?\s*", "", cleaned, flags=re.IGNORECASE)
            cleaned = re.sub(r"\s*```$", "", cleaned)
            cleaned = cleaned.strip()
        try:
            obj = json.loads(cleaned)
            if isinstance(obj, dict):
                return obj
        except json.JSONDecodeError:
            pass
        start = cleaned.find("{")
        end = cleaned.rfind("}")
        if start != -1 and end > start:
            obj = json.loads(cleaned[start : end + 1])
            if isinstance(obj, dict):
                return obj
        raise ValueError("La respuesta de IA no contiene un objeto JSON válido.")

    def _build_ai_audit_dossier(
        prop_snap: dict[str, Any],
        det_audit: dict[str, Any],
    ) -> dict[str, Any]:
        plan = prop_snap.get("plan") or {}
        all_els = plan.get("elementos") or []
        crit_set = set(det_audit.get("elementos_criticos") or [])
        cpm_map = det_audit.get("cpm_resumen") or {}

        sorted_els = sorted(
            all_els,
            key=lambda e: (
                0 if e.get("codigo_elemento") in crit_set else 1,
                -float(e.get("duracion_dias") or 0.0),
                -float(e.get("bac_coste_con_ci") or 0.0),
            ),
        )
        sample_els = [
            {
                "codigo_elemento": e.get("codigo_elemento"),
                "nombre_tarea": str(e.get("nombre_tarea") or "")[:72],
                "duracion_dias": e.get("duracion_dias"),
                "bac_coste_con_ci": e.get("bac_coste_con_ci"),
                "relacion_interna": e.get("relacion_interna"),
                "num_partidas": e.get("num_partidas_condensadas"),
                "predecesoras_internas": list(e.get("predecesoras_internas") or [])[:6],
                "critica": bool((cpm_map.get(str(e.get("codigo_elemento") or "")) or {}).get("critica")),
                "holgura_dias": (cpm_map.get(str(e.get("codigo_elemento") or "")) or {}).get("holgura_total_dias"),
            }
            for e in sorted_els[:80]
        ]
        top15 = sample_els[:15]
        dcma_failed = [
            i for i in (det_audit.get("indicadores_dcma") or []) if not i.get("cumple")
        ]
        return {
            "propuesta_id": det_audit.get("propuesta_id"),
            "version": det_audit.get("version"),
            "origen": det_audit.get("origen_identificador"),
            "kpis": {
                "indice_calidad_global": det_audit.get("indice_calidad_global"),
                "calificacion": det_audit.get("calificacion"),
                "duracion_estimada_red_dias": det_audit.get("duracion_estimada_red_dias"),
                "total_elementos_ejecucion": det_audit.get("total_elementos_ejecucion"),
                "bac_total_con_ci": det_audit.get("bac_total_con_ci"),
                "cobertura_presupuestaria_pct": det_audit.get("cobertura_presupuestaria_pct"),
                "partidas_sin_asignar_count": det_audit.get("partidas_sin_asignar_count"),
                "ratio_pico_promedio": det_audit.get("ratio_pico_promedio"),
            },
            "dcma_incumplidos": dcma_failed,
            "hallazgos_ingenieriles": det_audit.get("hallazgos_ingenieriles") or [],
            "observaciones_cuestionables": (det_audit.get("observaciones_cuestionables") or [])[:20],
            "top_15_elementos": top15,
            "elementos_disponibles": sample_els,
            "sugerencias_deterministas_existentes": [
                {
                    "titulo": s.get("titulo"),
                    "operaciones": s.get("operaciones"),
                }
                for s in (det_audit.get("sugerencias_aplicables") or [])
            ],
        }

    def _build_default_dictamen(det_audit: dict[str, Any]) -> dict[str, Any]:
        score = float(det_audit.get("indice_calidad_global") or 0.0)
        grade = str(det_audit.get("calificacion") or "")
        n_find = len(det_audit.get("hallazgos_ingenieriles") or [])
        n_sug = len(det_audit.get("sugerencias_aplicables") or [])
        cob = float(det_audit.get("cobertura_presupuestaria_pct") or 0.0)
        dur = det_audit.get("duracion_estimada_red_dias")
        strengths: list[str] = []
        risks: list[str] = []
        if cob >= 99.95:
            strengths.append("Cobertura presupuestaria completa (100% BAC)")
        else:
            risks.append(f"Cobertura parcial ({cob:.2f}%): existen partidas sin asignar")
        if score >= 85:
            strengths.append(f"Calidad DCMA-14 destacada ({score}/100)")
        elif score < 65:
            risks.append(f"Calidad DCMA-14 baja ({score}/100)")
        for f in (det_audit.get("hallazgos_ingenieriles") or [])[:3]:
            risks.append(f"{f.get('codigo')}: {f.get('descripcion')}")
        return {
            "fuente": "motor_determinista",
            "modelo_usado": None,
            "resumen_ejecutivo": (
                f"Evaluación determinista completada: {score}/100 ({grade}), plazo estimado "
                f"{dur} d, {n_find} hallazgo(s) y {n_sug} cambio(s) sugerido(s) aplicable(s) en 1 clic."
            ),
            "puntos_fuertes": strengths,
            "riesgos_clave": risks,
        }

    async def _invoke_gemini_proposal_audit(
        dossier: dict[str, Any],
        requested_model: str,
        api_key: str,
    ) -> tuple[dict[str, Any], str]:
        prompt = (
            "Eres un ingeniero jefe de planificación de obra civil (PMBOK, DCMA-14, EVM). "
            "Revisa la siguiente propuesta de Elementos de Ejecución (JSON) antes de volcarla "
            "a Microsoft Project y devuelve EXCLUSIVAMENTE un objeto JSON válido (sin markdown) "
            "con la estructura exacta:\n"
            "{\n"
            '  "resumen_ejecutivo": "diagnóstico breve en español (máx 3 frases)",\n'
            '  "puntos_fuertes": ["..."],\n'
            '  "riesgos_clave": ["..."],\n'
            '  "sugerencias_ia": [\n'
            "    {\n"
            '      "severidad": "alta|media|baja",\n'
            '      "titulo": "título breve accionable",\n'
            '      "motivo": "justificación técnica concisa",\n'
            '      "impacto_estimado": "efecto esperado en plazo/coste/DCMA",\n'
            '      "operaciones": [{"accion": "modificar_elemento|dividir|fusionar|ajustar_parametros", ...}]\n'
            "    }\n"
            "  ]\n"
            "}\n"
            "REGLAS ESTRICTAS:\n"
            "- Usa únicamente 'codigo_elemento' que existan en 'elementos_disponibles'.\n"
            "- No inventes códigos ni dupliques exactamente 'sugerencias_deterministas_existentes'.\n"
            "- Máximo 5 sugerencias IA concretas y ejecutables.\n"
            "- Para 'modificar_elemento' usa campos válidos: codigo_elemento, num_equipos, "
            "relacion_interna ('paralelo'|'secuencial'), predecesoras_internas, nuevo_nombre, notas_usuario.\n"
            "- Para 'dividir' usa: codigo_elemento, factor_division (0<f<1), vinculo_division ('FC'|'CC'|'paralelo'), nuevo_nombre.\n"
            "- Para 'fusionar' usa: codigos_elementos (lista >=2), nuevo_nombre.\n"
            "- Para 'ajustar_parametros' usa: modo_red, plazo_objetivo_meses, regenerar_red.\n\n"
            f"PROPUESTA:\n{json.dumps(dossier, ensure_ascii=False)}"
        )

        client = genai.Client(api_key=api_key)
        candidates = [requested_model]
        for fb in FALLBACK_GEMINI_MODELS:
            if fb not in candidates:
                candidates.append(fb)

        last_exc: BaseException | None = None
        for cand_model in candidates:
            try:
                cfg_kwargs: dict[str, Any] = {"response_mime_type": "application/json"}
                t_cfg = resolve_thinking_config(cand_model)
                if t_cfg is not None:
                    cfg_kwargs["thinking_config"] = t_cfg
                config = types.GenerateContentConfig(**cfg_kwargs)

                async def _call(m: str = cand_model, c: types.GenerateContentConfig = config) -> Any:
                    return await client.aio.models.generate_content(
                        model=m,
                        contents=prompt,
                        config=c,
                    )

                resp = await quota_controller.execute_with_retry(
                    _call,
                    estimated_tokens=max(1024, len(prompt) // 4),
                    overload_fail_fast=OVERLOAD_FAIL_FAST_ATTEMPTS,
                )
                raw_txt = getattr(resp, "text", None) or ""
                if not raw_txt and getattr(resp, "candidates", None):
                    parts = getattr(getattr(resp.candidates[0], "content", None), "parts", None) or []
                    raw_txt = "\n".join(str(getattr(p, "text", "")) for p in parts if getattr(p, "text", None))
                parsed = _parse_ai_json_payload(raw_txt)
                return parsed, cand_model
            except ModelOverloadedError as exc:
                last_exc = exc.original
                logger.warning("Auditoría IA: modelo %s sobrecargado; probando fallback.", cand_model)
                continue
            except Exception as exc:
                last_exc = exc
                if _is_model_not_found(exc):
                    logger.warning("Auditoría IA: modelo %s no disponible; probando fallback.", cand_model)
                    continue
                raise
        raise last_exc or RuntimeError("Ningún modelo Gemini respondió a la auditoría.")

    async def api_diagnostics(_request: Request) -> JSONResponse:
        try:
            report = await asyncio.to_thread(
                collect_environment_diagnostics,
                server_env=server_env,
                dotenv_path=target_env_file,
                bc3_upload_dir=target_bc3_dir,
                proposals_dir=_REPO_ROOT / "data" / "propuestas",
                project_adapter=mcp_server._project_adapter,
            )
            return JSONResponse(report)
        except Exception as exc:
            logger.exception("Error ejecutando diagnóstico de entorno")
            return JSONResponse(
                {"status": "error", "message": format_exception_message(exc)},
                status_code=500,
            )

    async def api_audit_proposal(request: Request) -> JSONResponse:
        try:
            body = await request.json()
        except Exception:
            body = {}
        if not isinstance(body, dict):
            return JSONResponse(
                {"status": "error", "message": "Se esperaba un objeto JSON."},
                status_code=400,
            )

        propuesta_id = str(body.get("propuesta_id") or "").strip() or None
        usar_ia = bool(body.get("usar_ia", True))
        req_model = str(body.get("model") or _resolve_default_model()).strip() or DEFAULT_GEMINI_MODEL
        provider, _clean_model = detect_provider(req_model, server_env)
        spec = PROVIDER_SPECS[provider]

        store = mcp_server.get_proposal_store()
        det_audit = await asyncio.to_thread(
            store.auditar_propuesta,
            propuesta_id=propuesta_id,
        )
        if det_audit.get("status") != "ok":
            status_code = 404 if det_audit.get("error_code") == "proposal_not_found" else 400
            return JSONResponse(det_audit, status_code=status_code)

        pid = str(det_audit["propuesta_id"])
        dictamen = _build_default_dictamen(det_audit)
        aviso_ia: str | None = None
        descartadas = 0
        merged_suggestions = list(det_audit.get("sugerencias_aplicables") or [])
        seen_ops_sigs = {
            json.dumps(s.get("operaciones") or [], sort_keys=True, ensure_ascii=False)
            for s in merged_suggestions
        }

        if usar_ia:
            prov_key = _provider_key(provider)
            if ai_proposal_auditor is None and spec.requires_api_key and not prov_key:
                if provider == "gemini":
                    aviso_ia = (
                        "No hay GEMINI_API_KEY configurada: se muestra únicamente la auditoría "
                        "y las sugerencias deterministas (DCMA-14 + reglas ingenieriles)."
                    )
                else:
                    aviso_ia = (
                        f"No hay {spec.env_key} configurada para {spec.label}: se muestra "
                        "únicamente la auditoría y las sugerencias deterministas (DCMA-14 + reglas ingenieriles)."
                    )
            else:
                prop_snap = store.get_proposal_snapshot(pid) or {}
                dossier = _build_ai_audit_dossier(prop_snap, det_audit)
                ai_source = f"ia_{provider}"
                try:
                    if ai_proposal_auditor is not None:
                        ai_raw = await ai_proposal_auditor(dossier, req_model)
                        model_used = str(ai_raw.get("modelo_usado") or req_model)
                        ai_source = str(ai_raw.get("fuente") or "ia_gemini")
                    elif provider == "gemini":
                        ai_raw, model_used = await _invoke_gemini_proposal_audit(
                            dossier, req_model, prov_key
                        )
                    else:
                        prompt_text = (
                            "Eres un ingeniero jefe de planificación de obra civil (PMBOK, DCMA-14, EVM). "
                            "Revisa la siguiente propuesta de Elementos de Ejecución (JSON) antes de volcarla "
                            "a Microsoft Project y devuelve EXCLUSIVAMENTE un objeto JSON válido (sin markdown) "
                            "con la estructura exacta:\n"
                            "{\n"
                            '  "resumen_ejecutivo": "diagnóstico breve en español (máx 3 frases)",\n'
                            '  "puntos_fuertes": ["..."],\n'
                            '  "riesgos_clave": ["..."],\n'
                            '  "sugerencias_ia": [\n'
                            "    {\n"
                            '      "severidad": "alta|media|baja",\n'
                            '      "titulo": "título breve accionable",\n'
                            '      "motivo": "justificación técnica concisa",\n'
                            '      "impacto_estimado": "efecto esperado en plazo/coste/DCMA",\n'
                            '      "operaciones": [{"accion": "modificar_elemento|dividir|fusionar|ajustar_parametros", ...}]\n'
                            "    }\n"
                            "  ]\n"
                            "}\n"
                            "REGLAS ESTRICTAS:\n"
                            "- Usa únicamente 'codigo_elemento' que existan en 'elementos_disponibles'.\n"
                            "- No inventes códigos ni dupliques exactamente 'sugerencias_deterministas_existentes'.\n"
                            "- Máximo 5 sugerencias IA concretas y ejecutables.\n\n"
                            f"PROPUESTA:\n{json.dumps(dossier, ensure_ascii=False)}"
                        )
                        raw_txt, clean_used = await invoke_http_json_completion(
                            prompt_text,
                            req_model,
                            api_key=prov_key,
                            base_url=_provider_base_url(provider) or None,
                            http_transport=http_transport,
                        )
                        ai_raw = _parse_ai_json_payload(raw_txt)
                        model_used = req_model if provider == "ollama" else clean_used

                    if not isinstance(ai_raw, dict):
                        raise ValueError("Respuesta de auditoría IA inesperada (no es JSON objeto).")

                    dictamen = {
                        "fuente": ai_source,
                        "modelo_usado": model_used,
                        "resumen_ejecutivo": str(
                            ai_raw.get("resumen_ejecutivo") or dictamen["resumen_ejecutivo"]
                        ).strip(),
                        "puntos_fuertes": [
                            str(x).strip()
                            for x in (ai_raw.get("puntos_fuertes") or [])
                            if str(x).strip()
                        ][:6],
                        "riesgos_clave": [
                            str(x).strip()
                            for x in (ai_raw.get("riesgos_clave") or [])
                            if str(x).strip()
                        ][:6],
                    }

                    ia_idx = 0
                    for raw_sug in (ai_raw.get("sugerencias_ia") or [])[:8]:
                        if not isinstance(raw_sug, dict):
                            descartadas += 1
                            continue
                        ops = raw_sug.get("operaciones")
                        if not isinstance(ops, list) or not ops:
                            descartadas += 1
                            continue
                        ok, reason = store.validate_suggested_operations(pid, ops)
                        if not ok:
                            descartadas += 1
                            logger.info(
                                "Sugerencia IA descartada en %s: %s", pid, reason
                            )
                            continue
                        sig = json.dumps(ops, sort_keys=True, ensure_ascii=False)
                        if sig in seen_ops_sigs:
                            continue
                        seen_ops_sigs.add(sig)
                        ia_idx += 1
                        sev = str(raw_sug.get("severidad") or "media").strip().lower()
                        if sev not in ("alta", "media", "baja"):
                            sev = "media"
                        merged_suggestions.append(
                            {
                                "id": f"IA-{ia_idx:02d}",
                                "origen": ai_source,
                                "severidad": sev,
                                "categoria": "ia",
                                "titulo": str(raw_sug.get("titulo") or f"Sugerencia IA #{ia_idx}").strip(),
                                "motivo": str(raw_sug.get("motivo") or "").strip(),
                                "impacto_estimado": str(raw_sug.get("impacto_estimado") or "").strip(),
                                "codigos_afectados": [
                                    str(op.get("codigo_elemento"))
                                    for op in ops
                                    if isinstance(op, dict) and op.get("codigo_elemento")
                                ],
                                "operaciones": ops,
                            }
                        )
                except Exception as exc:
                    logger.warning("Fallo consultando dictamen IA (%s) para %s: %s", provider, pid, exc)
                    aviso_ia = (
                        f"No se pudo completar el dictamen con IA {spec.short_label}; se muestra la "
                        f"auditoría determinista completa. ({format_exception_message(exc)})"
                    )

        payload = dict(det_audit)
        payload["dictamen_ia"] = dictamen
        payload["aviso_ia"] = aviso_ia
        payload["sugerencias_aplicables"] = merged_suggestions
        payload["sugerencias_ia_descartadas"] = descartadas
        return JSONResponse(payload)

    async def api_export_mspdi(request: Request) -> Response:
        qp = request.query_params
        propuesta_id = str(qp.get("propuesta_id") or "").strip() or None
        fecha_inicio = str(qp.get("fecha_inicio") or "2027-01-11").strip() or "2027-01-11"
        asignar_rec = str(qp.get("asignar_recursos") or "1").strip().lower() not in ("0", "false", "no")
        modo_coste = str(qp.get("modo_coste_recursos") or "").strip() or None
        store = mcp_server.get_proposal_store()
        try:
            xml_str, meta = await asyncio.to_thread(
                export_proposal_to_mspdi_xml,
                store,
                propuesta_id,
                None,
                fecha_inicio=fecha_inicio,
                asignar_recursos=asignar_rec,
                modo_coste_recursos=modo_coste,
            )
        except ValueError as exc:
            return JSONResponse({"status": "error", "message": str(exc)}, status_code=404)
        except Exception as exc:
            logger.exception("Error exportando propuesta a MSPDI XML")
            return JSONResponse(
                {"status": "error", "message": format_exception_message(exc)},
                status_code=500,
            )
        safe_pid = re.sub(r"[^A-Za-z0-9_-]", "_", str(meta.get("propuesta_id") or "propuesta"))
        fname = f"{safe_pid}_v{meta.get('version', 1)}_msproject.xml"
        return Response(
            content=xml_str.encode("utf-8"),
            media_type="application/xml; charset=utf-8",
            headers={"Content-Disposition": f'attachment; filename="{fname}"'},
        )

    async def api_list_calendars(_request: Request) -> JSONResponse:
        return JSONResponse(
            {
                "status": "ok",
                "perfiles": list_calendar_profiles(),
                "default": default_calendario_config(),
            }
        )

    async def api_set_calendar(request: Request) -> JSONResponse:
        try:
            body = await request.json()
        except Exception:
            return JSONResponse({"status": "error", "message": "JSON inválido."}, status_code=400)
        propuesta_id = str(body.get("propuesta_id") or "").strip() or None
        cal_cfg = body.get("calendario_config")
        fecha_inicio = str(body.get("fecha_inicio") or body.get("fecha_inicio_referencia") or "").strip() or None
        store = mcp_server.get_proposal_store()
        out = await asyncio.to_thread(
            store.configurar_calendario,
            propuesta_id=propuesta_id,
            calendario_config=cal_cfg,
            fecha_inicio_referencia=fecha_inicio,
        )
        code = 200 if out.get("status") == "ok" else (404 if out.get("error_code") == "proposal_not_found" else 400)
        return JSONResponse(out, status_code=code)

    async def api_clone_proposal(request: Request) -> JSONResponse:
        try:
            body = await request.json()
        except Exception:
            return JSONResponse({"status": "error", "message": "JSON inválido."}, status_code=400)
        propuesta_id = str(body.get("propuesta_id") or "").strip() or None
        etiqueta = str(body.get("etiqueta_escenario") or "").strip() or None
        activar = bool(body.get("activar", True))
        factor_eq = body.get("factor_equipos")
        turnos = body.get("turnos_por_dia")
        plazo_m = body.get("plazo_objetivo_meses")
        modo_red = str(body.get("modo_red") or "").strip() or None
        cal_cfg = body.get("calendario_config")
        regen = bool(body.get("regenerar_red", False))

        store = mcp_server.get_proposal_store()
        snap = store.get_proposal_snapshot(propuesta_id)
        snap_cfg = (snap.get("config") or {}) if snap else {}
        uses_excel = bool(snap and not snap_cfg.get("ruta_bc3"))
        excel_eng = (
            mcp_server.get_excel_engine_for_path(snap_cfg.get("ruta_excel"))
            if uses_excel
            else None
        )
        try:
            out = await asyncio.to_thread(
                store.clonar_propuesta,
                propuesta_id=propuesta_id,
                etiqueta_escenario=etiqueta,
                activar=activar,
                excel_engine=excel_eng,
                factor_equipos=float(factor_eq) if factor_eq is not None else None,
                turnos_por_dia=float(turnos) if turnos is not None else None,
                plazo_objetivo_meses=float(plazo_m) if plazo_m is not None else None,
                modo_red=modo_red,
                calendario_config=cal_cfg,
                regenerar_red=regen,
            )
        except Exception as exc:
            logger.exception("Error clonando propuesta")
            return JSONResponse(
                {"status": "error", "message": format_exception_message(exc)},
                status_code=500,
            )
        code = 200 if out.get("status") == "ok" else (404 if out.get("error_code") == "proposal_not_found" else 400)
        return JSONResponse(out, status_code=code)

    async def api_compare_proposals(request: Request) -> JSONResponse:
        qp = request.query_params
        base_id = str(qp.get("base_id") or "").strip()
        comp_id = str(qp.get("comp_id") or "").strip() or None
        fecha_inicio = str(qp.get("fecha_inicio") or "2027-01-11").strip() or "2027-01-11"
        if not base_id:
            return JSONResponse({"status": "error", "message": "Falta el parámetro base_id."}, status_code=400)
        store = mcp_server.get_proposal_store()
        out = await asyncio.to_thread(
            store.comparar_propuestas,
            propuesta_base_id=base_id,
            propuesta_comparada_id=comp_id,
            fecha_inicio=fecha_inicio,
        )
        code = 200 if out.get("status") == "ok" else (404 if out.get("error_code") == "proposal_not_found" else 400)
        return JSONResponse(out, status_code=code)

    async def api_export_dashboard(request: Request) -> Response:
        qp = request.query_params
        propuesta_id = str(qp.get("propuesta_id") or "").strip() or None
        fecha_inicio = str(qp.get("fecha_inicio") or "2027-01-11").strip() or "2027-01-11"
        comparar_con = str(qp.get("comparar_con") or "").strip() or None
        store = mcp_server.get_proposal_store()
        try:
            html_str, meta = await asyncio.to_thread(
                export_proposal_dashboard_html,
                store,
                propuesta_id,
                fecha_inicio=fecha_inicio,
                comparar_con_id=comparar_con,
            )
        except ValueError as exc:
            return JSONResponse({"status": "error", "message": str(exc)}, status_code=404)
        except Exception as exc:
            logger.exception("Error exportando dashboard HTML")
            return JSONResponse(
                {"status": "error", "message": format_exception_message(exc)},
                status_code=500,
            )
        safe_pid = re.sub(r"[^A-Za-z0-9_-]", "_", str(meta.get("propuesta_id") or "propuesta"))
        if meta.get("comparado_con"):
            safe_b = re.sub(r"[^A-Za-z0-9_-]", "_", str(meta["comparado_con"]))
            fname = f"{safe_b}_vs_{safe_pid}_dashboard.html"
        else:
            fname = f"{safe_pid}_v{meta.get('version', 1)}_dashboard.html"
        return Response(
            content=html_str.encode("utf-8"),
            media_type="text/html; charset=utf-8",
            headers={"Content-Disposition": f'attachment; filename="{fname}"'},
        )

    async def api_list_banks(_request: Request) -> JSONResponse:
        store = mcp_server.get_proposal_store()
        return JSONResponse(store.bank_store.list_banks())

    async def api_bank_detail(request: Request) -> JSONResponse:
        bid = str(request.query_params.get("bank_id") or "").strip() or None
        store = mcp_server.get_proposal_store()
        try:
            bank = store.bank_store.get_bank(bid)
            return JSONResponse({"status": "ok", "banco": bank})
        except ValueError as exc:
            return JSONResponse({"status": "error", "message": str(exc)}, status_code=404)

    async def api_save_or_activate_bank(request: Request) -> JSONResponse:
        try:
            body = await request.json()
        except Exception:
            return JSONResponse({"status": "error", "message": "JSON inválido."}, status_code=400)
        store = mcp_server.get_proposal_store()
        try:
            if body.get("solo_activar"):
                bid = str(body.get("bank_id") or "").strip()
                bank = store.bank_store.set_active_bank(bid)
            else:
                bank = store.bank_store.save_custom_bank(body, activar=bool(body.get("activar", False)))
            return JSONResponse({"status": "ok", "banco": bank})
        except ValueError as exc:
            return JSONResponse({"status": "error", "message": str(exc)}, status_code=400)

    async def api_delete_bank(request: Request) -> JSONResponse:
        bid = str(request.query_params.get("bank_id") or "").strip()
        if not bid:
            return JSONResponse({"status": "error", "message": "Falta bank_id."}, status_code=400)
        store = mcp_server.get_proposal_store()
        try:
            out = store.bank_store.delete_custom_bank(bid)
            return JSONResponse(out)
        except ValueError as exc:
            return JSONResponse({"status": "error", "message": str(exc)}, status_code=400)

    async def api_export_bank(request: Request) -> Response:
        qp = request.query_params
        bid = str(qp.get("bank_id") or "").strip() or "estandar_obra_civil"
        fmt = str(qp.get("formato") or "json").strip().lower()
        store = mcp_server.get_proposal_store()
        try:
            if fmt == "csv":
                content, bank = store.bank_store.export_bank_csv(bid)
                media = "text/csv; charset=utf-8"
                ext = "csv"
            else:
                content, bank = store.bank_store.export_bank_json(bid)
                media = "application/json; charset=utf-8"
                ext = "json"
        except ValueError as exc:
            return JSONResponse({"status": "error", "message": str(exc)}, status_code=404)
        safe_bid = re.sub(r"[^A-Za-z0-9_-]", "_", str(bank.get("bank_id") or "banco"))
        return Response(
            content=content.encode("utf-8"),
            media_type=media,
            headers={"Content-Disposition": f'attachment; filename="{safe_bid}.{ext}"'},
        )

    async def api_import_bank(request: Request) -> JSONResponse:
        try:
            body = await request.json()
        except Exception:
            return JSONResponse({"status": "error", "message": "JSON inválido."}, status_code=400)
        contenido = str(body.get("contenido") or "")
        formato = str(body.get("formato") or "auto")
        bank_id = str(body.get("bank_id") or "").strip() or None
        nombre = str(body.get("nombre") or "").strip() or None
        activar = bool(body.get("activar", False))
        store = mcp_server.get_proposal_store()
        try:
            bank = store.bank_store.import_bank(
                contenido,
                formato=formato,
                bank_id=bank_id,
                nombre=nombre,
                activar=activar,
            )
            return JSONResponse({"status": "ok", "banco": bank})
        except Exception as exc:
            return JSONResponse({"status": "error", "message": str(exc)}, status_code=400)

    async def api_apply_proposal_bank(request: Request) -> JSONResponse:
        try:
            body = await request.json()
        except Exception:
            return JSONResponse({"status": "error", "message": "JSON inválido."}, status_code=400)
        propuesta_id = str(body.get("propuesta_id") or "").strip() or None
        banco_id = str(body.get("banco_id") or "").strip()
        if not banco_id:
            return JSONResponse({"status": "error", "message": "Falta banco_id."}, status_code=400)
        store = mcp_server.get_proposal_store()
        snap = store.get_proposal_snapshot(propuesta_id)
        snap_cfg = (snap.get("config") or {}) if snap else {}
        uses_excel = bool(snap and not snap_cfg.get("ruta_bc3"))
        excel_eng = (
            mcp_server.get_excel_engine_for_path(snap_cfg.get("ruta_excel"))
            if uses_excel
            else None
        )
        out = await asyncio.to_thread(
            store.aplicar_banco_empresa,
            propuesta_id=propuesta_id,
            banco_id=banco_id,
            excel_engine=excel_eng,
        )
        code = 200 if out.get("status") == "ok" else (404 if out.get("error_code") in ("proposal_not_found", "bank_not_found") else 400)
        return JSONResponse(out, status_code=code)

    async def api_zone_proposal(request: Request) -> JSONResponse:
        try:
            body = await request.json()
        except Exception:
            return JSONResponse({"status": "error", "message": "JSON inválido."}, status_code=400)
        propuesta_id = str(body.get("propuesta_id") or "").strip() or None
        tramos = body.get("tramos") or []
        alcance = str(body.get("alcance") or "seleccion").strip().lower()
        codigos = body.get("codigos_elementos")
        capitulo = str(body.get("capitulo") or "").strip() or None
        vinculo = str(body.get("vinculo_entre_tramos") or "CC").strip()
        decalaje = float(body.get("decalaje_dias") or 0.0)
        store = mcp_server.get_proposal_store()
        snap = store.get_proposal_snapshot(propuesta_id)
        snap_cfg = (snap.get("config") or {}) if snap else {}
        uses_excel = bool(snap and not snap_cfg.get("ruta_bc3"))
        excel_eng = (
            mcp_server.get_excel_engine_for_path(snap_cfg.get("ruta_excel"))
            if uses_excel
            else None
        )
        out = await asyncio.to_thread(
            store.zonificar_elementos,
            propuesta_id=propuesta_id,
            tramos=tramos,
            alcance=alcance,  # type: ignore[arg-type]
            codigos_elementos=codigos,
            capitulo=capitulo,
            vinculo_entre_tramos=vinculo,
            decalaje_dias=decalaje,
            excel_engine=excel_eng,
        )
        code = 200 if out.get("status") == "ok" else (404 if out.get("error_code") == "proposal_not_found" else 400)
        return JSONResponse(out, status_code=code)

    async def api_list_risk_profiles(_request: Request) -> JSONResponse:
        return JSONResponse(
            {
                "status": "ok",
                "perfiles": list_risk_profiles(),
                "default": default_riesgo_config(),
            }
        )

    async def api_configure_risk(request: Request) -> JSONResponse:
        try:
            body = await request.json()
        except Exception:
            return JSONResponse({"status": "error", "message": "JSON inválido."}, status_code=400)
        propuesta_id = str(body.get("propuesta_id") or "").strip() or None
        riesgo_cfg = body.get("riesgo_config")
        store = mcp_server.get_proposal_store()
        try:
            out = await asyncio.to_thread(
                store.configurar_riesgo,
                propuesta_id=propuesta_id,
                riesgo_config=riesgo_cfg,
            )
        except Exception as exc:
            logger.exception("Error configurando riesgo Monte Carlo")
            return JSONResponse(
                {"status": "error", "message": format_exception_message(exc)},
                status_code=500,
            )
        code = 200 if out.get("status") == "ok" else (404 if out.get("error_code") == "proposal_not_found" else 400)
        return JSONResponse(out, status_code=code)

    async def api_simulate_risk(request: Request) -> JSONResponse:
        try:
            body = await request.json()
        except Exception:
            return JSONResponse({"status": "error", "message": "JSON inválido."}, status_code=400)
        propuesta_id = str(body.get("propuesta_id") or "").strip() or None
        riesgo_ov = body.get("riesgo_config")
        fecha_inicio = str(body.get("fecha_inicio") or "").strip() or None
        persistir = bool(body.get("persistir", True))
        store = mcp_server.get_proposal_store()
        try:
            out = await asyncio.to_thread(
                store.simular_riesgo_propuesta,
                propuesta_id=propuesta_id,
                config_override=riesgo_ov if isinstance(riesgo_ov, dict) else None,
                fecha_inicio=fecha_inicio,
                persistir=persistir,
            )
        except Exception as exc:
            logger.exception("Error ejecutando simulación Monte Carlo")
            return JSONResponse(
                {"status": "error", "message": format_exception_message(exc)},
                status_code=500,
            )
        code = 200 if out.get("status") == "ok" else (404 if out.get("error_code") == "proposal_not_found" else 400)
        return JSONResponse(out, status_code=code)

    def _inspect_uploaded_excel_sync(saved_path: Path) -> dict[str, Any]:
        eng = ExcelCalculationEngine(saved_path)
        hojas_info: list[dict[str, Any]] = []
        recommended: str | None = None
        best_score = -1
        for sh_name in eng.list_sheets():
            layout = eng._layouts.get(sh_name)
            is_budget = bool(layout is not None and layout.kind in ("pem", "pbl"))
            entry: dict[str, Any] = {
                "nombre": sh_name,
                "es_presupuesto": is_budget,
                "tipo_layout": layout.kind if layout is not None else "otro",
                "ci_embebido": bool(layout.ci_already_included) if layout is not None else False,
                "coef_ci": 1.0,
                "total_capitulos": 0,
                "total_partidas": 0,
                "total_con_ci": 0.0,
            }
            if is_budget:
                caps = eng.buscar_presupuesto(hoja=sh_name, naturaleza="capitulos", limite=5000)
                parts = eng.buscar_presupuesto(hoja=sh_name, naturaleza="partidas", limite=5000)
                coef_ci = float(parts.get("coef_costes_indirectos") or caps.get("coef_costes_indirectos") or 1.0)
                total_ci = round(sum(float(it.get("coste") or 0.0) for it in (parts.get("items") or [])), 2)
                n_caps = int(caps.get("total_coincidencias") or 0)
                n_parts = int(parts.get("total_coincidencias") or 0)
                entry.update(
                    {
                        "coef_ci": round(coef_ci, 4),
                        "total_capitulos": n_caps,
                        "total_partidas": n_parts,
                        "total_con_ci": total_ci,
                    }
                )
                score = n_parts * 10 + (1000 if layout and layout.kind == "pbl" else 0) + (500 if layout and layout.ci_already_included else 0)
                if score > best_score:
                    best_score = score
                    recommended = sh_name
            hojas_info.append(entry)
        if recommended is None:
            raise ValueError(
                "El archivo Excel no contiene ninguna hoja presupuestaria BC3/Presto reconocible "
                "(se esperan columnas Código, Nat, Ud, Resumen, CanPres, Pres, ImpPres)."
            )
        return {"hojas": hojas_info, "hoja_recomendada": recommended}

    async def api_upload_excel(request: Request) -> JSONResponse:
        ct = (request.headers.get("content-type") or "").lower()
        raw_filename = (
            request.query_params.get("filename")
            or request.headers.get("x-filename")
            or "presupuesto.xlsx"
        )
        raw_bytes = b""
        try:
            if "application/json" in ct:
                body = await request.json()
                if not isinstance(body, dict):
                    return JSONResponse(
                        {"status": "error", "message": "Se esperaba un objeto JSON."},
                        status_code=400,
                    )
                if isinstance(body.get("filename"), str) and body["filename"].strip():
                    raw_filename = body["filename"].strip()
                b64 = body.get("content_base64")
                if not isinstance(b64, str) or not b64.strip():
                    return JSONResponse(
                        {"status": "error", "message": "Falta 'content_base64'."},
                        status_code=400,
                    )
                raw_bytes = base64.b64decode(b64.strip(), validate=True)
            else:
                raw_bytes = await request.body()
        except Exception as exc:
            return JSONResponse(
                {"status": "error", "message": f"Error leyendo archivo Excel subido: {exc}"},
                status_code=400,
            )

        if not raw_bytes:
            return JSONResponse(
                {"status": "error", "message": "El archivo Excel está vacío."},
                status_code=400,
            )

        raw_filename = unquote(str(raw_filename))

        # Si es un .zip contenedor (no un .xlsx/.xlsm con xl/workbook.xml), extraer el primer Excel interno
        if raw_bytes[:4] == b"PK\x03\x04" and zipfile.is_zipfile(io.BytesIO(raw_bytes)):
            try:
                with zipfile.ZipFile(io.BytesIO(raw_bytes)) as zf:
                    names = zf.namelist()
                    if "xl/workbook.xml" not in names:
                        xl_members = [
                            info
                            for info in zf.infolist()
                            if not info.is_dir()
                            and "__MACOSX/" not in info.filename
                            and info.filename.lower().endswith((".xlsx", ".xlsm"))
                        ]
                        if not xl_members:
                            return JSONResponse(
                                {
                                    "status": "error",
                                    "message": "El archivo .zip no contiene ningún fichero .xlsx ni .xlsm.",
                                },
                                status_code=400,
                            )
                        raw_bytes = zf.read(xl_members[0])
                        raw_filename = Path(xl_members[0].filename).name
            except Exception as exc:
                return JSONResponse(
                    {"status": "error", "message": f"Error abriendo contenedor ZIP/Excel: {exc}"},
                    status_code=400,
                )

        base_name = Path(str(raw_filename)).name
        ext = Path(base_name).suffix.lower()
        if ext not in (".xlsx", ".xlsm"):
            ext = ".xlsx"
        safe_stem = re.sub(r"[^A-Za-z0-9._-]+", "_", Path(base_name).stem).strip("._") or "presupuesto"
        safe_name = f"{safe_stem}{ext}"

        target_excel_dir.mkdir(parents=True, exist_ok=True)
        saved_path = (target_excel_dir / safe_name).resolve()
        saved_path.write_bytes(raw_bytes)
        try:
            info = await asyncio.to_thread(_inspect_uploaded_excel_sync, saved_path)
        except Exception as exc:
            with suppress(OSError):
                saved_path.unlink()
            return JSONResponse(
                {"status": "error", "error_code": "excel_parse_error", "message": str(exc)},
                status_code=400,
            )

        return JSONResponse(
            {
                "status": "ok",
                "ruta_excel": str(saved_path),
                "source_name": safe_name,
                "hoja_recomendada": info["hoja_recomendada"],
                "hojas": info["hojas"],
            }
        )

    async def _invoke_gemini_xml_audit(
        report: dict[str, Any],
        requested_model: str,
        api_key: str,
    ) -> tuple[dict[str, Any], str]:
        dossier = {
            "proyecto": report.get("project_name"),
            "archivo": report.get("source_name"),
            "indice_calidad_global": report.get("indice_calidad_global"),
            "calificacion": report.get("calificacion"),
            "duracion_total_dias": report.get("duracion_total_dias"),
            "coste_total": report.get("coste_total"),
            "total_tareas_hoja": report.get("total_tareas_hoja"),
            "total_hitos": report.get("total_hitos"),
            "elementos_criticos_count": report.get("elementos_criticos_count"),
            "curva_s": {
                k: v
                for k, v in (report.get("curva_s") or {}).items()
                if k != "serie_mensual"
            },
            "dcma_incumplidos": [i for i in (report.get("indicadores_dcma") or []) if not i.get("cumple")],
            "hallazgos_ingenieriles": report.get("hallazgos_ingenieriles") or [],
            "top_criticas": (report.get("tareas_criticas") or [])[:15],
        }
        prompt = (
            "Eres un ingeniero jefe de planificación de obra civil (PMBOK, DCMA-14, EVM). "
            "Analiza el siguiente resumen de auditoría de un archivo Microsoft Project XML (MSPDI) "
            "y devuelve EXCLUSIVAMENTE un objeto JSON válido (sin markdown):\n"
            "{\n"
            '  "resumen_ejecutivo": "diagnóstico conciso en español (máx 3 frases)",\n'
            '  "puntos_fuertes": ["..."],\n'
            '  "riesgos_clave": ["..."]\n'
            "}\n\n"
            f"AUDITORIA_XML:\n{json.dumps(dossier, ensure_ascii=False)}"
        )
        client = genai.Client(api_key=api_key)
        candidates = [requested_model]
        for fb in FALLBACK_GEMINI_MODELS:
            if fb not in candidates:
                candidates.append(fb)
        last_exc: BaseException | None = None
        for cand_model in candidates:
            try:
                cfg_kwargs: dict[str, Any] = {"response_mime_type": "application/json"}
                t_cfg = resolve_thinking_config(cand_model)
                if t_cfg is not None:
                    cfg_kwargs["thinking_config"] = t_cfg
                config = types.GenerateContentConfig(**cfg_kwargs)

                async def _call(m: str = cand_model, c: types.GenerateContentConfig = config) -> Any:
                    return await client.aio.models.generate_content(
                        model=m,
                        contents=prompt,
                        config=c,
                    )

                resp = await quota_controller.execute_with_retry(
                    _call,
                    estimated_tokens=max(512, len(prompt) // 4),
                    overload_fail_fast=OVERLOAD_FAIL_FAST_ATTEMPTS,
                )
                raw_txt = getattr(resp, "text", None) or ""
                parsed = _parse_ai_json_payload(raw_txt)
                return parsed, cand_model
            except ModelOverloadedError as exc:
                last_exc = exc.original
                continue
            except Exception as exc:
                last_exc = exc
                if _is_model_not_found(exc):
                    continue
                raise
        raise last_exc or RuntimeError("Ningún modelo Gemini respondió a la auditoría XML.")

    async def api_audit_mspdi_xml(request: Request) -> JSONResponse:
        ct = (request.headers.get("content-type") or "").lower()
        qp = request.query_params
        raw_filename = qp.get("filename") or request.headers.get("x-filename") or "cronograma.xml"
        usar_ia = str(qp.get("usar_ia") or "1").strip().lower() not in ("0", "false", "no")
        req_model = str(qp.get("model") or DEFAULT_GEMINI_MODEL).strip() or DEFAULT_GEMINI_MODEL
        dur_max = 44.0
        holg_max = 44.0
        raw_bytes = b""
        try:
            if "application/json" in ct:
                body = await request.json()
                if not isinstance(body, dict):
                    return JSONResponse(
                        {"status": "error", "message": "Se esperaba un objeto JSON."},
                        status_code=400,
                    )
                if isinstance(body.get("filename"), str) and body["filename"].strip():
                    raw_filename = body["filename"].strip()
                if "usar_ia" in body:
                    usar_ia = bool(body["usar_ia"])
                if isinstance(body.get("model"), str) and body["model"].strip():
                    req_model = body["model"].strip()
                if body.get("duracion_maxima_dias") is not None:
                    dur_max = float(body["duracion_maxima_dias"])
                if body.get("holgura_maxima_dias") is not None:
                    holg_max = float(body["holgura_maxima_dias"])
                b64 = body.get("content_base64")
                if not isinstance(b64, str) or not b64.strip():
                    return JSONResponse(
                        {"status": "error", "message": "Falta 'content_base64'."},
                        status_code=400,
                    )
                raw_bytes = base64.b64decode(b64.strip(), validate=True)
            else:
                raw_bytes = await request.body()
        except Exception as exc:
            return JSONResponse(
                {"status": "error", "message": f"Error leyendo XML subido: {exc}"},
                status_code=400,
            )

        clean_name = Path(unquote(str(raw_filename))).name or "cronograma.xml"
        try:
            report = await asyncio.to_thread(
                audit_mspdi_xml_bytes,
                raw_bytes,
                source_name=clean_name,
                duracion_maxima_dias=dur_max,
                holgura_maxima_dias=holg_max,
            )
        except ValueError as exc:
            return JSONResponse(
                {"status": "error", "error_code": "xml_parse_error", "message": str(exc)},
                status_code=400,
            )
        except Exception as exc:
            logger.exception("Error auditando XML MSPDI")
            return JSONResponse(
                {"status": "error", "message": format_exception_message(exc)},
                status_code=500,
            )

        score = float(report.get("indice_calidad_global") or 0.0)
        grade = str(report.get("calificacion") or "")
        n_find = len(report.get("hallazgos_ingenieriles") or [])
        strengths: list[str] = []
        risks: list[str] = []
        if score >= 85:
            strengths.append(f"Calidad DCMA-14 destacada ({score}/100)")
        elif score < 65:
            risks.append(f"Calidad DCMA-14 baja ({score}/100)")
        if int(report.get("total_recursos") or 0) > 0:
            strengths.append(f"{report['total_recursos']} recurso(s) y {report.get('total_asignaciones', 0)} asignación(es) modelados")
        for f in (report.get("hallazgos_ingenieriles") or [])[:3]:
            risks.append(f"{f.get('codigo')}: {f.get('descripcion')}")
        dictamen: dict[str, Any] = {
            "fuente": "motor_determinista",
            "modelo_usado": None,
            "resumen_ejecutivo": (
                f"Auditoría MSPDI completada sobre {clean_name}: {score}/100 ({grade}), "
                f"{report.get('total_tareas_hoja', 0)} tareas hoja, plazo {report.get('duracion_total_dias', 0)} d "
                f"y {n_find} hallazgo(s) ingenieril(es)."
            ),
            "puntos_fuertes": strengths,
            "riesgos_clave": risks,
        }
        aviso_ia: str | None = None
        if usar_ia:
            provider, _clean_model = detect_provider(req_model, server_env)
            spec = PROVIDER_SPECS[provider]
            prov_key = _provider_key(provider)
            if spec.requires_api_key and not prov_key:
                if provider == "gemini":
                    aviso_ia = "Sin GEMINI_API_KEY configurada: se muestra únicamente el dictamen determinista DCMA-14."
                else:
                    aviso_ia = f"Sin {spec.env_key} configurada para {spec.label}: se muestra únicamente el dictamen determinista DCMA-14."
            else:
                try:
                    if provider == "gemini":
                        ai_out, model_used = await _invoke_gemini_xml_audit(report, req_model, prov_key)
                    else:
                        dossier = {
                            "proyecto": report.get("project_name"),
                            "archivo": report.get("source_name"),
                            "indice_calidad_global": report.get("indice_calidad_global"),
                            "calificacion": report.get("calificacion"),
                            "duracion_total_dias": report.get("duracion_total_dias"),
                            "coste_total": report.get("coste_total"),
                            "total_tareas_hoja": report.get("total_tareas_hoja"),
                            "total_hitos": report.get("total_hitos"),
                            "elementos_criticos_count": report.get("elementos_criticos_count"),
                            "curva_s": {
                                k: v
                                for k, v in (report.get("curva_s") or {}).items()
                                if k != "serie_mensual"
                            },
                            "dcma_incumplidos": [i for i in (report.get("indicadores_dcma") or []) if not i.get("cumple")],
                            "hallazgos_ingenieriles": report.get("hallazgos_ingenieriles") or [],
                            "top_criticas": (report.get("tareas_criticas") or [])[:15],
                        }
                        prompt_text = (
                            "Eres un ingeniero jefe de planificación de obra civil (PMBOK, DCMA-14, EVM). "
                            "Analiza el siguiente resumen de auditoría de un archivo Microsoft Project XML (MSPDI) "
                            "y devuelve EXCLUSIVAMENTE un objeto JSON válido (sin markdown):\n"
                            "{\n"
                            '  "resumen_ejecutivo": "diagnóstico conciso en español (máx 3 frases)",\n'
                            '  "puntos_fuertes": ["..."],\n'
                            '  "riesgos_clave": ["..."]\n'
                            "}\n\n"
                            f"AUDITORIA_XML:\n{json.dumps(dossier, ensure_ascii=False)}"
                        )
                        raw_txt, clean_used = await invoke_http_json_completion(
                            prompt_text,
                            req_model,
                            api_key=prov_key,
                            base_url=_provider_base_url(provider) or None,
                            http_transport=http_transport,
                        )
                        ai_out = _parse_ai_json_payload(raw_txt)
                        model_used = req_model if provider == "ollama" else clean_used
                    dictamen = {
                        "fuente": f"ia_{provider}",
                        "modelo_usado": model_used,
                        "resumen_ejecutivo": str(ai_out.get("resumen_ejecutivo") or dictamen["resumen_ejecutivo"]),
                        "puntos_fuertes": [str(x) for x in (ai_out.get("puntos_fuertes") or strengths)][:6],
                        "riesgos_clave": [str(x) for x in (ai_out.get("riesgos_clave") or risks)][:6],
                    }
                except Exception as exc:
                    aviso_ia = f"Fallback determinista ({spec.short_label} no disponible): {format_exception_message(exc)}"

        report["dictamen_ia"] = dictamen
        report["aviso_ia"] = aviso_ia
        return JSONResponse(report)

    routes = [
        Route("/", endpoint=index, methods=["GET"]),
        Route("/api/config", endpoint=api_config, methods=["GET"]),
        Route("/api/config/api-key", endpoint=api_save_api_key, methods=["POST"]),
        Route("/api/config/ollama-models", endpoint=api_ollama_models, methods=["GET"]),
        Route("/api/diagnostics", endpoint=api_diagnostics, methods=["GET"]),
        Route("/api/chat", endpoint=api_chat, methods=["POST"]),
        Route("/api/chat/stream", endpoint=api_chat_stream, methods=["POST"]),
        Route("/api/chat/confirm", endpoint=api_chat_confirm, methods=["POST"]),
        Route("/api/chat/reset", endpoint=api_chat_reset, methods=["POST"]),
        Route("/api/propuesta/upload-bc3", endpoint=api_upload_bc3, methods=["POST"]),
        Route("/api/propuesta/upload-excel", endpoint=api_upload_excel, methods=["POST"]),
        Route("/api/propuesta/auditar", endpoint=api_audit_proposal, methods=["POST"]),
        Route("/api/propuesta/auditar-xml", endpoint=api_audit_mspdi_xml, methods=["POST"]),
        Route("/api/propuesta/exportar-mspdi", endpoint=api_export_mspdi, methods=["GET"]),
        Route("/api/propuesta/calendarios", endpoint=api_list_calendars, methods=["GET"]),
        Route("/api/propuesta/calendario", endpoint=api_set_calendar, methods=["POST"]),
        Route("/api/propuesta/clonar", endpoint=api_clone_proposal, methods=["POST"]),
        Route("/api/propuesta/comparar", endpoint=api_compare_proposals, methods=["GET"]),
        Route("/api/propuesta/exportar-dashboard", endpoint=api_export_dashboard, methods=["GET"]),
        Route("/api/bancos", endpoint=api_list_banks, methods=["GET"]),
        Route("/api/bancos", endpoint=api_save_or_activate_bank, methods=["POST"]),
        Route("/api/bancos", endpoint=api_delete_bank, methods=["DELETE"]),
        Route("/api/bancos/detalle", endpoint=api_bank_detail, methods=["GET"]),
        Route("/api/bancos/exportar", endpoint=api_export_bank, methods=["GET"]),
        Route("/api/bancos/importar", endpoint=api_import_bank, methods=["POST"]),
        Route("/api/propuesta/banco", endpoint=api_apply_proposal_bank, methods=["POST"]),
        Route("/api/propuesta/zonificar", endpoint=api_zone_proposal, methods=["POST"]),
        Route("/api/propuesta/riesgo/perfiles", endpoint=api_list_risk_profiles, methods=["GET"]),
        Route("/api/propuesta/riesgo/configurar", endpoint=api_configure_risk, methods=["POST"]),
        Route("/api/propuesta/riesgo/simular", endpoint=api_simulate_risk, methods=["POST"]),
        Route("/api/schema", endpoint=api_schema, methods=["GET"]),
        Route("/api/call-tool", endpoint=api_call_tool, methods=["POST"]),
        Route("/api/read-resource", endpoint=api_read_resource, methods=["POST"]),
    ]
    return Starlette(routes=routes)


def main(argv: list[str] | None = None) -> None:
    """Inicia la ventana propia de Chat + Inspector MCP nativo en Python."""
    parser = argparse.ArgumentParser(
        description="Ventana de Chat en lenguaje natural e Inspector MCP para MSProject_Gemini_Bridge."
    )
    parser.add_argument(
        "--host",
        default="127.0.0.1",
        help="Host de escucha (por defecto '127.0.0.1').",
    )
    parser.add_argument(
        "--port",
        type=int,
        default=8765,
        help="Puerto HTTP local (por defecto 8765).",
    )
    parser.add_argument(
        "--no-browser",
        action="store_true",
        help="No abre automáticamente la ventana al arrancar.",
    )
    args = parser.parse_args(argv)

    url = f"http://{args.host}:{args.port}"
    logger.info("Iniciando Asistente MSProject_Gemini_Bridge en %s", url)

    if not args.no_browser:
        timer = threading.Timer(0.8, lambda: _open_app_window(url))
        timer.daemon = True
        timer.start()

    app = create_inspector_app()
    uvicorn.run(app, host=args.host, port=args.port, log_level="info")


if __name__ == "__main__":
    main()
