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
import inspect
import json
import os
import shutil
import subprocess
import sys
import threading
import time
import webbrowser
from collections.abc import AsyncIterator, Callable
from contextlib import asynccontextmanager, suppress
from pathlib import Path
from typing import Any

import uvicorn
from google.genai import types
from mcp import ClientSession
from starlette.applications import Starlette
from starlette.requests import Request
from starlette.responses import HTMLResponse, JSONResponse, StreamingResponse
from starlette.routing import Route

from msproject_mcp import configure_stderr_logging
from msproject_mcp.gemini_client import (
    DEFAULT_GEMINI_MODEL,
    ContextCacheManager,
    GeminiQuotaController,
    MSProjectGeminiOrchestrator,
    create_in_process_mcp_session,
    format_exception_message,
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
      align-items: center;
      justify-content: space-between;
      gap: 10px;
      flex-wrap: wrap;
      font-size: 0.86rem;
    }
    .config-banner.hidden { display: none; }
    .config-form {
      display: flex;
      align-items: center;
      gap: 8px;
      flex-wrap: wrap;
    }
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
        <button id="tabInspectorBtn" class="tab-btn" onclick="switchTab('inspector')">🛠️ Inspector Técnico MCP</button>
      </div>
    </div>
    <div class="header-right">
      <select id="modelSelect" title="Modelo Gemini">
        <option value="gemini-3.6-flash">gemini-3.6-flash</option>
        <option value="gemini-3.8-flash">gemini-3.8-flash</option>
        <option value="gemini-3.5-flash-lite">gemini-3.5-flash-lite</option>
        <option value="gemini-2.5-flash-lite">gemini-2.5-flash-lite</option>
      </select>
      <span id="keyStatusBadge" class="badge warn">Clave Gemini: verificando...</span>
      <label class="verbose-toggle" title="Muestra en tiempo real lo que Gemini está pensando, esperando y ejecutando en MCP">
        <input type="checkbox" id="verboseToggle" checked />
        <span>🔊 Verborrear LLM</span>
      </label>
      <button class="secondary" onclick="toggleConfigBanner()">🔑 Clave API</button>
      <button class="secondary" onclick="resetChat()">Nueva conversación</button>
      <span id="serverBadge" class="badge">MCP: conectando...</span>
    </div>
  </header>

  <section id="chatView">
    <div id="configBanner" class="config-banner hidden">
      <div>
        <strong>Configura tu clave de Google Gemini</strong> (se guardará en <code>.env</code> para futuras sesiones; consíguela gratis en <code>aistudio.google.com/apikey</code>).
      </div>
      <div class="config-form">
        <input id="apiKeyInput" type="password" placeholder="Pega aquí tu clave AIza..." size="34" />
        <button class="primary" onclick="saveApiKey()">Guardar en .env</button>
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
      const inspView = document.getElementById("inspectorView");
      const tabChatBtn = document.getElementById("tabChatBtn");
      const tabInspBtn = document.getElementById("tabInspectorBtn");
      if (tab === "chat") {
        chatView.style.display = "flex";
        inspView.classList.remove("active");
        tabChatBtn.classList.add("active");
        tabInspBtn.classList.remove("active");
      } else {
        chatView.style.display = "none";
        inspView.classList.add("active");
        tabChatBtn.classList.remove("active");
        tabInspBtn.classList.add("active");
      }
    }

    function escapeHtml(str) {
      return String(str)
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;");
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

    async function loadConfig() {
      const badge = document.getElementById("keyStatusBadge");
      try {
        const res = await fetch("/api/config");
        const data = await res.json();
        const sel = document.getElementById("modelSelect");
        if (Array.isArray(data.models) && data.models.length > 0) {
          sel.innerHTML = "";
          for (const m of data.models) {
            const opt = document.createElement("option");
            opt.value = m;
            opt.textContent = m;
            if (m === data.default_model) opt.selected = true;
            sel.appendChild(opt);
          }
        }
        if (data.has_api_key) {
          badge.className = "badge ok";
          badge.textContent = `Gemini lista (${data.masked_key || "****"})`;
          toggleConfigBanner(false);
        } else {
          badge.className = "badge warn";
          badge.textContent = "Falta clave Gemini";
          toggleConfigBanner(true);
        }
      } catch (err) {
        badge.className = "badge warn";
        badge.textContent = "Config no disponible";
      }
    }

    async function saveApiKey() {
      const input = document.getElementById("apiKeyInput");
      const key = input.value.trim();
      if (!key) return;
      const res = await fetch("/api/config/api-key", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ api_key: key, persist: true }),
      });
      const data = await res.json();
      if (data.status === "ok") {
        input.value = "";
        await loadConfig();
        appendMessage("assistant", "Clave `GEMINI_API_KEY` guardada en `.env`. Ya puedes escribir tus instrucciones abajo.", "Sistema");
      } else {
        appendMessage("error", data.message || "Error guardando la clave.", "Error");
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
            const cond = out.cbs_condensation_plan;
            const ratioTxt = cond
              ? ` | Condensación: ${cond.total_partidas_alcance_origen} partidas → ${cond.total_elementos_ejecucion} EE (${cond.ratio_condensacion}x)`
              : "";
            summaryText = `Volcado CBS/WBS completado en MS Project (ID ${out.root_task_id}): ${out.root_name || ""} [${out.summary_tasks_created ?? 0} resumen(es), ${out.operational_tasks_created} operativa(s), ${out.milestones_created ?? 0} hito(s)]${ratioTxt}`;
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
      const container = document.getElementById("chatMessages");
      const assistantEl = document.createElement("div");
      assistantEl.className = "msg assistant";

      const metaEl = document.createElement("div");
      metaEl.className = "msg-meta";
      metaEl.textContent = `Gemini (${model}) · procesando`;
      assistantEl.appendChild(metaEl);

      const statusRow = document.createElement("div");
      statusRow.className = "live-status-row";
      const dotEl = document.createElement("span");
      dotEl.className = "live-dot pulsing";
      const statusTextEl = document.createElement("span");
      statusTextEl.className = "live-status-text";
      statusTextEl.textContent = verboseOn
        ? `Conectando con Gemini (${model}) y Microsoft Project...`
        : "Consultando a Gemini y Microsoft Project...";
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
      thoughtsSummary.textContent = "Razonamiento interno de Gemini";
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
            statusTextEl.textContent = ev.message || "Esperando respuesta de Gemini...";
            pushFeedItem("⏳", ev.message || "Esperando respuesta...", "wait");
            break;
          case "llm_usage":
            pushFeedItem("📊", ev.message || "Tokens", "llm");
            break;
          case "quota_wait":
            statusTextEl.textContent = ev.message || "Esperando cuota Gemini...";
            pushFeedItem("🚦", ev.message || "Límite de cuota Gemini", "warn");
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
              statusTextEl.textContent = "Gemini razonando...";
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
        }
        dotEl.classList.remove("pulsing");
        dotEl.classList.add("done");
        const finalSecs = ((data.elapsed_ms ?? (performance.now() - startedAt)) / 1000.0).toFixed(1);
        timerEl.textContent = `${finalSecs}s`;
        const toolCount = Array.isArray(data.tool_calls) ? data.tool_calls.length : 0;
        statusTextEl.textContent = `Completado · ${data.turns ?? 1} turno(s) · ${toolCount} herramienta(s)`;
        metaEl.textContent = `Gemini (${usedModel}) · ${data.elapsed_ms ?? 0} ms`;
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
) -> Starlette:
    """Crea la aplicación ASGI de Chat en lenguaje natural + Inspector Técnico MCP."""
    target_env_file = dotenv_path or _DEFAULT_DOTENV_PATH
    quota_controller = GeminiQuotaController()
    cache_manager = ContextCacheManager()
    chat_sessions: dict[str, list[Any]] = {}

    def _current_api_key() -> str:
        if server_env and server_env.get("GEMINI_API_KEY"):
            return server_env["GEMINI_API_KEY"].strip()
        return os.environ.get("GEMINI_API_KEY", "").strip()

    async def index(_request: Request) -> HTMLResponse:
        return HTMLResponse(_INSPECTOR_HTML)

    async def api_config(_request: Request) -> JSONResponse:
        key = _current_api_key()
        return JSONResponse(
            {
                "status": "ok",
                "has_api_key": bool(key),
                "masked_key": _mask_api_key(key),
                "default_model": DEFAULT_GEMINI_MODEL,
                "models": list(SUPPORTED_GEMINI_MODELS),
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

        raw_key = body.get("api_key") if isinstance(body, dict) else None
        if not isinstance(raw_key, str) or not raw_key.strip():
            return JSONResponse(
                {"status": "error", "message": "Debe especificarse una clave GEMINI_API_KEY válida."},
                status_code=400,
            )

        clean_key = raw_key.strip()
        persist = bool(body.get("persist", True))
        os.environ["GEMINI_API_KEY"] = clean_key
        cache_manager.reset()
        if persist:
            _write_dotenv_key(target_env_file, "GEMINI_API_KEY", clean_key)

        return JSONResponse(
            {
                "status": "ok",
                "has_api_key": True,
                "masked_key": _mask_api_key(clean_key),
                "persisted": persist,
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
        model = str(body.get("model") or DEFAULT_GEMINI_MODEL).strip() or DEFAULT_GEMINI_MODEL

        api_key = _current_api_key()
        if orchestrator_factory is None and not api_key:
            return JSONResponse(
                {
                    "status": "error",
                    "error_code": "missing_api_key",
                    "message": "Falta configurar GEMINI_API_KEY. Pégala en el panel superior y guárdala en .env.",
                },
                status_code=400,
            )

        t0 = time.perf_counter()
        try:
            orchestrator = (
                orchestrator_factory(model)
                if orchestrator_factory is not None
                else MSProjectGeminiOrchestrator(
                    api_key=api_key,
                    model=model,
                    quota_controller=quota_controller,
                    cache_manager=cache_manager,
                    server_env=server_env,
                    in_process=True,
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
            logger.exception("Error ejecutando turno de chat con Gemini")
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
        model = str(body.get("model") or DEFAULT_GEMINI_MODEL).strip() or DEFAULT_GEMINI_MODEL

        api_key = _current_api_key()
        if orchestrator_factory is None and not api_key:
            return JSONResponse(
                {
                    "status": "error",
                    "error_code": "missing_api_key",
                    "message": "Falta configurar GEMINI_API_KEY. Pégala en el panel superior y guárdala en .env.",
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
                        "message": f"Conectando con servidor MCP y preparando {model}...",
                    }
                )
                orchestrator = (
                    orchestrator_factory(model)
                    if orchestrator_factory is not None
                    else MSProjectGeminiOrchestrator(
                        api_key=api_key,
                        model=model,
                        quota_controller=quota_controller,
                        cache_manager=cache_manager,
                        server_env=server_env,
                        in_process=True,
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

    routes = [
        Route("/", endpoint=index, methods=["GET"]),
        Route("/api/config", endpoint=api_config, methods=["GET"]),
        Route("/api/config/api-key", endpoint=api_save_api_key, methods=["POST"]),
        Route("/api/chat", endpoint=api_chat, methods=["POST"]),
        Route("/api/chat/stream", endpoint=api_chat_stream, methods=["POST"]),
        Route("/api/chat/confirm", endpoint=api_chat_confirm, methods=["POST"]),
        Route("/api/chat/reset", endpoint=api_chat_reset, methods=["POST"]),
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
