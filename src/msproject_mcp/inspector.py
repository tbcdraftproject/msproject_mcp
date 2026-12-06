"""Inspector web MCP nativo en Python (sin Node.js ni ``uv``).

Levanta una interfaz web local con Starlette + Uvicorn que se conecta al
servidor ``msproject_mcp.server`` por transporte ``stdio`` real mediante
``ClientSession``, permitiendo descubrir y probar las herramientas y recursos
MCP desde el navegador con ejemplos precargados.
"""

from __future__ import annotations

import argparse
import json
import os
import sys
import threading
import time
import webbrowser
from collections.abc import AsyncIterator
from contextlib import asynccontextmanager
from typing import Any

import uvicorn
from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client
from starlette.applications import Starlette
from starlette.requests import Request
from starlette.responses import HTMLResponse, JSONResponse
from starlette.routing import Route

from msproject_mcp import configure_stderr_logging

logger = configure_stderr_logging(logger_name="msproject_mcp.inspector")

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
}


@asynccontextmanager
async def _mcp_session(
    server_env: dict[str, str] | None = None,
) -> AsyncIterator[tuple[ClientSession, Any]]:
    env = dict(os.environ)
    if server_env:
        env.update(server_env)

    params = StdioServerParameters(
        command=sys.executable,
        args=["-m", "msproject_mcp.server"],
        env=env,
    )
    async with stdio_client(params) as (read_stream, write_stream):
        async with ClientSession(read_stream, write_stream) as session:
            init_result = await session.initialize()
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


_INSPECTOR_HTML = """<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>MSProject_Gemini_Bridge — Inspector MCP</title>
  <style>
    :root {
      --bg: #0f172a;
      --panel: #1e293b;
      --panel-alt: #0b1220;
      --border: #334155;
      --text: #e2e8f0;
      --muted: #94a3b8;
      --accent: #38bdf8;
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
      min-height: 100vh;
      display: flex;
      flex-direction: column;
    }
    header {
      padding: 14px 20px;
      border-bottom: 1px solid var(--border);
      background: var(--panel-alt);
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 12px;
    }
    header h1 {
      margin: 0;
      font-size: 1.05rem;
      font-weight: 600;
    }
    .badge {
      padding: 4px 10px;
      border-radius: 999px;
      font-size: 0.78rem;
      background: #1d4ed8;
      color: #fff;
    }
    .layout {
      display: grid;
      grid-template-columns: 290px 1fr;
      flex: 1;
      min-height: 0;
    }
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
    main {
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
    textarea {
      width: 100%;
      min-height: 150px;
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
    button.primary {
      background: #0284c7;
      color: #fff;
      border: none;
      padding: 9px 16px;
      border-radius: 6px;
      font-weight: 600;
      cursor: pointer;
    }
    button.primary:hover { background: #0369a1; }
    button.secondary {
      background: transparent;
      color: var(--text);
      border: 1px solid var(--border);
      padding: 8px 12px;
      border-radius: 6px;
      cursor: pointer;
    }
    pre {
      margin: 0;
      background: var(--panel-alt);
      border: 1px solid var(--border);
      border-radius: 6px;
      padding: 12px;
      font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
      font-size: 0.83rem;
      overflow-x: auto;
      max-height: 430px;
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
    details summary { cursor: pointer; color: var(--accent); font-size: 0.85rem; margin-bottom: 6px; }
    @media (max-width: 820px) {
      .layout { grid-template-columns: 1fr; }
      aside { border-right: none; border-bottom: 1px solid var(--border); }
    }
  </style>
</head>
<body>
  <header>
    <div>
      <h1>MSProject_Gemini_Bridge — Inspector MCP Local</h1>
    </div>
    <div style="display:flex;align-items:center;gap:10px;">
      <span id="serverBadge" class="badge">Conectando...</span>
      <button class="secondary" onclick="loadSchema()">Recargar esquema</button>
    </div>
  </header>
  <div class="layout">
    <aside>
      <h2>Herramientas (Tools)</h2>
      <div id="toolsList"></div>
      <h2>Recursos (Resources)</h2>
      <div id="resourcesList"></div>
    </aside>
    <main>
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
          <summary>Ver inputSchema / metadatos</summary>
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
    </main>
  </div>
  <script>
    let schemaData = { tools: [], resources: [], presets: {} };
    let selected = null;

    async function loadSchema() {
      const badge = document.getElementById("serverBadge");
      badge.textContent = "Conectando...";
      const res = await fetch("/api/schema");
      const data = await res.json();
      if (data.status !== "ok") {
        badge.textContent = "Error";
        document.getElementById("respOutput").textContent = JSON.stringify(data, null, 2);
        return;
      }
      schemaData = data;
      badge.textContent = `${data.server_name} (${data.tools.length} tools · ${data.resources.length} resources)`;
      renderSidebar();
      if (!selected && data.tools.length > 0) {
        selectTool(data.tools[0].name);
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

    loadSchema();
  </script>
</body>
</html>
"""


def create_inspector_app(server_env: dict[str, str] | None = None) -> Starlette:
    """Crea la aplicación ASGI del Inspector MCP conectada por ``stdio``."""

    async def index(_request: Request) -> HTMLResponse:
        return HTMLResponse(_INSPECTOR_HTML)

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
                {"status": "error", "message": str(exc)},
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
                {"status": "error", "tool": tool_name, "message": str(exc)},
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
                {"status": "error", "uri": uri, "message": str(exc)},
                status_code=500,
            )

    routes = [
        Route("/", endpoint=index, methods=["GET"]),
        Route("/api/schema", endpoint=api_schema, methods=["GET"]),
        Route("/api/call-tool", endpoint=api_call_tool, methods=["POST"]),
        Route("/api/read-resource", endpoint=api_read_resource, methods=["POST"]),
    ]
    return Starlette(routes=routes)


def main(argv: list[str] | None = None) -> None:
    """Inicia el Inspector Web MCP nativo en Python."""
    parser = argparse.ArgumentParser(
        description="Inspector Web MCP nativo para MSProject_Gemini_Bridge (sin Node.js ni uv)."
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
        help="No abre automáticamente el navegador web al arrancar.",
    )
    args = parser.parse_args(argv)

    url = f"http://{args.host}:{args.port}"
    logger.info("Iniciando Inspector MCP nativo en %s", url)

    if not args.no_browser:
        timer = threading.Timer(0.8, lambda: webbrowser.open(url))
        timer.daemon = True
        timer.start()

    app = create_inspector_app()
    uvicorn.run(app, host=args.host, port=args.port, log_level="info")


if __name__ == "__main__":
    main()
