"""Pruebas del Inspector web MCP nativo en Python (sin Node.js ni uv)."""

from __future__ import annotations

from pathlib import Path

import httpx
import pytest

from msproject_mcp.inspector import create_inspector_app


@pytest.mark.asyncio
async def test_native_inspector_serves_html_and_executes_mcp_calls(
    xlsm_path: Path,
) -> None:
    app = create_inspector_app(
        server_env={
            "MSPROJECT_EXCEL_PATH": str(xlsm_path),
            "MSPROJECT_DISABLE_COM": "1",
        }
    )
    transport = httpx.ASGITransport(app=app)
    async with httpx.AsyncClient(transport=transport, base_url="http://test") as client:
        # 1. Página HTML principal
        html_res = await client.get("/")
        assert html_res.status_code == 200
        assert "MSProject_Gemini_Bridge" in html_res.text

        # 2. Descubrimiento real de herramientas y recursos por stdio
        schema_res = await client.get("/api/schema")
        assert schema_res.status_code == 200
        schema_payload = schema_res.json()
        assert schema_payload["status"] == "ok"
        assert schema_payload["server_name"] == "MSProject_Gemini_Bridge"
        tool_names = {t["name"] for t in schema_payload["tools"]}
        assert tool_names == {
            "calcular_parametros_tarea_excel",
            "crear_tarea_ms_project",
            "generar_informe_estado_proyecto",
            "generar_informe_evolucion_produccion_mensual",
            "consultar_carga_trabajo_recursos",
            "consultar_detalle_asignaciones_recurso",
        }
        resource_uris = {r["uri"] for r in schema_payload["resources"]}
        assert {
            "project://estado/resumen",
            "project://produccion/mensual",
            "project://recursos/carga",
        }.issubset(resource_uris)

        # 3. Invocación real de calcular_parametros_tarea_excel
        calc_res = await client.post(
            "/api/call-tool",
            json={
                "name": "calcular_parametros_tarea_excel",
                "arguments": {
                    "hoja": "PBL ",
                    "parametros_entrada": {
                        "codigo": "C301c1a",
                        "rendimiento_diario": 10,
                    },
                },
            },
        )
        assert calc_res.status_code == 200
        calc_payload = calc_res.json()
        assert calc_payload["status"] == "ok"
        assert calc_payload["is_error"] is False
        assert calc_payload["output"]["duracion_dias"] == pytest.approx(13.5)
        assert calc_payload["output"]["coste"] == pytest.approx(1772.55)

        # 4. Lectura de recurso estático project://estado/resumen
        read_res = await client.post(
            "/api/read-resource",
            json={"uri": "project://estado/resumen"},
        )
        assert read_res.status_code == 200
        read_payload = read_res.json()
        assert read_payload["status"] == "ok"
        assert read_payload["output"]["status"] == "error"
        assert read_payload["output"]["error_code"] == "msproject_not_running"

        # 5. Validación de entradas inválidas en endpoints
        bad_tool = await client.post("/api/call-tool", json={"arguments": {}})
        assert bad_tool.status_code == 400
        bad_json = await client.post(
            "/api/call-tool",
            content=b"{invalid json",
            headers={"Content-Type": "application/json"},
        )
        assert bad_json.status_code == 400
