"""Servidor MCP ``MSProject_Gemini_Bridge`` basado en ``FastMCP``.

Expone herramientas para calcular duraciones/costes desde libros Excel con
``formualizer``, crear tareas en Microsoft Project con compuerta de seguridad
Human-in-the-Loop, y generar informes ejecutivos del estado del proyecto.

Regla crítica de transporte ``stdio``: nunca escribir en ``sys.stdout``; todos
los registros se envían a ``sys.stderr``.
"""

from __future__ import annotations

import argparse
import json
import os
import sys
from typing import Any, Literal

from mcp.server.fastmcp import FastMCP

from msproject_mcp import configure_stderr_logging
from msproject_mcp.excel_engine import ExcelCalculationEngine
from msproject_mcp.project_adapter import (
    DesktopCOMAdapter,
    MSProjectAdapterError,
    ProjectAdapterProtocol,
)

logger = configure_stderr_logging(logger_name="msproject_mcp.server")

mcp = FastMCP(
    "MSProject_Gemini_Bridge",
    instructions=(
        "Puente MCP entre Microsoft Project y un motor de cálculo presupuestario "
        "en Excel (formualizer). Antes de ejecutar crear_tarea_ms_project con "
        "confirmado=True, solicita primero una vista previa con confirmado=False "
        "y obtén autorización explícita del usuario."
    ),
)

_excel_engine: ExcelCalculationEngine | None = None
_project_adapter: ProjectAdapterProtocol | None = None


def set_excel_engine(engine: ExcelCalculationEngine | None) -> None:
    """Inyecta o reinicia la instancia de ``ExcelCalculationEngine`` usada por el servidor."""
    global _excel_engine
    _excel_engine = engine


def get_excel_engine() -> ExcelCalculationEngine:
    """Obtiene la instancia activa de ``ExcelCalculationEngine`` (carga diferida)."""
    global _excel_engine
    if _excel_engine is None:
        _excel_engine = ExcelCalculationEngine()
    return _excel_engine


def set_project_adapter(adapter: ProjectAdapterProtocol | None) -> None:
    """Inyecta o reinicia el adaptador de Microsoft Project (útil para tests o Fase 2 Cloud)."""
    global _project_adapter
    _project_adapter = adapter


def get_project_adapter() -> ProjectAdapterProtocol:
    """Obtiene el adaptador activo de Microsoft Project (por defecto ``DesktopCOMAdapter``)."""
    global _project_adapter
    if _project_adapter is None:
        _project_adapter = DesktopCOMAdapter()
    return _project_adapter


@mcp.tool()
def calcular_parametros_tarea_excel(
    hoja: str,
    parametros_entrada: dict[str, Any],
) -> dict[str, Any]:
    """Calcula duración en días y coste presupuestario recalculando fórmulas Excel en memoria.

    Carga la plantilla presupuestaria en ``formualizer``, aplica las mutaciones
    indicadas, ejecuta ``recalc()`` y devuelve resultados tipados capturando
    cualquier error de fórmula (como ``#DIV/0!`` o ``#VALUE!``) sin detener el
    servidor.

    Args:
        hoja: Nombre exacto o alias de la hoja Excel (ej. ``'PBL '``, ``'PBL'``,
            ``'PEM bc3 sinNegros'``, ``'PEM'``).
        parametros_entrada: Diccionario con parámetros de entrada. Admite:
            - Identificación: ``codigo`` (ej. ``'C301c1a'``, ``'01.02'``), ``fila``,
              ``capitulo`` padre o ``ocurrencia``.
            - Mutaciones presupuestarias: ``cantidad``, ``precio_unitario``,
              ``coef_costes_indirectos``.
            - Parámetros de duración: ``rendimiento_diario`` (Partidas),
              ``produccion_diaria_eur`` (Capítulos o ratio económico),
              ``num_equipos``, ``dias_laborables_mes``.
            - Modo genérico A1: ``celdas`` (o referencias A1 directas),
              ``formulas_personalizadas``, ``celda_duracion``, ``celda_coste``,
              ``celdas_salida``.

    Returns:
        Diccionario JSON con ``status`` (``'ok'`` o ``'error'``), ``duracion_dias``,
        ``coste`` (importe con Costes Indirectos cuando aplica), ``coste_pem``,
        desglose unitario y detalle de errores de fórmula si existieran.
    """
    try:
        engine = get_excel_engine()
        return engine.calcular_parametros_tarea(
            hoja=hoja,
            parametros_entrada=parametros_entrada,
        )
    except Exception as exc:
        logger.exception("Error inesperado en calcular_parametros_tarea_excel")
        return {
            "status": "error",
            "hoja": hoja,
            "error_code": "excel_engine_error",
            "message": str(exc),
        }


@mcp.tool()
def crear_tarea_ms_project(
    nombre: str,
    duracion_dias: float,
    predecesora_id: int | None = None,
    confirmado: bool = False,
    coste: float | None = None,
) -> dict[str, Any]:
    """Crea una tarea en el plan activo de Microsoft Project con barrera Human-in-the-Loop.

    Si ``confirmado`` es ``False`` (valor por defecto), NO modifica el cronograma
    de Microsoft Project y devuelve un resumen estructurado de la acción propuesta
    para que el usuario la apruebe explícitamente antes de re-invocar la
    herramienta con ``confirmado=True``.

    Args:
        nombre: Nombre descriptivo de la tarea a crear en Microsoft Project.
        duracion_dias: Duración estimada en días laborables (>= 0).
        predecesora_id: ID numérico opcional de una tarea predecesora existente
            a vincular mediante ``LinkPredecessors()``.
        confirmado: Bandera de confirmación explícita del usuario. Debe ser
            ``True`` para aplicar cambios reales en MS Project.
        coste: Coste total opcional a asignar a la tarea (p. ej. obtenido con
            ``calcular_parametros_tarea_excel``).

    Returns:
        Diccionario JSON con ``status`` igual a ``'pending_confirmation'``,
        ``'ok'`` o ``'error'``.
    """
    clean_name = nombre.strip() if isinstance(nombre, str) else ""
    if not clean_name:
        return {
            "status": "error",
            "error_code": "invalid_task_name",
            "message": "El nombre de la tarea no puede estar vacío.",
        }

    if duracion_dias < 0:
        return {
            "status": "error",
            "error_code": "invalid_duration",
            "message": f"La duración en días debe ser >= 0 (recibido: {duracion_dias}).",
        }

    if not confirmado:
        proposed_action: dict[str, Any] = {
            "operation": "create_task",
            "nombre": clean_name,
            "duracion_dias": round(float(duracion_dias), 2),
            "predecesora_id": predecesora_id,
            "coste": round(float(coste), 2) if coste is not None else None,
        }
        return {
            "status": "pending_confirmation",
            "requires_user_confirmation": True,
            "proposed_action": proposed_action,
            "message": (
                f"Confirmación requerida antes de modificar Microsoft Project: "
                f"se creará la tarea '{clean_name}' con duración de "
                f"{round(float(duracion_dias), 2)} días"
                + (f" y predecesora ID {predecesora_id}" if predecesora_id is not None else "")
                + (f" (coste: {round(float(coste), 2)} €)" if coste is not None else "")
                + "."
            ),
            "next_step": (
                "Solicita confirmación al usuario y vuelve a invocar "
                "crear_tarea_ms_project con confirmado=True."
            ),
        }

    try:
        adapter = get_project_adapter()
        result = adapter.create_task(
            nombre=clean_name,
            duracion_dias=duracion_dias,
            predecesora_id=predecesora_id,
            coste=coste,
        )
        return result.model_dump(mode="json")
    except MSProjectAdapterError as exc:
        logger.warning("Error controlado de MS Project al crear tarea: %s", exc.message)
        return exc.to_error_dict()
    except Exception as exc:
        logger.exception("Error inesperado en crear_tarea_ms_project")
        return {
            "status": "error",
            "error_code": "unexpected_msproject_error",
            "message": str(exc),
        }


def _build_project_status_json() -> str:
    """Genera el JSON ejecutivo del estado actual del proyecto activo."""
    try:
        adapter = get_project_adapter()
        report = adapter.get_project_status_summary()
        return json.dumps(report.model_dump(mode="json"), ensure_ascii=False)
    except MSProjectAdapterError as exc:
        logger.warning("Error controlado al consultar estado de MS Project: %s", exc.message)
        return json.dumps(exc.to_error_dict(), ensure_ascii=False)
    except Exception as exc:
        logger.exception("Error inesperado en generar_informe_estado_proyecto")
        return json.dumps(
            {
                "status": "error",
                "error_code": "unexpected_msproject_error",
                "message": str(exc),
            },
            ensure_ascii=False,
        )


@mcp.tool()
def generar_informe_estado_proyecto() -> str:
    """Inspecciona el proyecto activo de MS Project y devuelve métricas ejecutivas en JSON.

    Calcula localmente en Python el total de tareas no-resumen, tareas
    completadas/en curso/pendientes, porcentaje de avance ponderado, coste total
    y lista de tareas en ruta crítica sin volcar todo el cronograma al LLM.

    Returns:
        Cadena JSON compacta con el resumen ejecutivo o un objeto de error si
        Microsoft Project no está abierto o no tiene proyecto activo.
    """
    return _build_project_status_json()


@mcp.resource(
    "project://estado/resumen",
    name="Resumen Ejecutivo de Microsoft Project",
    description="Resumen ejecutivo de solo lectura del estado, avance y ruta crítica del proyecto activo.",
    mime_type="application/json",
)
def obtener_resumen_estado_proyecto() -> str:
    """Recurso MCP estático de solo lectura con el informe de estado del proyecto."""
    return _build_project_status_json()


def main(argv: list[str] | None = None) -> None:
    """Punto de entrada CLI del servidor MCP (``stdio`` por defecto, preparado para ``streamable-http``)."""
    parser = argparse.ArgumentParser(
        description="Servidor MCP MSProject_Gemini_Bridge"
    )
    default_transport = os.environ.get("MSPROJECT_MCP_TRANSPORT", "stdio")
    parser.add_argument(
        "--transport",
        choices=["stdio", "streamable-http", "sse"],
        default=default_transport,
        help="Transporte MCP a utilizar (por defecto 'stdio').",
    )
    parser.add_argument(
        "--host",
        default=os.environ.get("MSPROJECT_MCP_HOST", "127.0.0.1"),
        help="Host de escucha para transporte streamable-http/sse.",
    )
    parser.add_argument(
        "--port",
        type=int,
        default=int(os.environ.get("MSPROJECT_MCP_PORT", "8000")),
        help="Puerto de escucha para transporte streamable-http/sse.",
    )
    args = parser.parse_args(argv)

    transport: Literal["stdio", "streamable-http", "sse"] = args.transport
    if transport != "stdio":
        mcp.settings.host = args.host
        mcp.settings.port = args.port

    logger.info(
        "Iniciando servidor MCP MSProject_Gemini_Bridge con transporte=%s",
        transport,
    )
    mcp.run(transport=transport)


if __name__ == "__main__":
    main()
