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
        "en Excel (formualizer). Permite calcular duraciones/costes en Excel, "
        "analizar en profundidad la ruta crítica y holguras CPM (analizar_ruta_critica), "
        "obtener los equipos asociados y su desglose de tarifas/costes "
        "(consultar_equipos_y_costes), generar informes de evolución de producción "
        "mensual (Curva S con exportación a xlsx/csv/markdown), consultar carga de "
        "trabajo y sobreasignaciones de recursos, y crear tareas en MS Project. "
        "Antes de ejecutar crear_tarea_ms_project con confirmado=True, solicita "
        "primero una vista previa con confirmado=False y obtén autorización explícita "
        "del usuario."
    ),
)

_excel_engine: ExcelCalculationEngine | None = None
_excel_engine_injected: bool = False
_project_adapter: ProjectAdapterProtocol | None = None


def set_excel_engine(engine: ExcelCalculationEngine | None) -> None:
    """Inyecta o reinicia la instancia de ``ExcelCalculationEngine`` usada por el servidor."""
    global _excel_engine, _excel_engine_injected
    _excel_engine = engine
    _excel_engine_injected = engine is not None


def get_excel_engine() -> ExcelCalculationEngine:
    """Obtiene la instancia activa de ``ExcelCalculationEngine`` (carga diferida)."""
    global _excel_engine
    if _excel_engine_injected and _excel_engine is not None:
        return _excel_engine
    expected_path = ExcelCalculationEngine._resolve_workbook_path(None)
    if _excel_engine is None or _excel_engine.workbook_path != expected_path:
        _excel_engine = ExcelCalculationEngine(expected_path)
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


@mcp.tool()
def analizar_ruta_critica(
    umbral_holgura_dias: float = 5.0,
    capitulo_id: int | None = None,
    incluir_casi_criticas: bool = True,
    solo_pendientes: bool = False,
) -> dict[str, Any]:
    """Analiza en profundidad la ruta crítica, holguras, cadena conductora y línea base.

    Calcula la red CPM completa (Early/Late Start & Finish, holgura total y libre),
    combina holguras reales de MS Project cuando están disponibles, identifica tareas
    casi críticas bajo el umbral indicado, reconstruye la cadena conductora paso a paso
    siguiendo vínculos de precedencia (FS/FC, SS/CC, FF, SF/CF con retardos) y compara
    la ruta crítica actual frente a la línea base guardada.

    Args:
        umbral_holgura_dias: Umbral máximo de holgura total en días laborables (>= 0)
            para considerar una tarea no completada como casi crítica (por defecto ``5.0``).
        capitulo_id: ID numérico opcional de una tarea resumen (capítulo) o tarea para
            acotar el análisis a esa rama del cronograma.
        incluir_casi_criticas: Si es ``True``, devuelve la lista ordenada de tareas casi
            críticas con holgura <= ``umbral_holgura_dias``.
        solo_pendientes: Si es ``True``, filtra las listas devueltas para mostrar
            únicamente tareas críticas y casi críticas pendientes (``percent_complete < 100``).

    Returns:
        Diccionario JSON estructurado con métricas de red CPM, cadena crítica conductora,
        tareas críticas, tareas casi críticas y comparativa frente a línea base.
    """
    try:
        adapter = get_project_adapter()
        report = adapter.get_critical_path_analysis(
            umbral_holgura_dias=umbral_holgura_dias,
            capitulo_id=capitulo_id,
            incluir_casi_criticas=incluir_casi_criticas,
            solo_pendientes=solo_pendientes,
        )
        return report.model_dump(mode="json")
    except MSProjectAdapterError as exc:
        logger.warning("Error controlado analizando ruta crítica: %s", exc.message)
        return exc.to_error_dict()
    except Exception as exc:
        logger.exception("Error inesperado en analizar_ruta_critica")
        return {
            "status": "error",
            "error_code": "unexpected_msproject_error",
            "message": str(exc),
        }


@mcp.tool()
def generar_informe_evolucion_produccion_mensual(
    fecha_inicio: str | None = None,
    fecha_fin: str | None = None,
    capitulo_id: int | None = None,
    incluir_desglose_tareas: bool = False,
    formato_exportacion: Literal["ninguno", "xlsx", "csv", "markdown"] = "ninguno",
    ruta_archivo_salida: str | None = None,
) -> dict[str, Any]:
    """Genera el informe de evolución de producción mensual y Curva S de MS Project.

    Extrae las series temporales mensuales desde Microsoft Project (usando
    ``TimeScaleData`` vía COM cuando está disponible o prorrateo por días
    laborables) calculando producción planificada mensual y acumulada, línea base,
    producción ejecutada (Valor Ganado / EV), coste real (AC), desviaciones,
    índices SPI/CPI acumulados y horas de trabajo. Opcionalmente exporta el
    informe a ``.xlsx``, ``.csv`` o ``.md``.

    Args:
        fecha_inicio: Mes o fecha inicial del horizonte (ej. ``'2026-06'`` o ``'2026-06-01'``).
        fecha_fin: Mes o fecha final del horizonte (ej. ``'2026-12'`` o ``'2026-12-31'``).
        capitulo_id: ID de una tarea resumen (capítulo) o tarea individual para
            acotar el análisis a esa rama del cronograma.
        incluir_desglose_tareas: Si es ``True``, incluye en cada mes el detalle de
            contribución de cada tarea activa.
        formato_exportacion: Exporta opcionalmente el resultado a disco en
            ``'xlsx'``, ``'csv'`` o ``'markdown'`` (por defecto ``'ninguno'``).
        ruta_archivo_salida: Ruta destino personalizada cuando se exporta a archivo.

    Returns:
        Diccionario JSON estructurado con totales, mes pico, serie mensual Curva S
        y ruta del archivo exportado si aplica.
    """
    try:
        adapter = get_project_adapter()
        report = adapter.get_monthly_production_report(
            fecha_inicio=fecha_inicio,
            fecha_fin=fecha_fin,
            capitulo_id=capitulo_id,
            incluir_desglose_tareas=incluir_desglose_tareas,
            formato_exportacion=formato_exportacion,
            ruta_archivo_salida=ruta_archivo_salida,
        )
        return report.model_dump(mode="json")
    except MSProjectAdapterError as exc:
        logger.warning(
            "Error controlado generando informe de producción mensual: %s",
            exc.message,
        )
        return exc.to_error_dict()
    except Exception as exc:
        logger.exception("Error inesperado en generar_informe_evolucion_produccion_mensual")
        return {
            "status": "error",
            "error_code": "unexpected_msproject_error",
            "message": str(exc),
        }


@mcp.tool()
def consultar_carga_trabajo_recursos(
    tipo_recurso: Literal["trabajo", "material", "coste", "todos"] = "trabajo",
    solo_sobreasignados: bool = False,
    grupo: str | None = None,
    escala_temporal: Literal["mensual", "semanal", "ninguna"] = "mensual",
    fecha_inicio: str | None = None,
    fecha_fin: str | None = None,
) -> dict[str, Any]:
    """Consulta la carga de trabajo, capacidad disponible y sobreasignaciones de recursos.

    Inspecciona el catálogo de recursos del proyecto activo y sus asignaciones
    (protegiendo automáticamente los atributos no válidos en recursos materiales
    o de coste), calculando horas asignadas, reales, restantes, capacidad
    disponible, porcentaje de utilización, coste y evolución temporal.

    Args:
        tipo_recurso: Filtra por ``'trabajo'`` (personas/maquinaria), ``'material'``,
            ``'coste'`` o ``'todos'``.
        solo_sobreasignados: Si es ``True``, devuelve únicamente recursos con
            sobreasignación detectada.
        grupo: Nombre de grupo de recursos opcional para filtrar (insensible a
            mayúsculas y acentos).
        escala_temporal: Granularidad de la serie de ocupación: ``'mensual'``,
            ``'semanal'`` o ``'ninguna'``.
        fecha_inicio: Fecha o mes inicial opcional del análisis (``'YYYY-MM'`` o ``'YYYY-MM-DD'``).
        fecha_fin: Fecha o mes final opcional del análisis.

    Returns:
        Diccionario JSON con métricas agregadas del equipo y el detalle por recurso.
    """
    try:
        adapter = get_project_adapter()
        report = adapter.get_resource_workload(
            tipo_recurso=tipo_recurso,
            solo_sobreasignados=solo_sobreasignados,
            grupo=grupo,
            escala_temporal=escala_temporal,
            fecha_inicio=fecha_inicio,
            fecha_fin=fecha_fin,
        )
        return report.model_dump(mode="json")
    except MSProjectAdapterError as exc:
        logger.warning(
            "Error controlado consultando carga de trabajo de recursos: %s",
            exc.message,
        )
        return exc.to_error_dict()
    except Exception as exc:
        logger.exception("Error inesperado en consultar_carga_trabajo_recursos")
        return {
            "status": "error",
            "error_code": "unexpected_msproject_error",
            "message": str(exc),
        }


@mcp.tool()
def consultar_detalle_asignaciones_recurso(
    recurso_id: int | None = None,
    nombre_recurso: str | None = None,
    escala_temporal: Literal["mensual", "semanal", "diaria"] = "mensual",
    fecha_inicio: str | None = None,
    fecha_fin: str | None = None,
    solo_tareas_pendientes: bool = False,
) -> dict[str, Any]:
    """Consulta las tareas asignadas y los cuellos de botella temporales de un recurso.

    Permite localizar el recurso por ID o nombre y obtener todas sus asignaciones
    (unidades, horas planificadas/reales/restantes, coste, criticidad) junto con
    los periodos exactos donde está sobreasignado y las tareas concurrentes.

    Args:
        recurso_id: ID numérico del recurso en Microsoft Project.
        nombre_recurso: Nombre completo o fragmento único del recurso si no se
            indica ``recurso_id``.
        escala_temporal: Granularidad de análisis temporal: ``'mensual'``,
            ``'semanal'`` o ``'diaria'``.
        fecha_inicio: Fecha o mes inicial opcional para el perfil temporal.
        fecha_fin: Fecha o mes final opcional para el perfil temporal.
        solo_tareas_pendientes: Si es ``True``, devuelve únicamente asignaciones
            con trabajo restante pendiente.

    Returns:
        Diccionario JSON con el resumen del recurso, sus asignaciones y la lista
        de ``overallocated_periods`` con las tareas concurrentes en cada periodo.
    """
    try:
        adapter = get_project_adapter()
        report = adapter.get_resource_assignments_detail(
            recurso_id=recurso_id,
            nombre_recurso=nombre_recurso,
            escala_temporal=escala_temporal,
            fecha_inicio=fecha_inicio,
            fecha_fin=fecha_fin,
            solo_tareas_pendientes=solo_tareas_pendientes,
        )
        return report.model_dump(mode="json")
    except MSProjectAdapterError as exc:
        logger.warning(
            "Error controlado consultando asignaciones de recurso: %s",
            exc.message,
        )
        return exc.to_error_dict()
    except Exception as exc:
        logger.exception("Error inesperado en consultar_detalle_asignaciones_recurso")
        return {
            "status": "error",
            "error_code": "unexpected_msproject_error",
            "message": str(exc),
        }


@mcp.tool()
def consultar_equipos_y_costes(
    tarea_id: int | None = None,
    nombre_tarea: str | None = None,
    capitulo_id: int | None = None,
    solo_ruta_critica: bool = False,
    tipo_recurso: Literal["trabajo", "material", "coste", "todos"] = "todos",
    grupo: str | None = None,
    incluir_detalle_por_tarea: bool = True,
) -> dict[str, Any]:
    """Obtiene los equipos/recursos asociados a tareas y el desglose detallado de sus costes.

    Permite consultar qué equipos, operarios, maquinaria, materiales o subcontratas
    están asignados a una tarea concreta (por ID o nombre), a un capítulo, a las
    tareas de la ruta crítica o a todo el proyecto, devolviendo tarifas estándar/extra,
    coste por uso, tabla de tasas, unidades asignadas, horas y desglose económico
    (coste de equipos vs coste fijo, real, restante y línea base).

    Args:
        tarea_id: ID numérico opcional de una tarea o resumen concreto.
        nombre_tarea: Nombre completo o fragmento único de la tarea si no se
            indica ``tarea_id``.
        capitulo_id: ID de una tarea resumen (capítulo) para acotar el informe.
        solo_ruta_critica: Si es ``True``, restringe el desglose únicamente a las
            tareas pertenecientes a la ruta crítica.
        tipo_recurso: Filtra asignaciones por ``'trabajo'``, ``'material'``,
            ``'coste'`` o ``'todos'`` (por defecto ``'todos'``).
        grupo: Filtro opcional por grupo de recursos/equipos (insensible a
            mayúsculas, tildes y coincidencias parciales).
        incluir_detalle_por_tarea: Si es ``True``, incluye ``tasks_breakdown`` con
            los equipos asociados de cada tarea evaluada.

    Returns:
        Diccionario JSON con ``equipment_summary`` (ranking por equipo),
        ``cost_by_resource_type``, ``cost_by_group`` y ``tasks_breakdown``.
    """
    try:
        adapter = get_project_adapter()
        report = adapter.get_equipment_and_costs(
            tarea_id=tarea_id,
            nombre_tarea=nombre_tarea,
            capitulo_id=capitulo_id,
            solo_ruta_critica=solo_ruta_critica,
            tipo_recurso=tipo_recurso,
            grupo=grupo,
            incluir_detalle_por_tarea=incluir_detalle_por_tarea,
        )
        return report.model_dump(mode="json")
    except MSProjectAdapterError as exc:
        logger.warning("Error controlado consultando equipos y costes: %s", exc.message)
        return exc.to_error_dict()
    except Exception as exc:
        logger.exception("Error inesperado en consultar_equipos_y_costes")
        return {
            "status": "error",
            "error_code": "unexpected_msproject_error",
            "message": str(exc),
        }


@mcp.resource(
    "project://estado/resumen",
    name="Resumen Ejecutivo de Microsoft Project",
    description="Resumen ejecutivo de solo lectura del estado, avance y ruta crítica del proyecto activo.",
    mime_type="application/json",
)
def obtener_resumen_estado_proyecto() -> str:
    """Recurso MCP estático de solo lectura con el informe de estado del proyecto."""
    return _build_project_status_json()


@mcp.resource(
    "project://ruta-critica/analisis",
    name="Análisis CPM de Ruta Crítica y Holguras",
    description="Análisis detallado de ruta crítica, holgura total/libre, tareas casi críticas, cadena conductora y desviación frente a línea base.",
    mime_type="application/json",
)
def obtener_analisis_ruta_critica_recurso() -> str:
    """Recurso MCP estático de solo lectura con el análisis CPM de ruta crítica."""
    try:
        adapter = get_project_adapter()
        report = adapter.get_critical_path_analysis()
        return json.dumps(report.model_dump(mode="json"), ensure_ascii=False)
    except MSProjectAdapterError as exc:
        logger.warning("Error leyendo recurso project://ruta-critica/analisis: %s", exc.message)
        return json.dumps(exc.to_error_dict(), ensure_ascii=False)
    except Exception as exc:
        logger.exception("Error inesperado en project://ruta-critica/analisis")
        return json.dumps(
            {
                "status": "error",
                "error_code": "unexpected_msproject_error",
                "message": str(exc),
            },
            ensure_ascii=False,
        )


@mcp.resource(
    "project://produccion/mensual",
    name="Evolución de Producción Mensual",
    description="Curva S y serie mensual de producción planificada, ejecutada y coste real del proyecto activo.",
    mime_type="application/json",
)
def obtener_informe_produccion_mensual_recurso() -> str:
    """Recurso MCP de solo lectura con la evolución mensual de producción."""
    try:
        adapter = get_project_adapter()
        report = adapter.get_monthly_production_report()
        return json.dumps(report.model_dump(mode="json"), ensure_ascii=False)
    except MSProjectAdapterError as exc:
        logger.warning("Error leyendo recurso project://produccion/mensual: %s", exc.message)
        return json.dumps(exc.to_error_dict(), ensure_ascii=False)
    except Exception as exc:
        logger.exception("Error inesperado en project://produccion/mensual")
        return json.dumps(
            {
                "status": "error",
                "error_code": "unexpected_msproject_error",
                "message": str(exc),
            },
            ensure_ascii=False,
        )


@mcp.resource(
    "project://recursos/carga",
    name="Carga de Trabajo de Recursos",
    description="Resumen de ocupación, capacidad y sobreasignación de los recursos de trabajo del proyecto activo.",
    mime_type="application/json",
)
def obtener_carga_recursos_recurso() -> str:
    """Recurso MCP de solo lectura con la carga de trabajo de recursos."""
    try:
        adapter = get_project_adapter()
        report = adapter.get_resource_workload()
        return json.dumps(report.model_dump(mode="json"), ensure_ascii=False)
    except MSProjectAdapterError as exc:
        logger.warning("Error leyendo recurso project://recursos/carga: %s", exc.message)
        return json.dumps(exc.to_error_dict(), ensure_ascii=False)
    except Exception as exc:
        logger.exception("Error inesperado en project://recursos/carga")
        return json.dumps(
            {
                "status": "error",
                "error_code": "unexpected_msproject_error",
                "message": str(exc),
            },
            ensure_ascii=False,
        )


@mcp.resource(
    "project://equipos/costes",
    name="Equipos Asociados y Costes del Proyecto",
    description="Resumen de equipos, maquinaria y recursos asociados a las tareas del proyecto activo con sus tarifas y desglose de costes.",
    mime_type="application/json",
)
def obtener_equipos_y_costes_recurso() -> str:
    """Recurso MCP estático de solo lectura con equipos asociados y costes."""
    try:
        adapter = get_project_adapter()
        report = adapter.get_equipment_and_costs()
        return json.dumps(report.model_dump(mode="json"), ensure_ascii=False)
    except MSProjectAdapterError as exc:
        logger.warning("Error leyendo recurso project://equipos/costes: %s", exc.message)
        return json.dumps(exc.to_error_dict(), ensure_ascii=False)
    except Exception as exc:
        logger.exception("Error inesperado en project://equipos/costes")
        return json.dumps(
            {
                "status": "error",
                "error_code": "unexpected_msproject_error",
                "message": str(exc),
            },
            ensure_ascii=False,
        )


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
