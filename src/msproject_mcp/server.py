"""Servidor MCP ``MSProject_Gemini_Bridge`` basado en ``FastMCP``.

Expone herramientas para calcular duraciones/costes desde libros Excel con
``formualizer``, crear tareas en Microsoft Project con compuerta de seguridad
Human-in-the-Loop, y generar informes ejecutivos del estado del proyecto.

Regla crítica de transporte ``stdio``: nunca escribir en ``sys.stdout``; todos
los registros se envían a ``sys.stderr``.
"""

from __future__ import annotations

import argparse
import functools
import inspect
import json
import os
import time
from pathlib import Path
from typing import Any, Callable, Literal

from mcp.server.fastmcp import FastMCP

from msproject_mcp import (
    configure_stderr_logging,
    summarize_tool_args,
    summarize_tool_result,
)
from msproject_mcp.bc3_parser import buscar_en_documento_bc3, parse_bc3_file
from msproject_mcp.cbs_wbs_condenser import condensar_cbs_a_elementos_ejecucion
from msproject_mcp.diagnostics import collect_environment_diagnostics
from msproject_mcp.excel_engine import ExcelCalculationEngine
from msproject_mcp.proposal_store import ProposalStore
from msproject_mcp.project_adapter import (
    DesktopCOMAdapter,
    MSProjectAdapterError,
    ProjectAdapterProtocol,
    WbsImportNodeInput,
    normalize_link_type,
    validate_assign_equipment_request,
    validate_create_task_request,
    validate_manage_task_links_request,
    validate_update_task_progress_request,
    validate_update_task_request,
    validate_wbs_tree_import_request,
)

MAX_EXPLICIT_1TO1_PARTIDAS = 15
_REPO_ROOT = Path(__file__).resolve().parents[2]

logger = configure_stderr_logging(logger_name="msproject_mcp.server")

mcp = FastMCP(
    "MSProject_Gemini_Bridge",
    instructions=(
        "Puente MCP entre Microsoft Project y motores presupuestarios en Excel "
        "(formualizer) y FIEBDC-3 (.bc3). Regla Operativa 1: prohíbe el mapeo 1:1 "
        "masivo de partidas a Tasks.Add(); condensa siempre el presupuesto en "
        "Elementos de Ejecución mediante `condensar_elementos_ejecucion_ms_project` "
        "(por subcapítulos, lotes de subcontrata, zonificación o sistemas constructivos, "
        "calculando D(E_k) en paralelo max o serie sum con trazabilidad [CBS_TRACE]) o "
        "usa el flujo editable `proponer_elementos_ejecucion` → `consultar_propuesta_elementos` "
        "→ `editar_propuesta_elementos` → `volcar_propuesta_ms_project`, o "
        "`importar_capitulo_excel_a_ms_project` (condensado por defecto; selección "
        "acotada <= 15 partidas). Permite explorar presupuestos (`buscar_presupuesto_excel`, "
        "`analizar_archivo_bc3`, `project://presupuesto/estructura` y "
        "`project://conocimiento/cbs-wbs-evm`), calcular en memoria (`calcular_parametros_tarea_excel`), "
        "analizar ruta crítica CPM (`analizar_ruta_critica`), consultar equipos y costes "
        "(`consultar_equipos_y_costes`), generar Curvas S (`generar_informe_evolucion_produccion_mensual`), "
        "consultar carga de recursos, crear tareas/resumen/hitos, actualizar avance real, "
        "modificar atributos, gestionar vínculos FC/CC/FF/CF y asignar equipos. "
        "Antes de ejecutar cualquier mutación con confirmado=True, solicita primero una "
        "vista previa con confirmado=False y obtén autorización explícita del usuario."
    ),
)

_excel_engine: ExcelCalculationEngine | None = None
_excel_engine_injected: bool = False
_project_adapter: ProjectAdapterProtocol | None = None
_proposal_store: ProposalStore | None = None


def _trace_mcp_tool(fn: Callable[..., Any]) -> Callable[..., Any]:
    """Envuelve una herramienta MCP para registrar inicio, fin y duración en stderr.

    Nunca escribe en stdout para preservar el transporte MCP ``stdio``.
    """
    sig = inspect.signature(fn)

    def _build_args_summary(args: tuple[Any, ...], kwargs: dict[str, Any]) -> str:
        try:
            bound = sig.bind_partial(*args, **kwargs)
            return summarize_tool_args(dict(bound.arguments))
        except Exception:
            return summarize_tool_args(kwargs)

    if inspect.iscoroutinefunction(fn):

        @functools.wraps(fn)
        async def _async_wrapper(*args: Any, **kwargs: Any) -> Any:
            started = time.perf_counter()
            args_summary = _build_args_summary(args, kwargs)
            logger.info("▶ [MCP Tool] %s(%s)", fn.__name__, args_summary)
            try:
                result = await fn(*args, **kwargs)
            except Exception as exc:
                elapsed_ms = (time.perf_counter() - started) * 1000.0
                logger.error(
                    "✖ [MCP Tool] %s falló tras %.1f ms: %s",
                    fn.__name__,
                    elapsed_ms,
                    exc,
                )
                raise
            elapsed_ms = (time.perf_counter() - started) * 1000.0
            summary = summarize_tool_result(fn.__name__, result)
            logger.info(
                "✔ [MCP Tool] %s completada en %.1f ms -> %s",
                fn.__name__,
                elapsed_ms,
                summary,
            )
            return result

        return _async_wrapper

    @functools.wraps(fn)
    def _sync_wrapper(*args: Any, **kwargs: Any) -> Any:
        started = time.perf_counter()
        args_summary = _build_args_summary(args, kwargs)
        logger.info("▶ [MCP Tool] %s(%s)", fn.__name__, args_summary)
        try:
            result = fn(*args, **kwargs)
        except Exception as exc:
            elapsed_ms = (time.perf_counter() - started) * 1000.0
            logger.error(
                "✖ [MCP Tool] %s falló tras %.1f ms: %s",
                fn.__name__,
                elapsed_ms,
                exc,
            )
            raise
        elapsed_ms = (time.perf_counter() - started) * 1000.0
        summary = summarize_tool_result(fn.__name__, result)
        logger.info(
            "✔ [MCP Tool] %s completada en %.1f ms -> %s",
            fn.__name__,
            elapsed_ms,
            summary,
        )
        return result

    return _sync_wrapper


def set_excel_engine(engine: ExcelCalculationEngine | None) -> None:
    """Inyecta o reinicia la instancia de ``ExcelCalculationEngine`` usada por el servidor."""
    global _excel_engine, _excel_engine_injected
    _excel_engine = engine
    _excel_engine_injected = engine is not None


_excel_engines_by_path: dict[str, ExcelCalculationEngine] = {}


def get_excel_engine() -> ExcelCalculationEngine:
    """Obtiene la instancia activa de ``ExcelCalculationEngine`` (carga diferida)."""
    global _excel_engine
    if _excel_engine_injected and _excel_engine is not None:
        return _excel_engine
    expected_path = ExcelCalculationEngine._resolve_workbook_path(None)
    if _excel_engine is None or _excel_engine.workbook_path != expected_path:
        _excel_engine = ExcelCalculationEngine(expected_path)
    return _excel_engine


def get_excel_engine_for_path(ruta_excel: str | None) -> ExcelCalculationEngine:
    """Devuelve un ``ExcelCalculationEngine`` para ``ruta_excel`` o el libro por defecto si se omite."""
    clean = str(ruta_excel or "").strip().strip('"').strip("'")
    if not clean:
        return get_excel_engine()
    resolved = Path(clean).expanduser().resolve()
    if not resolved.is_file():
        raise FileNotFoundError(f"No existe el archivo Excel especificado: {resolved}")
    key = str(resolved)
    cached = _excel_engines_by_path.get(key)
    if cached is not None:
        st = resolved.stat()
        cached_sig = getattr(cached, "_cached_file_sig", None)
        if cached_sig == (st.st_mtime_ns, st.st_size):
            return cached
    eng = ExcelCalculationEngine(resolved)
    st = resolved.stat()
    eng._cached_file_sig = (st.st_mtime_ns, st.st_size)  # type: ignore[attr-defined]
    _excel_engines_by_path[key] = eng
    return eng


def set_proposal_store(store: ProposalStore | None) -> None:
    """Inyecta o reinicia el almacén de propuestas editables (útil para tests)."""
    global _proposal_store
    _proposal_store = store


def get_proposal_store() -> ProposalStore:
    """Obtiene el almacén activo de propuestas editables BC3/Excel → EE."""
    global _proposal_store
    if _proposal_store is None:
        _proposal_store = ProposalStore(persist_dir=_REPO_ROOT / "data" / "propuestas")
    return _proposal_store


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
@_trace_mcp_tool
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
@_trace_mcp_tool
def buscar_presupuesto_excel(
    hoja: str | None = None,
    texto: str | None = None,
    capitulo: str | None = None,
    naturaleza: Literal["todos", "capitulos", "partidas"] = "todos",
    nivel_maximo_capitulo: int | None = None,
    limite: int = 50,
) -> dict[str, Any]:
    """Explora y busca capítulos, subcapítulos o partidas en el presupuesto Excel BC3.

    Evalúa fórmulas con ``formualizer`` y devuelve el listado filtrado junto con el
    coeficiente de costes indirectos, importes PEM y totales con CI.

    Args:
        hoja: Nombre exacto o alias de hoja (ej. ``'PBL '``, ``'PBL'``, ``'PEM'``).
            Si se omite usa ``PBL `` cuando existe o la primera hoja BC3 detectada.
        texto: Subcadena de búsqueda insensible a acentos sobre código o resumen.
        capitulo: Código de capítulo o prefijo jerárquico para acotar resultados
            (ej. ``'01'``, ``'02.02'``).
        naturaleza: ``'todos'``, ``'capitulos'`` o ``'partidas'``.
        nivel_maximo_capitulo: Profundidad WBS máxima cuando se consultan capítulos.
        limite: Número máximo de elementos devueltos en ``items`` (por defecto 50).
    """
    try:
        engine = get_excel_engine()
        return engine.buscar_presupuesto(
            hoja=hoja,
            texto=texto,
            capitulo=capitulo,
            naturaleza=naturaleza,
            nivel_maximo_capitulo=nivel_maximo_capitulo,
            limite=limite,
        )
    except Exception as exc:
        logger.exception("Error inesperado en buscar_presupuesto_excel")
        return {
            "status": "error",
            "hoja": hoja,
            "error_code": "excel_engine_error",
            "message": str(exc),
        }


@mcp.tool()
@_trace_mcp_tool
def importar_capitulo_excel_a_ms_project(
    hoja: str | None = None,
    codigo_capitulo: str | None = None,
    nombre_capitulo: str | None = None,
    codigos_partidas: list[str] | None = None,
    modo_desglose: Literal["solo_capitulos", "partidas"] | None = None,
    conservar_subcapitulos: bool = True,
    incluir_hito_fin_capitulo: bool = True,
    vincular_partidas_secuencialmente: bool = True,
    tipo_vinculo: str = "FC",
    retardo_dias: float = 0.0,
    produccion_diaria_eur: float = 5000.0,
    num_equipos: float = 1.0,
    dias_laborables_mes: float = 22.0,
    duracion_minima_dias: float = 0.5,
    coef_costes_indirectos: float | None = None,
    rendimientos_por_partida: dict[str, float] | None = None,
    duraciones_fijas_por_partida: dict[str, float] | None = None,
    equipos_por_partida: dict[str, float] | None = None,
    cantidades_por_partida: dict[str, float] | None = None,
    precios_por_partida: dict[str, float] | None = None,
    nombre_resumen_personalizado: str | None = None,
    tarea_resumen_padre_id: int | None = None,
    predecesora_id: int | None = None,
    fecha_inicio: str | None = None,
    confirmado: bool = False,
) -> dict[str, Any]:
    """Puente Excel BC3 -> MS Project con condensación CBS-WBS por defecto y guarda anti-1:1.

    Aplica la **Regla Operativa 1** de ingeniería CBS–WBS: si se omite
    ``modo_desglose`` y no se indica ``codigos_partidas``, condensa el capítulo en
    subcapítulos ejecutables (``'solo_capitulos'``). Si se solicita
    ``modo_desglose='partidas'`` sobre más de ``15`` partidas individuales, bloquea
    el mapeo 1:1 masivo indicando utilizar ``condensar_elementos_ejecucion_ms_project``.

    Args:
        hoja: Nombre o alias de hoja (por defecto ``'PBL '`` / ``'PEM'``).
        codigo_capitulo: Código exacto del capítulo o subcapítulo raíz (ej. ``'01.02'``).
        nombre_capitulo: Nombre o subcadena del capítulo si no se conoce el código.
        codigos_partidas: Lista acotada de códigos de partida (<= 15) para importación selectiva.
        modo_desglose: ``'solo_capitulos'`` (por defecto al importar capítulos, condensando
            partidas por subcapítulo) o ``'partidas'`` (solo selecciones acotadas <= 15).
        conservar_subcapitulos: Si True mantiene la jerarquía intermedia de subcapítulos.
        incluir_hito_fin_capitulo: Si True añade un hito de cierre ``Hito: Fin ...``.
        vincular_partidas_secuencialmente: Si True encadena las tareas operativas en serie
            (y el hito final a la última operativa).
        tipo_vinculo: Tipo de dependencia entre tareas (``'FC'``, ``'CC'``, ``'FF'``, ``'CF'``
            o equivalentes ``'FS'``, ``'SS'``, ``'SF'``).
        retardo_dias: Retardo (>0) o adelanto (<0) en días laborables entre predecesoras.
        produccion_diaria_eur: Ratio económico por defecto (EUR/día por equipo) para capítulos
            y partidas sin rendimiento específico.
        num_equipos: Número de equipos por defecto (>= 1 salvo override por partida).
        dias_laborables_mes: Días laborables por mes para partidas medidas en ``mes``.
        duracion_minima_dias: Duración mínima en días para tareas operativas no nulas.
        coef_costes_indirectos: Sobrescribe opcionalmente el coeficiente CI de la hoja.
        rendimientos_por_partida: Mapa ``codigo_partida -> rendimiento_diario`` (cantidad/día).
        duraciones_fijas_por_partida: Mapa ``codigo_partida -> duracion_dias`` fija.
        equipos_por_partida: Mapa ``codigo_partida -> num_equipos`` específico.
        cantidades_por_partida: Mapa ``codigo_partida -> cantidad`` sobrescrita en memoria.
        precios_por_partida: Mapa ``codigo_partida -> precio_unitario`` sobrescrito en memoria.
        nombre_resumen_personalizado: Título alternativo para la tarea resumen raíz.
        tarea_resumen_padre_id: ID de tarea resumen existente en MS Project donde anidar el árbol.
        predecesora_id: ID de tarea predecesora existente en MS Project para la primera operativa.
        fecha_inicio: Fecha de inicio opcional (``YYYY-MM-DD``) aplicable a las operativas iniciales.
        confirmado: Debe ser ``False`` primero para mostrar la vista previa HITL y
            ``True`` únicamente tras aprobación explícita del usuario.
    """
    if modo_desglose is None:
        effective_modo: Literal["solo_capitulos", "partidas"] = (
            "partidas" if codigos_partidas else "solo_capitulos"
        )
    else:
        raw_mode = str(modo_desglose).strip().lower()
        if raw_mode not in ("solo_capitulos", "partidas"):
            return {
                "status": "error",
                "hoja": hoja,
                "error_code": "invalid_task_parameters",
                "message": f"modo_desglose inválido: {modo_desglose!r}. Usa 'solo_capitulos' o 'partidas'.",
            }
        effective_modo = raw_mode  # type: ignore[assignment]

    try:
        eng_link_type, spa_link_type = normalize_link_type(tipo_vinculo)
    except MSProjectAdapterError as exc:
        logger.warning(
            "Validación controlada rechazada en importar_capitulo_excel_a_ms_project: %s",
            exc.message,
        )
        return exc.to_error_dict()
    except ValueError as exc:
        return {
            "status": "error",
            "error_code": "invalid_task_parameters",
            "message": str(exc),
        }

    try:
        engine = get_excel_engine()
        plan = engine.preparar_plan_capitulo_bc3(
            hoja=hoja,
            codigo_capitulo=codigo_capitulo,
            nombre_capitulo=nombre_capitulo,
            codigos_partidas=codigos_partidas,
            modo_desglose=effective_modo,
            conservar_subcapitulos=conservar_subcapitulos,
            incluir_hito_fin_capitulo=incluir_hito_fin_capitulo,
            vincular_partidas_secuencialmente=vincular_partidas_secuencialmente,
            tipo_vinculo=eng_link_type,
            retardo_dias=retardo_dias,
            produccion_diaria_eur=produccion_diaria_eur,
            num_equipos=num_equipos,
            dias_laborables_mes=dias_laborables_mes,
            duracion_minima_dias=duracion_minima_dias,
            coef_costes_indirectos=coef_costes_indirectos,
            rendimientos_por_partida=rendimientos_por_partida,
            duraciones_fijas_por_partida=duraciones_fijas_por_partida,
            equipos_por_partida=equipos_por_partida,
            cantidades_por_partida=cantidades_por_partida,
            precios_por_partida=precios_por_partida,
            nombre_resumen_personalizado=nombre_resumen_personalizado,
        )
    except Exception as exc:
        logger.exception("Error inesperado calculando plan BC3 en importar_capitulo_excel_a_ms_project")
        return {
            "status": "error",
            "hoja": hoja,
            "error_code": "excel_bc3_error",
            "message": str(exc),
        }

    if plan.get("status") != "ok":
        error_payload = dict(plan)
        error_payload.setdefault("error_code", "excel_bc3_error")
        if "message" not in error_payload:
            error_payload["message"] = error_payload.get(
                "mensaje", "Error al preparar el plan BC3 desde Excel."
            )
        return error_payload

    total_ops_detected = int(plan.get("total_tareas_operativas") or 0)
    if effective_modo == "partidas" and total_ops_detected > MAX_EXPLICIT_1TO1_PARTIDAS:
        return {
            "status": "error",
            "hoja": plan.get("hoja"),
            "capitulo_origen_codigo": plan.get("capitulo_origen_codigo"),
            "capitulo_origen_nombre": plan.get("capitulo_origen_nombre"),
            "error_code": "cbs_1to1_mapping_blocked",
            "total_partidas_detectadas": total_ops_detected,
            "limite_seleccion_acotada": MAX_EXPLICIT_1TO1_PARTIDAS,
            "message": (
                f"Bloqueado por Regla 1 (prohibición de mapeo 1:1 masivo): el alcance "
                f"tiene {total_ops_detected} partidas (> límite acotado de {MAX_EXPLICIT_1TO1_PARTIDAS}). "
                f"Usa modo_desglose='solo_capitulos' o condensa en Elementos de Ejecución mediante "
                f"condensar_elementos_ejecucion_ms_project."
            ),
        }

    try:
        wbs_nodes = [
            WbsImportNodeInput(
                code=node.get("codigo"),
                name=node["nombre_tarea"],
                task_type=node["tipo_tarea"],
                relative_level=int(node["nivel_relativo"]),
                duration_days=node.get("duracion_dias"),
                cost=node.get("coste"),
                notes=node.get("notas"),
            )
            for node in plan.get("nodos", [])
        ]
        (
            validated_nodes,
            validated_eng_link,
            validated_spa_link,
            validated_lag,
            validated_start_date,
            validated_parent_id,
            validated_pred_id,
        ) = validate_wbs_tree_import_request(
            nodes=wbs_nodes,
            tarea_resumen_padre_id=tarea_resumen_padre_id,
            predecesora_id=predecesora_id,
            tipo_vinculo=spa_link_type,
            retardo_dias=retardo_dias,
            fecha_inicio=fecha_inicio,
        )
    except MSProjectAdapterError as exc:
        logger.warning(
            "Validación WBS rechazada en importar_capitulo_excel_a_ms_project: %s",
            exc.message,
        )
        return exc.to_error_dict()
    except ValueError as exc:
        return {
            "status": "error",
            "error_code": "invalid_task_parameters",
            "message": str(exc),
        }

    if not confirmado:
        nodos_plan = list(plan.get("nodos", []))
        preview_limit = 80
        nodos_vista_previa = nodos_plan[:preview_limit]
        vista_previa_truncada = len(nodos_plan) > preview_limit
        cap_label = (
            f"{plan.get('capitulo_origen_codigo')} {plan.get('capitulo_origen_nombre')}"
            if plan.get("capitulo_origen_codigo")
            else str(plan.get("capitulo_origen_nombre") or "Selección BC3")
        ).strip()
        extra_parts: list[str] = []
        if validated_parent_id is not None:
            extra_parts.append(f"dentro de la tarea resumen ID {validated_parent_id}")
        if validated_pred_id is not None:
            extra_parts.append(f"tras predecesora ID {validated_pred_id}")
        if validated_start_date is not None:
            extra_parts.append(f"inicio {validated_start_date}")
        extra_txt = f" ({', '.join(extra_parts)})" if extra_parts else ""

        proposed_action: dict[str, Any] = {
            "operation": "import_excel_bc3_chapter",
            "tool_name": "importar_capitulo_excel_a_ms_project",
            "hoja": plan.get("hoja"),
            "capitulo_origen_codigo": plan.get("capitulo_origen_codigo"),
            "capitulo_origen_nombre": plan.get("capitulo_origen_nombre"),
            "modo_desglose": plan.get("modo_desglose"),
            "conservar_subcapitulos": plan.get("conservar_subcapitulos"),
            "incluir_hito_fin_capitulo": incluir_hito_fin_capitulo,
            "vincular_partidas_secuencialmente": vincular_partidas_secuencialmente,
            "tipo_vinculo": validated_spa_link,
            "retardo_dias": validated_lag,
            "tarea_resumen_padre_id": validated_parent_id,
            "predecesora_id": validated_pred_id,
            "fecha_inicio": validated_start_date,
            "coef_costes_indirectos": plan.get("coef_costes_indirectos"),
            "produccion_diaria_eur_defecto": plan.get("produccion_diaria_eur_defecto"),
            "num_equipos_defecto": plan.get("num_equipos_defecto"),
            "total_nodos": plan.get("total_nodos"),
            "total_resumenes": plan.get("total_resumenes"),
            "total_tareas_operativas": plan.get("total_tareas_operativas"),
            "total_hitos": plan.get("total_hitos"),
            "coste_total_pem": plan.get("coste_total_pem"),
            "coste_total_con_ci": plan.get("coste_total_con_ci"),
            "duracion_estimada_secuencial_dias": plan.get("duracion_estimada_secuencial_dias"),
            "duracion_estimada_con_vinculo_dias": plan.get("duracion_estimada_con_vinculo_dias"),
            "nodos_vista_previa": nodos_vista_previa,
            "vista_previa_truncada": vista_previa_truncada,
            "errores_formula": plan.get("errores_formula", []),
        }
        return {
            "status": "pending_confirmation",
            "requires_user_confirmation": True,
            "proposed_action": proposed_action,
            "message": (
                f"Confirmación requerida antes de modificar Microsoft Project: se volcará "
                f"'{cap_label}' desde Excel ({plan.get('hoja')}, modo {effective_modo}) con "
                f"{plan.get('total_resumenes')} resumen(es), "
                f"{plan.get('total_tareas_operativas')} tarea(s) operativa(s) y "
                f"{plan.get('total_hitos')} hito(s); coste total con CI "
                f"{round(float(plan.get('coste_total_con_ci') or 0.0), 2)} EUR y duración "
                f"estimada {plan.get('duracion_estimada_con_vinculo_dias')} días{extra_txt}."
            ),
            "next_step": (
                "Solicita confirmación al usuario y vuelve a invocar "
                "importar_capitulo_excel_a_ms_project con confirmado=True."
            ),
        }

    try:
        adapter = get_project_adapter()
        result = adapter.import_wbs_tree(
            nodes=validated_nodes,
            tarea_resumen_padre_id=validated_parent_id,
            predecesora_id=validated_pred_id,
            vincular_secuencialmente=vincular_partidas_secuencialmente,
            tipo_vinculo=validated_spa_link,
            retardo_dias=validated_lag,
            fecha_inicio=validated_start_date,
        )
        payload = result.model_dump(mode="json")
        payload["excel_plan"] = {
            "hoja": plan.get("hoja"),
            "capitulo_origen_codigo": plan.get("capitulo_origen_codigo"),
            "capitulo_origen_nombre": plan.get("capitulo_origen_nombre"),
            "modo_desglose": plan.get("modo_desglose"),
            "conservar_subcapitulos": plan.get("conservar_subcapitulos"),
            "coef_costes_indirectos": plan.get("coef_costes_indirectos"),
            "coste_total_pem": plan.get("coste_total_pem"),
            "coste_total_con_ci": plan.get("coste_total_con_ci"),
            "duracion_estimada_secuencial_dias": plan.get("duracion_estimada_secuencial_dias"),
            "duracion_estimada_con_vinculo_dias": plan.get("duracion_estimada_con_vinculo_dias"),
            "errores_formula": plan.get("errores_formula", []),
        }
        return payload
    except MSProjectAdapterError as exc:
        logger.warning(
            "Error controlado de MS Project en importar_capitulo_excel_a_ms_project: %s",
            exc.message,
        )
        return exc.to_error_dict()
    except Exception as exc:
        logger.exception("Error inesperado en importar_capitulo_excel_a_ms_project")
        return {
            "status": "error",
            "error_code": "unexpected_msproject_error",
            "message": str(exc),
        }


@mcp.tool()
@_trace_mcp_tool
def analizar_archivo_bc3(
    ruta_bc3: str | None = None,
    texto: str | None = None,
    capitulo: str | None = None,
    naturaleza: Literal["resumen_estructura", "capitulos", "partidas", "todos"] = "resumen_estructura",
    incluir_mediciones_y_apu: bool = False,
    limite: int = 50,
) -> dict[str, Any]:
    """Lee y sintetiza localmente un archivo FIEBDC-3 (``.bc3``) en RAM sin saturar el LLM.

    Decodifica registros ``~V`` (cabecera), ``~K`` (costes indirectos e IVA), ``~C``
    (conceptos y tipos de recurso), ``~D`` (descomposición y APU), ``~M`` (mediciones con
    etiquetas de zona/fase/BIM ``OC 1/2025``), ``~T`` y ``~L`` (pliegos), autodetectando
    ``UTF-8``, ``CP850`` y ``CP1252`` y calculando importes en ``formualizer``.

    Args:
        ruta_bc3: Ruta local al fichero ``.bc3`` (opcional si ``MSPROJECT_BC3_PATH`` está definida).
        texto: Subcadena de búsqueda insensible a tildes sobre código o resumen.
        capitulo: Código de capítulo o prefijo para filtrar descendientes.
        naturaleza: ``'resumen_estructura'`` (capítulos hasta nivel 2), ``'capitulos'``,
            ``'partidas'`` o ``'todos'``.
        incluir_mediciones_y_apu: Si True adjunta descompuesto APU y líneas ``~M`` en partidas.
        limite: Número máximo de elementos devueltos en ``items`` (por defecto 50).
    """
    try:
        doc = parse_bc3_file(ruta_bc3)
        return buscar_en_documento_bc3(
            doc,
            texto=texto,
            capitulo=capitulo,
            naturaleza=naturaleza,
            incluir_mediciones_y_apu=incluir_mediciones_y_apu,
            limite=limite,
        )
    except Exception as exc:
        logger.warning("Error analizando archivo BC3: %s", exc)
        return {
            "status": "error",
            "ruta_bc3": ruta_bc3,
            "error_code": "bc3_parse_error",
            "message": str(exc),
        }


@mcp.tool()
@_trace_mcp_tool
def condensar_elementos_ejecucion_ms_project(
    hoja: str | None = None,
    ruta_bc3: str | None = None,
    codigo_capitulo: str | None = None,
    nombre_capitulo: str | None = None,
    codigos_capitulos: list[str] | None = None,
    codigos_partidas: list[str] | None = None,
    criterio_condensacion: Literal[
        "subcapitulos",
        "subcapitulos_y_lotes",
        "lotes_subcontrata",
        "zonificacion",
        "sistemas_constructivos",
        "personalizado",
    ] = "subcapitulos",
    elementos_ejecucion: list[dict[str, Any]] | None = None,
    zonas: list[dict[str, Any]] | None = None,
    relacion_interna: Literal["paralelo", "secuencial", "max", "sum"] = "paralelo",
    conservar_jerarquia_capitulos: bool = True,
    incluir_hito_fin: bool = True,
    vincular_elementos_secuencialmente: bool = True,
    tipo_vinculo: str = "FC",
    retardo_dias: float = 0.0,
    objetivo_lineas: int | None = None,
    modo_red: Literal["auto", "constructiva", "secuencial", "ninguna"] = "auto",
    incluir_hitos_por_capitulo: bool | None = None,
    decalaje_frentes_dias: float = 3.0,
    produccion_diaria_eur: float = 5000.0,
    num_equipos: float = 1.0,
    horas_jornada: float = 8.0,
    dias_laborables_mes: float = 22.0,
    duracion_minima_dias: float = 0.5,
    usar_rendimiento_apu_bc3: bool = True,
    coef_costes_indirectos: float | None = None,
    rendimientos_por_partida: dict[str, float] | None = None,
    equipos_por_partida: dict[str, float] | None = None,
    cantidades_por_partida: dict[str, float] | None = None,
    precios_por_partida: dict[str, float] | None = None,
    nombre_resumen_raiz: str | None = None,
    permitir_exceso_medicion: bool = False,
    tarea_resumen_padre_id: int | None = None,
    predecesora_id: int | None = None,
    fecha_inicio: str | None = None,
    confirmado: bool = False,
    aplicar_criterio_ingenieril: bool | None = None,
    plazo_objetivo_meses: float | None = None,
    duracion_maxima_tajo_dias: float = 44.0,
    dias_curado_hormigon: float = 7.0,
    factor_climatico_pct: float = 0.0,
    turnos_por_dia: float = 1.0,
) -> dict[str, Any]:
    """Condensa partidas CBS (Excel o ``.bc3``) en Elementos de Ejecución ($E_k$) y los vuelca en MS Project.

    Transforma cientos de partidas en paquetes de trabajo ejecutables mediante
    agregación por ``'subcapitulos'``, ``'subcapitulos_y_lotes'`` (multinivel
    calibrable con ``objetivo_lineas`` y ``modo_red='constructiva'`` para Gantt
    completos de 200+ líneas en 1 llamada), ``'lotes_subcontrata'``, ``'zonificacion'``,
    ``'sistemas_constructivos'`` o lista explícita ``elementos_ejecucion``, calcula
    $D(E_k) = \\max_i Q_i/(R_i N_i)$ (paralelo) o $\\sum_i Q_i/(R_i N_i)$ (serie) y
    BAC en memoria con ``formualizer``, bloquea mapeos 1:1 masivos e inserta
    trazabilidad ``[CBS_TRACE:{...}]`` en ``Task.Notes`` previo paso HITL.

    Criterio ingenieril (``aplicar_criterio_ingenieril``, activo por defecto con
    ``subcapitulos_y_lotes`` o ``plazo_objetivo_meses``): partidas ``ud·mes``/alquileres/
    soporte se tratan como hamacas LOE sin inflar el plazo, banco de productividad por
    oficio/unidad y cuadrillas automáticas (``duracion_maxima_tajo_dias``); con
    ``plazo_objetivo_meses`` refuerza cuadrillas críticas. Añade curado de hormigón
    (``dias_curado_hormigon``), pérdida climática (``factor_climatico_pct``), turnos
    (``turnos_por_dia``) y curva S mensual. Ver ``supuestos_ingenieriles``.
    """
    try:
        eng_link_type, spa_link_type = normalize_link_type(tipo_vinculo)
    except MSProjectAdapterError as exc:
        logger.warning(
            "Validación controlada rechazada en condensar_elementos_ejecucion_ms_project: %s",
            exc.message,
        )
        return exc.to_error_dict()
    except ValueError as exc:
        return {
            "status": "error",
            "error_code": "invalid_task_parameters",
            "message": str(exc),
        }

    try:
        excel_eng: ExcelCalculationEngine | None = None
        if not ruta_bc3:
            excel_eng = get_excel_engine()
        plan = condensar_cbs_a_elementos_ejecucion(
            excel_engine=excel_eng,
            hoja=hoja,
            ruta_bc3=ruta_bc3,
            codigo_capitulo=codigo_capitulo,
            nombre_capitulo=nombre_capitulo,
            codigos_capitulos=codigos_capitulos,
            codigos_partidas=codigos_partidas,
            criterio_condensacion=criterio_condensacion,
            elementos_ejecucion=elementos_ejecucion,
            zonas=zonas,
            relacion_interna=relacion_interna,
            conservar_jerarquia_capitulos=conservar_jerarquia_capitulos,
            incluir_hito_fin=incluir_hito_fin,
            vincular_elementos_secuencialmente=vincular_elementos_secuencialmente,
            tipo_vinculo=eng_link_type,
            retardo_dias=retardo_dias,
            objetivo_lineas=objetivo_lineas,
            modo_red=modo_red,
            incluir_hitos_por_capitulo=incluir_hitos_por_capitulo,
            decalaje_frentes_dias=decalaje_frentes_dias,
            produccion_diaria_eur=produccion_diaria_eur,
            num_equipos=num_equipos,
            horas_jornada=horas_jornada,
            dias_laborables_mes=dias_laborables_mes,
            duracion_minima_dias=duracion_minima_dias,
            usar_rendimiento_apu_bc3=usar_rendimiento_apu_bc3,
            coef_costes_indirectos=coef_costes_indirectos,
            rendimientos_por_partida=rendimientos_por_partida,
            equipos_por_partida=equipos_por_partida,
            cantidades_por_partida=cantidades_por_partida,
            precios_por_partida=precios_por_partida,
            nombre_resumen_raiz=nombre_resumen_raiz,
            permitir_exceso_medicion=permitir_exceso_medicion,
            aplicar_criterio_ingenieril=aplicar_criterio_ingenieril,
            plazo_objetivo_meses=plazo_objetivo_meses,
            duracion_maxima_tajo_dias=duracion_maxima_tajo_dias,
            dias_curado_hormigon=dias_curado_hormigon,
            factor_climatico_pct=factor_climatico_pct,
            turnos_por_dia=turnos_por_dia,
        )
    except Exception as exc:
        logger.exception("Error inesperado en condensar_elementos_ejecucion_ms_project")
        return {
            "status": "error",
            "error_code": "cbs_condensation_error",
            "message": str(exc),
        }

    if plan.get("status") != "ok":
        err_out = dict(plan)
        err_out.setdefault("error_code", "cbs_condensation_error")
        if "message" not in err_out:
            err_out["message"] = err_out.get(
                "mensaje", "Error en la condensación CBS–WBS."
            )
        return err_out

    try:
        wbs_nodes = [
            WbsImportNodeInput(
                code=node.get("code"),
                name=node["name"],
                task_type=node["task_type"],
                relative_level=int(node["relative_level"]),
                duration_days=float(node.get("duration_days") or 0.0),
                cost=node.get("cost"),
                notes=node.get("notes"),
                predecessor_codes=list(node.get("predecessor_codes") or []),
            )
            for node in plan.get("nodos_wbs", [])
        ]
        (
            validated_nodes,
            _validated_eng_link,
            validated_spa_link,
            validated_lag,
            validated_start_date,
            validated_parent_id,
            validated_pred_id,
        ) = validate_wbs_tree_import_request(
            nodes=wbs_nodes,
            tarea_resumen_padre_id=tarea_resumen_padre_id,
            predecesora_id=predecesora_id,
            tipo_vinculo=spa_link_type,
            retardo_dias=retardo_dias,
            fecha_inicio=fecha_inicio,
        )
    except MSProjectAdapterError as exc:
        logger.warning(
            "Validación WBS rechazada en condensar_elementos_ejecucion_ms_project: %s",
            exc.message,
        )
        return exc.to_error_dict()
    except ValueError as exc:
        return {
            "status": "error",
            "error_code": "invalid_task_parameters",
            "message": str(exc),
        }

    if not confirmado:
        elementos_all = list(plan.get("elementos", []))
        preview_limit = 50
        elementos_vista_previa = elementos_all[:preview_limit]
        vista_previa_truncada = len(elementos_all) > preview_limit
        proposed_action: dict[str, Any] = {
            "operation": "condense_cbs_to_wbs_elements",
            "tool_name": "condensar_elementos_ejecucion_ms_project",
            "fuente": plan.get("fuente"),
            "origen_identificador": plan.get("origen_identificador"),
            "criterio_condensacion": plan.get("criterio_condensacion"),
            "modo_red": modo_red,
            "relacion_interna_defecto": plan.get("relacion_interna_defecto"),
            "coef_costes_indirectos": plan.get("coef_costes_indirectos"),
            "total_partidas_alcance_origen": plan.get("total_partidas_alcance_origen"),
            "total_elementos_ejecucion": plan.get("total_elementos_ejecucion"),
            "ratio_condensacion": plan.get("ratio_condensacion"),
            "total_nodos_wbs": plan.get("total_nodos_wbs"),
            "total_resumenes": plan.get("total_resumenes"),
            "total_hitos": plan.get("total_hitos"),
            "coste_alcance_origen_con_ci": plan.get("coste_alcance_origen_con_ci"),
            "coste_total_pem": plan.get("coste_total_pem"),
            "bac_total_con_ci": plan.get("bac_total_con_ci"),
            "cobertura_presupuestaria_pct": plan.get("cobertura_presupuestaria_pct"),
            "duracion_estimada_red_dias": plan.get("duracion_estimada_red_dias"),
            "supuestos_ingenieriles": plan.get("supuestos_ingenieriles") or {},
            "tipo_vinculo": validated_spa_link,
            "retardo_dias": validated_lag,
            "tarea_resumen_padre_id": validated_parent_id,
            "predecesora_id": validated_pred_id,
            "fecha_inicio": validated_start_date,
            "elementos_vista_previa": elementos_vista_previa,
            "vista_previa_truncada": vista_previa_truncada,
            "errores_formula": plan.get("errores_formula", []),
        }
        return {
            "status": "pending_confirmation",
            "requires_user_confirmation": True,
            "proposed_action": proposed_action,
            "message": (
                f"Confirmación requerida antes de modificar Microsoft Project: se condensarán "
                f"{plan.get('total_partidas_alcance_origen')} partida(s) CBS en "
                f"{plan.get('total_elementos_ejecucion')} Elemento(s) de Ejecución "
                f"(ratio {plan.get('ratio_condensacion')}x, criterio '{plan.get('criterio_condensacion')}'), "
                f"BAC total {round(float(plan.get('bac_total_con_ci') or 0.0), 2)} EUR "
                f"(cobertura {plan.get('cobertura_presupuestaria_pct')}%) y duración estimada "
                f"{plan.get('duracion_estimada_red_dias')} días."
            ),
            "next_step": (
                "Solicita confirmación al usuario y vuelve a invocar "
                "condensar_elementos_ejecucion_ms_project con confirmado=True."
            ),
        }

    try:
        adapter = get_project_adapter()
        eff_vincular_seq = bool(
            vincular_elementos_secuencialmente
            and str(modo_red or "auto").strip().lower() != "ninguna"
        )
        result = adapter.import_wbs_tree(
            nodes=validated_nodes,
            tarea_resumen_padre_id=validated_parent_id,
            predecesora_id=validated_pred_id,
            vincular_secuencialmente=eff_vincular_seq,
            tipo_vinculo=validated_spa_link,
            retardo_dias=validated_lag,
            fecha_inicio=validated_start_date,
        )
        payload = result.model_dump(mode="json")
        payload["cbs_condensation_plan"] = {
            "fuente": plan.get("fuente"),
            "origen_identificador": plan.get("origen_identificador"),
            "criterio_condensacion": plan.get("criterio_condensacion"),
            "modo_red": modo_red,
            "relacion_interna_defecto": plan.get("relacion_interna_defecto"),
            "coef_costes_indirectos": plan.get("coef_costes_indirectos"),
            "total_partidas_alcance_origen": plan.get("total_partidas_alcance_origen"),
            "total_elementos_ejecucion": plan.get("total_elementos_ejecucion"),
            "ratio_condensacion": plan.get("ratio_condensacion"),
            "total_nodos_wbs": plan.get("total_nodos_wbs"),
            "total_resumenes": plan.get("total_resumenes"),
            "total_hitos": plan.get("total_hitos"),
            "coste_alcance_origen_con_ci": plan.get("coste_alcance_origen_con_ci"),
            "coste_total_pem": plan.get("coste_total_pem"),
            "bac_total_con_ci": plan.get("bac_total_con_ci"),
            "cobertura_presupuestaria_pct": plan.get("cobertura_presupuestaria_pct"),
            "duracion_estimada_red_dias": plan.get("duracion_estimada_red_dias"),
            "supuestos_ingenieriles": plan.get("supuestos_ingenieriles") or {},
        }
        return payload
    except MSProjectAdapterError as exc:
        logger.warning(
            "Error controlado de MS Project en condensar_elementos_ejecucion_ms_project: %s",
            exc.message,
        )
        return exc.to_error_dict()
    except Exception as exc:
        logger.exception("Error inesperado en condensar_elementos_ejecucion_ms_project")
        return {
            "status": "error",
            "error_code": "unexpected_msproject_error",
            "message": str(exc),
        }


@mcp.tool()
@_trace_mcp_tool
def proponer_elementos_ejecucion(
    ruta_bc3: str | None = None,
    ruta_excel: str | None = None,
    hoja: str | None = None,
    codigo_capitulo: str | None = None,
    nombre_capitulo: str | None = None,
    codigos_capitulos: list[str] | None = None,
    codigos_partidas: list[str] | None = None,
    criterio_condensacion: Literal[
        "subcapitulos",
        "subcapitulos_y_lotes",
        "lotes_subcontrata",
        "zonificacion",
        "sistemas_constructivos",
    ] = "subcapitulos_y_lotes",
    zonas: list[dict[str, Any]] | None = None,
    relacion_interna: Literal["paralelo", "secuencial", "max", "sum"] = "paralelo",
    conservar_jerarquia_capitulos: bool = True,
    incluir_hito_fin: bool = True,
    vincular_elementos_secuencialmente: bool = True,
    tipo_vinculo: str = "FC",
    retardo_dias: float = 0.0,
    objetivo_lineas: int | None = None,
    modo_red: Literal["auto", "constructiva", "secuencial", "ninguna"] = "constructiva",
    incluir_hitos_por_capitulo: bool | None = None,
    decalaje_frentes_dias: float = 3.0,
    produccion_diaria_eur: float = 5000.0,
    num_equipos: float = 1.0,
    horas_jornada: float = 8.0,
    dias_laborables_mes: float = 22.0,
    duracion_minima_dias: float = 0.5,
    usar_rendimiento_apu_bc3: bool = True,
    coef_costes_indirectos: float | None = None,
    rendimientos_por_partida: dict[str, float] | None = None,
    equipos_por_partida: dict[str, float] | None = None,
    cantidades_por_partida: dict[str, float] | None = None,
    precios_por_partida: dict[str, float] | None = None,
    nombre_resumen_raiz: str | None = None,
    permitir_exceso_medicion: bool = False,
    aplicar_criterio_ingenieril: bool | None = True,
    plazo_objetivo_meses: float | None = None,
    duracion_maxima_tajo_dias: float = 44.0,
    dias_curado_hormigon: float = 7.0,
    factor_climatico_pct: float = 0.0,
    turnos_por_dia: float = 1.0,
    banco_id: str | None = None,
) -> dict[str, Any]:
    """Importa un presupuesto ``.bc3`` o Excel y crea una propuesta editable de Elementos de Ejecución ($E_k$).

    No modifica Microsoft Project: persiste un borrador consultable y cuestionable
    identificado por ``propuesta_id`` con recálculo determinista en ``formualizer``,
    criterio ingenieril y alertas para revisión previa al volcado.

    Args:
        ruta_bc3: Ruta local al archivo FIEBDC-3 (``.bc3``).
        ruta_excel: Ruta local opcional a un libro ``.xlsx`` / ``.xlsm`` alternativo (p. ej. Presto Mediciones).
        hoja: Nombre de hoja Excel alternativa si no se usa ``ruta_bc3``.
        codigo_capitulo: Código de capítulo opcional para acotar el alcance.
        nombre_capitulo: Nombre de capítulo opcional para acotar el alcance.
        codigos_capitulos: Lista opcional de capítulos a incluir.
        codigos_partidas: Lista opcional de códigos de partida a incluir.
        criterio_condensacion: Estrategia de agrupación inicial (por defecto ``subcapitulos_y_lotes``).
        zonas: Definición opcional de zonas o fases para desdoblar partidas.
        relacion_interna: Cálculo interno ``paralelo`` (MAX) o ``secuencial`` (SUM).
        conservar_jerarquia_capitulos: Si True mantiene la jerarquía de capítulos WBS.
        incluir_hito_fin: Si True añade el hito de cierre del alcance.
        vincular_elementos_secuencialmente: Si True genera red de dependencias.
        tipo_vinculo: Tipo de vínculo por defecto (``FC``, ``CC``, ``FF``, ``CF``).
        retardo_dias: Retardo o adelanto global en días laborables.
        objetivo_lineas: Número objetivo aproximado de líneas WBS.
        modo_red: Modo de red (``constructiva``, ``secuencial``, ``auto``, ``ninguna``).
        incluir_hitos_por_capitulo: Si True añade hitos de cierre por capítulo.
        decalaje_frentes_dias: Escalonado CC entre frentes en red constructiva.
        produccion_diaria_eur: Ratio económica fallback en EUR/día.
        num_equipos: Número base de cuadrillas/equipos.
        horas_jornada: Horas laborables por día.
        dias_laborables_mes: Días laborables por mes.
        duracion_minima_dias: Duración mínima de un elemento operativo.
        usar_rendimiento_apu_bc3: Si True prioriza rendimientos APU del ``.bc3``.
        coef_costes_indirectos: Coeficiente de costes indirectos alternativo.
        rendimientos_por_partida: Mapa opcional ``codigo -> rendimiento``.
        equipos_por_partida: Mapa opcional ``codigo -> num_equipos``.
        cantidades_por_partida: Mapa opcional ``codigo -> cantidad``.
        precios_por_partida: Mapa opcional ``codigo -> precio``.
        nombre_resumen_raiz: Título personalizado de la tarea resumen raíz.
        permitir_exceso_medicion: Si True permite asignaciones >100%.
        aplicar_criterio_ingenieril: Activa hamacas LOE y banco de rendimientos.
        plazo_objetivo_meses: Plazo objetivo para refuerzo iterativo de cuadrillas.
        duracion_maxima_tajo_dias: Umbral de duración por tajo (días).
        dias_curado_hormigon: Días de curado FC+Nd en hormigón estructural.
        factor_climatico_pct: Porcentaje adicional por pérdida climática.
        turnos_por_dia: Número de turnos diarios (1 a 3).
        banco_id: Identificador opcional de banco corporativo de rendimientos, cuadrillas y tarifas.
    """
    try:
        excel_eng: ExcelCalculationEngine | None = None if ruta_bc3 else get_excel_engine_for_path(ruta_excel)
        return get_proposal_store().crear_propuesta(
            excel_engine=excel_eng,
            ruta_bc3=ruta_bc3,
            ruta_excel=ruta_excel,
            hoja=hoja,
            codigo_capitulo=codigo_capitulo,
            nombre_capitulo=nombre_capitulo,
            codigos_capitulos=codigos_capitulos,
            codigos_partidas=codigos_partidas,
            criterio_condensacion=criterio_condensacion,
            zonas=zonas,
            relacion_interna=relacion_interna,
            conservar_jerarquia_capitulos=conservar_jerarquia_capitulos,
            incluir_hito_fin=incluir_hito_fin,
            vincular_elementos_secuencialmente=vincular_elementos_secuencialmente,
            tipo_vinculo=tipo_vinculo,
            retardo_dias=retardo_dias,
            objetivo_lineas=objetivo_lineas,
            modo_red=modo_red,
            incluir_hitos_por_capitulo=incluir_hitos_por_capitulo,
            decalaje_frentes_dias=decalaje_frentes_dias,
            produccion_diaria_eur=produccion_diaria_eur,
            num_equipos=num_equipos,
            horas_jornada=horas_jornada,
            dias_laborables_mes=dias_laborables_mes,
            duracion_minima_dias=duracion_minima_dias,
            usar_rendimiento_apu_bc3=usar_rendimiento_apu_bc3,
            coef_costes_indirectos=coef_costes_indirectos,
            rendimientos_por_partida=rendimientos_por_partida,
            equipos_por_partida=equipos_por_partida,
            cantidades_por_partida=cantidades_por_partida,
            precios_por_partida=precios_por_partida,
            nombre_resumen_raiz=nombre_resumen_raiz,
            permitir_exceso_medicion=permitir_exceso_medicion,
            aplicar_criterio_ingenieril=aplicar_criterio_ingenieril,
            plazo_objetivo_meses=plazo_objetivo_meses,
            duracion_maxima_tajo_dias=duracion_maxima_tajo_dias,
            dias_curado_hormigon=dias_curado_hormigon,
            factor_climatico_pct=factor_climatico_pct,
            turnos_por_dia=turnos_por_dia,
            banco_id=banco_id,
        )
    except MSProjectAdapterError as exc:
        return exc.to_error_dict()
    except Exception as exc:
        logger.exception("Error inesperado en proponer_elementos_ejecucion")
        return {"status": "error", "error_code": "proposal_error", "message": str(exc)}


@mcp.tool()
@_trace_mcp_tool
def consultar_propuesta_elementos(
    propuesta_id: str | None = None,
    listar_propuestas: bool = False,
    codigo_elemento: str | None = None,
    capitulo: str | None = None,
    texto: str | None = None,
    solo_cuestionables: bool = False,
    solo_sin_asignar: bool = False,
    incluir_partidas: bool = False,
    offset: int = 0,
    limite: int = 50,
    comparar_con_propuesta_id: str | None = None,
    simular_riesgo: bool = False,
    fecha_inicio_referencia: str | None = None,
) -> dict[str, Any]:
    """Consulta y cuestiona una propuesta editable de Elementos de Ejecución ($E_k$).

    Devuelve el resumen paginado, alertas cuestionables, partidas sin asignar,
    una comparativa What-If entre dos propuestas, una simulación de riesgo
    Monte Carlo / Beta-PERT (P50/P80/P90 + Tornado) o el detalle completo de un EE
    con su justificación ingenieril y contrafactuales ``MAX`` vs ``SUM``.

    Args:
        propuesta_id: Identificador de la propuesta (omite para usar la activa).
        listar_propuestas: Si True lista todas las propuestas disponibles.
        codigo_elemento: Si se indica, devuelve el detalle y justificación de ese EE.
        capitulo: Filtro opcional por capítulo origen o padre.
        texto: Búsqueda insensible a tildes sobre código, nombre, lote o partidas.
        solo_cuestionables: Si True muestra solo EEs con observaciones cuestionables.
        solo_sin_asignar: Si True devuelve únicamente las partidas pendientes de asignar.
        incluir_partidas: Si True adjunta ``partidas_detalle`` en la vista de lista.
        offset: Desplazamiento de paginación.
        limite: Máximo de filas devueltas.
        comparar_con_propuesta_id: Si se indica, devuelve comparativa What-If frente a esa propuesta.
        simular_riesgo: Si True ejecuta y devuelve simulación Monte Carlo/PERT de plazo y coste.
        fecha_inicio_referencia: Fecha ISO opcional de inicio para proyectar fechas reales.
    """
    try:
        return get_proposal_store().consultar_propuesta(
            propuesta_id=propuesta_id,
            listar_propuestas=listar_propuestas,
            codigo_elemento=codigo_elemento,
            capitulo=capitulo,
            texto=texto,
            solo_cuestionables=solo_cuestionables,
            solo_sin_asignar=solo_sin_asignar,
            incluir_partidas=incluir_partidas,
            offset=offset,
            limite=limite,
            comparar_con_propuesta_id=comparar_con_propuesta_id,
            fecha_inicio_referencia=fecha_inicio_referencia,
            simular_riesgo=simular_riesgo,
        )
    except Exception as exc:
        logger.exception("Error inesperado en consultar_propuesta_elementos")
        return {"status": "error", "error_code": "proposal_error", "message": str(exc)}


@mcp.tool()
@_trace_mcp_tool
def editar_propuesta_elementos(
    propuesta_id: str | None = None,
    accion: str | None = None,
    operaciones: list[dict[str, Any]] | None = None,
    codigo_elemento: str | None = None,
    codigos_elementos: list[str] | None = None,
    nuevo_nombre: str | None = None,
    nuevo_codigo: str | None = None,
    relacion_interna: str | None = None,
    predecesoras_internas: list[str] | None = None,
    num_equipos: float | None = None,
    produccion_diaria_eur: float | None = None,
    duracion_fija_dias: float | None = None,
    limpiar_duracion_fija: bool = False,
    notas_usuario: str | None = None,
    origen_codigo_elemento: str | None = None,
    destino_codigo_elemento: str | None = None,
    codigos_partidas: list[str] | None = None,
    ordenes_partidas: list[int] | None = None,
    factor: float | None = None,
    factor_division: float | None = None,
    vinculo_division: str | None = None,
    capitulo_padre_wbs: str | None = None,
    extraer_de_existentes: bool = True,
    rendimientos_por_partida: dict[str, float] | None = None,
    equipos_por_partida: dict[str, float] | None = None,
    plazo_objetivo_meses: float | None = None,
    modo_red: str | None = None,
    aplicar_criterio_ingenieril: bool | None = None,
    dias_curado_hormigon: float | None = None,
    factor_climatico_pct: float | None = None,
    turnos_por_dia: float | None = None,
    regenerar_red: bool = False,
    calendario_config: dict[str, Any] | None = None,
    banco_id: str | None = None,
    zonas: list[dict[str, Any]] | None = None,
    retardo_dias: float | None = None,
    riesgo_config: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Edita atómicamente una propuesta de Elementos de Ejecución y recalcula con ``formualizer``.

    Soporta renombrar, modificar, mover partidas, fusionar, dividir, crear, eliminar,
    ajustar rendimientos/equipos/red, clonar escenarios What-If, configurar calendario
    laboral, configurar simulación de riesgo Monte Carlo/PERT, aplicar banco corporativo,
    zonificar por tramos y deshacer, con rollback automático ante violaciones de Regla 1 o
    sobreasignación presupuestaria (>100%).

    Args:
        propuesta_id: Identificador de la propuesta (omite para usar la activa).
        accion: Acción individual (``renombrar``, ``modificar_elemento``, ``mover_partidas``, ``fusionar``, ``dividir``, ``crear_elemento``, ``eliminar_elemento``, ``ajustar_partidas``, ``ajustar_parametros``, ``clonar``, ``configurar_calendario``, ``configurar_riesgo``, ``aplicar_banco``, ``zonificar``, ``deshacer``).
        operaciones: Lista opcional de operaciones por lote.
        codigo_elemento: Código del EE objetivo.
        codigos_elementos: Lista de códigos de EE para fusionar o eliminar.
        nuevo_nombre: Nuevo nombre del EE (o etiqueta del escenario si ``accion='clonar'``).
        nuevo_codigo: Nuevo código del EE (reescribe referencias en la red).
        relacion_interna: ``paralelo`` (MAX) o ``secuencial`` (SUM).
        predecesoras_internas: Lista de predecesoras (ej. ``['EE-01:FC', 'EE-02:CC+3d']``).
        num_equipos: Número de cuadrillas del EE (o factor multiplicador si ``accion='clonar'``).
        produccion_diaria_eur: Producción diaria EUR del EE.
        duracion_fija_dias: Fija manualmente la duración del EE en días.
        limpiar_duracion_fija: Si True elimina la duración fija manual.
        notas_usuario: Nota libre que se anexará al volcar en MS Project.
        origen_codigo_elemento: EE origen en ``mover_partidas``.
        destino_codigo_elemento: EE destino en ``mover_partidas``.
        codigos_partidas: Códigos de partida (admite ``CAP::COD`` o ``#ORDEN``).
        ordenes_partidas: Identificadores únicos ``orden_origen`` de partidas.
        factor: Fracción (0..1) a mover o asignar.
        factor_division: Fracción (0..1) enviada al segundo EE al dividir.
        vinculo_division: Vínculo entre partes al dividir o zonificar (``FC``, ``CC``, ``FF`` o ``paralelo``).
        capitulo_padre_wbs: Capítulo WBS padre opcional (o capítulo a zonificar en ``accion='zonificar'``).
        extraer_de_existentes: En ``crear_elemento``, extrae las partidas desde otros EEs.
        rendimientos_por_partida: Mapa ``codigo_o_#orden -> rendimiento``.
        equipos_por_partida: Mapa ``codigo_o_#orden -> num_equipos``.
        plazo_objetivo_meses: Nuevo plazo objetivo en meses.
        modo_red: Nuevo modo de red (``constructiva``, ``secuencial``, ``ninguna``).
        aplicar_criterio_ingenieril: Activa o desactiva el criterio ingenieril.
        dias_curado_hormigon: Días de curado de hormigón estructural.
        factor_climatico_pct: Porcentaje de pérdida climática.
        turnos_por_dia: Turnos diarios de trabajo.
        regenerar_red: Si True recalcula automáticamente todas las precedencias.
        calendario_config: Configuración de calendario laboral (``perfil``, ``jornada_verano``, ``incluir_puentes_convenio``, ``trasladar_domingos``, ``festivos_extra``).
        banco_id: Identificador del banco corporativo para ``accion='aplicar_banco'``.
        zonas: Lista de tramos/frentes ``[{'codigo': 'T1', 'nombre': 'Tramo 1', 'peso': 50}, ...]`` para ``accion='zonificar'``.
        retardo_dias: Decalaje en días entre tramos para ``accion='zonificar'``.
        riesgo_config: Configuración de simulación Monte Carlo / PERT (``perfil_incertidumbre``, ``distribucion``, ``iteraciones``, ``overrides_elementos``, etc.) para ``accion='configurar_riesgo'``.
    """
    try:
        store = get_proposal_store()
        snap = store.get_proposal_snapshot(propuesta_id)
        snap_cfg = (snap.get("config") or {}) if snap else {}
        uses_excel = bool(snap and not snap_cfg.get("ruta_bc3"))
        excel_eng: ExcelCalculationEngine | None = (
            get_excel_engine_for_path(snap_cfg.get("ruta_excel")) if uses_excel else None
        )
        return store.editar_propuesta(
            propuesta_id=propuesta_id,
            excel_engine=excel_eng,
            operaciones=operaciones,
            accion=accion,
            codigo_elemento=codigo_elemento,
            codigos_elementos=codigos_elementos,
            nuevo_nombre=nuevo_nombre,
            nuevo_codigo=nuevo_codigo,
            relacion_interna=relacion_interna,
            predecesoras_internas=predecesoras_internas,
            num_equipos=num_equipos,
            produccion_diaria_eur=produccion_diaria_eur,
            duracion_fija_dias=duracion_fija_dias,
            limpiar_duracion_fija=limpiar_duracion_fija,
            notas_usuario=notas_usuario,
            origen_codigo_elemento=origen_codigo_elemento,
            destino_codigo_elemento=destino_codigo_elemento,
            codigos_partidas=codigos_partidas,
            ordenes_partidas=ordenes_partidas,
            factor=factor,
            factor_division=factor_division,
            vinculo_division=vinculo_division,
            capitulo_padre_wbs=capitulo_padre_wbs,
            extraer_de_existentes=extraer_de_existentes,
            rendimientos_por_partida=rendimientos_por_partida,
            equipos_por_partida=equipos_por_partida,
            plazo_objetivo_meses=plazo_objetivo_meses,
            modo_red=modo_red,
            aplicar_criterio_ingenieril=aplicar_criterio_ingenieril,
            dias_curado_hormigon=dias_curado_hormigon,
            factor_climatico_pct=factor_climatico_pct,
            turnos_por_dia=turnos_por_dia,
            regenerar_red=regenerar_red,
            calendario_config=calendario_config,
            banco_id=banco_id,
            zonas=zonas,
            retardo_dias=retardo_dias,
            riesgo_config=riesgo_config,
        )
    except Exception as exc:
        logger.exception("Error inesperado en editar_propuesta_elementos")
        return {"status": "error", "error_code": "proposal_error", "message": str(exc)}


@mcp.tool()
@_trace_mcp_tool
def volcar_propuesta_ms_project(
    propuesta_id: str | None = None,
    tarea_resumen_padre_id: int | None = None,
    predecesora_id: int | None = None,
    tipo_vinculo: str = "FC",
    retardo_dias: float = 0.0,
    fecha_inicio: str | None = None,
    permitir_cobertura_parcial: bool = True,
    asignar_recursos: bool = True,
    modo_recursos: Literal["auto", "banco_cuadrillas", "apu_bc3"] | None = None,
    modo_coste_recursos: Literal["conciliar_bac", "solo_horas", "coste_recursos"] | None = None,
    actualizar_tarifas_existentes: bool = True,
    confirmado: bool = False,
) -> dict[str, Any]:
    """Vuelca una propuesta revisada de Elementos de Ejecución en Microsoft Project (HITL).

    Con ``confirmado=False`` devuelve vista previa sin modificar el archivo ``.mpp``.
    Solo con ``confirmado=True`` inserta jerarquía WBS, vínculos, recursos/cuadrillas
    (desde APU ``.bc3`` o banco ingenieril), conciliación de costes y ``[CBS_TRACE]``.

    Args:
        propuesta_id: Identificador de la propuesta (omite para usar la activa).
        tarea_resumen_padre_id: ID opcional de tarea resumen padre en MS Project.
        predecesora_id: ID opcional de tarea predecesora del bloque completo.
        tipo_vinculo: Tipo de vínculo (``FC``, ``CC``, ``FF``, ``CF``).
        retardo_dias: Retardo o adelanto global en días laborables.
        fecha_inicio: Fecha ISO opcional de arranque del bloque.
        permitir_cobertura_parcial: Si False bloquea el volcado si cobertura < 99.95%.
        asignar_recursos: Si True crea y asigna automáticamente recursos, maquinaria y cuadrillas.
        modo_recursos: Fuente de recursos (``auto``, ``banco_cuadrillas`` o ``apu_bc3``).
        modo_coste_recursos: Conciliación económica (``conciliar_bac``, ``solo_horas`` o ``coste_recursos``).
        actualizar_tarifas_existentes: Si True actualiza tarifas de recursos ya existentes en el catálogo.
        confirmado: False para vista previa HITL; True para volcar en MS Project.
    """
    store = get_proposal_store()
    prop = store.get_proposal_snapshot(propuesta_id)
    if prop is None:
        return {
            "status": "error",
            "error_code": "proposal_not_found",
            "message": (
                f"No existe la propuesta {propuesta_id!r}."
                if propuesta_id
                else "No hay ninguna propuesta activa. Usa primero proponer_elementos_ejecucion."
            ),
        }

    plan = prop.get("plan") or {}
    cfg = prop.get("config") or {}
    coverage = float(plan.get("cobertura_presupuestaria_pct") or 0.0)
    if not permitir_cobertura_parcial and coverage < 99.95:
        return {
            "status": "error",
            "error_code": "incomplete_budget_coverage",
            "message": (
                f"Volcado bloqueado: cobertura presupuestaria {coverage:.2f}% (< 99.95%). "
                "Reasigna las partidas pendientes o usa permitir_cobertura_parcial=True."
            ),
        }

    pid = prop["propuesta_id"]
    ver = prop.get("version", 1)
    try:
        _eng_link, spa_link = normalize_link_type(tipo_vinculo)
        raw_nodes, res_summary = store.prepare_wbs_nodes_for_dump(
            propuesta_id=pid,
            asignar_recursos=bool(asignar_recursos),
            modo_recursos=modo_recursos,
            modo_coste_recursos=modo_coste_recursos,
        )
        eff_cost_mode: Literal["conciliar_bac", "solo_horas", "coste_recursos"] = (
            res_summary["modo_coste_recursos"]
            if res_summary is not None
            else (modo_coste_recursos or "conciliar_bac")
        )
        (
            validated_nodes,
            _validated_eng_link,
            validated_spa_link,
            validated_lag,
            validated_start_date,
            validated_parent_id,
            validated_pred_id,
        ) = validate_wbs_tree_import_request(
            nodes=raw_nodes,
            tarea_resumen_padre_id=tarea_resumen_padre_id,
            predecesora_id=predecesora_id,
            tipo_vinculo=spa_link,
            retardo_dias=retardo_dias,
            fecha_inicio=fecha_inicio,
        )
    except MSProjectAdapterError as exc:
        return exc.to_error_dict()
    except ValueError as exc:
        return {
            "status": "error",
            "error_code": "invalid_task_parameters",
            "message": str(exc),
        }

    if not confirmado:
        elementos_all = list(plan.get("elementos", []))
        cov_warn = (
            f" AVISO: cobertura parcial ({coverage:.2f}%)."
            if coverage < 99.95
            else ""
        )
        res_msg = ""
        if res_summary is not None:
            over_n = int(res_summary.get("sobreasignados_count") or 0)
            over_txt = f" | ⚠️ {over_n} sobreasignado(s)" if over_n else ""
            res_msg = (
                f" Recursos: {res_summary.get('total_recursos_activos', 0)} activo(s), "
                f"{res_summary.get('total_asignaciones', 0)} asignación(es), "
                f"{res_summary.get('total_horas_trabajo', 0)} h, "
                f"modo coste={eff_cost_mode}{over_txt}."
            )
        proposed_action: dict[str, Any] = {
            "operation": "dump_editable_proposal_to_ms_project",
            "tool_name": "volcar_propuesta_ms_project",
            "propuesta_id": pid,
            "version": ver,
            "fuente": plan.get("fuente"),
            "origen_identificador": plan.get("origen_identificador"),
            "criterio_condensacion": cfg.get("criterio_condensacion"),
            "modo_red": cfg.get("modo_red"),
            "total_partidas_alcance_origen": plan.get("total_partidas_alcance_origen"),
            "total_elementos_ejecucion": plan.get("total_elementos_ejecucion"),
            "ratio_condensacion": plan.get("ratio_condensacion"),
            "total_nodos_wbs": plan.get("total_nodos_wbs"),
            "total_resumenes": plan.get("total_resumenes"),
            "total_hitos": plan.get("total_hitos"),
            "bac_total_con_ci": plan.get("bac_total_con_ci"),
            "cobertura_presupuestaria_pct": coverage,
            "duracion_estimada_red_dias": plan.get("duracion_estimada_red_dias"),
            "tipo_vinculo": validated_spa_link,
            "retardo_dias": validated_lag,
            "tarea_resumen_padre_id": validated_parent_id,
            "predecesora_id": validated_pred_id,
            "fecha_inicio": validated_start_date,
            "asignar_recursos": bool(asignar_recursos),
            "resumen_recursos": res_summary,
            "elementos_vista_previa": elementos_all[:50],
            "vista_previa_truncada": len(elementos_all) > 50,
        }
        if coverage < 99.95:
            proposed_action["aviso_cobertura"] = (
                f"Cobertura parcial ({coverage:.2f}%): existen partidas sin asignar."
            )
        return {
            "status": "pending_confirmation",
            "requires_user_confirmation": True,
            "proposed_action": proposed_action,
            "message": (
                f"Confirmación requerida antes de modificar Microsoft Project: se volcará la "
                f"propuesta {pid} (v{ver}) con {plan.get('total_elementos_ejecucion')} Elemento(s) de "
                f"Ejecución ({plan.get('total_partidas_alcance_origen')} partidas, ratio "
                f"{plan.get('ratio_condensacion')}x), BAC {round(float(plan.get('bac_total_con_ci') or 0.0), 2)} EUR "
                f"(cobertura {coverage}%) y duración estimada {plan.get('duracion_estimada_red_dias')} días."
                f"{cov_warn}{res_msg}"
            ),
            "next_step": (
                "Solicita confirmación al usuario y vuelve a invocar "
                "volcar_propuesta_ms_project con confirmado=True."
            ),
        }

    try:
        adapter = get_project_adapter()
        eff_vincular_seq = bool(
            cfg.get("vincular_elementos_secuencialmente", True)
            and str(cfg.get("modo_red") or "auto").strip().lower() != "ninguna"
        )
        result = adapter.import_wbs_tree(
            nodes=validated_nodes,
            tarea_resumen_padre_id=validated_parent_id,
            predecesora_id=validated_pred_id,
            vincular_secuencialmente=eff_vincular_seq,
            tipo_vinculo=validated_spa_link,
            retardo_dias=validated_lag,
            fecha_inicio=validated_start_date,
            modo_coste_recursos=eff_cost_mode,
            actualizar_tarifa_si_existe=bool(actualizar_tarifas_existentes),
        )
        payload = result.model_dump(mode="json")
        meta = {
            "propuesta_id": pid,
            "version": ver,
            "fuente": plan.get("fuente"),
            "origen_identificador": plan.get("origen_identificador"),
            "criterio_condensacion": cfg.get("criterio_condensacion"),
            "modo_red": cfg.get("modo_red"),
            "total_partidas_alcance_origen": plan.get("total_partidas_alcance_origen"),
            "total_elementos_ejecucion": plan.get("total_elementos_ejecucion"),
            "ratio_condensacion": plan.get("ratio_condensacion"),
            "bac_total_con_ci": plan.get("bac_total_con_ci"),
            "cobertura_presupuestaria_pct": coverage,
            "duracion_estimada_red_dias": plan.get("duracion_estimada_red_dias"),
        }
        payload["cbs_condensation_plan"] = meta
        payload["propuesta_volcada"] = meta
        if res_summary is not None:
            payload["resumen_recursos_previstos"] = res_summary
        store.record_dump_result(
            pid,
            {
                "root_task_id": payload.get("root_task_id"),
                "operational_tasks_created": payload.get("operational_tasks_created"),
                "summary_tasks_created": payload.get("summary_tasks_created"),
                "milestones_created": payload.get("milestones_created"),
                "resources_created": payload.get("resources_created", 0),
                "assignments_created": payload.get("assignments_created", 0),
                "overallocated_resources": payload.get("overallocated_resources") or [],
            },
        )
        return payload
    except MSProjectAdapterError as exc:
        logger.warning("Error controlado de MS Project en volcar_propuesta_ms_project: %s", exc.message)
        return exc.to_error_dict()
    except Exception as exc:
        logger.exception("Error inesperado en volcar_propuesta_ms_project")
        return {
            "status": "error",
            "error_code": "unexpected_msproject_error",
            "message": str(exc),
        }


@mcp.tool()
@_trace_mcp_tool
def planificar_recursos_propuesta(
    propuesta_id: str | None = None,
    accion: Literal[
        "consultar",
        "configurar",
        "ajustar_capacidad_al_pico",
        "nivelar_sobreasignaciones",
        "simular_rcpsp",
        "nivelar_rcpsp",
    ] = "consultar",
    modo_recursos: Literal["auto", "banco_cuadrillas", "apu_bc3"] | None = None,
    modo_coste_recursos: Literal["conciliar_bac", "solo_horas", "coste_recursos"] | None = None,
    incluir_mano_obra: bool | None = None,
    incluir_maquinaria: bool | None = None,
    incluir_materiales_apu: bool | None = None,
    factor_tarifa: float | None = None,
    overrides_recursos: dict[str, dict[str, Any]] | None = None,
    regla_prioridad: Literal[
        "auto_optima",
        "holgura_minima",
        "fin_temprano",
        "mayor_trabajo",
        "mayor_bac",
        "orden_edt",
    ] = "auto_optima",
    esquema_sgs: Literal["auto", "serial", "paralelo"] = "auto",
    ajustar_cuadrillas_a_capacidad: bool = True,
    excluir_recursos_loe: bool = True,
) -> dict[str, Any]:
    """Planifica recursos, tarifas y sobreasignaciones (incluyendo nivelación RCPSP) antes del volcado.

    Extrae mano de obra, maquinaria y materiales opcionales del APU ``.bc3`` o sintetiza
    cuadrillas del banco ingenieril, detecta picos concurrentes y permite nivelar en 1 clic
    (ingenuo o RCPSP con tope duro de capacidad multi-cuadrilla y 5 reglas heurísticas).

    Args:
        propuesta_id: Identificador de la propuesta (omite para usar la activa).
        accion: ``consultar``, ``configurar``, ``ajustar_capacidad_al_pico``, ``nivelar_sobreasignaciones``, ``simular_rcpsp`` o ``nivelar_rcpsp``.
        modo_recursos: Origen de recursos (``auto``, ``banco_cuadrillas`` o ``apu_bc3``).
        modo_coste_recursos: Conciliación frente al BAC (``conciliar_bac``, ``solo_horas`` o ``coste_recursos``).
        incluir_mano_obra: Si True incluye cuadrillas / mano de obra en la asignación.
        incluir_maquinaria: Si True incluye maquinaria / equipos en la asignación.
        incluir_materiales_apu: Si True añade los principales materiales APU del ``.bc3`` como recursos Material.
        factor_tarifa: Multiplicador global sobre las tarifas base (por defecto 1.0).
        overrides_recursos: Mapa ``res_key -> {tarifa_estandar, tarifa_horas_extra, coste_por_uso, unidades_maximas, activo}``.
        regla_prioridad: Regla RCPSP (``auto_optima``, ``holgura_minima``, ``fin_temprano``, ``mayor_trabajo``, ``mayor_bac``, ``orden_edt``).
        esquema_sgs: Esquema de generación de cronograma RCPSP (``auto``, ``serial`` SSGS o ``paralelo`` PSGS).
        ajustar_cuadrillas_a_capacidad: Si True ajusta elementos individuales cuya demanda supera ``unidades_maximas``.
        excluir_recursos_loe: Si True evita serializar hamacas transversales ``Soporte LOE``.

    Returns:
        Diccionario JSON con ``resumen``, ``catalogo_recursos``, ``sobreasignaciones``,
        ``asignaciones_por_elemento``, ``nivelacion_rcpsp`` (en acciones RCPSP) y ``puede_deshacer``.
    """
    try:
        store = get_proposal_store()
        excel_eng: ExcelCalculationEngine | None = None
        if str(accion or "").strip().lower() in (
            "nivelar_sobreasignaciones",
            "simular_rcpsp",
            "nivelar_rcpsp",
        ):
            snap = store.get_proposal_snapshot(propuesta_id)
            snap_cfg = (snap.get("config") or {}) if snap else {}
            if snap and not snap_cfg.get("ruta_bc3"):
                excel_eng = get_excel_engine_for_path(snap_cfg.get("ruta_excel"))
        return store.planificar_recursos(
            propuesta_id=propuesta_id,
            accion=accion,
            modo_recursos=modo_recursos,
            modo_coste_recursos=modo_coste_recursos,
            incluir_mano_obra=incluir_mano_obra,
            incluir_maquinaria=incluir_maquinaria,
            incluir_materiales_apu=incluir_materiales_apu,
            factor_tarifa=factor_tarifa,
            overrides_recursos=overrides_recursos,
            regla_prioridad=regla_prioridad,
            esquema_sgs=esquema_sgs,
            ajustar_cuadrillas_a_capacidad=ajustar_cuadrillas_a_capacidad,
            excluir_recursos_loe=excluir_recursos_loe,
            excel_engine=excel_eng,
        )
    except Exception as exc:
        logger.exception("Error inesperado en planificar_recursos_propuesta")
        return {
            "status": "error",
            "error_code": "proposal_resources_error",
            "message": str(exc),
        }


@mcp.tool()
@_trace_mcp_tool
def auditar_propuesta_elementos(
    propuesta_id: str | None = None,
    duracion_maxima_dias: float | None = None,
    holgura_maxima_dias: float = 44.0,
    simular_monte_carlo: bool = False,
    iteraciones_mc: int = 2000,
    perfil_incertidumbre: str | None = None,
    fecha_inicio_referencia: str | None = None,
) -> dict[str, Any]:
    """Audita una propuesta editable BC3/Excel → EE antes de volcarla a Microsoft Project.

    Ejecuta evaluación DCMA-14, pase CPM de holguras, reglas constructivas, cobertura
    presupuestaria y genera sugerencias deterministas aplicables en 1 clic. Opcionalmente
    ejecuta simulación cuantitativa de riesgo Monte Carlo / Beta-PERT.

    Args:
        propuesta_id: Identificador de la propuesta (omite para usar la activa).
        duracion_maxima_dias: Umbral máximo de duración por tajo en días laborables (DCMA-08).
        holgura_maxima_dias: Umbral máximo de holgura total en días laborables (DCMA-06).
        simular_monte_carlo: Si True ejecuta y adjunta ``simulacion_monte_carlo`` (P50/P80/P90 y Tornado).
        iteraciones_mc: Número de iteraciones Monte Carlo (100..15000).
        perfil_incertidumbre: Perfil opcional (``bajo``, ``medio``, ``alto``, ``personalizado``).
        fecha_inicio_referencia: Fecha ISO opcional de inicio para proyectar fechas P50/P80/P90.

    Returns:
        Diccionario JSON con ``indice_calidad_global``, ``calificacion``,
        ``indicadores_dcma``, ``hallazgos_ingenieriles``, ``cpm_resumen`` y
        ``sugerencias_aplicables`` listas para ``editar_propuesta_elementos``.
    """
    try:
        return get_proposal_store().auditar_propuesta(
            propuesta_id=propuesta_id,
            duracion_maxima_dias=duracion_maxima_dias,
            holgura_maxima_dias=holgura_maxima_dias,
            simular_monte_carlo=simular_monte_carlo,
            iteraciones_mc=iteraciones_mc,
            perfil_incertidumbre=perfil_incertidumbre,
            fecha_inicio_referencia=fecha_inicio_referencia,
        )
    except Exception as exc:
        logger.exception("Error inesperado en auditar_propuesta_elementos")
        return {
            "status": "error",
            "error_code": "proposal_audit_error",
            "message": str(exc),
        }


@mcp.tool()
@_trace_mcp_tool
def diagnosticar_entorno_ms_project() -> dict[str, Any]:
    """Diagnostica de forma pasiva la conexión COM, Gemini API, Excel, .bc3 y entorno Python.

    No abre instancias ocultas de Microsoft Project ni modifica archivos del usuario;
    detecta conflictos de privilegios Windows (``0x80080005``) y sugiere remedios.

    Returns:
        Diccionario JSON con ``estado_global`` (``ok``/``warn``/``error``),
        ``resumen`` y la lista detallada de ``checks`` con soluciones accionables.
    """
    try:
        return collect_environment_diagnostics(
            project_adapter=_project_adapter,
            dotenv_path=_REPO_ROOT / ".env",
            bc3_upload_dir=_REPO_ROOT / "data" / "bc3_imports",
            proposals_dir=_REPO_ROOT / "data" / "propuestas",
        )
    except Exception as exc:
        logger.exception("Error inesperado en diagnosticar_entorno_ms_project")
        return {
            "status": "error",
            "error_code": "diagnostics_error",
            "message": str(exc),
        }


def _build_confirmation_message(validated: Any) -> str:
    """Construye un mensaje legible para la compuerta Human-in-the-Loop."""
    suffix = ""
    if validated.tarea_resumen_padre_id is not None:
        suffix += f" dentro de la tarea resumen ID {validated.tarea_resumen_padre_id}"
    if validated.predecesora_id is not None:
        suffix += f" con predecesora ID {validated.predecesora_id}"
    if validated.fecha_inicio is not None:
        suffix += f" (inicio: {validated.fecha_inicio})"
    if validated.coste is not None:
        suffix += f" (coste: {round(float(validated.coste), 2)} €)"

    if validated.effective_type == "hito":
        return (
            f"Confirmación requerida antes de modificar Microsoft Project: "
            f"se creará el hito '{validated.nombre}' (duración 0 días){suffix}."
        )

    if validated.effective_type == "resumen":
        details: list[str] = []
        if validated.subtasks:
            n_milestones = sum(1 for st in validated.subtasks if st.tipo_tarea == "hito")
            n_normal = len(validated.subtasks) - n_milestones
            sub_parts: list[str] = []
            if n_normal:
                sub_parts.append(f"{n_normal} subtarea(s)")
            if n_milestones:
                sub_parts.append(f"{n_milestones} hito(s)")
            details.append(" + ".join(sub_parts))
        if validated.existing_ids:
            details.append(
                f"agrupando tareas existentes IDs {validated.existing_ids}"
            )
        detail_text = f" ({'; '.join(details)})" if details else " (sin subtareas iniciales)"
        return (
            f"Confirmación requerida antes de modificar Microsoft Project: "
            f"se creará la tarea resumen '{validated.nombre}'{detail_text}{suffix}."
        )

    return (
        f"Confirmación requerida antes de modificar Microsoft Project: "
        f"se creará la tarea '{validated.nombre}' con duración de "
        f"{round(float(validated.effective_duration_days), 2)} días{suffix}."
    )


def _handle_create_task_tool(
    *,
    tool_name: str,
    nombre: str,
    duracion_dias: float | None = None,
    predecesora_id: int | None = None,
    confirmado: bool = False,
    coste: float | None = None,
    tipo_tarea: Literal["normal", "resumen", "hito"] = "normal",
    tarea_resumen_padre_id: int | None = None,
    subtareas: list[dict[str, Any]] | None = None,
    subtareas_existentes_ids: list[int] | None = None,
    fecha_inicio: str | None = None,
    notas: str | None = None,
) -> dict[str, Any]:
    """Valida y ejecuta (o solicita confirmación HITL) la creación de tareas/hitos/resúmenes."""
    try:
        validated = validate_create_task_request(
            nombre=nombre,
            duracion_dias=duracion_dias,
            predecesora_id=predecesora_id,
            coste=coste,
            tipo_tarea=tipo_tarea,
            tarea_resumen_padre_id=tarea_resumen_padre_id,
            subtareas=subtareas,
            subtareas_existentes_ids=subtareas_existentes_ids,
            fecha_inicio=fecha_inicio,
            notas=notas,
        )
    except MSProjectAdapterError as exc:
        logger.warning("Validación controlada rechazada en %s: %s", tool_name, exc.message)
        return exc.to_error_dict()
    except ValueError as exc:
        return {
            "status": "error",
            "error_code": "invalid_task_parameters",
            "message": str(exc),
        }

    if not confirmado:
        operation_map = {
            "normal": "create_task",
            "resumen": "create_summary_task",
            "hito": "create_milestone",
        }
        proposed_dur: float | None = None
        if validated.has_explicit_duration or validated.effective_type == "hito":
            proposed_dur = round(float(validated.effective_duration_days), 2)

        proposed_action: dict[str, Any] = {
            "operation": operation_map[validated.effective_type],
            "tool_name": tool_name,
            "nombre": validated.nombre,
            "tipo_tarea": validated.effective_type,
            "is_summary": validated.effective_type == "resumen",
            "is_milestone": validated.effective_type == "hito",
            "duracion_dias": proposed_dur,
            "predecesora_id": validated.predecesora_id,
            "coste": (
                round(float(validated.coste), 2)
                if validated.coste is not None
                else None
            ),
            "tarea_resumen_padre_id": validated.tarea_resumen_padre_id,
            "subtareas": [st.model_dump(mode="json") for st in validated.subtasks],
            "subtareas_existentes_ids": list(validated.existing_ids),
            "fecha_inicio": validated.fecha_inicio,
            "notas": validated.notas,
        }
        return {
            "status": "pending_confirmation",
            "requires_user_confirmation": True,
            "proposed_action": proposed_action,
            "message": _build_confirmation_message(validated),
            "next_step": (
                f"Solicita confirmación al usuario y vuelve a invocar "
                f"{tool_name} con confirmado=True."
            ),
        }

    try:
        adapter = get_project_adapter()
        result = adapter.create_task(
            nombre=validated.nombre,
            duracion_dias=(
                validated.effective_duration_days
                if validated.has_explicit_duration or validated.effective_type == "hito"
                else None
            ),
            predecesora_id=validated.predecesora_id,
            coste=validated.coste,
            tipo_tarea=validated.effective_type,
            tarea_resumen_padre_id=validated.tarea_resumen_padre_id,
            subtareas=validated.subtasks or None,
            subtareas_existentes_ids=validated.existing_ids or None,
            fecha_inicio=validated.fecha_inicio,
            notas=validated.notas,
        )
        return result.model_dump(mode="json")
    except MSProjectAdapterError as exc:
        logger.warning("Error controlado de MS Project en %s: %s", tool_name, exc.message)
        return exc.to_error_dict()
    except Exception as exc:
        logger.exception("Error inesperado en %s", tool_name)
        return {
            "status": "error",
            "error_code": "unexpected_msproject_error",
            "message": str(exc),
        }


@mcp.tool()
@_trace_mcp_tool
def crear_tarea_ms_project(
    nombre: str,
    duracion_dias: float | None = None,
    predecesora_id: int | None = None,
    confirmado: bool = False,
    coste: float | None = None,
    tipo_tarea: Literal["normal", "resumen", "hito"] = "normal",
    tarea_resumen_padre_id: int | None = None,
    subtareas: list[dict[str, Any]] | None = None,
    subtareas_existentes_ids: list[int] | None = None,
    fecha_inicio: str | None = None,
    notas: str | None = None,
) -> dict[str, Any]:
    """Crea una tarea normal, tarea resumen o hito en Microsoft Project con barrera Human-in-the-Loop.

    Si ``confirmado`` es ``False`` (valor por defecto), NO modifica el cronograma
    de Microsoft Project y devuelve un resumen estructurado de la acción propuesta
    para que el usuario la apruebe explícitamente antes de re-invocar la
    herramienta con ``confirmado=True``.

    Args:
        nombre: Nombre descriptivo de la tarea, tarea resumen o hito.
        duracion_dias: Duración estimada en días laborables (>= 0). Obligatoria para
            tareas normales salvo que se indique ``tipo_tarea='hito'`` (fija ``0``)
            o ``tipo_tarea='resumen'`` (la calcula MS Project según subtareas).
        predecesora_id: ID numérico opcional de una tarea predecesora existente
            a vincular mediante ``LinkPredecessors()``.
        confirmado: Bandera de confirmación explícita del usuario. Debe ser
            ``True`` para aplicar cambios reales en MS Project.
        coste: Coste total opcional a asignar a la tarea (p. ej. obtenido con
            ``calcular_parametros_tarea_excel``).
        tipo_tarea: Tipo de elemento a crear: ``'normal'``, ``'resumen'`` o ``'hito'``.
        tarea_resumen_padre_id: ID opcional de una tarea resumen padre donde
            anidar este elemento con ``OutlineLevel = parent.OutlineLevel + 1``.
        subtareas: Lista opcional de diccionarios con subtareas nuevas a crear
            bajo una tarea resumen (cada elemento acepta ``nombre``,
            ``tipo_tarea`` ``'normal'|'hito'``, ``duracion_dias``,
            ``predecesora_id``, ``vincular_con_anterior``, ``coste``,
            ``fecha_inicio`` y ``notas``).
        subtareas_existentes_ids: Lista opcional de IDs consecutivos de tareas
            ya existentes para agruparlas bajo la nueva tarea resumen.
        fecha_inicio: Fecha ISO opcional (``YYYY-MM-DD``) de inicio/fecha del hito.
        notas: Notas o comentarios opcionales a guardar en ``Task.Notes``.

    Returns:
        Diccionario JSON con ``status`` igual a ``'pending_confirmation'``,
        ``'ok'`` o ``'error'``.
    """
    return _handle_create_task_tool(
        tool_name="crear_tarea_ms_project",
        nombre=nombre,
        duracion_dias=duracion_dias,
        predecesora_id=predecesora_id,
        confirmado=confirmado,
        coste=coste,
        tipo_tarea=tipo_tarea,
        tarea_resumen_padre_id=tarea_resumen_padre_id,
        subtareas=subtareas,
        subtareas_existentes_ids=subtareas_existentes_ids,
        fecha_inicio=fecha_inicio,
        notas=notas,
    )


@mcp.tool()
@_trace_mcp_tool
def crear_hito_ms_project(
    nombre: str,
    fecha: str | None = None,
    predecesora_id: int | None = None,
    tarea_resumen_padre_id: int | None = None,
    confirmado: bool = False,
    coste: float | None = None,
    notas: str | None = None,
) -> dict[str, Any]:
    """Crea un hito (``Milestone=True``, duración ``0d``) en Microsoft Project con barrera Human-in-the-Loop.

    Si ``confirmado`` es ``False`` (valor por defecto), NO modifica el cronograma
    y devuelve un resumen estructurado pendiente de aprobación explícita.

    Args:
        nombre: Nombre descriptivo del hito (p. ej. ``'Hito: Fin de Estructura'``).
        fecha: Fecha objetivo opcional en formato ISO ``YYYY-MM-DD``.
        predecesora_id: ID opcional de la tarea predecesora que dispara el hito.
        tarea_resumen_padre_id: ID opcional de la tarea resumen o capítulo padre
            dentro del cual se insertará el hito.
        confirmado: Bandera de confirmación explícita del usuario (``True`` para aplicar).
        coste: Coste fijo opcional asociado al hito (p. ej. pago por hito contractual).
        notas: Notas o descripción opcional para el campo ``Notes`` del hito.

    Returns:
        Diccionario JSON con ``status`` igual a ``'pending_confirmation'``,
        ``'ok'`` o ``'error'``.
    """
    return _handle_create_task_tool(
        tool_name="crear_hito_ms_project",
        nombre=nombre,
        duracion_dias=0.0,
        predecesora_id=predecesora_id,
        confirmado=confirmado,
        coste=coste,
        tipo_tarea="hito",
        tarea_resumen_padre_id=tarea_resumen_padre_id,
        fecha_inicio=fecha,
        notas=notas,
    )


@mcp.tool()
@_trace_mcp_tool
def crear_tarea_resumen_ms_project(
    nombre: str,
    subtareas: list[dict[str, Any]] | None = None,
    subtareas_existentes_ids: list[int] | None = None,
    tarea_resumen_padre_id: int | None = None,
    predecesora_id: int | None = None,
    confirmado: bool = False,
    fecha_inicio: str | None = None,
    notas: str | None = None,
) -> dict[str, Any]:
    """Crea una tarea resumen (capítulo WBS) con subtareas nuevas o agrupando existentes.

    MS Project promociona automáticamente a tarea resumen todo elemento que
    tenga hijas con ``OutlineLevel = parent.OutlineLevel + 1`` (nunca escribe
    la propiedad de solo lectura ``Task.Summary``). Protegida con barrera
    Human-in-the-Loop (``confirmado=False`` por defecto).

    Args:
        nombre: Nombre del capítulo o tarea resumen a crear.
        subtareas: Lista opcional de diccionarios de subtareas nuevas (normales o
            hitos) a crear bajo este resumen. Cada elemento acepta:
            ``nombre`` (str), ``tipo_tarea`` (``'normal'`` o ``'hito'``),
            ``duracion_dias`` (float), ``predecesora_id`` (int),
            ``vincular_con_anterior`` (bool), ``coste`` (float),
            ``fecha_inicio`` (str ``YYYY-MM-DD``) y ``notas`` (str).
        subtareas_existentes_ids: Lista opcional de IDs consecutivos de tareas
            existentes (del mismo nivel jerárquico) para agruparlas bajo el nuevo
            resumen indentando su ``OutlineLevel``.
        tarea_resumen_padre_id: ID opcional de una tarea resumen superior para
            anidar este nuevo capítulo como subcapítulo.
        predecesora_id: ID opcional de predecesora a vincular a la tarea resumen.
        confirmado: Bandera de confirmación explícita del usuario (``True`` para aplicar).
        fecha_inicio: Fecha ISO opcional (``YYYY-MM-DD``) de inicio.
        notas: Notas o descripción opcional para ``Task.Notes``.

    Returns:
        Diccionario JSON con ``status`` igual a ``'pending_confirmation'``,
        ``'ok'`` o ``'error'``.
    """
    return _handle_create_task_tool(
        tool_name="crear_tarea_resumen_ms_project",
        nombre=nombre,
        duracion_dias=None,
        predecesora_id=predecesora_id,
        confirmado=confirmado,
        coste=None,
        tipo_tarea="resumen",
        tarea_resumen_padre_id=tarea_resumen_padre_id,
        subtareas=subtareas,
        subtareas_existentes_ids=subtareas_existentes_ids,
        fecha_inicio=fecha_inicio,
        notas=notas,
    )


@mcp.tool()
@_trace_mcp_tool
def actualizar_avance_tareas_ms_project(
    tarea_id: int | None = None,
    nombre_tarea: str | None = None,
    porcentaje_completado: float | None = None,
    inicio_real: str | None = None,
    fin_real: str | None = None,
    duracion_restante_dias: float | None = None,
    coste_real: float | None = None,
    actualizaciones: list[dict[str, Any]] | None = None,
    aplicar_a_subtareas_si_resumen: bool = True,
    confirmado: bool = False,
) -> dict[str, Any]:
    """Actualiza el avance real (``% completado``, fechas reales, duración restante, coste real).

    Admite actualizar una sola tarea (por ``tarea_id`` o ``nombre_tarea``) o un
    lote completo en ``actualizaciones``. Si se apunta a una tarea resumen y
    ``aplicar_a_subtareas_si_resumen=True``, expande el avance porcentual/fechas
    a sus subtareas operativas. Protegida con Human-in-the-Loop (``confirmado=False``).

    Args:
        tarea_id: ID numérico de la tarea a actualizar.
        nombre_tarea: Nombre exacto o parcial de la tarea a buscar si no se pasa ID.
        porcentaje_completado: Nuevo porcentaje completado entre ``0`` y ``100``.
        inicio_real: Fecha real de inicio ISO (``YYYY-MM-DD``).
        fin_real: Fecha real de fin ISO (``YYYY-MM-DD``). Implica ``100%`` si no se pasa porcentaje.
        duracion_restante_dias: Días laborables restantes (>= 0).
        coste_real: Coste real acumulado en EUR (>= 0).
        actualizaciones: Lista opcional de diccionarios para actualizar varias tareas a la vez
            (cada item acepta ``tarea_id``, ``nombre_tarea``, ``porcentaje_completado``,
            ``inicio_real``, ``fin_real``, ``duracion_restante_dias`` y ``coste_real``).
        aplicar_a_subtareas_si_resumen: Si ``True``, propaga avance de capítulo resumen a sus hojas.
        confirmado: Bandera HITL (``False`` devuelve vista previa sin tocar MS Project).

    Returns:
        Diccionario JSON con ``status`` igual a ``'pending_confirmation'``,
        ``'ok'`` o ``'error'``.
    """
    try:
        validated = validate_update_task_progress_request(
            tarea_id=tarea_id,
            nombre_tarea=nombre_tarea,
            porcentaje_completado=porcentaje_completado,
            inicio_real=inicio_real,
            fin_real=fin_real,
            duracion_restante_dias=duracion_restante_dias,
            coste_real=coste_real,
            actualizaciones=actualizaciones,
        )
    except MSProjectAdapterError as exc:
        logger.warning(
            "Validación rechazada en actualizar_avance_tareas_ms_project: %s",
            exc.message,
        )
        return exc.to_error_dict()
    except Exception as exc:
        return {
            "status": "error",
            "error_code": "invalid_progress_parameters",
            "message": str(exc),
        }

    if not confirmado:
        return {
            "status": "pending_confirmation",
            "requires_user_confirmation": True,
            "proposed_action": {
                "operation": "update_task_progress",
                "tool_name": "actualizar_avance_tareas_ms_project",
                "actualizaciones": [item.model_dump(mode="json") for item in validated],
                "aplicar_a_subtareas_si_resumen": bool(aplicar_a_subtareas_si_resumen),
            },
            "message": (
                f"Confirmación requerida antes de modificar Microsoft Project: "
                f"se registrará avance real en {len(validated)} entrada(s) de tarea."
            ),
            "next_step": (
                "Solicita confirmación al usuario y vuelve a invocar "
                "actualizar_avance_tareas_ms_project con confirmado=True."
            ),
        }

    try:
        adapter = get_project_adapter()
        result = adapter.update_task_progress(
            actualizaciones=validated,
            aplicar_a_subtareas_si_resumen=aplicar_a_subtareas_si_resumen,
        )
        return result.model_dump(mode="json")
    except MSProjectAdapterError as exc:
        logger.warning(
            "Error controlado en actualizar_avance_tareas_ms_project: %s",
            exc.message,
        )
        return exc.to_error_dict()
    except Exception as exc:
        logger.exception("Error inesperado en actualizar_avance_tareas_ms_project")
        return {
            "status": "error",
            "error_code": "unexpected_msproject_error",
            "message": str(exc),
        }


@mcp.tool()
@_trace_mcp_tool
def modificar_tarea_ms_project(
    tarea_id: int | None = None,
    nombre_tarea: str | None = None,
    nuevo_nombre: str | None = None,
    duracion_dias: float | None = None,
    convertir_en_hito: bool | None = None,
    fecha_inicio: str | None = None,
    fecha_fin: str | None = None,
    coste: float | None = None,
    coste_fijo: float | None = None,
    notas: str | None = None,
    modo_notas: Literal["reemplazar", "anadir"] = "reemplazar",
    confirmado: bool = False,
) -> dict[str, Any]:
    """Modifica atributos de una tarea existente en Microsoft Project con barrera Human-in-the-Loop.

    Permite cambiar nombre, duración, fechas, coste, coste fijo, notas (reemplazar
    o añadir línea) o convertir la tarea en hito. Respeta que duración y coste
    de tareas resumen se calculan automáticamente.

    Args:
        tarea_id: ID numérico de la tarea a modificar.
        nombre_tarea: Nombre exacto o parcial de la tarea si no se pasa ``tarea_id``.
        nuevo_nombre: Nuevo título opcional para la tarea.
        duracion_dias: Nueva duración estimada en días laborables (>= 0).
        convertir_en_hito: Si ``True``, marca ``Milestone=True`` (y duración ``0d`` si no se indica);
            si ``False``, la devuelve a tarea normal.
        fecha_inicio: Nueva fecha de inicio ISO (``YYYY-MM-DD``).
        fecha_fin: Nueva fecha de fin ISO (``YYYY-MM-DD``).
        coste: Nuevo coste total en EUR (>= 0).
        coste_fijo: Nuevo coste fijo en EUR (>= 0).
        notas: Texto de notas a guardar en ``Task.Notes``.
        modo_notas: ``'reemplazar'`` (defecto) o ``'anadir'`` tras salto de línea.
        confirmado: Bandera HITL (``False`` por defecto no modifica MS Project).

    Returns:
        Diccionario JSON con ``status`` igual a ``'pending_confirmation'``,
        ``'ok'`` o ``'error'``.
    """
    try:
        validated = validate_update_task_request(
            tarea_id=tarea_id,
            nombre_tarea=nombre_tarea,
            nuevo_nombre=nuevo_nombre,
            duracion_dias=duracion_dias,
            convertir_en_hito=convertir_en_hito,
            fecha_inicio=fecha_inicio,
            fecha_fin=fecha_fin,
            coste=coste,
            coste_fijo=coste_fijo,
            notas=notas,
            modo_notas=modo_notas,
        )
    except MSProjectAdapterError as exc:
        logger.warning("Validación rechazada en modificar_tarea_ms_project: %s", exc.message)
        return exc.to_error_dict()
    except Exception as exc:
        return {
            "status": "error",
            "error_code": "invalid_task_update_parameters",
            "message": str(exc),
        }

    if not confirmado:
        target_desc = (
            f"ID {validated.tarea_id}"
            if validated.tarea_id is not None
            else f"'{validated.nombre_tarea}'"
        )
        return {
            "status": "pending_confirmation",
            "requires_user_confirmation": True,
            "proposed_action": {
                "operation": "update_task",
                "tool_name": "modificar_tarea_ms_project",
                **validated.model_dump(mode="json"),
            },
            "message": (
                f"Confirmación requerida antes de modificar Microsoft Project: "
                f"se actualizarán atributos de la tarea {target_desc}."
            ),
            "next_step": (
                "Solicita confirmación al usuario y vuelve a invocar "
                "modificar_tarea_ms_project con confirmado=True."
            ),
        }

    try:
        adapter = get_project_adapter()
        result = adapter.update_task(
            tarea_id=validated.tarea_id,
            nombre_tarea=validated.nombre_tarea,
            nuevo_nombre=validated.nuevo_nombre,
            duracion_dias=validated.duracion_dias,
            convertir_en_hito=validated.convertir_en_hito,
            fecha_inicio=validated.fecha_inicio,
            fecha_fin=validated.fecha_fin,
            coste=validated.coste,
            coste_fijo=validated.coste_fijo,
            notas=validated.notas,
            modo_notas=validated.modo_notas,
        )
        return result.model_dump(mode="json")
    except MSProjectAdapterError as exc:
        logger.warning("Error controlado en modificar_tarea_ms_project: %s", exc.message)
        return exc.to_error_dict()
    except Exception as exc:
        logger.exception("Error inesperado en modificar_tarea_ms_project")
        return {
            "status": "error",
            "error_code": "unexpected_msproject_error",
            "message": str(exc),
        }


@mcp.tool()
@_trace_mcp_tool
def vincular_tareas_ms_project(
    predecesora_id: int | None = None,
    sucesora_id: int | None = None,
    tipo_vinculo: str = "FC",
    retardo_dias: float = 0.0,
    accion: Literal["vincular", "eliminar"] = "vincular",
    vinculos: list[dict[str, Any]] | None = None,
    reemplazar_predecesoras_existentes: bool = False,
    confirmado: bool = False,
) -> dict[str, Any]:
    """Crea, actualiza o elimina dependencias avanzadas (``FC``, ``CC``, ``FF``, ``CF``) y lags.

    Soporta tipos en español o inglés (``FC``/``FS``, ``CC``/``SS``, ``FF``,
    ``CF``/``SF``) y retardos positivos (solapes de espera) o negativos (adelantos).
    Si ya existe el vínculo entre el par ``(predecesora, sucesora)`` lo actualiza
    sin duplicarlo. Protegida con Human-in-the-Loop (``confirmado=False``).

    Args:
        predecesora_id: ID numérico de la tarea predecesora.
        sucesora_id: ID numérico de la tarea sucesora.
        tipo_vinculo: Tipo de dependencia (``'FC'``/``'FS'``, ``'CC'``/``'SS'``,
            ``'FF'``, ``'CF'``/``'SF'``).
        retardo_dias: Retardo en días laborables (> 0) o adelanto (< 0).
        accion: ``'vincular'`` (crea o actualiza) o ``'eliminar'``.
        vinculos: Lista opcional por lote con diccionarios ``{predecesora_id,
            sucesora_id, tipo_vinculo, retardo_dias, accion}``.
        reemplazar_predecesoras_existentes: Si ``True``, elimina antes las
            predecesoras actuales de las tareas sucesoras afectadas.
        confirmado: Bandera HITL (``False`` por defecto no modifica MS Project).

    Returns:
        Diccionario JSON con ``status`` igual a ``'pending_confirmation'``,
        ``'ok'`` o ``'error'``.
    """
    try:
        links, replace_existing = validate_manage_task_links_request(
            predecesora_id=predecesora_id,
            sucesora_id=sucesora_id,
            tipo_vinculo=tipo_vinculo,
            retardo_dias=retardo_dias,
            accion=accion,
            vinculos=vinculos,
            reemplazar_predecesoras_existentes=reemplazar_predecesoras_existentes,
        )
    except MSProjectAdapterError as exc:
        logger.warning("Validación rechazada en vincular_tareas_ms_project: %s", exc.message)
        return exc.to_error_dict()
    except Exception as exc:
        return {
            "status": "error",
            "error_code": "invalid_task_links_parameters",
            "message": str(exc),
        }

    if not confirmado:
        return {
            "status": "pending_confirmation",
            "requires_user_confirmation": True,
            "proposed_action": {
                "operation": "manage_task_links",
                "tool_name": "vincular_tareas_ms_project",
                "vinculos": [lk.model_dump(mode="json") for lk in links],
                "reemplazar_predecesoras_existentes": replace_existing,
            },
            "message": (
                f"Confirmación requerida antes de modificar Microsoft Project: "
                f"se procesarán {len(links)} operación(es) de vínculo entre tareas."
            ),
            "next_step": (
                "Solicita confirmación al usuario y vuelve a invocar "
                "vincular_tareas_ms_project con confirmado=True."
            ),
        }

    try:
        adapter = get_project_adapter()
        result = adapter.manage_task_links(
            vinculos=links,
            reemplazar_predecesoras_existentes=replace_existing,
        )
        return result.model_dump(mode="json")
    except MSProjectAdapterError as exc:
        logger.warning("Error controlado en vincular_tareas_ms_project: %s", exc.message)
        return exc.to_error_dict()
    except Exception as exc:
        logger.exception("Error inesperado en vincular_tareas_ms_project")
        return {
            "status": "error",
            "error_code": "unexpected_msproject_error",
            "message": str(exc),
        }


@mcp.tool()
@_trace_mcp_tool
def asignar_equipos_ms_project(
    tarea_id: int | None = None,
    nombre_tarea: str | None = None,
    tareas_ids: list[int] | None = None,
    recurso_id: int | None = None,
    nombre_recurso: str | None = None,
    tipo_recurso: Literal["trabajo", "material", "coste"] = "trabajo",
    unidades: float = 1.0,
    grupo: str | None = None,
    etiqueta_material: str | None = None,
    tarifa_estandar: float | None = None,
    tarifa_horas_extra: float | None = None,
    coste_por_uso: float | None = None,
    unidades_maximas: float | None = None,
    coste_asignacion: float | None = None,
    equipos: list[dict[str, Any]] | None = None,
    crear_si_no_existe: bool = True,
    actualizar_tarifa_si_existe: bool = False,
    modo_si_ya_asignado: Literal["actualizar", "omitir", "error"] = "actualizar",
    confirmado: bool = False,
) -> dict[str, Any]:
    """Da de alta equipos/recursos en catálogo (si faltan) y los asigna a tareas con HITL.

    Soporta recursos de **Trabajo** (personal/maquinaria con ``unidades``,
    ``tarifa_estandar``, ``unidades_maximas``), **Material** (consumibles con
    ``etiqueta_material`` y tarifa) y **Coste** (partidas/subcontratas con
    ``coste_asignacion``), evitando errores COM 1101 por propiedades incompatibles.

    Args:
        tarea_id: ID de la tarea operativa destino.
        nombre_tarea: Nombre exacto o parcial de la tarea si no se pasa ``tarea_id``.
        tareas_ids: Lista opcional de IDs de múltiples tareas destino. (Si no se indica
            ninguna tarea, solo registra/actualiza el equipo en el catálogo de recursos).
        recurso_id: ID de un recurso existente en ``ActiveProject.Resources``.
        nombre_recurso: Nombre del equipo/recurso a buscar o crear.
        tipo_recurso: ``'trabajo'``, ``'material'`` o ``'coste'``.
        unidades: Unidades asignadas (p. ej. ``1.0`` = 100%, ``2.0`` = 2 equipos, o
            cantidad en recursos Material).
        grupo: Grupo o cuadrilla (p. ej. ``'Maquinaria'``, ``'Estructuras'``).
        etiqueta_material: Unidad de medida para recursos Material (``'m³'``, ``'kg'``, etc.).
        tarifa_estandar: Tarifa estándar (EUR/h o EUR/ud) para Trabajo/Material.
        tarifa_horas_extra: Tarifa de horas extra (solo Trabajo).
        coste_por_uso: Coste fijo por uso para Trabajo/Material.
        unidades_maximas: Capacidad máxima disponible en proyecto (solo Trabajo).
        coste_asignacion: Coste específico de la asignación (obligatorio/útil en Coste).
        equipos: Lista opcional por lote con diccionarios de múltiples equipos a asignar.
        crear_si_no_existe: Si ``True``, crea en ``Resources`` los recursos que no existan.
        actualizar_tarifa_si_existe: Si ``True``, actualiza grupo/tarifas de recursos existentes.
        modo_si_ya_asignado: Comportamiento si ya existe asignación en la tarea:
            ``'actualizar'`` (defecto), ``'omitir'`` o ``'error'``.
        confirmado: Bandera HITL (``False`` por defecto no modifica MS Project).

    Returns:
        Diccionario JSON con ``status`` igual a ``'pending_confirmation'``,
        ``'ok'`` o ``'error'``.
    """
    try:
        validated = validate_assign_equipment_request(
            tarea_id=tarea_id,
            nombre_tarea=nombre_tarea,
            tareas_ids=tareas_ids,
            recurso_id=recurso_id,
            nombre_recurso=nombre_recurso,
            tipo_recurso=tipo_recurso,
            unidades=unidades,
            grupo=grupo,
            etiqueta_material=etiqueta_material,
            tarifa_estandar=tarifa_estandar,
            tarifa_horas_extra=tarifa_horas_extra,
            coste_por_uso=coste_por_uso,
            unidades_maximas=unidades_maximas,
            coste_asignacion=coste_asignacion,
            equipos=equipos,
            crear_si_no_existe=crear_si_no_existe,
            actualizar_tarifa_si_existe=actualizar_tarifa_si_existe,
            modo_si_ya_asignado=modo_si_ya_asignado,
        )
    except MSProjectAdapterError as exc:
        logger.warning("Validación rechazada en asignar_equipos_ms_project: %s", exc.message)
        return exc.to_error_dict()
    except Exception as exc:
        return {
            "status": "error",
            "error_code": "invalid_equipment_parameters",
            "message": str(exc),
        }

    if not confirmado:
        eq_names = [
            e.nombre_recurso or f"ID {e.recurso_id}" for e in validated.equipos
        ]
        target_count = len(validated.tareas_ids) or (1 if validated.nombre_tarea else 0)
        scope_msg = (
            f"en {target_count} tarea(s)"
            if target_count > 0
            else "en el catálogo de recursos"
        )
        return {
            "status": "pending_confirmation",
            "requires_user_confirmation": True,
            "proposed_action": {
                "operation": "assign_equipment",
                "tool_name": "asignar_equipos_ms_project",
                **validated.model_dump(mode="json"),
            },
            "message": (
                f"Confirmación requerida antes de modificar Microsoft Project: "
                f"se gestionarán {len(validated.equipos)} equipo(s)/recurso(s) "
                f"({', '.join(eq_names)}) {scope_msg}."
            ),
            "next_step": (
                "Solicita confirmación al usuario y vuelve a invocar "
                "asignar_equipos_ms_project con confirmado=True."
            ),
        }

    try:
        adapter = get_project_adapter()
        result = adapter.assign_equipment_to_tasks(
            nombre_tarea=validated.nombre_tarea if not validated.tareas_ids else None,
            tareas_ids=validated.tareas_ids or None,
            equipos=validated.equipos,
            crear_si_no_existe=validated.crear_si_no_existe,
            actualizar_tarifa_si_existe=validated.actualizar_tarifa_si_existe,
            modo_si_ya_asignado=validated.modo_si_ya_asignado,
        )
        return result.model_dump(mode="json")
    except MSProjectAdapterError as exc:
        logger.warning("Error controlado en asignar_equipos_ms_project: %s", exc.message)
        return exc.to_error_dict()
    except Exception as exc:
        logger.exception("Error inesperado en asignar_equipos_ms_project")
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
@_trace_mcp_tool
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
@_trace_mcp_tool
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
@_trace_mcp_tool
def auditar_calidad_cronograma_ms_project(
    capitulo_id: int | None = None,
    duracion_maxima_dias: float = 44.0,
    holgura_maxima_dias: float = 44.0,
    incluir_reglas_constructivas: bool = True,
    limite_ejemplos_por_hallazgo: int = 10,
) -> dict[str, Any]:
    """Audita la calidad del cronograma (DCMA 14-Point + coherencia constructiva).

    Calcula en Python: lógica faltante, leads/lags, tipos de vínculo, restricciones duras,
    holguras y duraciones altas, cobertura de recursos/línea base/``[CBS_TRACE]`` y reglas
    de ingeniería (secuencia tecnológica invertida, curado de hormigón, LOE en ruta crítica,
    concentración del flujo de caja). Solo lectura.

    Args:
        capitulo_id: ID de tarea resumen para acotar la auditoría.
        duracion_maxima_dias: Umbral de duración alta (excluye LOE).
        holgura_maxima_dias: Umbral de holgura total alta.
        incluir_reglas_constructivas: Activa las reglas de coherencia constructiva.
        limite_ejemplos_por_hallazgo: Máximo de ejemplos por indicador/hallazgo.

    Returns:
        JSON con ``indice_calidad_global`` (0-100), ``calificacion``, indicadores DCMA y hallazgos.
    """
    try:
        adapter = get_project_adapter()
        report = adapter.audit_schedule_quality(
            capitulo_id=capitulo_id,
            duracion_maxima_dias=duracion_maxima_dias,
            holgura_maxima_dias=holgura_maxima_dias,
            incluir_reglas_constructivas=incluir_reglas_constructivas,
            limite_ejemplos=limite_ejemplos_por_hallazgo,
        )
        return report.model_dump(mode="json")
    except MSProjectAdapterError as exc:
        logger.warning("Error controlado auditando calidad del cronograma: %s", exc.message)
        return exc.to_error_dict()
    except Exception as exc:
        logger.exception("Error inesperado en auditar_calidad_cronograma_ms_project")
        return {
            "status": "error",
            "error_code": "unexpected_msproject_error",
            "message": str(exc),
        }


@mcp.tool()
@_trace_mcp_tool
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
@_trace_mcp_tool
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
@_trace_mcp_tool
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
@_trace_mcp_tool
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


@mcp.resource(
    "project://presupuesto/estructura",
    name="estructura_presupuesto_excel_bc3",
    description="Estructura jerárquica de capítulos y subcapítulos del presupuesto Excel BC3 activo con importes PEM y con Costes Indirectos.",
    mime_type="application/json",
)
def obtener_estructura_presupuesto_recurso() -> str:
    """Recurso MCP estático de solo lectura con el índice de capítulos BC3 del libro Excel."""
    try:
        engine = get_excel_engine()
        data = engine.buscar_presupuesto(
            naturaleza="capitulos",
            nivel_maximo_capitulo=3,
            limite=200,
        )
        return json.dumps(data, ensure_ascii=False)
    except Exception as exc:
        logger.exception("Error inesperado en project://presupuesto/estructura")
        return json.dumps(
            {
                "status": "error",
                "error_code": "excel_engine_error",
                "message": str(exc),
            },
            ensure_ascii=False,
        )


@mcp.resource(
    "project://conocimiento/cbs-wbs-evm",
    name="base_conocimiento_cbs_wbs_bc3_evm",
    description="Base de Conocimiento de Dominio: integración CBS-WBS, Elementos de Ejecución D(E_k), estándar FIEBDC-3 (.bc3), control EVM y las 5 Reglas Operativas del servidor MCP.",
    mime_type="application/json",
)
def obtener_base_conocimiento_cbs_wbs_recurso() -> str:
    """Recurso MCP estático con la metodología CBS-WBS, FIEBDC-3, EVM y reglas operativas."""
    knowledge = {
        "status": "ok",
        "dominio": "Integración CBS–WBS, Condensación en Elementos de Ejecución y Control EVM",
        "estandar_intercambio": {
            "formato": "FIEBDC-3 (.bc3)",
            "especificaciones": ["FIEBDC-3/2020", "FIEBDC-3/2024"],
            "registros_fundamentales": {
                "~V": "Cabecera (versión, emisor, juego de caracteres UTF-8/CP850/CP1252, tipo)",
                "~K": "Coeficientes globales (CI, GG, BI, baja, IVA y divisa)",
                "~C": "Conceptos (## raíz, # capítulo, tipo 0 partida, 1 mano de obra, 2 maquinaria, 3 materiales)",
                "~D": "Descomposición padre-hijo y APU (rendimientos y recurso crítico)",
                "~M": "Mediciones con líneas, subtotales, zonas/fases/EDT y parámetros BIM (OC 1/2025)",
                "~T": "Descripciones largas de unidades de obra",
                "~L": "Secciones de pliego de prescripciones técnicas",
            },
        },
        "criterios_condensacion_cbs_wbs": [
            {
                "criterio": "subcapitulos",
                "descripcion": "Condensa las partidas de cada subcapítulo terminal en un Elemento de Ejecución E_k conservando jerarquía resumen.",
            },
            {
                "criterio": "lotes_subcontrata",
                "descripcion": "Agrupa por contrato, gremio o lote de compra transversal entre capítulos.",
            },
            {
                "criterio": "zonificacion",
                "descripcion": "Desdobla y reasigna por sectores físicos, plantas o etiquetas ~M preservando 100% del presupuesto.",
            },
            {
                "criterio": "sistemas_constructivos",
                "descripcion": "Agrupa según sistemas funcionales normalizados (UNIFORMAT / ISO 12006-2 / MasterFormat / OmniClass).",
            },
        ],
        "ecuaciones_duracion": {
            "paralelo_max": "D(E_k) = max_i (Q_i / (R_i * N_i))",
            "secuencial_sum": "D(E_k) = sum_i (Q_i / (R_i * N_i))",
        },
        "metricas_evm": ["BAC", "PV (BCWS)", "EV (BCWP)", "AC", "CV = EV - AC", "SV = EV - PV", "CPI = EV / AC", "SPI = EV / PV", "EAC", "ETC", "VAC"],
        "reglas_operativas_mcp": [
            f"1. Prohibición de mapeo 1:1 masivo hacia Tasks.Add() (límite máximo en selección acotada: {MAX_EXPLICIT_1TO1_PARTIDAS} partidas; usar condensación por defecto).",
            "2. Separación estricta entre cálculo determinista (formualizer / Python) y mutación en Microsoft Project.",
            "3. Preservación de trazabilidad CBS–WBS mediante etiquetas [CBS_TRACE:{...}] en Task.Notes leídas en generar_informe_estado_proyecto.",
            "4. Sintetización local en Python devolviendo resúmenes estructurados al LLM.",
            "5. Validación Human-in-the-Loop obligatoria (confirmado=False primero) antes de mutar el cronograma.",
        ],
    }
    return json.dumps(knowledge, ensure_ascii=False)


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
