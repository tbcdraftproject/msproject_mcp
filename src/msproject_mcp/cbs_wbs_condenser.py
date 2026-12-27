"""Motor de Condensación CBS–WBS en Elementos de Ejecución ($E_k$).

Implementa la metodología de integración presupuesto–cronograma transformando
partidas presupuestarias (de libros Excel BC3 vía ``ExcelCalculationEngine`` o de
archivos nativos FIEBDC-3 ``.bc3`` vía ``BC3Document``) en **Elementos de
Ejecución** agrupados por subcapítulos, lotes de subcontrata, zonificación
espacial (pesos o líneas ``~M``) o sistemas constructivos.

Calcula costes (PEM y BAC con Costes Indirectos) y duraciones :math:`D(E_k)` en
paralelo (:math:`\\max_i Q_i/(R_i N_i)`) o en serie (:math:`\\sum_i Q_i/(R_i N_i)`)
evaluando fórmulas reales en memoria mediante ``formualizer``, impide el mapeo
1:1 masivo hacia ``Tasks.Add()`` y estampa etiquetas ``[CBS_TRACE:{...}]`` para
auditoría y control EVM/ruta crítica en Microsoft Project.
"""

from __future__ import annotations

import math
import os
import unicodedata
from dataclasses import dataclass, field
from typing import Any, Literal

import formualizer as fz
from pydantic import BaseModel, Field

from msproject_mcp.analytics import append_cbs_trace_to_notes
from msproject_mcp.bc3_parser import BC3Document, parse_bc3_file
from msproject_mcp.engineering_rules import (
    classify_loe_partida,
    compute_auto_crew_count,
    resolve_engineering_productivity,
)
from msproject_mcp.excel_engine import (
    ErrorFormulaDetalle,
    ExcelCalculationEngine,
    _extract_formula_error,
    _to_json_scalar,
    col_index_to_letter,
)
from msproject_mcp.project_adapter import parse_wbs_predecessor_spec

MAX_UNCONDENSED_1TO1_ELEMENTS = 15

# (macro_ola 1..4, orden_etapa_tecnologica, es_transversal)
_LOT_STAGE_ORDER: dict[str, tuple[int, int, bool]] = {
    "LOTE-DEM": (1, 10, False),
    "LOTE-TIE": (1, 20, False),
    "LOTE-DRE": (2, 30, False),
    "LOTE-EST": (2, 40, False),
    "LOTE-MET": (2, 50, False),
    "LOTE-FIR": (3, 60, False),
    "LOTE-INS": (4, 70, False),
    "LOTE-URB": (4, 80, False),
    "LOTE-SEG": (0, 90, True),
}


@dataclass
class _WbsTrieNode:
    code: str
    title: str
    subgroups: list[_WbsTrieNode] = field(default_factory=list)
    subgroup_by_code: dict[str, _WbsTrieNode] = field(default_factory=dict)
    leaves: list[ElementoEjecucionPlanificado] = field(default_factory=list)
    rolled_cost: float = 0.0

_TRADE_LOT_RULES: list[tuple[str, str, tuple[str, ...]]] = [
    (
        "LOTE-DEM",
        "Demoliciones, desbroces y actuaciones previas",
        ("demol", "desmont", "levantad", "desbroc", "tala", "retirada", "fresad", "picad"),
    ),
    (
        "LOTE-TIE",
        "Movimiento de tierras y explanación",
        ("excav", "terrapl", "rellen", "cajeado", "asiento", "escoller", "zanja", "explanad", "vaciamiento", "desmonte"),
    ),
    (
        "LOTE-DRE",
        "Drenaje y obras hidráulicas",
        ("dren", "colector", "tuber", "cuneta", "arquet", "pozo", "imbornal", "hidraul", "encauz", "caño", "marco", "obra de fabrica"),
    ),
    (
        "LOTE-EST",
        "Cimentaciones y estructuras de hormigón",
        ("hormig", "encofr", "ferrall", "acero corrug", "armadur", "pilot", "zapata", "estribo", "pila", "tablero", "losa", "forjad", "muro", "prelosa", "viga", "dintel", "pretens", "postes"),
    ),
    (
        "LOTE-MET",
        "Estructuras metálicas y cerrajería",
        ("acero lamin", "metalic", "cerraj", "barandill", "marquesina", "bionda", "pretil", "perfil"),
    ),
    (
        "LOTE-FIR",
        "Firmes, pavimentos, cubiertas y superestructura",
        ("firme", "mezcla bitumin", "bitumin", "paviment", "adoquin", "baldos", "bordillo", "acera", "impermeab", "aislam", "cubiert", "teja", "carril", "balast", "travies", "via", "riego"),
    ),
    (
        "LOTE-INS",
        "Instalaciones, energía, alumbrado y sistemas",
        ("instalac", "electr", "alumbr", "cable", "canaliz", "semafor", "catenar", "subestac", "comunic", "bombeo", "red ", "farola", "luminaria"),
    ),
    (
        "LOTE-SEG",
        "Seguridad, salud, gestión de residuos y control",
        ("seguridad", "salud", "residuo", "ambiental", "control de calidad", "ensayo", "auscult"),
    ),
]
_DEFAULT_LOT = ("LOTE-URB", "Urbanización, señalización y remates")

_SYSTEM_RULES: list[tuple[str, str, tuple[str, ...]]] = [
    (
        "SIS-A",
        "Subestructura, tierras y cimentaciones",
        ("excav", "terrapl", "cajeado", "asiento", "escoller", "zanja", "zapata", "pilot", "ciment", "desmont", "demol", "desbroc"),
    ),
    (
        "SIS-B",
        "Superestructura y obra civil principal",
        ("hormig", "encofr", "ferrall", "armadur", "estribo", "pila", "tablero", "losa", "forjad", "muro", "viga", "metalic", "acero", "marquesina"),
    ),
    (
        "SIS-C",
        "Firmes, pavimentos, vía y envolvente",
        ("firme", "bitumin", "paviment", "adoquin", "baldos", "bordillo", "acera", "impermeab", "aislam", "cubiert", "teja", "carril", "balast", "travies"),
    ),
    (
        "SIS-D",
        "Sistemas e instalaciones técnicas",
        ("instalac", "electr", "alumbr", "cable", "canaliz", "semafor", "catenar", "subestac", "comunic", "bombeo", "luminaria"),
    ),
    (
        "SIS-G",
        "Drenaje, urbanización exterior y señalización",
        ("dren", "colector", "tuber", "cuneta", "arquet", "pozo", "imbornal", "señal", "baliz", "marca vial", "bionda", "pretil", "barandill", "jardin"),
    ),
    (
        "SIS-Z",
        "Seguridad y salud, residuos y control",
        ("seguridad", "salud", "residuo", "ambiental", "control", "ensayo"),
    ),
]


def _norm_txt(text: str) -> str:
    decomposed = unicodedata.normalize("NFD", str(text or ""))
    stripped = "".join(ch for ch in decomposed if unicodedata.category(ch) != "Mn")
    return " ".join(stripped.lower().split())


def _normalize_internal_relation(raw: str | None) -> Literal["paralelo", "secuencial"]:
    val = str(raw or "paralelo").strip().lower()
    if val in ("paralelo", "parallel", "max", "cuadrilla_critica"):
        return "paralelo"
    if val in ("secuencial", "sequential", "serie", "sum", "suma"):
        return "secuencial"
    raise ValueError(
        f"relacion_interna inválida: {raw!r}. Usa 'paralelo' (max) o 'secuencial' (sum)."
    )


class PartidaCondensadaDetalle(BaseModel):
    """Trazabilidad unitaria de cada partida CBS incluida en un Elemento de Ejecución."""

    orden_origen: int | None = None
    codigo: str
    capitulo_origen: str | None = None
    unidad: str = ""
    resumen: str = ""
    cantidad_original: float = 0.0
    factor_asignado: float = 1.0
    cantidad_asignada: float = 0.0
    precio_unitario_pem: float = 0.0
    coste_pem: float = 0.0
    coste_con_ci: float = 0.0
    modo_duracion_componente: str
    rendimiento_aplicado: float | None = None
    num_equipos: float = 1.0
    duracion_individual_dias: float = 0.0
    max_equipos_frente: float | None = None
    unidades_simultaneas: float | None = None


class ElementoEjecucionPlanificado(BaseModel):
    """Elemento de Ejecución ($E_k$) listo para consolidar en MS Project."""

    orden: int
    codigo_elemento: str
    nombre_tarea: str
    criterio: str
    subcontrata_o_lote: str | None = None
    zona: str | None = None
    sistema_constructivo: str | None = None
    capitulo_padre_wbs: str | None = None
    capitulo_origen_wbs: str | None = None
    es_subdivision_lote: bool = False
    lot_code: str | None = None
    nivel_relativo: int = 1
    relacion_interna: Literal["paralelo", "secuencial"] = "paralelo"
    predecesoras_internas: list[str] = Field(default_factory=list)
    num_partidas_condensadas: int = 0
    partida_conductora_codigo: str | None = None
    partida_conductora_duracion_dias: float | None = None
    duracion_dias: float = 0.0
    coste_pem: float = 0.0
    bac_coste_con_ci: float = 0.0
    codigos_partidas: list[str] = Field(default_factory=list)
    partidas_detalle: list[PartidaCondensadaDetalle] = Field(default_factory=list)
    notas: str = ""


class PlanCondensacionCBSWBS(BaseModel):
    """Resultado completo de la condensación CBS–WBS calculado con ``formualizer``."""

    status: Literal["ok", "error"]
    fuente: Literal["excel", "bc3"]
    origen_identificador: str
    criterio_condensacion: str
    relacion_interna_defecto: Literal["paralelo", "secuencial"] = "paralelo"
    coef_costes_indirectos: float = 1.0
    total_partidas_alcance_origen: int = 0
    total_elementos_ejecucion: int = 0
    ratio_condensacion: float = 0.0
    total_nodos_wbs: int = 0
    total_resumenes: int = 0
    total_hitos: int = 0
    coste_alcance_origen_con_ci: float = 0.0
    coste_total_pem: float = 0.0
    bac_total_con_ci: float = 0.0
    cobertura_presupuestaria_pct: float = 0.0
    duracion_estimada_red_dias: float = 0.0
    supuestos_ingenieriles: dict[str, Any] = Field(default_factory=dict)
    elementos: list[ElementoEjecucionPlanificado] = Field(default_factory=list)
    nodos_wbs: list[dict[str, Any]] = Field(default_factory=list)
    errores_formula: list[ErrorFormulaDetalle] = Field(default_factory=list)
    error_code: str | None = None
    mensaje: str | None = None


@dataclass
class _SourceChapter:
    codigo: str
    resumen: str
    nivel_wbs: int
    capitulo_padre: str | None
    coste_pem: float
    coste_con_ci: float
    num_subcapitulos: int
    num_partidas: int


@dataclass
class _SourcePartida:
    orden: int
    codigo: str
    capitulo_padre: str | None
    unidad: str
    resumen: str
    cantidad: float
    precio_unitario_pem: float
    coste_pem: float
    coste_con_ci: float
    recurso_critico_horas_por_ud: float = 0.0
    lineas_medicion_raw: list[dict[str, Any]] = field(default_factory=list)


@dataclass
class _ComponentAllocation:
    partida: _SourcePartida
    factor: float
    cantidad_asignada: float
    rendimiento_override: float | None = None
    equipos_override: float | None = None


@dataclass
class _ElementSpec:
    codigo_elemento: str
    nombre_tarea: str
    criterio: str
    allocations: list[_ComponentAllocation]
    relacion_interna: Literal["paralelo", "secuencial"]
    subcontrata_o_lote: str | None = None
    zona: str | None = None
    sistema_constructivo: str | None = None
    capitulo_padre_wbs: str | None = None
    capitulo_padre_titulo: str | None = None
    cbs_account: str | None = None
    num_equipos_override: float | None = None
    produccion_diaria_override: float | None = None
    duracion_fija_dias: float | None = None
    predecesoras_internas: list[str] = field(default_factory=list)
    capitulo_origen_wbs: str | None = None
    es_subdivision_lote: bool = False
    lot_code: str | None = None


def _match_override(mapping: dict[str, float] | None, code: str) -> float | None:
    if not mapping:
        return None
    if code in mapping:
        return float(mapping[code])
    low = code.strip().lower()
    for k, v in mapping.items():
        if str(k).strip().lower() == low:
            return float(v)
    return None


def _classify_lot(p: _SourcePartida) -> tuple[str, str]:
    text = _norm_txt(f"{p.resumen} {p.codigo} {p.capitulo_padre or ''}")
    for lot_code, lot_name, keywords in _TRADE_LOT_RULES:
        if any(kw in text for kw in keywords):
            return lot_code, lot_name
    return _DEFAULT_LOT


def _classify_system(p: _SourcePartida) -> tuple[str, str]:
    text = _norm_txt(f"{p.resumen} {p.codigo} {p.capitulo_padre or ''}")
    for sys_code, sys_name, keywords in _SYSTEM_RULES:
        if any(kw in text for kw in keywords):
            return sys_code, sys_name
    return ("SIS-G", "Drenaje, urbanización exterior y señalización")


def _extract_bc3_measurement_qty_for_zone(
    p: _SourcePartida, filtro: str
) -> float | None:
    if not p.lineas_medicion_raw:
        return None
    f_norm = _norm_txt(filtro)
    if not f_norm:
        return None
    matched_sum = 0.0
    matched_any = False
    for ml in p.lineas_medicion_raw:
        if int(ml.get("tipo") or 0) != 0:
            continue
        haystack = _norm_txt(
            f"{ml.get('etiqueta_zona_o_edt') or ''} {ml.get('comentario') or ''}"
        )
        if f_norm in haystack:
            matched_sum += float(ml.get("parcial") or 0.0)
            matched_any = True
    return round(matched_sum, 4) if matched_any else 0.0


def _compute_network_duration(
    elementos: list[ElementoEjecucionPlanificado],
    vincular_secuencialmente: bool,
    tipo_vinculo: Literal["FS", "SS", "FF", "SF"],
    retardo_dias: float,
    es_out: dict[str, float] | None = None,
) -> float:
    if not elementos:
        return 0.0

    has_dag = any(bool(el.predecesoras_internas) for el in elementos)
    if has_dag:
        by_code = {el.codigo_elemento: el for el in elementos}
        ef_by_code: dict[str, float] = {}
        es_by_code: dict[str, float] = {}
        lag = float(retardo_dias)
        ltype = str(tipo_vinculo or "FS").upper()

        # Orden topológico tolerante siguiendo el orden de aparición si ya es DAG
        remaining = list(elementos)
        guard = len(remaining) * 2 + 5
        while remaining and guard > 0:
            guard -= 1
            progressed = False
            next_rem: list[ElementoEjecucionPlanificado] = []
            for el in remaining:
                parsed_edges: list[tuple[str, str, float]] = []
                for p_spec in el.predecesoras_internas:
                    t_code, e_en, e_lag = parse_wbs_predecessor_spec(
                        p_spec,
                        known_codes=by_code,
                        default_type_en=ltype,  # type: ignore[arg-type]
                        default_lag_days=lag,
                    )
                    if t_code in by_code:
                        parsed_edges.append((t_code, e_en, e_lag))
                if all(t_code in ef_by_code for t_code, _, _ in parsed_edges):
                    if not parsed_edges:
                        es = 0.0
                    else:
                        cands: list[float] = []
                        for t_code, e_en, e_lag in parsed_edges:
                            p_es = es_by_code[t_code]
                            p_ef = ef_by_code[t_code]
                            if e_en == "FS":
                                cands.append(p_ef + e_lag)
                            elif e_en == "SS":
                                cands.append(p_es + e_lag)
                            elif e_en == "FF":
                                cands.append(p_ef + e_lag - el.duracion_dias)
                            else:
                                cands.append(p_es + e_lag - el.duracion_dias)
                        es = max(0.0, max(cands))
                    es_by_code[el.codigo_elemento] = es
                    ef_by_code[el.codigo_elemento] = es + el.duracion_dias
                    progressed = True
                else:
                    next_rem.append(el)
            remaining = next_rem
            if not progressed:
                break
        if remaining:
            for el in remaining:
                ef_by_code[el.codigo_elemento] = el.duracion_dias
                es_by_code.setdefault(el.codigo_elemento, 0.0)
        if es_out is not None:
            es_out.update(es_by_code)
        return round(max(ef_by_code.values()), 2)

    if not vincular_secuencialmente or len(elementos) == 1:
        if es_out is not None:
            es_out.update({el.codigo_elemento: 0.0 for el in elementos})
        return round(max(el.duracion_dias for el in elementos), 2)

    prev_es = 0.0
    prev_ef = float(elementos[0].duracion_dias)
    max_ef = prev_ef
    lag = float(retardo_dias)
    ltype = str(tipo_vinculo or "FS").upper()
    if es_out is not None:
        es_out[elementos[0].codigo_elemento] = 0.0
    for el in elementos[1:]:
        dur = float(el.duracion_dias)
        if ltype == "FS":
            es = prev_ef + lag
        elif ltype == "SS":
            es = prev_es + lag
        elif ltype == "FF":
            es = prev_ef + lag - dur
        else:
            es = prev_es + lag - dur
        es = max(0.0, es)
        if es_out is not None:
            es_out[el.codigo_elemento] = es
        ef = es + dur
        if ef > max_ef:
            max_ef = ef
        prev_es, prev_ef = es, ef
    return round(max_ef, 2)


def _condensar_core(
    *,
    excel_engine: ExcelCalculationEngine | None = None,
    hoja: str | None = None,
    ruta_bc3: str | None = None,
    bc3_doc: BC3Document | None = None,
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
    tipo_vinculo: Literal["FS", "SS", "FF", "SF"] = "FS",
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
    conservar_alcance_origen: bool = False,
    aplicar_criterio_ingenieril: bool = False,
    duracion_maxima_tajo_dias: float = 44.0,
    plazo_referencia_meses: float = 21.0,
    dias_curado_hormigon: float = 7.0,
    factor_climatico_pct: float = 0.0,
    turnos_por_dia: float = 1.0,
    banco_empresa: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Condensa partidas CBS en Elementos de Ejecución ($E_k$) listos para MS Project."""
    eff_ing = bool(aplicar_criterio_ingenieril)
    sup_stats: dict[str, Any] = {
        "partidas_loe_detectadas": 0,
        "partidas_banco_fisico": 0,
        "partidas_banco_oficio_eur": 0,
        "partidas_con_cuadrillas_multiples": 0,
        "codigos_loe": [],
    }
    if isinstance(banco_empresa, dict):
        sup_stats["banco_id"] = banco_empresa.get("bank_id")
        sup_stats["banco_nombre"] = banco_empresa.get("nombre")
    pure_loe_codes: set[str] = set()
    try:
        rel_default = _normalize_internal_relation(relacion_interna)
    except ValueError as exc:
        return PlanCondensacionCBSWBS(
            status="error",
            fuente="bc3" if (bc3_doc is not None or ruta_bc3) else "excel",
            origen_identificador=str(ruta_bc3 or hoja or ""),
            criterio_condensacion=str(criterio_condensacion or ""),
            error_code="invalid_condensation_parameters",
            mensaje=str(exc),
        ).model_dump(mode="json")

    crit_clean = str(criterio_condensacion or "subcapitulos").strip().lower()
    valid_criteria = (
        "subcapitulos",
        "subcapitulos_y_lotes",
        "lotes_subcontrata",
        "zonificacion",
        "sistemas_constructivos",
        "personalizado",
    )
    if crit_clean not in valid_criteria:
        return PlanCondensacionCBSWBS(
            status="error",
            fuente="bc3" if (bc3_doc is not None or ruta_bc3) else "excel",
            origen_identificador=str(ruta_bc3 or hoja or ""),
            criterio_condensacion=crit_clean,
            error_code="invalid_condensation_parameters",
            mensaje=(
                f"criterio_condensacion inválido: {criterio_condensacion!r}. "
                f"Valores válidos: {valid_criteria}."
            ),
        ).model_dump(mode="json")

    modo_red_clean = str(modo_red or "auto").strip().lower()
    valid_net_modes = ("auto", "constructiva", "secuencial", "ninguna")
    if modo_red_clean not in valid_net_modes:
        return PlanCondensacionCBSWBS(
            status="error",
            fuente="bc3" if (bc3_doc is not None or ruta_bc3) else "excel",
            origen_identificador=str(ruta_bc3 or hoja or ""),
            criterio_condensacion=crit_clean,
            error_code="invalid_condensation_parameters",
            mensaje=f"modo_red inválido: {modo_red!r}. Valores válidos: {valid_net_modes}.",
        ).model_dump(mode="json")

    if float(decalaje_frentes_dias) < 0.0:
        return PlanCondensacionCBSWBS(
            status="error",
            fuente="bc3" if (bc3_doc is not None or ruta_bc3) else "excel",
            origen_identificador=str(ruta_bc3 or hoja or ""),
            criterio_condensacion=crit_clean,
            error_code="invalid_condensation_parameters",
            mensaje="decalaje_frentes_dias debe ser >= 0.",
        ).model_dump(mode="json")

    if objetivo_lineas is not None and int(objetivo_lineas) < 5:
        return PlanCondensacionCBSWBS(
            status="error",
            fuente="bc3" if (bc3_doc is not None or ruta_bc3) else "excel",
            origen_identificador=str(ruta_bc3 or hoja or ""),
            criterio_condensacion=crit_clean,
            error_code="invalid_condensation_parameters",
            mensaje="objetivo_lineas debe ser >= 5 (o None).",
        ).model_dump(mode="json")

    if float(produccion_diaria_eur) <= 0.0 or float(num_equipos) <= 0.0 or float(horas_jornada) <= 0.0:
        return PlanCondensacionCBSWBS(
            status="error",
            fuente="bc3" if (bc3_doc is not None or ruta_bc3) else "excel",
            origen_identificador=str(ruta_bc3 or hoja or ""),
            criterio_condensacion=crit_clean,
            error_code="invalid_condensation_parameters",
            mensaje="produccion_diaria_eur, num_equipos y horas_jornada deben ser > 0.",
        ).model_dump(mode="json")

    # 1. Cargar fuente presupuestaria (BC3 nativo vs Excel)
    use_bc3 = bc3_doc is not None or bool(ruta_bc3) or (
        excel_engine is None and bool(os.environ.get("MSPROJECT_BC3_PATH"))
    )
    all_chapters: list[_SourceChapter] = []
    all_partidas: list[_SourcePartida] = []
    bc3_zones_detected: list[str] = []

    if use_bc3:
        fuente: Literal["excel", "bc3"] = "bc3"
        try:
            doc = bc3_doc if bc3_doc is not None else parse_bc3_file(ruta_bc3)
        except Exception as exc:
            return PlanCondensacionCBSWBS(
                status="error",
                fuente="bc3",
                origen_identificador=str(ruta_bc3 or os.environ.get("MSPROJECT_BC3_PATH") or ""),
                criterio_condensacion=crit_clean,
                error_code="bc3_parse_error",
                mensaje=str(exc),
            ).model_dump(mode="json")

        origen_id = doc.source_name
        default_root_title = doc.root_title
        source_coef_ci = float(doc.coefficients.coef_costes_indirectos)
        bc3_zones_detected = list(doc.zonas_detectadas)

        p_ord = 0
        for n in doc.nodes:
            if n.naturaleza == "Capítulo":
                all_chapters.append(
                    _SourceChapter(
                        codigo=n.codigo,
                        resumen=n.resumen,
                        nivel_wbs=n.nivel_wbs,
                        capitulo_padre=n.capitulo_padre,
                        coste_pem=float(n.coste_pem),
                        coste_con_ci=float(n.coste_con_ci),
                        num_subcapitulos=n.num_subcapitulos,
                        num_partidas=n.num_partidas,
                    )
                )
            else:
                p_ord += 1
                all_partidas.append(
                    _SourcePartida(
                        orden=p_ord,
                        codigo=n.codigo,
                        capitulo_padre=n.capitulo_padre,
                        unidad=n.unidad,
                        resumen=n.resumen,
                        cantidad=float(n.cantidad),
                        precio_unitario_pem=float(n.precio_unitario_pem),
                        coste_pem=float(n.coste_pem),
                        coste_con_ci=float(n.coste_con_ci),
                        recurso_critico_horas_por_ud=float(n.recurso_critico_horas_por_ud),
                        lineas_medicion_raw=[m.model_dump(mode="json") for m in n.lineas_medicion],
                    )
                )
    else:
        fuente = "excel"
        if excel_engine is None:
            return PlanCondensacionCBSWBS(
                status="error",
                fuente="excel",
                origen_identificador=str(hoja or ""),
                criterio_condensacion=crit_clean,
                error_code="missing_budget_source",
                mensaje="Se requiere ExcelCalculationEngine o un archivo .bc3.",
            ).model_dump(mode="json")

        budget_data = excel_engine.buscar_presupuesto(
            hoja=hoja,
            naturaleza="todos",
            limite=50000,
            _sin_limite_interno=True,
        )
        if budget_data.get("status") != "ok":
            return PlanCondensacionCBSWBS(
                status="error",
                fuente="excel",
                origen_identificador=str(hoja or ""),
                criterio_condensacion=crit_clean,
                error_code="excel_bc3_error",
                mensaje=str(budget_data.get("mensaje") or "Error leyendo presupuesto Excel."),
            ).model_dump(mode="json")

        origen_id = str(budget_data.get("hoja") or hoja or "Excel")
        default_root_title = f"Presupuesto {origen_id}"
        source_coef_ci = float(budget_data.get("coef_costes_indirectos") or 1.0)
        p_ord = 0
        for item in budget_data.get("items", []):
            if item.get("naturaleza") == "Capítulo":
                all_chapters.append(
                    _SourceChapter(
                        codigo=str(item["codigo"]),
                        resumen=str(item.get("resumen") or item["codigo"]),
                        nivel_wbs=int(item.get("nivel_wbs") or 1),
                        capitulo_padre=item.get("capitulo_padre"),
                        coste_pem=float(item.get("coste_pem") or 0.0),
                        coste_con_ci=float(item.get("coste") or 0.0),
                        num_subcapitulos=int(item.get("num_subcapitulos") or 0),
                        num_partidas=int(item.get("num_partidas") or 0),
                    )
                )
            else:
                p_ord += 1
                all_partidas.append(
                    _SourcePartida(
                        orden=p_ord,
                        codigo=str(item["codigo"]),
                        capitulo_padre=item.get("capitulo_padre"),
                        unidad=str(item.get("unidad") or ""),
                        resumen=str(item.get("resumen") or item["codigo"]),
                        cantidad=float(item.get("cantidad") or 0.0),
                        precio_unitario_pem=float(item.get("precio_unitario_pem") or 0.0),
                        coste_pem=float(item.get("coste_pem") or 0.0),
                        coste_con_ci=float(item.get("coste") or 0.0),
                    )
                )

    eff_coef_ci = (
        round(float(coef_costes_indirectos), 6)
        if coef_costes_indirectos is not None
        else source_coef_ci
    )

    cap_map = {c.codigo: c for c in all_chapters}
    cap_map_low = {c.codigo.lower(): c for c in all_chapters}
    part_by_code_low: dict[str, list[_SourcePartida]] = {}
    for p in all_partidas:
        part_by_code_low.setdefault(p.codigo.lower(), []).append(p)

    def _descendant_chapters(root_cap_code: str) -> set[str]:
        res = {root_cap_code}
        changed = True
        while changed:
            changed = False
            for ch in all_chapters:
                if ch.codigo not in res and (
                    ch.capitulo_padre in res
                    or ch.codigo.lower().startswith(f"{root_cap_code.lower()}.")
                ):
                    res.add(ch.codigo)
                    changed = True
        return res

    def _resolve_chapter(code: str | None, name: str | None) -> _SourceChapter | None:
        if code:
            c = cap_map_low.get(code.strip().lower())
            if c is None:
                raise ValueError(f"No se encontró el capítulo {code!r} en {origen_id!r}.")
            return c
        if name:
            needle = _norm_txt(name)
            exact = [c for c in all_chapters if _norm_txt(c.resumen) == needle]
            matches = exact or [c for c in all_chapters if needle in _norm_txt(c.resumen)]
            if not matches:
                raise ValueError(f"No se encontró capítulo que coincida con {name!r}.")
            if len(matches) > 1:
                raise ValueError(
                    f"El nombre {name!r} es ambiguo ({len(matches)} capítulos coinciden): "
                    + ", ".join(f"{m.codigo} {m.resumen}" for m in matches[:5])
                )
            return matches[0]
        return None

    # 2. Delimitar el alcance CBS de partidas y capítulos
    scope_chapters: list[_SourceChapter] = []
    scope_partidas: list[_SourcePartida] = []
    root_code = "CBS-WBS"
    root_title = (
        nombre_resumen_raiz.strip()
        if isinstance(nombre_resumen_raiz, str) and nombre_resumen_raiz.strip()
        else default_root_title
    )

    try:
        clean_caps_list = [str(c).strip() for c in (codigos_capitulos or []) if str(c).strip()]
        clean_parts_list = [str(c).strip() for c in (codigos_partidas or []) if str(c).strip()]

        if clean_caps_list:
            allowed_cap_codes: set[str] = set()
            resolved_caps: list[_SourceChapter] = []
            for cc in clean_caps_list:
                ch_obj = _resolve_chapter(cc, None)
                assert ch_obj is not None
                resolved_caps.append(ch_obj)
                allowed_cap_codes.update(_descendant_chapters(ch_obj.codigo))
            scope_chapters = [c for c in all_chapters if c.codigo in allowed_cap_codes]
            scope_partidas = [p for p in all_partidas if p.capitulo_padre in allowed_cap_codes]
            for ch_obj in resolved_caps:
                if not any(p.capitulo_padre == ch_obj.codigo for p in scope_partidas) and ch_obj.num_partidas == 0 and ch_obj.num_subcapitulos == 0:
                    scope_partidas.append(
                        _SourcePartida(
                            orden=10000 + len(scope_partidas),
                            codigo=ch_obj.codigo,
                            capitulo_padre=ch_obj.codigo,
                            unidad="PA",
                            resumen=ch_obj.resumen,
                            cantidad=1.0,
                            precio_unitario_pem=ch_obj.coste_pem,
                            coste_pem=ch_obj.coste_pem,
                            coste_con_ci=ch_obj.coste_con_ci,
                        )
                    )
            if not (isinstance(nombre_resumen_raiz, str) and nombre_resumen_raiz.strip()):
                root_title = " + ".join(f"[{c.codigo}] {c.resumen}" for c in resolved_caps[:3])
                if len(resolved_caps) > 3:
                    root_title += f" (+{len(resolved_caps) - 3})"
            root_code = "+".join(c.codigo for c in resolved_caps)

        elif codigo_capitulo or nombre_capitulo:
            anchor = _resolve_chapter(codigo_capitulo, nombre_capitulo)
            assert anchor is not None
            allowed_cap_codes = _descendant_chapters(anchor.codigo)
            scope_chapters = [c for c in all_chapters if c.codigo in allowed_cap_codes]
            scope_partidas = [p for p in all_partidas if p.capitulo_padre in allowed_cap_codes]
            if not scope_partidas and anchor.num_subcapitulos == 0:
                scope_partidas = [
                    _SourcePartida(
                        orden=1,
                        codigo=anchor.codigo,
                        capitulo_padre=anchor.codigo,
                        unidad="PA",
                        resumen=anchor.resumen,
                        cantidad=1.0,
                        precio_unitario_pem=anchor.coste_pem,
                        coste_pem=anchor.coste_pem,
                        coste_con_ci=anchor.coste_con_ci,
                    )
                ]
            root_code = anchor.codigo
            if not (isinstance(nombre_resumen_raiz, str) and nombre_resumen_raiz.strip()):
                root_title = f"[{anchor.codigo}] {anchor.resumen}"

        elif clean_parts_list:
            seen_p: set[tuple[int, str]] = set()
            for tok in clean_parts_list:
                matches = part_by_code_low.get(tok.lower(), [])
                if not matches:
                    raise ValueError(f"No se encontró la partida {tok!r} en {origen_id!r}.")
                for m in matches:
                    key = (m.orden, m.codigo)
                    if key not in seen_p:
                        seen_p.add(key)
                        scope_partidas.append(m)
            used_caps = {p.capitulo_padre for p in scope_partidas if p.capitulo_padre}
            scope_chapters = [c for c in all_chapters if c.codigo in used_caps]
            if not (isinstance(nombre_resumen_raiz, str) and nombre_resumen_raiz.strip()):
                root_title = "Selección Condensada CBS"
            root_code = "CBS-SEL"

        elif elementos_ejecucion and not conservar_alcance_origen and not (
            clean_caps_list or codigo_capitulo or nombre_capitulo or clean_parts_list
        ):
            seen_el_p: set[tuple[int, str]] = set()
            seen_el_c: set[str] = set()
            for raw_el in elementos_ejecucion:
                for cap_tok in raw_el.get("codigos_capitulos") or []:
                    ch_obj = _resolve_chapter(str(cap_tok), None)
                    assert ch_obj is not None
                    desc = _descendant_chapters(ch_obj.codigo)
                    for sc_c in desc:
                        if sc_c not in seen_el_c and sc_c in cap_map:
                            seen_el_c.add(sc_c)
                            scope_chapters.append(cap_map[sc_c])
                    for sp in all_partidas:
                        if sp.capitulo_padre in desc and (sp.orden, sp.codigo) not in seen_el_p:
                            seen_el_p.add((sp.orden, sp.codigo))
                            scope_partidas.append(sp)
                for p_tok in raw_el.get("codigos_partidas") or []:
                    p_str = str(p_tok).strip().lower()
                    candidates = part_by_code_low.get(p_str, [])
                    if not candidates:
                        raise ValueError(
                            f"No se encontró la partida {p_tok!r} en {origen_id!r}."
                        )
                    for sp in candidates:
                        if (sp.orden, sp.codigo) not in seen_el_p:
                            seen_el_p.add((sp.orden, sp.codigo))
                            scope_partidas.append(sp)
                        if sp.capitulo_padre and sp.capitulo_padre not in seen_el_c and sp.capitulo_padre in cap_map:
                            seen_el_c.add(sp.capitulo_padre)
                            scope_chapters.append(cap_map[sp.capitulo_padre])
            root_code = "CBS-LOTES"
            if not (isinstance(nombre_resumen_raiz, str) and nombre_resumen_raiz.strip()):
                root_title = f"Elementos de Ejecución ({origen_id})"

        else:
            scope_chapters = list(all_chapters)
            scope_partidas = list(all_partidas)
            # Añadir capítulos a tanto alzado sin partidas ni subcapítulos en presupuesto completo
            existing_codes = {p.codigo for p in scope_partidas}
            for ch_obj in scope_chapters:
                if (
                    ch_obj.num_partidas == 0
                    and ch_obj.num_subcapitulos == 0
                    and ch_obj.coste_pem > 0
                    and ch_obj.codigo not in existing_codes
                ):
                    scope_partidas.append(
                        _SourcePartida(
                            orden=10000 + len(scope_partidas),
                            codigo=ch_obj.codigo,
                            capitulo_padre=ch_obj.codigo,
                            unidad="PA",
                            resumen=ch_obj.resumen,
                            cantidad=1.0,
                            precio_unitario_pem=ch_obj.coste_pem,
                            coste_pem=ch_obj.coste_pem,
                            coste_con_ci=ch_obj.coste_con_ci,
                        )
                    )
            root_code = "OBRA"
    except ValueError as exc:
        return PlanCondensacionCBSWBS(
            status="error",
            fuente=fuente,
            origen_identificador=origen_id,
            criterio_condensacion=crit_clean,
            coef_costes_indirectos=eff_coef_ci,
            error_code="cbs_scope_not_found",
            mensaje=str(exc),
        ).model_dump(mode="json")

    if not scope_partidas:
        return PlanCondensacionCBSWBS(
            status="error",
            fuente=fuente,
            origen_identificador=origen_id,
            criterio_condensacion=crit_clean,
            coef_costes_indirectos=eff_coef_ci,
            error_code="empty_cbs_scope",
            mensaje="No hay partidas en el alcance seleccionado para condensar.",
        ).model_dump(mode="json")

    # 3. Construir especificaciones de Elementos de Ejecución ($E_k$)
    scope_cap_codes = {c.codigo for c in scope_chapters}

    def _chapter_ancestor_chain(cap_code: str | None) -> list[str]:
        """Cadena de códigos ancestros estrictamente bajo ``root_code`` (de raíz a padre)."""
        chain: list[str] = []
        seen_c: set[str] = set()
        curr = cap_code
        while curr and curr != root_code and curr not in seen_c:
            seen_c.add(curr)
            ch = cap_map.get(curr)
            if ch is None:
                break
            if curr in scope_cap_codes:
                chain.append(curr)
            else:
                break
            curr = ch.capitulo_padre
        chain.reverse()
        return chain

    specs: list[_ElementSpec] = []
    allocated_factor_by_partida: dict[tuple[int, str], float] = {}

    def _record_alloc(
        p: _SourcePartida,
        factor: float,
        *,
        rendimiento_override: float | None = None,
        equipos_override: float | None = None,
    ) -> _ComponentAllocation:
        k = (p.orden, p.codigo)
        allocated_factor_by_partida[k] = allocated_factor_by_partida.get(k, 0.0) + factor
        return _ComponentAllocation(
            partida=p,
            factor=factor,
            cantidad_asignada=round(p.cantidad * factor, 4),
            rendimiento_override=rendimiento_override,
            equipos_override=equipos_override,
        )

    scope_by_code_low: dict[str, list[_SourcePartida]] = {}
    scope_by_orden: dict[int, _SourcePartida] = {}
    scope_by_cap_code: dict[tuple[str, str], list[_SourcePartida]] = {}
    for p in scope_partidas:
        scope_by_code_low.setdefault(p.codigo.lower(), []).append(p)
        scope_by_orden[p.orden] = p
        scope_by_cap_code.setdefault(
            ((p.capitulo_padre or "").strip().lower(), p.codigo.lower()), []
        ).append(p)
    all_by_orden: dict[int, _SourcePartida] = {p.orden: p for p in all_partidas}
    all_by_cap_code: dict[tuple[str, str], list[_SourcePartida]] = {}
    for p in all_partidas:
        all_by_cap_code.setdefault(
            ((p.capitulo_padre or "").strip().lower(), p.codigo.lower()), []
        ).append(p)

    try:
        if elementos_ejecucion:
            for idx, raw_el in enumerate(elementos_ejecucion, start=1):
                el_name = str(raw_el.get("nombre") or "").strip()
                if not el_name:
                    raise ValueError(f"El Elemento de Ejecución #{idx} requiere 'nombre'.")
                el_code = str(raw_el.get("codigo_elemento") or f"EE-{idx:02d}").strip()
                el_rel = _normalize_internal_relation(
                    raw_el.get("relacion_interna") or rel_default
                )
                el_sub = (
                    str(raw_el["subcontrata_o_lote"]).strip()
                    if raw_el.get("subcontrata_o_lote")
                    else None
                )
                el_zona = str(raw_el["zona"]).strip() if raw_el.get("zona") else None
                el_sys = (
                    str(raw_el["sistema_constructivo"]).strip()
                    if raw_el.get("sistema_constructivo")
                    else None
                )
                filtro_med = (
                    str(raw_el["filtro_medicion_zona"]).strip()
                    if raw_el.get("filtro_medicion_zona")
                    else None
                )

                raw_asig = raw_el.get("asignaciones_partidas")
                allocs: list[_ComponentAllocation] = []
                if isinstance(raw_asig, list) and len(raw_asig) > 0:
                    for asig_idx, asig_item in enumerate(raw_asig, start=1):
                        if not isinstance(asig_item, dict):
                            raise ValueError(
                                f"Asignación #{asig_idx} en {el_name!r} debe ser un objeto JSON."
                            )
                        ord_val = asig_item.get("orden")
                        cod_raw = str(asig_item.get("codigo") or "").strip()
                        cap_orig_raw = str(asig_item.get("capitulo_origen") or "").strip()
                        sp_match: _SourcePartida | None = None
                        if ord_val is not None:
                            try:
                                ord_int = int(ord_val)
                            except (TypeError, ValueError) as exc:
                                raise ValueError(
                                    f"El campo 'orden' ({ord_val!r}) en {el_name!r} no es un entero válido."
                                ) from exc
                            sp_match = scope_by_orden.get(ord_int) or all_by_orden.get(ord_int)
                            if sp_match is not None:
                                candidates_asig = [sp_match]
                            else:
                                candidates_asig = []
                        elif cap_orig_raw and cod_raw:
                            key_cc = (cap_orig_raw.lower(), cod_raw.lower())
                            candidates_asig = scope_by_cap_code.get(key_cc) or all_by_cap_code.get(
                                key_cc, []
                            )
                        elif cod_raw:
                            p_str = cod_raw.lower()
                            candidates_asig = scope_by_code_low.get(p_str) or part_by_code_low.get(
                                p_str, []
                            )
                        else:
                            raise ValueError(
                                f"Asignación #{asig_idx} en {el_name!r} requiere 'orden' o 'codigo'."
                            )

                        if not candidates_asig:
                            raise ValueError(
                                f"Partida {cod_raw or ord_val!r} del elemento {el_name!r} "
                                f"no existe en {origen_id!r}."
                            )

                        eff_factor = float(
                            asig_item["factor"]
                            if asig_item.get("factor") is not None
                            else 1.0
                        )
                        if eff_factor < 0.0:
                            raise ValueError(
                                f"El factor para {cod_raw or ord_val!r} en {el_name!r} "
                                "no puede ser negativo."
                            )
                        rend_asig = (
                            float(asig_item["rendimiento"])
                            if asig_item.get("rendimiento") is not None
                            else None
                        )
                        eq_asig = (
                            float(asig_item["num_equipos"])
                            if asig_item.get("num_equipos") is not None
                            else None
                        )
                        if eff_factor > 0.0:
                            for sp_cand in candidates_asig:
                                allocs.append(
                                    _record_alloc(
                                        sp_cand,
                                        eff_factor,
                                        rendimiento_override=rend_asig,
                                        equipos_override=eq_asig,
                                    )
                                )
                else:
                    # Resolver partidas del elemento (cruzando capítulos si hace falta)
                    selected_parts: list[_SourcePartida] = []
                    seen_keys: set[tuple[int, str]] = set()
                    for cap_tok in raw_el.get("codigos_capitulos") or []:
                        ch_obj = _resolve_chapter(str(cap_tok), None)
                        assert ch_obj is not None
                        desc = _descendant_chapters(ch_obj.codigo)
                        for sp in all_partidas:
                            if sp.capitulo_padre in desc and (sp.orden, sp.codigo) not in seen_keys:
                                seen_keys.add((sp.orden, sp.codigo))
                                selected_parts.append(sp)
                    for p_tok in raw_el.get("codigos_partidas") or []:
                        p_raw = str(p_tok).strip()
                        candidates: list[_SourcePartida] = []
                        if p_raw.startswith("#") and p_raw[1:].isdigit():
                            ord_int = int(p_raw[1:])
                            sp_o = scope_by_orden.get(ord_int) or all_by_orden.get(ord_int)
                            if sp_o is not None:
                                candidates = [sp_o]
                        elif "::" in p_raw:
                            cap_part, code_part = p_raw.split("::", 1)
                            key_cc = (cap_part.strip().lower(), code_part.strip().lower())
                            candidates = scope_by_cap_code.get(key_cc) or all_by_cap_code.get(
                                key_cc, []
                            )
                        else:
                            p_str = p_raw.lower()
                            candidates = scope_by_code_low.get(p_str) or part_by_code_low.get(
                                p_str, []
                            )
                        if not candidates:
                            raise ValueError(
                                f"Partida {p_tok!r} del elemento {el_name!r} no existe en {origen_id!r}."
                            )
                        for sp in candidates:
                            if (sp.orden, sp.codigo) not in seen_keys:
                                seen_keys.add((sp.orden, sp.codigo))
                                selected_parts.append(sp)

                    if not selected_parts:
                        raise ValueError(
                            f"El Elemento de Ejecución {el_name!r} no agrupa ninguna partida."
                        )

                    fac_map = raw_el.get("factores_por_partida") or {}
                    qty_map = raw_el.get("cantidades_por_partida_elemento") or {}
                    for sp in selected_parts:
                        qty_ov = _match_override(qty_map, sp.codigo)
                        fac_ov = _match_override(fac_map, sp.codigo)
                        if qty_ov is not None:
                            eff_factor = (
                                float(qty_ov) / float(sp.cantidad)
                                if sp.cantidad > 0
                                else 1.0
                            )
                        elif fac_ov is not None:
                            eff_factor = float(fac_ov)
                        elif filtro_med is not None and fuente == "bc3":
                            mqty = _extract_bc3_measurement_qty_for_zone(sp, filtro_med)
                            if mqty is not None:
                                eff_factor = (
                                    float(mqty) / float(sp.cantidad)
                                    if sp.cantidad > 0
                                    else 0.0
                                )
                            else:
                                eff_factor = 1.0
                        else:
                            eff_factor = 1.0

                        if eff_factor < 0.0:
                            raise ValueError(
                                f"El factor para {sp.codigo!r} en {el_name!r} no puede ser negativo."
                            )
                        if eff_factor > 0.0:
                            allocs.append(_record_alloc(sp, eff_factor))

                if not allocs:
                    continue

                preds_raw = [
                    str(pr).strip()
                    for pr in (raw_el.get("predecesoras_internas") or [])
                    if str(pr).strip()
                ]
                el_cap_orig = (
                    str(raw_el["capitulo_origen_wbs"]).strip()
                    if raw_el.get("capitulo_origen_wbs")
                    else None
                )
                el_cap_padre = (
                    str(raw_el["capitulo_padre_wbs"]).strip()
                    if raw_el.get("capitulo_padre_wbs")
                    else el_zona
                )
                cap_p_info = cap_map.get(el_cap_padre or "")
                el_cap_titulo = (
                    str(raw_el["capitulo_padre_titulo"]).strip()
                    if raw_el.get("capitulo_padre_titulo")
                    else (
                        f"[{cap_p_info.codigo}] {cap_p_info.resumen}"
                        if cap_p_info is not None
                        else el_zona
                    )
                )
                el_es_subdiv = bool(raw_el.get("es_subdivision_lote", False))
                el_lot_code = (
                    str(raw_el["lot_code"]).strip()
                    if raw_el.get("lot_code")
                    else None
                )
                if el_lot_code is None and el_cap_orig and allocs:
                    lot_costs_el: dict[str, float] = {}
                    for al_x in allocs:
                        lc_x, _ln_x = _classify_lot(al_x.partida)
                        lot_costs_el[lc_x] = lot_costs_el.get(lc_x, 0.0) + float(
                            al_x.partida.coste_con_ci * al_x.factor
                        )
                    if lot_costs_el:
                        el_lot_code = max(lot_costs_el.items(), key=lambda kv: kv[1])[0]

                specs.append(
                    _ElementSpec(
                        codigo_elemento=el_code,
                        nombre_tarea=el_name,
                        criterio=crit_clean if crit_clean != "subcapitulos" else "personalizado",
                        allocations=allocs,
                        relacion_interna=el_rel,
                        subcontrata_o_lote=el_sub,
                        zona=el_zona,
                        sistema_constructivo=el_sys,
                        capitulo_padre_wbs=el_cap_padre,
                        capitulo_padre_titulo=el_cap_titulo,
                        cbs_account=el_code,
                        num_equipos_override=(
                            float(raw_el["num_equipos"])
                            if raw_el.get("num_equipos") is not None
                            else None
                        ),
                        produccion_diaria_override=(
                            float(raw_el["produccion_diaria_eur"])
                            if raw_el.get("produccion_diaria_eur") is not None
                            else None
                        ),
                        duracion_fija_dias=(
                            float(raw_el["duracion_fija_dias"])
                            if raw_el.get("duracion_fija_dias") is not None
                            else None
                        ),
                        predecesoras_internas=preds_raw,
                        capitulo_origen_wbs=el_cap_orig,
                        es_subdivision_lote=el_es_subdiv,
                        lot_code=el_lot_code,
                    )
                )

        elif crit_clean == "zonificacion":
            zone_defs: list[dict[str, Any]] = []
            if zonas:
                zone_defs = [dict(z) for z in zonas]
            elif fuente == "bc3" and bc3_zones_detected:
                zone_defs = [
                    {"nombre": z_name, "filtro_medicion": z_name}
                    for z_name in bc3_zones_detected
                ]
            else:
                return PlanCondensacionCBSWBS(
                    status="error",
                    fuente=fuente,
                    origen_identificador=origen_id,
                    criterio_condensacion=crit_clean,
                    coef_costes_indirectos=eff_coef_ci,
                    error_code="missing_zonification_config",
                    mensaje=(
                        "El criterio 'zonificacion' requiere 'zonas' con pesos o etiquetas de medición "
                        "(o un archivo .bc3 con etiquetas [ZONA:...] en registros ~M)."
                    ),
                ).model_dump(mode="json")

            # Agrupar scope_partidas por capítulo terminal para respetar subcapítulos dentro de cada zona si procede
            parts_by_term_cap: dict[str, list[_SourcePartida]] = {}
            for sp in scope_partidas:
                t_cap = sp.capitulo_padre or root_code
                parts_by_term_cap.setdefault(t_cap, []).append(sp)
            multi_term_caps = len(parts_by_term_cap) > 1 and conservar_jerarquia_capitulos

            for z_idx, z_def in enumerate(zone_defs, start=1):
                z_name = str(z_def.get("nombre") or f"Zona {z_idx}").strip()
                z_code = str(z_def.get("codigo_zona") or f"ZONA-{z_idx:02d}").strip()
                z_filter = (
                    str(z_def["filtro_medicion"]).strip()
                    if z_def.get("filtro_medicion")
                    else None
                )
                z_weight = (
                    float(z_def["peso"]) if z_def.get("peso") is not None else None
                )
                if z_weight is None and z_filter is None:
                    z_weight = round(1.0 / len(zone_defs), 6)

                z_preds = [
                    str(pr).strip()
                    for pr in (z_def.get("predecesoras_internas") or [])
                    if str(pr).strip()
                ]
                groups_iter = (
                    list(parts_by_term_cap.items())
                    if multi_term_caps
                    else [(root_code, list(scope_partidas))]
                )

                for sub_idx, (t_cap_code, cap_parts) in enumerate(groups_iter, start=1):
                    allocs: list[_ComponentAllocation] = []
                    for sp in cap_parts:
                        if z_filter is not None and fuente == "bc3":
                            mqty = _extract_bc3_measurement_qty_for_zone(sp, z_filter)
                            if mqty is not None:
                                fac = float(mqty) / float(sp.cantidad) if sp.cantidad > 0 else 0.0
                            else:
                                fac = float(z_weight if z_weight is not None else 0.0)
                        else:
                            fac = float(z_weight if z_weight is not None else 0.0)
                        if fac > 0.0:
                            allocs.append(_record_alloc(sp, fac))
                    if not allocs:
                        continue

                    if multi_term_caps:
                        cap_info = cap_map.get(t_cap_code)
                        cap_resumen = cap_info.resumen if cap_info else t_cap_code
                        ee_code = f"{z_code}-{t_cap_code}"
                        ee_name = f"[{z_name}] {t_cap_code} {cap_resumen}"
                        p_wbs_code: str | None = z_code
                        p_wbs_title: str | None = f"[{z_code}] {z_name}"
                    else:
                        ee_code = z_code
                        ee_name = f"[{z_code}] {root_title} - {z_name}"
                        p_wbs_code = None
                        p_wbs_title = None

                    specs.append(
                        _ElementSpec(
                            codigo_elemento=ee_code,
                            nombre_tarea=ee_name,
                            criterio="zonificacion",
                            allocations=allocs,
                            relacion_interna=rel_default,
                            zona=z_name,
                            capitulo_padre_wbs=p_wbs_code,
                            capitulo_padre_titulo=p_wbs_title,
                            cbs_account=f"{z_code}:{t_cap_code}",
                            predecesoras_internas=z_preds if sub_idx == 1 else [],
                        )
                    )

        elif crit_clean == "lotes_subcontrata":
            by_lot: dict[tuple[str, str], list[_SourcePartida]] = {}
            for sp in scope_partidas:
                lot_key = _classify_lot(sp)
                by_lot.setdefault(lot_key, []).append(sp)
            for lot_code, lot_name in by_lot:
                parts_in_lot = by_lot[(lot_code, lot_name)]
                allocs = [_record_alloc(sp, 1.0) for sp in parts_in_lot]
                specs.append(
                    _ElementSpec(
                        codigo_elemento=lot_code,
                        nombre_tarea=f"[{lot_code}] {lot_name}",
                        criterio="lotes_subcontrata",
                        allocations=allocs,
                        relacion_interna=rel_default,
                        subcontrata_o_lote=lot_name,
                        cbs_account=lot_code,
                    )
                )

        elif crit_clean == "sistemas_constructivos":
            by_sys: dict[tuple[str, str], list[_SourcePartida]] = {}
            for sp in scope_partidas:
                sys_key = _classify_system(sp)
                by_sys.setdefault(sys_key, []).append(sp)
            for sys_code, sys_name in by_sys:
                parts_in_sys = by_sys[(sys_code, sys_name)]
                allocs = [_record_alloc(sp, 1.0) for sp in parts_in_sys]
                specs.append(
                    _ElementSpec(
                        codigo_elemento=sys_code,
                        nombre_tarea=f"[{sys_code}] {sys_name}",
                        criterio="sistemas_constructivos",
                        allocations=allocs,
                        relacion_interna=rel_default,
                        sistema_constructivo=sys_name,
                        cbs_account=sys_code,
                    )
                )

        elif crit_clean == "subcapitulos_y_lotes":
            by_cap_sl: dict[str, list[_SourcePartida]] = {}
            for sp in scope_partidas:
                c_key = sp.capitulo_padre or root_code
                by_cap_sl.setdefault(c_key, []).append(sp)

            zone_defs_sl: list[tuple[str | None, str | None, str | None, float]] = []
            if zonas:
                for z_idx, z_def in enumerate(zonas, start=1):
                    zn = str(z_def.get("nombre") or f"Zona {z_idx}").strip()
                    zc = str(z_def.get("codigo_zona") or f"ZONA-{z_idx:02d}").strip()
                    zf = (
                        str(z_def["filtro_medicion"]).strip()
                        if z_def.get("filtro_medicion")
                        else None
                    )
                    zw = (
                        float(z_def["peso"])
                        if z_def.get("peso") is not None
                        else round(1.0 / len(zonas), 6)
                    )
                    zone_defs_sl.append((zc, zn, zf, zw))
            else:
                zone_defs_sl.append((None, None, None, 1.0))

            lots_sorted_by_cap: dict[str, list[tuple[tuple[str, str], list[_SourcePartida]]]] = {}
            for c_key, parts_in_cap in by_cap_sl.items():
                tmp_lots: dict[tuple[str, str], list[_SourcePartida]] = {}
                for sp in parts_in_cap:
                    tmp_lots.setdefault(_classify_lot(sp), []).append(sp)
                ordered_lots = sorted(
                    tmp_lots.items(),
                    key=lambda kv: (_LOT_STAGE_ORDER.get(kv[0][0], (4, 85, False))[1], kv[0][0]),
                )
                lots_sorted_by_cap[c_key] = ordered_lots

            distinct_sl_count = len({(sp.orden, sp.codigo) for sp in scope_partidas})
            eff_hitos_cap_est = (
                incluir_hitos_por_capitulo
                if incluir_hitos_por_capitulo is not None
                else bool(incluir_hito_fin)
            )
            multi_zones = len(zone_defs_sl) > 1

            def _estimate_total_wbs_lines(thresh: int) -> tuple[int, int, float]:
                est_ops = 0
                summaries: set[str] = set()
                lvl1_caps: set[str] = set()
                for c_key, parts_in_cap in by_cap_sl.items():
                    lots_cnt = len(lots_sorted_by_cap[c_key])
                    split_flag = len(parts_in_cap) >= thresh and lots_cnt >= 2
                    per_zone_ops = lots_cnt if split_flag else 1
                    est_ops += per_zone_ops * len(zone_defs_sl)
                    if conservar_jerarquia_capitulos:
                        chain = _chapter_ancestor_chain(c_key)
                        anc = chain if (split_flag or multi_zones) else chain[:-1]
                        summaries.update(anc)
                        if anc:
                            lvl1_caps.add(anc[0])
                est_miles = (len(lvl1_caps) if eff_hitos_cap_est else 0) + (
                    1 if incluir_hito_fin else 0
                )
                est_total = 1 + len(summaries) + est_ops + est_miles
                est_avg = (distinct_sl_count / est_ops) if est_ops > 0 else 0.0
                return est_total, est_ops, est_avg

            if objetivo_lineas is not None:
                target_n = int(objetivo_lineas)
                candidates_sl: list[tuple[int, int, int, float]] = []
                for th in (1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 12, 15, 20, 25, 35, 50, 100000):
                    tot_wbs, ops_cnt, avg_p = _estimate_total_wbs_lines(th)
                    candidates_sl.append((th, tot_wbs, ops_cnt, avg_p))
                safe_cands = [
                    c
                    for c in candidates_sl
                    if c[2] <= MAX_UNCONDENSED_1TO1_ELEMENTS or c[3] > 1.15
                ] or candidates_sl
                best_cand = min(
                    safe_cands,
                    key=lambda c: (abs(c[1] - target_n), 0 if c[1] >= target_n else 1, c[0]),
                )
                min_parts_split = best_cand[0]
            else:
                if len(scope_partidas) >= 300:
                    min_parts_split = 10
                elif len(scope_partidas) >= 60:
                    min_parts_split = 4
                else:
                    min_parts_split = 2

            for z_code, z_name, z_filter, z_weight in zone_defs_sl:
                z_prefix = f"{z_code}-" if z_code else ""
                z_label = f"[{z_name}] " if z_name else ""
                for c_key, parts_in_cap in by_cap_sl.items():
                    cap_info = cap_map.get(c_key)
                    c_resumen = cap_info.resumen if cap_info else root_title

                    # Agrupar por lotes respetando orden tecnológico y calculando asignaciones por zona
                    allocs_by_lot: list[tuple[str, str, list[_ComponentAllocation]]] = []
                    all_zone_allocs: list[_ComponentAllocation] = []
                    for (lot_code, lot_name), lot_parts in lots_sorted_by_cap[c_key]:
                        lot_allocs: list[_ComponentAllocation] = []
                        for sp in lot_parts:
                            if z_code is None:
                                fac = 1.0
                            elif z_filter is not None and fuente == "bc3":
                                mqty = _extract_bc3_measurement_qty_for_zone(sp, z_filter)
                                if mqty is not None:
                                    fac = float(mqty) / float(sp.cantidad) if sp.cantidad > 0 else 0.0
                                else:
                                    fac = float(z_weight)
                            else:
                                fac = float(z_weight)
                            if fac > 0.0:
                                rec_a = _record_alloc(sp, fac)
                                lot_allocs.append(rec_a)
                                all_zone_allocs.append(rec_a)
                        if lot_allocs:
                            allocs_by_lot.append((lot_code, lot_name, lot_allocs))

                    if not all_zone_allocs:
                        continue

                    will_split = len(parts_in_cap) >= min_parts_split and len(allocs_by_lot) >= 2
                    if will_split:
                        for lot_code, lot_name, lot_allocs in allocs_by_lot:
                            specs.append(
                                _ElementSpec(
                                    codigo_elemento=f"{z_prefix}{c_key}-{lot_code}",
                                    nombre_tarea=f"{z_label}[{c_key} · {lot_code}] {lot_name} ({c_resumen})",
                                    criterio="subcapitulos_y_lotes",
                                    allocations=lot_allocs,
                                    relacion_interna=rel_default,
                                    subcontrata_o_lote=lot_name,
                                    zona=z_name,
                                    capitulo_padre_wbs=c_key if c_key != root_code else None,
                                    capitulo_padre_titulo=(
                                        f"[{c_key}] {c_resumen}" if c_key != root_code else None
                                    ),
                                    cbs_account=f"{c_key}:{lot_code}",
                                    capitulo_origen_wbs=c_key,
                                    es_subdivision_lote=True,
                                    lot_code=lot_code,
                                )
                            )
                    else:
                        # Lote dominante por importe dentro del subcapítulo
                        best_lot = max(
                            allocs_by_lot,
                            key=lambda item: sum(
                                a.partida.coste_con_ci * a.factor for a in item[2]
                            ),
                        )
                        dom_lot_code, dom_lot_name = best_lot[0], best_lot[1]
                        parent_wbs: str | None = None
                        parent_title: str | None = None
                        if (
                            conservar_jerarquia_capitulos
                            and cap_info is not None
                            and cap_info.capitulo_padre
                            and cap_info.capitulo_padre != root_code
                            and cap_info.capitulo_padre in scope_cap_codes
                        ):
                            p_info = cap_map.get(cap_info.capitulo_padre)
                            if p_info is not None:
                                parent_wbs = p_info.codigo
                                parent_title = f"[{p_info.codigo}] {p_info.resumen}"
                        specs.append(
                            _ElementSpec(
                                codigo_elemento=f"{z_prefix}{c_key}",
                                nombre_tarea=(
                                    f"{z_label}[{c_key}] {c_resumen}"
                                    if c_key != root_code
                                    else f"{z_label}Ejecución {c_resumen}"
                                ),
                                criterio="subcapitulos_y_lotes",
                                allocations=all_zone_allocs,
                                relacion_interna=rel_default,
                                subcontrata_o_lote=dom_lot_name,
                                zona=z_name,
                                capitulo_padre_wbs=(
                                    c_key
                                    if (multi_zones and c_key != root_code)
                                    else parent_wbs
                                ),
                                capitulo_padre_titulo=(
                                    f"[{c_key}] {c_resumen}"
                                    if (multi_zones and c_key != root_code)
                                    else parent_title
                                ),
                                cbs_account=f"{z_code}:{c_key}" if z_code else c_key,
                                capitulo_origen_wbs=c_key,
                                es_subdivision_lote=multi_zones,
                                lot_code=dom_lot_code,
                            )
                        )

        else:  # "subcapitulos" o "personalizado" sin lista explícita
            by_cap: dict[str, list[_SourcePartida]] = {}
            for sp in scope_partidas:
                c_key = sp.capitulo_padre or root_code
                by_cap.setdefault(c_key, []).append(sp)
            for c_key, parts_in_cap in by_cap.items():
                cap_info = cap_map.get(c_key)
                c_resumen = cap_info.resumen if cap_info else root_title
                parent_wbs: str | None = None
                parent_title: str | None = None
                if (
                    conservar_jerarquia_capitulos
                    and cap_info is not None
                    and cap_info.capitulo_padre
                    and cap_info.capitulo_padre != root_code
                    and cap_info.capitulo_padre in scope_cap_codes
                ):
                    p_info = cap_map.get(cap_info.capitulo_padre)
                    if p_info is not None:
                        parent_wbs = p_info.codigo
                        parent_title = f"[{p_info.codigo}] {p_info.resumen}"
                allocs = [_record_alloc(sp, 1.0) for sp in parts_in_cap]
                lot_costs: dict[str, float] = {}
                for sp in parts_in_cap:
                    lc, _ln = _classify_lot(sp)
                    lot_costs[lc] = lot_costs.get(lc, 0.0) + float(sp.coste_con_ci or 0.0)
                dom_lot = max(lot_costs.items(), key=lambda kv: kv[1])[0] if lot_costs else None
                specs.append(
                    _ElementSpec(
                        codigo_elemento=c_key,
                        nombre_tarea=f"[{c_key}] {c_resumen}" if c_key != root_code else f"Ejecución {c_resumen}",
                        criterio="subcapitulos",
                        allocations=allocs,
                        relacion_interna=rel_default,
                        capitulo_padre_wbs=parent_wbs,
                        capitulo_padre_titulo=parent_title,
                        cbs_account=c_key,
                        capitulo_origen_wbs=c_key,
                        es_subdivision_lote=False,
                        lot_code=dom_lot,
                    )
                )
    except ValueError as exc:
        return PlanCondensacionCBSWBS(
            status="error",
            fuente=fuente,
            origen_identificador=origen_id,
            criterio_condensacion=crit_clean,
            coef_costes_indirectos=eff_coef_ci,
            error_code="invalid_condensation_parameters",
            mensaje=str(exc),
        ).model_dump(mode="json")

    if not specs:
        return PlanCondensacionCBSWBS(
            status="error",
            fuente=fuente,
            origen_identificador=origen_id,
            criterio_condensacion=crit_clean,
            coef_costes_indirectos=eff_coef_ci,
            error_code="empty_execution_elements",
            mensaje="No se generó ningún Elemento de Ejecución con las condiciones indicadas.",
        ).model_dump(mode="json")

    # Verificar sobreasignación presupuestaria (> 100.05%) entre zonas o elementos
    if not permitir_exceso_medicion:
        over = [
            (k[1], round(total_fac * 100.0, 2))
            for k, total_fac in allocated_factor_by_partida.items()
            if total_fac > 1.0005
        ]
        if over:
            sample = ", ".join(f"{code} ({pct}%)" for code, pct in over[:5])
            return PlanCondensacionCBSWBS(
                status="error",
                fuente=fuente,
                origen_identificador=origen_id,
                criterio_condensacion=crit_clean,
                coef_costes_indirectos=eff_coef_ci,
                error_code="cbs_over_allocation",
                mensaje=(
                    f"Sobreasignación detectada (>100% de medición original) en: {sample}. "
                    "Ajusta los pesos/factores o usa permitir_exceso_medicion=True."
                ),
            ).model_dump(mode="json")

    # Regla Operativa 1: Prohibir mapeo 1:1 masivo hacia Tasks.Add()
    distinct_partidas_count = len({(sp.orden, sp.codigo) for sp in scope_partidas})
    total_elements_count = len(specs)
    avg_partidas_per_el = (
        sum(len(s.allocations) for s in specs) / total_elements_count
        if total_elements_count > 0
        else 0.0
    )
    avg_unique_codes_per_el = (
        sum(len({a.partida.codigo for a in s.allocations}) for s in specs)
        / total_elements_count
        if total_elements_count > 0
        else 0.0
    )
    ratio_cond = round(distinct_partidas_count / total_elements_count, 2) if total_elements_count else 0.0
    if (
        total_elements_count > MAX_UNCONDENSED_1TO1_ELEMENTS
        and crit_clean != "zonificacion"
        and (avg_partidas_per_el <= 1.05 or avg_unique_codes_per_el <= 1.05)
    ):
        return PlanCondensacionCBSWBS(
            status="error",
            fuente=fuente,
            origen_identificador=origen_id,
            criterio_condensacion=crit_clean,
            coef_costes_indirectos=eff_coef_ci,
            total_partidas_alcance_origen=distinct_partidas_count,
            total_elementos_ejecucion=total_elements_count,
            ratio_condensacion=ratio_cond,
            error_code="cbs_1to1_mapping_blocked",
            mensaje=(
                f"Bloqueado por Regla 1 (prohibición de mapeo 1:1 masivo): se intentarían crear "
                f"{total_elements_count} tareas sin condensar para {distinct_partidas_count} partidas "
                f"(límite={MAX_UNCONDENSED_1TO1_ELEMENTS}). Agrupa por 'subcapitulos', "
                f"'lotes_subcontrata', 'sistemas_constructivos' o 'elementos_ejecucion'."
            ),
        ).model_dump(mode="json")

    # 4. Evaluación determinista de costes y duraciones D(E_k) en memoria con formualizer
    wb = fz.Workbook()
    calc = "__CBS_WBS_CALC__"
    wb.add_sheet(calc)

    wb.set_value(calc, 1, 1, "Elemento")
    wb.set_value(calc, 1, 2, "Partida")
    wb.set_value(calc, 1, 10, eff_coef_ci)  # J1 = CoefCI
    wb.set_value(calc, 1, 11, float(horas_jornada))  # K1 = Horas/día
    wb.set_value(calc, 1, 12, float(dias_laborables_mes))  # L1 = Días laborables/mes
    wb.set_value(calc, 1, 13, float(produccion_diaria_eur))  # M1 = Prod diaria EUR
    wb.set_value(calc, 1, 14, float(duracion_minima_dias))  # N1 = Duración mínima días

    curr_row = 2
    # Guardar metadatos de filas para leer resultados tras un único recalc()
    el_row_meta: list[dict[str, Any]] = []

    for spec in specs:
        r_start = curr_row
        comp_meta: list[dict[str, Any]] = []
        el_prod = float(
            spec.produccion_diaria_override
            if spec.produccion_diaria_override is not None
            else produccion_diaria_eur
        )

        loe_by_idx: list[Any] = []
        for alloc_x in spec.allocations:
            sp_x = alloc_x.partida
            cls_x = None
            if eff_ing:
                cap_x = cap_map.get(sp_x.capitulo_padre or "")
                cls_x = classify_loe_partida(
                    sp_x.codigo,
                    sp_x.unidad,
                    float(sp_x.cantidad),
                    sp_x.resumen,
                    cap_x.resumen if cap_x is not None else "",
                    plazo_referencia_meses=plazo_referencia_meses,
                )
                if not cls_x.es_loe:
                    cls_x = None
            loe_by_idx.append(cls_x)
        el_pure_loe = bool(loe_by_idx) and all(c is not None for c in loe_by_idx)
        if el_pure_loe:
            pure_loe_codes.add(spec.codigo_elemento)

        for alloc_i, alloc in enumerate(spec.allocations):
            sp = alloc.partida
            r = curr_row
            loe_cls = loe_by_idx[alloc_i]
            bank_res = None
            sim_units: float | None = None
            can_ov = _match_override(cantidades_por_partida, sp.codigo)
            pu_ov = _match_override(precios_por_partida, sp.codigo)
            rend_ov = (
                alloc.rendimiento_override
                if alloc.rendimiento_override is not None
                else _match_override(rendimientos_por_partida, sp.codigo)
            )
            eq_ov = (
                alloc.equipos_override
                if alloc.equipos_override is not None
                else _match_override(equipos_por_partida, sp.codigo)
            )
            eff_eq = float(
                eq_ov
                if eq_ov is not None
                else (
                    spec.num_equipos_override
                    if spec.num_equipos_override is not None
                    else num_equipos
                )
            )
            eff_can_full = float(can_ov) if can_ov is not None else float(sp.cantidad)
            eff_pu = float(pu_ov) if pu_ov is not None else float(sp.precio_unitario_pem)

            wb.set_value(calc, r, 1, eff_can_full)  # A: Cantidad original del presupuesto
            wb.set_value(calc, r, 2, float(alloc.factor))  # B: Factor / peso asignado al elemento
            wb.set_formula(calc, r, 3, f"=ROUND(A{r}*B{r}, 4)")  # C: Cantidad asignada Q_i
            wb.set_value(calc, r, 4, eff_pu)  # D: Precio unitario PEM

            has_price_or_ci_override = (
                can_ov is not None
                or pu_ov is not None
                or coef_costes_indirectos is not None
            )
            if has_price_or_ci_override:
                wb.set_formula(calc, r, 5, f"=ROUND(A{r}*D{r}, 2)")  # E: BasePEM
                wb.set_formula(calc, r, 6, f"=ROUND(E{r}*B{r}, 2)")  # F: CostePEM_i
                wb.set_formula(calc, r, 7, f"=ROUND(E{r}*$J$1, 2)")  # G: BaseCI
                wb.set_formula(calc, r, 8, f"=ROUND(G{r}*B{r}, 2)")  # H: BAC_i
            else:
                wb.set_value(calc, r, 5, float(sp.coste_pem))  # E: BasePEM exacto
                wb.set_formula(calc, r, 6, f"=ROUND(E{r}*B{r}, 2)")  # F: CostePEM_i
                wb.set_value(calc, r, 7, float(sp.coste_con_ci))  # G: BaseCI exacto
                wb.set_formula(calc, r, 8, f"=ROUND(G{r}*B{r}, 2)")  # H: BAC_i

            wb.set_value(calc, r, 10, eff_eq)  # J: N_i equipos

            if rend_ov is not None:
                m_dur = "rendimiento_fisico"
                m_rend: float | None = float(rend_ov)
                wb.set_value(calc, r, 9, m_rend)
                wb.set_formula(calc, r, 11, f"=C{r}/(I{r}*J{r})")
            elif (
                fuente == "bc3"
                and usar_rendimiento_apu_bc3
                and sp.recurso_critico_horas_por_ud > 0.0
            ):
                m_dur = "apu_bc3_recurso_critico"
                m_rend = float(sp.recurso_critico_horas_por_ud)
                wb.set_value(calc, r, 9, m_rend)
                wb.set_formula(calc, r, 11, f"=(C{r}*I{r})/($K$1*J{r})")
            elif loe_cls is not None and sp.unidad.strip().lower() in ("mes", "meses"):
                sup_stats["partidas_loe_detectadas"] += 1
                sup_stats["codigos_loe"].append(sp.codigo)
                if el_pure_loe:
                    m_dur = "loe_hamaca_ud_mes"
                    sim_units = float(loe_cls.unidades_simultaneas_estimadas)
                    m_rend = sim_units
                    wb.set_value(calc, r, 9, sim_units)
                    wb.set_formula(calc, r, 11, f"=(C{r}*$L$1)/(I{r}*J{r})")
                else:
                    m_dur = "loe_hamaca_no_conductora"
                    sim_units = float(loe_cls.unidades_simultaneas_estimadas)
                    m_rend = None
                    wb.set_value(calc, r, 9, 1.0)
                    wb.set_value(calc, r, 11, 0.0)
            elif loe_cls is not None and not el_pure_loe:
                sup_stats["partidas_loe_detectadas"] += 1
                sup_stats["codigos_loe"].append(sp.codigo)
                m_dur = "loe_hamaca_no_conductora"
                m_rend = None
                wb.set_value(calc, r, 9, 1.0)
                wb.set_value(calc, r, 11, 0.0)
            elif sp.unidad.strip().lower() == "mes":
                m_dur = "unidad_temporal_mes"
                m_rend = None
                wb.set_value(calc, r, 9, float(dias_laborables_mes))
                wb.set_formula(calc, r, 11, f"=(C{r}*$L$1)/J{r}")
            elif eff_ing and loe_cls is None and spec.produccion_diaria_override is None:
                bank_res = resolve_engineering_productivity(
                    spec.lot_code or _classify_lot(sp)[0],
                    sp.unidad,
                    sp.resumen,
                    float(eff_pu) * float(eff_coef_ci),
                    default_prod_eur=el_prod,
                    bank=banco_empresa,
                )
                m_dur = bank_res.modo_duracion
                if bank_res.rendimiento_fisico is not None:
                    m_rend = float(bank_res.rendimiento_fisico)
                    wb.set_value(calc, r, 9, m_rend)
                    wb.set_formula(calc, r, 11, f"=C{r}/(I{r}*J{r})")
                    sup_stats["partidas_banco_fisico"] += 1
                else:
                    m_rend = float(bank_res.prod_diaria_eur)
                    wb.set_value(calc, r, 9, m_rend)
                    wb.set_formula(calc, r, 11, f"=H{r}/(I{r}*J{r})")
                    sup_stats["partidas_banco_oficio_eur"] += 1
            else:
                m_dur = "produccion_economica"
                m_rend = el_prod
                wb.set_value(calc, r, 9, el_prod)
                wb.set_formula(calc, r, 11, f"=H{r}/(I{r}*J{r})")

            comp_meta.append(
                {
                    "row": r,
                    "alloc": alloc,
                    "modo": m_dur,
                    "rend": m_rend,
                    "eq": eff_eq,
                    "eff_can_full": eff_can_full,
                    "eff_pu": eff_pu,
                    "max_eq": (float(bank_res.max_equipos_frente) if bank_res is not None else None),
                    "auto_crew": bool(
                        bank_res is not None
                        and eq_ov is None
                        and spec.num_equipos_override is None
                    ),
                    "sim": sim_units,
                }
            )
            curr_row += 1

        r_end = curr_row - 1
        sum_r = curr_row
        wb.set_value(calc, sum_r, 1, spec.codigo_elemento)
        wb.set_formula(calc, sum_r, 6, f"=ROUND(SUM(F{r_start}:F{r_end}), 2)")
        wb.set_formula(calc, sum_r, 8, f"=ROUND(SUM(H{r_start}:H{r_end}), 2)")
        if spec.duracion_fija_dias is not None:
            wb.set_value(calc, sum_r, 11, round(float(spec.duracion_fija_dias), 2))
        elif spec.relacion_interna == "paralelo":
            wb.set_formula(
                calc,
                sum_r,
                11,
                f"=MAX($N$1, ROUND(MAX(K{r_start}:K{r_end}), 2))",
            )
        else:
            wb.set_formula(
                calc,
                sum_r,
                11,
                f"=MAX($N$1, ROUND(SUM(K{r_start}:K{r_end}), 2))",
            )

        el_row_meta.append({"spec": spec, "sum_row": sum_r, "components": comp_meta})
        curr_row += 1

    wb.recalc()

    # Dimensionado inverso de cuadrillas (criterio ingenieril): N_i = ceil(D_1 / D_max)
    if eff_ing and float(duracion_maxima_tajo_dias) > 0.0:
        crews_changed = False
        for meta_c in el_row_meta:
            for cm_c in meta_c["components"]:
                if not cm_c.get("auto_crew") or not cm_c.get("max_eq"):
                    continue
                raw_d = wb.evaluate_cell(calc, cm_c["row"], 11)
                d1 = _to_json_scalar(raw_d)
                if not isinstance(d1, (int, float)):
                    continue
                n_c = compute_auto_crew_count(
                    float(d1), float(duracion_maxima_tajo_dias), int(cm_c["max_eq"])
                )
                if n_c > 1:
                    wb.set_value(calc, cm_c["row"], 10, float(n_c))
                    cm_c["eq"] = float(n_c)
                    sup_stats["partidas_con_cuadrillas_multiples"] += 1
                    crews_changed = True
        if crews_changed:
            wb.recalc()

    # Leer evaluaciones y capturar cualquier error de fórmula (#DIV/0!, #VALUE!, ...)
    formula_errors: list[ErrorFormulaDetalle] = []

    def _eval_num(row_i: int, col_i: int) -> float | None:
        val = wb.evaluate_cell(calc, row_i, col_i)
        err = _extract_formula_error(val)
        if err is not None:
            ref = f"{col_index_to_letter(col_i)}{row_i}"
            f_txt = wb.get_formula(calc, row_i, col_i)
            formula_errors.append(
                ErrorFormulaDetalle(
                    hoja=calc,
                    celda=ref,
                    error_excel=err,
                    formula=f_txt if isinstance(f_txt, str) else None,
                )
            )
            return None
        scalar = _to_json_scalar(val)
        return float(scalar) if isinstance(scalar, (int, float)) else None

    elementos_plan: list[ElementoEjecucionPlanificado] = []
    for idx, meta in enumerate(el_row_meta, start=1):
        spec = meta["spec"]
        sum_r = meta["sum_row"]
        el_pem = _eval_num(sum_r, 6)
        el_bac = _eval_num(sum_r, 8)
        el_dur = _eval_num(sum_r, 11)

        detalles: list[PartidaCondensadaDetalle] = []
        for cm in meta["components"]:
            r = cm["row"]
            alloc = cm["alloc"]
            sp = alloc.partida
            c_qty = _eval_num(r, 3)
            c_pem = _eval_num(r, 6)
            c_ci = _eval_num(r, 8)
            c_dur = _eval_num(r, 11)
            detalles.append(
                PartidaCondensadaDetalle(
                    orden_origen=sp.orden,
                    codigo=sp.codigo,
                    capitulo_origen=sp.capitulo_padre,
                    unidad=sp.unidad,
                    resumen=sp.resumen,
                    cantidad_original=round(float(cm["eff_can_full"]), 4),
                    factor_asignado=round(float(alloc.factor), 4),
                    cantidad_asignada=round(float(c_qty or 0.0), 4),
                    precio_unitario_pem=round(float(cm["eff_pu"]), 4),
                    coste_pem=round(float(c_pem or 0.0), 2),
                    coste_con_ci=round(float(c_ci or 0.0), 2),
                    modo_duracion_componente=cm["modo"],
                    rendimiento_aplicado=cm["rend"],
                    num_equipos=round(float(cm["eq"]), 2),
                    duracion_individual_dias=round(float(c_dur or 0.0), 2),
                    max_equipos_frente=cm.get("max_eq"),
                    unidades_simultaneas=cm.get("sim"),
                )
            )

        governing = max(
            detalles,
            key=lambda d: d.duracion_individual_dias,
            default=None,
        )
        codes_list = [d.codigo for d in detalles]
        pem_val = round(float(el_pem or 0.0), 2)
        bac_val = round(float(el_bac or 0.0), 2)
        dur_val = round(float(el_dur or 0.0), 2)
        rel_lbl = "MAX paralelo" if spec.relacion_interna == "paralelo" else "SUM serie"
        gov_txt = (
            f" | Conductora {governing.codigo} ({governing.duracion_individual_dias:g}d)"
            if governing is not None
            else ""
        )
        human_note = (
            f"EE {spec.codigo_elemento} ({spec.criterio}, {rel_lbl}) | "
            f"{len(detalles)} partidas | BAC {bac_val:.2f} EUR | PEM {pem_val:.2f} EUR{gov_txt}"
        )
        full_notes = append_cbs_trace_to_notes(
            human_note,
            ee_code=spec.codigo_elemento,
            cbs_account=spec.cbs_account or spec.codigo_elemento,
            criterion=spec.criterio,
            relation=spec.relacion_interna,
            bac=bac_val,
            pem=pem_val,
            partida_codes=codes_list,
            partidas_total_count=len(detalles),
            zone=spec.zona,
            governing_code=governing.codigo if governing else None,
        )
        elementos_plan.append(
            ElementoEjecucionPlanificado(
                orden=idx,
                codigo_elemento=spec.codigo_elemento,
                nombre_tarea=spec.nombre_tarea,
                criterio=spec.criterio,
                subcontrata_o_lote=spec.subcontrata_o_lote,
                zona=spec.zona,
                sistema_constructivo=spec.sistema_constructivo,
                capitulo_padre_wbs=spec.capitulo_padre_wbs,
                capitulo_origen_wbs=spec.capitulo_origen_wbs,
                es_subdivision_lote=spec.es_subdivision_lote,
                lot_code=spec.lot_code,
                nivel_relativo=1,
                relacion_interna=spec.relacion_interna,
                predecesoras_internas=list(spec.predecesoras_internas),
                num_partidas_condensadas=len(detalles),
                partida_conductora_codigo=governing.codigo if governing else None,
                partida_conductora_duracion_dias=(
                    governing.duracion_individual_dias if governing else None
                ),
                duracion_dias=dur_val,
                coste_pem=pem_val,
                bac_coste_con_ci=bac_val,
                codigos_partidas=codes_list,
                partidas_detalle=detalles,
                notas=full_notes,
            )
        )

    # 4a. Calendario efectivo: turnos y pérdida climática (solo trabajo productivo)
    if eff_ing and (float(factor_climatico_pct) > 0.0 or float(turnos_por_dia) > 1.0):
        cap_turnos = 1.0 + 0.85 * (max(1.0, min(3.0, float(turnos_por_dia))) - 1.0)
        clima = 1.0 + max(0.0, float(factor_climatico_pct)) / 100.0
        for el in elementos_plan:
            if el.codigo_elemento in pure_loe_codes:
                continue
            el.duracion_dias = round(max(float(duracion_minima_dias), el.duracion_dias * clima / cap_turnos), 2)
        sup_stats["calendario_efectivo"] = {
            "factor_climatico_pct": float(factor_climatico_pct),
            "turnos_por_dia": float(turnos_por_dia),
            "factor_capacidad_turnos": round(cap_turnos, 3),
        }

    if formula_errors:
        return PlanCondensacionCBSWBS(
            status="error",
            fuente=fuente,
            origen_identificador=origen_id,
            criterio_condensacion=crit_clean,
            relacion_interna_defecto=rel_default,
            coef_costes_indirectos=eff_coef_ci,
            errores_formula=formula_errors,
            error_code="excel_formula_error",
            mensaje="Se detectaron errores de fórmula al calcular los Elementos de Ejecución en formualizer.",
        ).model_dump(mode="json")

    # 4b. Red de precedencias constructiva (DAG con oficios, frentes escalonados y macro-olas)
    if not vincular_elementos_secuencialmente or modo_red_clean == "ninguna":
        eff_net_mode = "ninguna"
    elif modo_red_clean == "auto":
        eff_net_mode = (
            "constructiva"
            if (crit_clean == "subcapitulos_y_lotes" and not elementos_ejecucion)
            else "secuencial"
        )
    else:
        eff_net_mode = modo_red_clean

    if (
        eff_net_mode == "constructiva"
        and len(elementos_plan) > 1
        and not any(el.predecesoras_internas for el in elementos_plan)
    ):
        el_by_code: dict[str, ElementoEjecucionPlanificado] = {
            el.codigo_elemento: el for el in elementos_plan
        }
        ancestors_dag: dict[str, set[str]] = {el.codigo_elemento: set() for el in elementos_plan}
        descendants_dag: dict[str, set[str]] = {el.codigo_elemento: set() for el in elementos_plan}
        existing_pred_targets: dict[str, set[str]] = {
            el.codigo_elemento: set() for el in elementos_plan
        }

        def _safe_add_edge(pred_code: str, succ_code: str, suffix: str) -> bool:
            if (
                pred_code == succ_code
                or pred_code not in el_by_code
                or succ_code not in el_by_code
                or succ_code in ancestors_dag[pred_code]
            ):
                return False
            if pred_code in existing_pred_targets[succ_code]:
                return True
            el_by_code[succ_code].predecesoras_internas.append(f"{pred_code}:{suffix}")
            existing_pred_targets[succ_code].add(pred_code)
            new_anc = ancestors_dag[pred_code] | {pred_code}
            affected = {succ_code} | descendants_dag[succ_code]
            for node_c in affected:
                ancestors_dag[node_c] |= new_anc
            for anc_c in new_anc:
                descendants_dag[anc_c] |= affected
            return True

        def _spec_stage_info(
            spec_obj: _ElementSpec,
            el_obj: ElementoEjecucionPlanificado,
        ) -> tuple[int, int, bool]:
            base_w, base_st, is_tr = _LOT_STAGE_ORDER.get(
                spec_obj.lot_code or "", (2, 45, False)
            )
            ch_chain = _chapter_ancestor_chain(spec_obj.capitulo_origen_wbs)
            top_c = ch_chain[0] if ch_chain else (spec_obj.capitulo_origen_wbs or "")
            top_title_low = _norm_txt(cap_map[top_c].resumen) if top_c in cap_map else ""
            orig_title_low = (
                _norm_txt(cap_map[spec_obj.capitulo_origen_wbs].resumen)
                if spec_obj.capitulo_origen_wbs in cap_map
                else ""
            )
            joined = f"{top_title_low} {orig_title_low} {_norm_txt(el_obj.nombre_tarea)}"
            if any(
                kw in joined
                for kw in (
                    "seguridad y salud",
                    "estudio de seguridad",
                    "gestion de residuos",
                    "auscultacion",
                    "control arqueologico",
                )
            ):
                return (0, 90, True)
            if any(
                kw in top_title_low
                for kw in ("servicios afectados", "situaciones provisionales", "movimiento de tierras")
            ):
                return (1, base_st, False)
            if "superestructura de via" in top_title_low or "firme" in top_title_low:
                return (max(base_w, 3), max(base_st, 60), False)
            if any(
                kw in top_title_low
                for kw in ("reorganizacion de viales", "integracion urbana", "integracion ambiental")
            ):
                return (max(base_w, 3), base_st, False)
            return (base_w, base_st, is_tr)

        lag_fc_suffix = "FC" if abs(float(retardo_dias)) < 1e-6 else f"FC{float(retardo_dias):+g}d"
        lag_step = float(decalaje_frentes_dias)
        lag_cc_suffix = f"CC+{lag_step:g}d" if lag_step > 0.0 else "CC"

        front_buckets: dict[tuple[str, str], list[tuple[int, int, int, _ElementSpec, ElementoEjecucionPlanificado]]] = {}
        front_order: list[tuple[str, str]] = []
        transversal_items: list[tuple[_ElementSpec, ElementoEjecucionPlanificado]] = []

        for seq_idx, (sp_obj, el_obj) in enumerate(zip(specs, elementos_plan)):
            w_val, st_val, is_tr = _spec_stage_info(sp_obj, el_obj)
            if is_tr:
                transversal_items.append((sp_obj, el_obj))
            else:
                fk = (sp_obj.zona or "", sp_obj.capitulo_origen_wbs or el_obj.codigo_elemento)
                if fk not in front_buckets:
                    front_buckets[fk] = []
                    front_order.append(fk)
                front_buckets[fk].append((w_val, st_val, seq_idx, sp_obj, el_obj))

        front_entry: dict[tuple[str, str], str] = {}
        front_exit: dict[tuple[str, str], str] = {}
        front_wave: dict[tuple[str, str], int] = {}

        for fk in front_order:
            items_fk = sorted(front_buckets[fk], key=lambda tup: (tup[1], tup[2]))
            front_entry[fk] = items_fk[0][4].codigo_elemento
            front_exit[fk] = items_fk[-1][4].codigo_elemento
            front_wave[fk] = items_fk[0][0]
            for j in range(1, len(items_fk)):
                _safe_add_edge(
                    items_fk[j - 1][4].codigo_elemento,
                    items_fk[j][4].codigo_elemento,
                    lag_fc_suffix,
                )

        # Agrupar frentes por (zona, top_cap) -> subramas parent_cap
        by_top_branch: dict[tuple[str, str], dict[str, list[tuple[str, str]]]] = {}
        top_branch_order: list[tuple[str, str]] = []
        for fk in front_order:
            z_k, orig_cap = fk
            ch_chain = _chapter_ancestor_chain(orig_cap)
            top_cap = ch_chain[0] if ch_chain else orig_cap
            if len(ch_chain) >= 2:
                parent_cap = ch_chain[-2]
            elif ch_chain and ch_chain[0] != orig_cap:
                parent_cap = ch_chain[0]
            else:
                parent_cap = root_code
            tb_key = (z_k, top_cap)
            if tb_key not in by_top_branch:
                by_top_branch[tb_key] = {}
                top_branch_order.append(tb_key)
            by_top_branch[tb_key].setdefault(parent_cap, []).append(fk)

        top_entry: dict[tuple[str, str], str] = {}
        top_first_exit: dict[tuple[str, str], str] = {}
        top_wave: dict[tuple[str, str], int] = {}

        for tb_key in top_branch_order:
            parent_groups_dict = by_top_branch[tb_key]
            groups_list = list(parent_groups_dict.items())
            for p_code_g, fk_list in groups_list:
                if len(fk_list) <= 4 and p_code_g != root_code:
                    for j in range(1, len(fk_list)):
                        _safe_add_edge(
                            front_exit[fk_list[j - 1]],
                            front_entry[fk_list[j]],
                            "FC",
                        )
                else:
                    # Tren de trabajo escalonado en 3 frentes simultáneos (rolling wave)
                    for j in range(1, len(fk_list)):
                        _safe_add_edge(
                            front_entry[fk_list[j - 1]],
                            front_entry[fk_list[j]],
                            lag_cc_suffix,
                        )
                        if j >= 3:
                            _safe_add_edge(
                                front_exit[fk_list[j - 3]],
                                front_entry[fk_list[j]],
                                "FC",
                            )
            for b_idx in range(1, len(groups_list)):
                prev_grp = groups_list[b_idx - 1][1]
                curr_grp = groups_list[b_idx][1]
                _safe_add_edge(
                    front_entry[prev_grp[0]],
                    front_entry[curr_grp[0]],
                    lag_cc_suffix,
                )
                if b_idx >= 3:
                    release_grp = groups_list[b_idx - 3][1]
                    _safe_add_edge(
                        front_exit[release_grp[-1]],
                        front_entry[curr_grp[0]],
                        "FC",
                    )

            first_fk = groups_list[0][1][0]
            top_entry[tb_key] = front_entry[first_fk]
            top_first_exit[tb_key] = front_exit[first_fk]
            top_wave[tb_key] = min(front_wave[fk] for _, fk_l in groups_list for fk in fk_l)

        chapters_by_wave: dict[int, list[tuple[str, str]]] = {}
        for tb_key in top_branch_order:
            chapters_by_wave.setdefault(top_wave[tb_key], []).append(tb_key)

        sorted_waves = sorted(chapters_by_wave.keys())
        for w_idx, w_val in enumerate(sorted_waves):
            tb_list = chapters_by_wave[w_val]
            if w_idx > 0:
                prev_w = sorted_waves[w_idx - 1]
                prev_anchor = top_entry[chapters_by_wave[prev_w][0]]
                wave_lag = max(lag_step, 2.0)
                _safe_add_edge(prev_anchor, top_entry[tb_list[0]], f"CC+{wave_lag:g}d")
                if sorted_waves[0] == 1:
                    lead_wave1_tb = chapters_by_wave[1][0]
                    _safe_add_edge(
                        top_first_exit[lead_wave1_tb],
                        top_entry[tb_list[0]],
                        "FC",
                    )
            for k_idx in range(1, len(tb_list)):
                _safe_add_edge(
                    top_entry[tb_list[k_idx - 1]],
                    top_entry[tb_list[k_idx]],
                    lag_cc_suffix,
                )

        global_first_prod = front_entry[front_order[0]] if front_order else None
        for sp_obj, el_obj in transversal_items:
            fk = (sp_obj.zona or "", sp_obj.capitulo_origen_wbs or el_obj.codigo_elemento)
            anchor = front_entry.get(fk) or global_first_prod
            if anchor is not None and anchor != el_obj.codigo_elemento:
                _safe_add_edge(anchor, el_obj.codigo_elemento, "CC")

    # 4b'. Curado del hormigón: FC+Nd tras elementos cuya partida conductora es hormigón estructural
    if eff_ing and float(dias_curado_hormigon) > 0.0:
        conc_codes: set[str] = set()
        for el in elementos_plan:
            gov = next(
                (d for d in el.partidas_detalle if d.codigo == el.partida_conductora_codigo), None
            )
            if gov is not None and "hormig" in _norm_txt(gov.resumen) and _norm_txt(gov.unidad) in ("m3", "m2"):
                conc_codes.add(el.codigo_elemento)
        lag_cur = float(dias_curado_hormigon)
        n_cur = 0
        for el in elementos_plan:
            new_preds: list[str] = []
            for ps in el.predecesoras_internas:
                code_p, sep, suf = ps.rpartition(":")
                if sep and suf.strip().upper() == "FC" and code_p in conc_codes and code_p != el.codigo_elemento:
                    new_preds.append(f"{code_p}:FC+{lag_cur:g}d")
                    n_cur += 1
                else:
                    new_preds.append(ps)
            el.predecesoras_internas = new_preds
        sup_stats["vinculos_con_curado"] = n_cur
        sup_stats["dias_curado_hormigon"] = lag_cur

    # 4c. Elementos LOE puros: hamacas acotadas al horizonte productivo de la red
    if eff_ing and pure_loe_codes and len(elementos_plan) > len(pure_loe_codes):
        _link_seq = bool(vincular_elementos_secuencialmente and eff_net_mode != "ninguna")
        loe_els = [el for el in elementos_plan if el.codigo_elemento in pure_loe_codes]
        saved_dur = {el.codigo_elemento: el.duracion_dias for el in loe_els}
        for el in loe_els:
            el.duracion_dias = 0.0
        horizon = _compute_network_duration(
            elementos_plan,
            vincular_secuencialmente=_link_seq,
            tipo_vinculo=tipo_vinculo,
            retardo_dias=retardo_dias,
        )
        for el in loe_els:
            el.duracion_dias = round(min(saved_dur[el.codigo_elemento], horizon), 2)
        for _ in range(4):
            nd = _compute_network_duration(
                elementos_plan,
                vincular_secuencialmente=_link_seq,
                tipo_vinculo=tipo_vinculo,
                retardo_dias=retardo_dias,
            )
            if nd <= horizon + 0.01:
                break
            excess = nd - horizon
            for el in loe_els:
                el.duracion_dias = round(max(float(duracion_minima_dias), el.duracion_dias - excess), 2)
        sup_stats["horizonte_productivo_dias"] = round(horizon, 2)
        sup_stats["elementos_loe_acotados"] = [
            {"codigo": c, "duracion_original_dias": round(d, 2)} for c, d in saved_dur.items()
        ]

    # 5. Construir nodos WBS jerárquicos compatibles con import_wbs_tree
    total_pem = round(sum(el.coste_pem for el in elementos_plan), 2)
    total_bac = round(sum(el.bac_coste_con_ci for el in elementos_plan), 2)

    scope_origin_ci = 0.0
    seen_orig: set[tuple[int, str]] = set()
    for sp in scope_partidas:
        key = (sp.orden, sp.codigo)
        if key not in seen_orig:
            seen_orig.add(key)
            can_ov = _match_override(cantidades_por_partida, sp.codigo)
            pu_ov = _match_override(precios_por_partida, sp.codigo)
            if can_ov is not None or pu_ov is not None or coef_costes_indirectos is not None:
                c_eff = float(can_ov) if can_ov is not None else float(sp.cantidad)
                p_eff = float(pu_ov) if pu_ov is not None else float(sp.precio_unitario_pem)
                scope_origin_ci += round(c_eff * p_eff * eff_coef_ci, 2)
            else:
                scope_origin_ci += float(sp.coste_con_ci)
    scope_origin_ci = round(scope_origin_ci, 2)
    coverage_pct = (
        round((total_bac / scope_origin_ci) * 100.0, 2) if scope_origin_ci > 0 else 100.0
    )

    nodos_wbs: list[dict[str, Any]] = [
        {
            "code": root_code,
            "name": root_title,
            "task_type": "resumen",
            "relative_level": 0,
            "duration_days": 0.0,
            "cost": total_bac,
            "notes": f"EDT Condensada CBS–WBS ({crit_clean}) | {distinct_partidas_count} partidas -> {total_elements_count} elementos",
            "predecessor_codes": [],
        }
    ]
    summary_count = 1
    milestone_count = 0

    eff_hitos_cap = (
        incluir_hitos_por_capitulo
        if incluir_hitos_por_capitulo is not None
        else (crit_clean == "subcapitulos_y_lotes" and bool(incluir_hito_fin))
    )

    has_hierarchy_origins = any(
        bool(sp_s.capitulo_origen_wbs and sp_s.capitulo_origen_wbs in cap_map)
        for sp_s in specs
    )
    if conservar_jerarquia_capitulos and (
        (crit_clean in ("subcapitulos", "subcapitulos_y_lotes") and not elementos_ejecucion)
        or (bool(elementos_ejecucion) and has_hierarchy_origins)
    ):
        ancestor_caps_of_others: set[str] = {
            c
            for sp_s in specs
            for c in _chapter_ancestor_chain(sp_s.capitulo_origen_wbs)
            if c != sp_s.capitulo_origen_wbs
        }
        orig_cap_counts: dict[str, int] = {}
        for sp_s in specs:
            if sp_s.capitulo_origen_wbs:
                orig_cap_counts[sp_s.capitulo_origen_wbs] = (
                    orig_cap_counts.get(sp_s.capitulo_origen_wbs, 0) + 1
                )
        trie_root = _WbsTrieNode(code=root_code, title=root_title, rolled_cost=total_bac)

        for sp_obj, el in zip(specs, elementos_plan):
            ch_chain = _chapter_ancestor_chain(sp_obj.capitulo_origen_wbs)
            if (
                sp_obj.es_subdivision_lote
                or orig_cap_counts.get(sp_obj.capitulo_origen_wbs or "", 0) > 1
                or sp_obj.capitulo_origen_wbs in ancestor_caps_of_others
            ):
                anc_codes = ch_chain
            else:
                anc_codes = [c for c in ch_chain if c != sp_obj.capitulo_origen_wbs]

            curr_node = trie_root
            for ac in anc_codes:
                child = curr_node.subgroup_by_code.get(ac)
                if child is None:
                    cap_inf = cap_map.get(ac)
                    ac_title = f"[{ac}] {cap_inf.resumen}" if cap_inf is not None else ac
                    child = _WbsTrieNode(code=ac, title=ac_title)
                    curr_node.subgroup_by_code[ac] = child
                    curr_node.subgroups.append(child)
                child.rolled_cost += float(el.bac_coste_con_ci or 0.0)
                curr_node = child
            curr_node.leaves.append(el)

        def _collect_subtree_leaves(node: _WbsTrieNode) -> list[ElementoEjecucionPlanificado]:
            out: list[ElementoEjecucionPlanificado] = []
            for sub in node.subgroups:
                out.extend(_collect_subtree_leaves(sub))
            out.extend(node.leaves)
            return out

        def _compute_sinks(leaves_list: list[ElementoEjecucionPlanificado]) -> list[str]:
            if not leaves_list:
                return []
            if not vincular_elementos_secuencialmente or eff_net_mode == "ninguna":
                return []
            code_set = {lf.codigo_elemento for lf in leaves_list}
            if any(bool(lf.predecesoras_internas) for lf in leaves_list):
                refs: set[str] = set()
                for lf in leaves_list:
                    for p_sp in lf.predecesoras_internas:
                        tc = parse_wbs_predecessor_spec(p_sp, known_codes=code_set)[0]
                        if tc in code_set:
                            refs.add(tc)
                sinks_out = [
                    lf.codigo_elemento for lf in leaves_list if lf.codigo_elemento not in refs
                ]
                return sinks_out or [leaves_list[-1].codigo_elemento]
            return [leaves_list[-1].codigo_elemento]

        chapter_milestone_codes: list[str] = []

        def _emit_trie_group(grp: _WbsTrieNode, rel_lvl: int) -> None:
            nonlocal summary_count, milestone_count
            nodos_wbs.append(
                {
                    "code": grp.code,
                    "name": grp.title,
                    "task_type": "resumen",
                    "relative_level": rel_lvl,
                    "duration_days": 0.0,
                    "cost": round(grp.rolled_cost, 2),
                    "notes": f"Agrupación WBS {grp.code}",
                    "predecessor_codes": [],
                }
            )
            summary_count += 1
            for sub in grp.subgroups:
                _emit_trie_group(sub, rel_lvl + 1)
            for lf in grp.leaves:
                lf.nivel_relativo = rel_lvl + 1
                nodos_wbs.append(
                    {
                        "code": lf.codigo_elemento,
                        "name": lf.nombre_tarea,
                        "task_type": "normal",
                        "relative_level": rel_lvl + 1,
                        "duration_days": lf.duracion_dias,
                        "cost": lf.bac_coste_con_ci,
                        "notes": lf.notas,
                        "predecessor_codes": list(lf.predecesoras_internas),
                    }
                )
            if rel_lvl == 1 and eff_hitos_cap:
                sub_leaves = _collect_subtree_leaves(grp)
                sinks = _compute_sinks(sub_leaves)
                ch_m_code = f"HITO-CAP-{grp.code}"
                nodos_wbs.append(
                    {
                        "code": ch_m_code,
                        "name": f"Hito: Fin {grp.title}",
                        "task_type": "hito",
                        "relative_level": rel_lvl + 1,
                        "duration_days": 0.0,
                        "cost": 0.0,
                        "notes": f"Hito de fase capítulo {grp.code}",
                        "predecessor_codes": [f"{sc}:FC" for sc in sinks],
                    }
                )
                milestone_count += 1
                chapter_milestone_codes.append(ch_m_code)

        for top_sub in trie_root.subgroups:
            _emit_trie_group(top_sub, 1)

        for lf in trie_root.leaves:
            lf.nivel_relativo = 1
            nodos_wbs.append(
                {
                    "code": lf.codigo_elemento,
                    "name": lf.nombre_tarea,
                    "task_type": "normal",
                    "relative_level": 1,
                    "duration_days": lf.duracion_dias,
                    "cost": lf.bac_coste_con_ci,
                    "notes": lf.notas,
                    "predecessor_codes": list(lf.predecesoras_internas),
                }
            )

        if incluir_hito_fin:
            milestone_count += 1
            end_preds: list[str] = [f"{mc}:FC" for mc in chapter_milestone_codes]
            if trie_root.leaves and (
                chapter_milestone_codes or any(lf.predecesoras_internas for lf in trie_root.leaves)
            ):
                end_preds.extend(f"{sc}:FC" for sc in _compute_sinks(trie_root.leaves))
            nodos_wbs.append(
                {
                    "code": f"HITO-{root_code}",
                    "name": f"Hito: Fin {root_title}",
                    "task_type": "hito",
                    "relative_level": 1,
                    "duration_days": 0.0,
                    "cost": 0.0,
                    "notes": f"Hito de cierre EDT {root_code}",
                    "predecessor_codes": end_preds,
                }
            )
    else:
        # Agrupación plana / de 2 niveles para lotes, sistemas, zonificación o lista explícita
        parent_groups_ordered: list[str] = []
        elems_by_parent: dict[str | None, list[ElementoEjecucionPlanificado]] = {}
        title_by_parent: dict[str, str] = {}

        if conservar_jerarquia_capitulos and any(el.capitulo_padre_wbs for el in elementos_plan):
            for el in elementos_plan:
                p_k = el.capitulo_padre_wbs
                if p_k and p_k not in elems_by_parent:
                    parent_groups_ordered.append(p_k)
                elems_by_parent.setdefault(p_k, []).append(el)
            for spec in specs:
                if spec.capitulo_padre_wbs and spec.capitulo_padre_wbs not in title_by_parent:
                    title_by_parent[spec.capitulo_padre_wbs] = (
                        spec.capitulo_padre_titulo or spec.capitulo_padre_wbs
                    )
            for p_k in parent_groups_ordered:
                grp_elems = elems_by_parent[p_k]
                grp_cost = round(sum(e.bac_coste_con_ci for e in grp_elems), 2)
                nodos_wbs.append(
                    {
                        "code": p_k,
                        "name": title_by_parent.get(p_k, p_k),
                        "task_type": "resumen",
                        "relative_level": 1,
                        "duration_days": 0.0,
                        "cost": grp_cost,
                        "notes": f"Agrupación WBS {p_k}",
                        "predecessor_codes": [],
                    }
                )
                summary_count += 1
                for el in grp_elems:
                    el.nivel_relativo = 2
                    nodos_wbs.append(
                        {
                            "code": el.codigo_elemento,
                            "name": el.nombre_tarea,
                            "task_type": "normal",
                            "relative_level": 2,
                            "duration_days": el.duracion_dias,
                            "cost": el.bac_coste_con_ci,
                            "notes": el.notas,
                            "predecessor_codes": list(el.predecesoras_internas),
                        }
                    )
            for el in elems_by_parent.get(None, []):
                el.nivel_relativo = 1
                nodos_wbs.append(
                    {
                        "code": el.codigo_elemento,
                        "name": el.nombre_tarea,
                        "task_type": "normal",
                        "relative_level": 1,
                        "duration_days": el.duracion_dias,
                        "cost": el.bac_coste_con_ci,
                        "notes": el.notas,
                        "predecessor_codes": list(el.predecesoras_internas),
                    }
                )
        else:
            for el in elementos_plan:
                el.nivel_relativo = 1
                nodos_wbs.append(
                    {
                        "code": el.codigo_elemento,
                        "name": el.nombre_tarea,
                        "task_type": "normal",
                        "relative_level": 1,
                        "duration_days": el.duracion_dias,
                        "cost": el.bac_coste_con_ci,
                        "notes": el.notas,
                        "predecessor_codes": list(el.predecesoras_internas),
                    }
                )

        if incluir_hito_fin:
            milestone_count = 1
            nodos_wbs.append(
                {
                    "code": f"HITO-{root_code}",
                    "name": f"Hito: Fin {root_title}",
                    "task_type": "hito",
                    "relative_level": 1,
                    "duration_days": 0.0,
                    "cost": 0.0,
                    "notes": f"Hito de cierre EDT {root_code}",
                    "predecessor_codes": [],
                }
            )

    es_map: dict[str, float] = {}
    net_duration = _compute_network_duration(
        elementos_plan,
        vincular_secuencialmente=(vincular_elementos_secuencialmente and eff_net_mode != "ninguna"),
        tipo_vinculo=tipo_vinculo,
        retardo_dias=retardo_dias,
        es_out=es_map,
    )
    if eff_ing:
        dm = max(1.0, float(dias_laborables_mes))
        n_m = max(1, int(math.ceil(max(net_duration, 0.01) / dm)))
        buckets = [0.0] * n_m
        for el in elementos_plan:
            es0 = float(es_map.get(el.codigo_elemento, 0.0))
            dur0 = float(el.duracion_dias)
            if dur0 <= 0.0:
                buckets[min(n_m - 1, int(es0 // dm))] += el.bac_coste_con_ci
                continue
            for m_i in range(n_m):
                lo, hi = m_i * dm, (m_i + 1) * dm
                ov = max(0.0, min(hi, es0 + dur0) - max(lo, es0))
                if ov > 0.0:
                    buckets[m_i] += el.bac_coste_con_ci * ov / dur0
        tot_b = sum(buckets) or 1.0
        acc = 0.0
        curva: list[dict[str, Any]] = []
        for m_i, b in enumerate(buckets, start=1):
            acc += b
            curva.append({"mes": m_i, "coste": round(b, 2), "acumulado_pct": round(100.0 * acc / tot_b, 2)})
        avg_b = tot_b / n_m
        sup_stats["curva_s_mensual"] = curva
        sup_stats["ratio_pico_promedio"] = round(max(buckets) / avg_b, 2) if avg_b > 0 else 0.0
        if n_m >= 6 and sup_stats["ratio_pico_promedio"] > 2.5:
            sup_stats["aviso_flujo_caja"] = "Pico mensual > 2,5x el promedio: revisar escalonado de frentes."

    return PlanCondensacionCBSWBS(
        status="ok",
        fuente=fuente,
        origen_identificador=origen_id,
        criterio_condensacion=crit_clean,
        relacion_interna_defecto=rel_default,
        coef_costes_indirectos=eff_coef_ci,
        total_partidas_alcance_origen=distinct_partidas_count,
        total_elementos_ejecucion=total_elements_count,
        ratio_condensacion=ratio_cond,
        total_nodos_wbs=len(nodos_wbs),
        total_resumenes=summary_count,
        total_hitos=milestone_count,
        coste_alcance_origen_con_ci=scope_origin_ci,
        coste_total_pem=total_pem,
        bac_total_con_ci=total_bac,
        cobertura_presupuestaria_pct=coverage_pct,
        duracion_estimada_red_dias=net_duration,
        supuestos_ingenieriles=(
            {
                "criterio_ingenieril_aplicado": True,
                "duracion_maxima_tajo_dias": float(duracion_maxima_tajo_dias),
                "plazo_referencia_meses": float(plazo_referencia_meses),
                **sup_stats,
            }
            if eff_ing
            else {}
        ),
        elementos=elementos_plan,
        nodos_wbs=nodos_wbs,
    ).model_dump(mode="json")


def condensar_cbs_a_elementos_ejecucion(
    *,
    aplicar_criterio_ingenieril: bool | None = None,
    plazo_objetivo_meses: float | None = None,
    duracion_maxima_tajo_dias: float = 44.0,
    **kwargs: Any,
) -> dict[str, Any]:
    """Condensa partidas CBS en Elementos de Ejecución ($E_k$) listos para MS Project.

    Añade criterio ingenieril determinista: hamacas LOE (``ud·mes``), banco de productividad
    por oficio/unidad, cuadrillas automáticas y ajuste iterativo a ``plazo_objetivo_meses``.
    Por defecto se activa con ``subcapitulos_y_lotes`` o si se indica ``plazo_objetivo_meses``.
    """
    crit = str(kwargs.get("criterio_condensacion") or "subcapitulos").strip().lower()
    eff = (
        bool(aplicar_criterio_ingenieril)
        if aplicar_criterio_ingenieril is not None
        else (crit == "subcapitulos_y_lotes" or plazo_objetivo_meses is not None)
    )
    dias_mes = float(kwargs.get("dias_laborables_mes", 22.0))
    ref_meses = float(plazo_objetivo_meses) if plazo_objetivo_meses else 21.0
    plan = _condensar_core(
        aplicar_criterio_ingenieril=eff,
        duracion_maxima_tajo_dias=duracion_maxima_tajo_dias,
        plazo_referencia_meses=ref_meses,
        **kwargs,
    )
    if plazo_objetivo_meses is None or plan.get("status") != "ok":
        return plan

    target_days = float(plazo_objetivo_meses) * dias_mes
    boosts: dict[str, float] = {}
    user_eq = dict(kwargs.get("equipos_por_partida") or {})
    iterations = 0
    base_duration = float(plan.get("duracion_estimada_red_dias") or 0.0)
    for _ in range(8):
        dur = float(plan.get("duracion_estimada_red_dias") or 0.0)
        if dur <= target_days:
            break
        els = sorted(plan["elementos"], key=lambda e: e["duracion_dias"], reverse=True)
        top = els[: max(1, len(els) // 4)]
        progressed = False
        for el in top:
            code = el.get("partida_conductora_codigo")
            if not code or code in user_eq:
                continue
            det = next((d for d in el["partidas_detalle"] if d["codigo"] == code), None)
            if det is None or not det.get("max_equipos_frente"):
                continue
            cur_n = boosts.get(code, float(det["num_equipos"]))
            if cur_n < float(det["max_equipos_frente"]):
                boosts[code] = cur_n + 1.0
                progressed = True
        if not progressed:
            break
        iterations += 1
        kw2 = dict(kwargs)
        kw2["equipos_por_partida"] = {**boosts, **user_eq}
        plan = _condensar_core(
            aplicar_criterio_ingenieril=eff,
            duracion_maxima_tajo_dias=duracion_maxima_tajo_dias,
            plazo_referencia_meses=ref_meses,
            **kw2,
        )
        if plan.get("status") != "ok":
            return plan
    sup = plan.setdefault("supuestos_ingenieriles", {})
    sup.update(
        {
            "plazo_objetivo_meses": float(plazo_objetivo_meses),
            "plazo_objetivo_dias": round(target_days, 2),
            "duracion_sin_ajuste_dias": round(base_duration, 2),
            "duracion_final_dias": plan.get("duracion_estimada_red_dias"),
            "iteraciones_ajuste_cuadrillas": iterations,
            "plazo_cumplido": float(plan.get("duracion_estimada_red_dias") or 0.0) <= target_days,
            "cuadrillas_reforzadas": {k: v for k, v in boosts.items()},
        }
    )
    return plan
