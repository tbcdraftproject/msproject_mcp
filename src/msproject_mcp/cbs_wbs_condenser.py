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

import os
import unicodedata
from dataclasses import dataclass, field
from typing import Any, Literal

import formualizer as fz
from pydantic import BaseModel, Field

from msproject_mcp.analytics import append_cbs_trace_to_notes
from msproject_mcp.bc3_parser import BC3Document, parse_bc3_file
from msproject_mcp.excel_engine import (
    ErrorFormulaDetalle,
    ExcelCalculationEngine,
    _extract_formula_error,
    _to_json_scalar,
    col_index_to_letter,
)

MAX_UNCONDENSED_1TO1_ELEMENTS = 15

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
                preds = [p for p in el.predecesoras_internas if p in by_code]
                if all(p in ef_by_code for p in preds):
                    if not preds:
                        es = 0.0
                    else:
                        cands: list[float] = []
                        for p in preds:
                            p_es = es_by_code[p]
                            p_ef = ef_by_code[p]
                            if ltype == "FS":
                                cands.append(p_ef + lag)
                            elif ltype == "SS":
                                cands.append(p_es + lag)
                            elif ltype == "FF":
                                cands.append(p_ef + lag - el.duracion_dias)
                            else:
                                cands.append(p_es + lag - el.duracion_dias)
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
        return round(max(ef_by_code.values()), 2)

    if not vincular_secuencialmente or len(elementos) == 1:
        return round(max(el.duracion_dias for el in elementos), 2)

    prev_es = 0.0
    prev_ef = float(elementos[0].duracion_dias)
    max_ef = prev_ef
    lag = float(retardo_dias)
    ltype = str(tipo_vinculo or "FS").upper()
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
        ef = es + dur
        if ef > max_ef:
            max_ef = ef
        prev_es, prev_ef = es, ef
    return round(max_ef, 2)


def condensar_cbs_a_elementos_ejecucion(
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
) -> dict[str, Any]:
    """Condensa partidas CBS en Elementos de Ejecución ($E_k$) listos para MS Project."""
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
            limite=5000,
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

        elif elementos_ejecucion and not (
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
    specs: list[_ElementSpec] = []
    allocated_factor_by_partida: dict[tuple[int, str], float] = {}

    def _record_alloc(p: _SourcePartida, factor: float) -> _ComponentAllocation:
        k = (p.orden, p.codigo)
        allocated_factor_by_partida[k] = allocated_factor_by_partida.get(k, 0.0) + factor
        return _ComponentAllocation(
            partida=p,
            factor=factor,
            cantidad_asignada=round(p.cantidad * factor, 4),
        )

    scope_by_code_low: dict[str, list[_SourcePartida]] = {}
    for p in scope_partidas:
        scope_by_code_low.setdefault(p.codigo.lower(), []).append(p)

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
                    p_str = str(p_tok).strip().lower()
                    candidates = scope_by_code_low.get(p_str) or part_by_code_low.get(p_str, [])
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
                allocs: list[_ComponentAllocation] = []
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
                        capitulo_padre_wbs=el_zona,
                        capitulo_padre_titulo=el_zona,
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

        else:  # "subcapitulos" o "personalizado" sin lista explícita
            by_cap: dict[str, list[_SourcePartida]] = {}
            scope_cap_codes = {c.codigo for c in scope_chapters}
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

        for alloc in spec.allocations:
            sp = alloc.partida
            r = curr_row
            can_ov = _match_override(cantidades_por_partida, sp.codigo)
            pu_ov = _match_override(precios_por_partida, sp.codigo)
            rend_ov = _match_override(rendimientos_por_partida, sp.codigo)
            eq_ov = _match_override(equipos_por_partida, sp.codigo)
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
            elif sp.unidad.strip().lower() == "mes":
                m_dur = "unidad_temporal_mes"
                m_rend = None
                wb.set_value(calc, r, 9, float(dias_laborables_mes))
                wb.set_formula(calc, r, 11, f"=(C{r}*$L$1)/J{r}")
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

    # Decidir si agrupar bajo resúmenes intermedios (p. ej. zonas con múltiples subcapítulos o subcapítulos con padre común)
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

    milestone_count = 0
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

    net_duration = _compute_network_duration(
        elementos_plan,
        vincular_secuencialmente=vincular_elementos_secuencialmente,
        tipo_vinculo=tipo_vinculo,
        retardo_dias=retardo_dias,
    )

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
        elementos=elementos_plan,
        nodos_wbs=nodos_wbs,
    ).model_dump(mode="json")
