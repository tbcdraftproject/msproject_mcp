"""Criterio ingenieril determinista para el MCP.

Bloque 1: clasificación LOE / hamaca (``ud·mes``, alquileres, seguridad y salud...).
Bloque 2: banco paramétrico de productividad por oficio/unidad y dimensionado de cuadrillas.
Bloque 3: auditoría de calidad del cronograma (DCMA 14-Point + coherencia constructiva).

Todo el cálculo es determinista (Python puro); el LLM solo interpreta resultados.
"""

from __future__ import annotations

import math
import re
import unicodedata
from dataclasses import dataclass, field
from typing import Any

from pydantic import BaseModel, Field


def _norm(text: str) -> str:
    dec = unicodedata.normalize("NFD", str(text or ""))
    return " ".join("".join(c for c in dec if unicodedata.category(c) != "Mn").lower().split())


# ---------------------------------------------------------------------------
# Bloque 1: LOE / Hamaca
# ---------------------------------------------------------------------------
_RENTAL_KW = (
    "alquiler", "arrendamiento", "torreta", "valla", "caseta", "modulo",
    "semaforo", "baliza", "bomba", "grupo electrogeno",
)
_SUPPORT_KW = (
    "seguridad y salud", "estudio de seguridad", "gestion de residuos", "auscultacion",
    "control arqueologico", "supervision mensual", "vigilancia", "control de calidad",
    "supervision arqueologica",
)


@dataclass
class LOEClassification:
    es_loe: bool
    tipo: str  # "alquiler_ud_mes" | "soporte" | "ninguno"
    unidades_simultaneas_estimadas: float = 1.0
    motivo: str = ""


def classify_loe_partida(
    codigo: str,
    unidad: str,
    cantidad: float,
    resumen: str,
    capitulo_titulo: str = "",
    plazo_referencia_meses: float = 24.0,
) -> LOEClassification:
    """Detecta partidas de nivel de esfuerzo (no conductoras del calendario físico)."""
    u = _norm(unidad)
    txt = _norm(f"{resumen} {capitulo_titulo}")
    plazo = max(1.0, float(plazo_referencia_meses))
    if u in ("mes", "meses"):
        big = float(cantidad) > max(plazo * 1.25, 36.0)
        if big or any(k in txt for k in _RENTAL_KW):
            sim = max(1.0, float(round(float(cantidad) / plazo)))
            return LOEClassification(True, "alquiler_ud_mes", sim, "unidad temporal mes (alquiler/recurso continuo)")
        return LOEClassification(True, "soporte", 1.0, "unidad temporal mes (soporte)")
    if any(k in txt for k in _SUPPORT_KW):
        return LOEClassification(True, "soporte", 1.0, "partida de soporte/control (LOE)")
    return LOEClassification(False, "ninguno")


# ---------------------------------------------------------------------------
# Bloque 2: banco de productividad
# ---------------------------------------------------------------------------
# lote -> (producción diaria EUR por cuadrilla, máx. cuadrillas/frente, descripción cuadrilla)
_TRADE_BANK: dict[str, tuple[float, int, str]] = {
    "LOTE-DEM": (6000.0, 3, "Cuadrilla demolición (retro + martillo + peones)"),
    "LOTE-TIE": (14000.0, 4, "Equipo movimiento de tierras (excavadora + camiones)"),
    "LOTE-DRE": (5000.0, 3, "Cuadrilla zanja/tubería (retro + oficiales)"),
    "LOTE-EST": (9000.0, 4, "Cuadrilla estructuras (encofrado, ferralla, hormigonado)"),
    "LOTE-MET": (7000.0, 3, "Cuadrilla estructura metálica/montaje"),
    "LOTE-FIR": (16000.0, 3, "Tren de firmes (extendedora + compactadores)"),
    "LOTE-INS": (4500.0, 3, "Cuadrilla instalaciones eléctricas/sistemas"),
    "LOTE-SEG": (3000.0, 1, "Equipo seguridad/control"),
    "LOTE-URB": (4000.0, 3, "Cuadrilla urbanización/remates"),
}

# (lote, unidad, palabras clave opcionales) -> rendimiento físico por cuadrilla y día
_PHYSICAL_YIELDS: list[tuple[str, str, tuple[str, ...], float]] = [
    ("LOTE-TIE", "m3", ("zanja", "cimient"), 180.0),
    ("LOTE-TIE", "m3", ("terraplen", "zahorra", "relleno", "pedraplen"), 900.0),
    ("LOTE-TIE", "m3", (), 1200.0),
    ("LOTE-DRE", "m", ("colector", "tuber", "cuneta", "dren"), 40.0),
    ("LOTE-DRE", "ud", ("arquet", "pozo", "imbornal"), 2.5),
    ("LOTE-EST", "m", ("pilot",), 60.0),
    ("LOTE-EST", "m2", ("encofr",), 55.0),
    ("LOTE-EST", "kg", (), 1800.0),
    ("LOTE-EST", "m3", ("hormig",), 60.0),
    ("LOTE-MET", "kg", (), 1200.0),
    ("LOTE-FIR", "t", ("mezcla", "bitumin", "aglomerado", "filler"), 450.0),
    ("LOTE-FIR", "m2", (), 600.0),
    ("LOTE-FIR", "m", ("bordillo",), 120.0),
    ("LOTE-FIR", "m", ("carril", "via"), 90.0),
    ("LOTE-INS", "m", ("cable", "canaliz", "tuber"), 120.0),
]


@dataclass
class ProductivityResolution:
    modo_duracion: str  # "banco_ingenieril_fisico" | "banco_ingenieril_oficio_eur"
    rendimiento_fisico: float | None
    prod_diaria_eur: float
    max_equipos_frente: int
    cuadrilla_tipo: str


def resolve_engineering_productivity(
    lot_code: str,
    unidad: str,
    resumen: str,
    precio_unitario_con_ci: float,
    default_prod_eur: float = 5000.0,
    bank: dict[str, Any] | None = None,
) -> ProductivityResolution:
    if isinstance(bank, dict):
        lot_info = (bank.get("lotes_oficio") or {}).get(lot_code)
        if isinstance(lot_info, dict):
            prod_ref = float(lot_info.get("prod_diaria_eur") or default_prod_eur)
            max_eq = int(lot_info.get("max_equipos_frente") or 2)
            crew = str(lot_info.get("cuadrilla_tipo") or "Cuadrilla genérica")
        else:
            prod_ref, max_eq, crew = _TRADE_BANK.get(lot_code, (float(default_prod_eur), 2, "Cuadrilla genérica"))
        is_custom_bank = str(bank.get("bank_id") or "") not in ("", "estandar_obra_civil")
        raw_yields = bank.get("rendimientos_fisicos")
        yields_iter: list[tuple[str, str, tuple[str, ...], float, bool]] = []
        if isinstance(raw_yields, list):
            for item in raw_yields:
                if not isinstance(item, dict):
                    continue
                yields_iter.append(
                    (
                        str(item.get("lote") or ""),
                        _norm(str(item.get("unidad") or "")),
                        tuple(_norm(str(k)) for k in (item.get("palabras_clave") or []) if str(k).strip()),
                        float(item.get("rendimiento_diario") or 0.0),
                        bool(item.get("forzar", False)),
                    )
                )
        else:
            yields_iter = [(l, _norm(un), kws, r, False) for l, un, kws, r in _PHYSICAL_YIELDS]
    else:
        prod_ref, max_eq, crew = _TRADE_BANK.get(lot_code, (float(default_prod_eur), 2, "Cuadrilla genérica"))
        is_custom_bank = False
        yields_iter = [(l, _norm(un), kws, r, False) for l, un, kws, r in _PHYSICAL_YIELDS]

    u = _norm(unidad)
    txt = _norm(resumen)
    pu_ci = float(precio_unitario_con_ci or 0.0)
    for lot, unit, kws, rend, force in yields_iter:
        if lot != lot_code or unit != u or rend <= 0.0:
            continue
        if kws and not any(k in txt for k in kws):
            continue
        implied = rend * pu_ci
        if force or (is_custom_bank and pu_ci <= 0.0):
            return ProductivityResolution("banco_ingenieril_fisico", rend, prod_ref, max_eq, crew)
        lo_mult = 0.10 if is_custom_bank else 0.35
        hi_mult = 8.0 if is_custom_bank else 2.8
        if lo_mult * prod_ref <= implied <= hi_mult * prod_ref:
            return ProductivityResolution("banco_ingenieril_fisico", rend, prod_ref, max_eq, crew)
        break
    return ProductivityResolution("banco_ingenieril_oficio_eur", None, prod_ref, max_eq, crew)


def compute_auto_crew_count(
    duracion_1_equipo_dias: float,
    duracion_maxima_tajo_dias: float,
    max_equipos_frente: int,
) -> int:
    if duracion_maxima_tajo_dias <= 0 or duracion_1_equipo_dias <= duracion_maxima_tajo_dias:
        return 1
    return int(max(1, min(int(max_equipos_frente), math.ceil(duracion_1_equipo_dias / duracion_maxima_tajo_dias))))


# ---------------------------------------------------------------------------
# Bloque 3: auditoría de calidad del cronograma
# ---------------------------------------------------------------------------
@dataclass
class AuditTask:
    task_id: int
    name: str = ""
    unique_id: Any = None
    wbs: str = ""
    outline_level: int = 1
    is_summary: bool = False
    is_milestone: bool = False
    manual_scheduled: bool = False
    constraint_type: int = 0
    duration_days: float = 0.0
    percent_complete: float = 0.0
    cost: float = 0.0
    start: str | None = None
    finish: str | None = None
    predecessors: str = ""
    critical_flag: bool = False
    total_slack_days: float | None = None
    baseline_start: str | None = None
    resource_names: list[str] = field(default_factory=list)
    notes: str = ""


class DcmaIndicatorResult(BaseModel):
    id: str
    nombre: str
    valor: float
    umbral: float
    unidad: str = "%"
    cumple: bool
    tareas_afectadas: int = 0
    ejemplos: list[str] = Field(default_factory=list)


class EngineeringFinding(BaseModel):
    codigo: str
    severidad: str  # alta | media | baja
    descripcion: str
    ejemplos: list[str] = Field(default_factory=list)


class ScheduleQualityAuditReport(BaseModel):
    status: str = "ok"
    project_name: str = ""
    scope_chapter_id: int | None = None
    scope_chapter_name: str | None = None
    indice_calidad_global: float = 0.0
    calificacion: str = ""
    resumen_metricas: dict[str, Any] = Field(default_factory=dict)
    indicadores_dcma: list[DcmaIndicatorResult] = Field(default_factory=list)
    hallazgos_ingenieriles: list[EngineeringFinding] = Field(default_factory=list)
    recomendaciones_prioritarias: list[str] = Field(default_factory=list)


_PRED_RE = re.compile(
    r"^\s*(\d+)\s*(FS|SS|FF|SF|FC|CC|CF)?\s*(?:([+-])\s*(\d+(?:[.,]\d+)?)\s*([a-zA-Z%]*))?\s*$"
)


def parse_predecessor_links(raw: str) -> list[tuple[int, str, float]]:
    """Devuelve ``[(id, tipo FS/SS/FF/SF, lag_dias)]`` desde ``'3FS+2d,5CC-1d'``."""
    out: list[tuple[int, str, float]] = []
    for tok in re.split(r"[;,]", str(raw or "")):
        if not tok.strip():
            continue
        m = _PRED_RE.match(tok)
        if not m:
            continue
        t = (m.group(2) or "FS").upper().replace("FC", "FS").replace("CC", "SS").replace("CF", "SF")
        lag = 0.0
        if m.group(3):
            lag = float(m.group(4).replace(",", "."))
            if m.group(5).lower().startswith("%"):
                lag = 0.0
            if m.group(3) == "-":
                lag = -lag
        out.append((int(m.group(1)), t, lag))
    return out


_PHASE_RULES: list[tuple[int, tuple[str, ...]]] = [
    (1, ("movimiento de tierras", "excavacion", "desbroce", "demolicion", "terraplen", "drenaje", "colector", "servicios afectados")),
    (2, ("cimentacion", "pilote", "zapata", "estribo", "pila ", "pilas", "subestructura")),
    (3, ("tablero", "superestructura", "forjado", "cubierta", "viga")),
    (4, ("firme", "paviment", "aglomerado", "acabado", "señalizacion", "carril", "balasto")),
]
_LOE_NAME_KW = _RENTAL_KW + _SUPPORT_KW


def _phase_of(name: str) -> int | None:
    n = _norm(name)
    phases = [ph for ph, kws in _PHASE_RULES if any(k in n for k in kws)]
    return max(phases) if phases else None


def _is_loe_name(name: str) -> bool:
    n = _norm(name)
    return any(k in n for k in _LOE_NAME_KW)


def _grade(score: float) -> str:
    if score >= 90:
        return "Excelente"
    if score >= 75:
        return "Buena"
    if score >= 55:
        return "Mejorable"
    return "Deficiente"


def _parse_date(raw: str | None):
    from datetime import datetime

    if not raw:
        return None
    s = str(raw).strip()[:10]
    try:
        return datetime.strptime(s, "%Y-%m-%d")
    except ValueError:
        return None


def build_schedule_quality_audit_report(
    *,
    project_name: str,
    tasks: list[AuditTask],
    scope_chapter_id: int | None = None,
    scope_chapter_name: str | None = None,
    duracion_maxima_dias: float = 44.0,
    holgura_maxima_dias: float = 44.0,
    incluir_reglas_constructivas: bool = True,
    limite_ejemplos: int = 10,
) -> ScheduleQualityAuditReport:
    lim = max(1, int(limite_ejemplos))
    leaves = [t for t in tasks if not t.is_summary]
    work = [t for t in leaves if not t.is_milestone]
    ids = {t.task_id for t in tasks}
    by_id = {t.task_id: t for t in tasks}
    n_leaf = max(1, len(leaves))
    n_work = max(1, len(work))

    links: dict[int, list[tuple[int, str, float]]] = {
        t.task_id: [l for l in parse_predecessor_links(t.predecessors) if l[0] in ids] for t in tasks
    }
    successors: dict[int, int] = {}
    for tid, lks in links.items():
        for p, _, _ in lks:
            successors[p] = successors.get(p, 0) + 1

    def _names(ts: list[AuditTask]) -> list[str]:
        return [f"[{t.task_id}] {t.name}" for t in ts[:lim]]

    indicators: list[DcmaIndicatorResult] = []

    def _add(id_: str, nombre: str, afect: list[AuditTask], base: int, umbral: float, unidad: str = "%") -> None:
        val = round(100.0 * len(afect) / max(1, base), 2) if unidad == "%" else float(len(afect))
        indicators.append(
            DcmaIndicatorResult(
                id=id_, nombre=nombre, valor=val, umbral=umbral, unidad=unidad,
                cumple=val <= umbral, tareas_afectadas=len(afect), ejemplos=_names(afect),
            )
        )

    first_last = {t.task_id for t in leaves if not links[t.task_id]}
    # Una única tarea inicial y final es legítima: se toleran como máximo 1 de cada.
    no_pred = [t for t in leaves if not links[t.task_id] and not (t.is_milestone and False)]
    no_succ = [t for t in leaves if successors.get(t.task_id, 0) == 0]
    allowed = 2  # inicio/fin de proyecto
    _add("DCMA-01a", "Tareas sin predecesora", no_pred[allowed:] if len(no_pred) > allowed else [], n_leaf, 5.0)
    _add("DCMA-01b", "Tareas sin sucesora", no_succ[allowed:] if len(no_succ) > allowed else [], n_leaf, 5.0)
    del first_last
    summ_links = [t for t in tasks if t.is_summary and links[t.task_id]]
    _add("DCMA-01c", "Vínculos en tareas resumen", summ_links, 1, 0.0, "ud")
    neg = [t for t in leaves if any(l[2] < 0 for l in links[t.task_id])]
    _add("DCMA-02", "Adelantos (lead) negativos", neg, n_leaf, 0.0)
    pos = [t for t in leaves if any(l[2] > 0 for l in links[t.task_id])]
    _add("DCMA-03", "Retardos (lag) positivos", pos, n_leaf, 5.0)
    total_links = sum(len(v) for v in links.values())
    fs = sum(1 for v in links.values() for l in v if l[1] == "FS")
    sf = [t for t in leaves if any(l[1] == "SF" for l in links[t.task_id])]
    fs_pct = round(100.0 * fs / total_links, 2) if total_links else 100.0
    indicators.append(
        DcmaIndicatorResult(
            id="DCMA-04", nombre="Vínculos FS (mínimo 90%) y ausencia de SF", valor=fs_pct, umbral=90.0,
            cumple=(fs_pct >= 90.0 and not sf), tareas_afectadas=len(sf), ejemplos=_names(sf),
        )
    )
    hard = [t for t in leaves if t.constraint_type in (2, 3, 5, 7) or t.manual_scheduled]
    _add("DCMA-05", "Restricciones duras / tareas manuales", hard, n_leaf, 5.0)
    hf = [t for t in work if (t.total_slack_days or 0.0) > holgura_maxima_dias]
    _add("DCMA-06", f"Holgura total > {holgura_maxima_dias:g} d", hf, n_work, 5.0)
    nf = [t for t in work if (t.total_slack_days is not None and t.total_slack_days < 0)]
    _add("DCMA-07", "Holgura negativa", nf, 1, 0.0, "ud")
    hd = [t for t in work if t.duration_days > duracion_maxima_dias and not _is_loe_name(t.name)]
    _add("DCMA-08", f"Duración > {duracion_maxima_dias:g} d (excluye LOE)", hd, n_work, 5.0)
    nores = [t for t in work if not t.resource_names and t.cost <= 0]
    _add("DCMA-10", "Tareas sin recursos ni coste", nores, n_work, 20.0)
    nobl = [t for t in work if not t.baseline_start]
    _add("DCMA-14", "Tareas sin línea base", nobl, n_work, 100.0)
    notr = [t for t in work if "[CBS_TRACE" not in (t.notes or "")]
    _add("CBS-01", "Tareas sin trazabilidad [CBS_TRACE]", notr, n_work, 100.0)

    findings: list[EngineeringFinding] = []
    if incluir_reglas_constructivas:
        # Orden tecnológico invertido dentro del mismo padre (por nivel de esquema + WBS)
        order = {t.task_id: i for i, t in enumerate(tasks)}
        parent_of: dict[int, int | None] = {}
        stack: list[AuditTask] = []
        for t in tasks:
            while stack and stack[-1].outline_level >= t.outline_level:
                stack.pop()
            parent_of[t.task_id] = stack[-1].task_id if stack else None
            stack.append(t)

        def _ancestors_succ(tid: int) -> set[int]:
            out: set[int] = set()
            fr = [tid]
            rev: dict[int, list[int]] = {}
            for k, v in links.items():
                for p, _, _ in v:
                    rev.setdefault(p, []).append(k)
            while fr:
                cur = fr.pop()
                for s in rev.get(cur, []):
                    if s not in out:
                        out.add(s)
                        fr.append(s)
            return out

        inverted: list[str] = []
        phases = {t.task_id: _phase_of(t.name) for t in work}
        for t in work:
            ph = phases.get(t.task_id)
            if ph is None or ph < 3:
                continue
            for s in _ancestors_succ(t.task_id):
                sp = phases.get(s)
                if sp is not None and sp < ph and by_id[s] in work and (sp <= 2):
                    inverted.append(f"[{t.task_id}] {t.name} → precede a [{s}] {by_id[s].name}")
                    break
        del order, parent_of
        if inverted:
            findings.append(EngineeringFinding(
                codigo="SECUENCIA_TECNOLOGICA_INVERTIDA", severidad="alta",
                descripcion="Trabajos de superestructura/firmes preceden a tierras, drenaje o cimentación.",
                ejemplos=inverted[:lim],
            ))
        # Curado del hormigón
        cur: list[str] = []
        for t in work:
            n = _norm(t.name)
            if "hormig" in n and t.duration_days < 7:
                for s in _ancestors_succ(t.task_id):
                    sn = _norm(by_id[s].name)
                    if any(k in sn for k in ("tablero", "descimbr", "carga", "pretens")):
                        lk = [l for l in links[s] if l[0] == t.task_id]
                        if lk and all(l[1] == "FS" and l[2] <= 0 for l in lk):
                            cur.append(f"[{t.task_id}] {t.name} → [{s}] {by_id[s].name}")
                            break
        if cur:
            findings.append(EngineeringFinding(
                codigo="CURADO_HORMIGON_NO_CONSIDERADO", severidad="media",
                descripcion="Hormigón estructural enlazado FS+0d con tarea de carga/descimbrado sin plazo de curado (≥7 d).",
                ejemplos=cur[:lim],
            ))
        # LOE en ruta crítica
        loe_crit = [t for t in work if t.critical_flag and _is_loe_name(t.name)]
        if loe_crit:
            findings.append(EngineeringFinding(
                codigo="LOE_EN_RUTA_CRITICA", severidad="alta",
                descripcion="Tareas de alquiler/soporte (LOE) marcadas como críticas; deben ser hamacas no conductoras.",
                ejemplos=_names(loe_crit),
            ))
        # Flujo de caja concentrado
        dated = [(t, _parse_date(t.start), _parse_date(t.finish)) for t in work if t.cost > 0]
        dated = [(t, s, f) for t, s, f in dated if s and f]
        if dated:
            from datetime import timedelta

            t0 = min(s for _, s, _ in dated)
            t1 = max(f for _, _, f in dated)
            months = max(1, int((t1 - t0).days / 30.4) + 1)
            buckets = [0.0] * months
            for t, s, f in dated:
                span = max(1, (f - s).days + 1)
                for d in range(span):
                    m = min(months - 1, int(((s + timedelta(days=d)) - t0).days / 30.4))
                    buckets[m] += t.cost / span
            total = sum(buckets)
            avg = total / months if months else 0.0
            peak = max(buckets) if buckets else 0.0
            ratio = round(peak / avg, 2) if avg > 0 else 0.0
            first_share = buckets[0] / total if total > 0 else 0.0
            if months >= 6 and (ratio > 2.5 or first_share > 0.25):
                findings.append(EngineeringFinding(
                    codigo="FLUJO_CAJA_CONCENTRADO", severidad="media",
                    descripcion=f"Pico mensual/promedio={ratio}, mes 1 = {round(first_share*100,1)}% del coste.",
                ))
            resumen_flujo = {"meses": months, "pico_sobre_promedio": ratio, "porcentaje_mes_1": round(first_share * 100, 1)}
        else:
            resumen_flujo = {}
    else:
        resumen_flujo = {}

    # Puntuación: penalización proporcional por indicador incumplido + hallazgos
    penal = 0.0
    weights = {"DCMA-01a": 10, "DCMA-01b": 10, "DCMA-02": 8, "DCMA-03": 5, "DCMA-04": 8,
               "DCMA-05": 10, "DCMA-06": 6, "DCMA-07": 10, "DCMA-08": 8, "DCMA-10": 3}
    for ind in indicators:
        w = weights.get(ind.id)
        if w and not ind.cumple:
            over = (ind.valor - ind.umbral) / max(ind.umbral, 5.0) if ind.id != "DCMA-04" else 1.0
            penal += w * min(1.0, max(0.3, over))
    for f in findings:
        penal += {"alta": 12, "media": 6, "baja": 2}.get(f.severidad, 2)
    score = round(max(0.0, 100.0 - penal), 1)

    recs: list[str] = []
    for ind in indicators:
        if not ind.cumple and ind.id in weights:
            recs.append(f"{ind.id} {ind.nombre}: {ind.valor}{ind.unidad if ind.unidad=='%' else ''} (umbral {ind.umbral})")
    for f in findings:
        recs.append(f"{f.codigo}: {f.descripcion}")

    return ScheduleQualityAuditReport(
        status="ok",
        project_name=project_name,
        scope_chapter_id=scope_chapter_id,
        scope_chapter_name=scope_chapter_name,
        indice_calidad_global=score,
        calificacion=_grade(score),
        resumen_metricas={
            "total_tareas": len(tasks), "tareas_hoja": len(leaves), "hitos": sum(1 for t in leaves if t.is_milestone),
            "resumenes": sum(1 for t in tasks if t.is_summary), "vinculos": total_links, "flujo_caja": resumen_flujo,
        },
        indicadores_dcma=indicators,
        hallazgos_ingenieriles=findings,
        recomendaciones_prioritarias=recs[:10],
    )
