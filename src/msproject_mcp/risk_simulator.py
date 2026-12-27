"""Simulador cuantitativo de riesgo de plazo y coste (Monte Carlo / Beta-PERT y Triangular).

Módulo de biblioteca estándar pura (sin dependencias externas) que ejecuta análisis
integrado de riesgo sobre propuestas editables de ``ProposalStore``:
- Distribuciones Beta-PERT (parámetro ``lambda`` configurable) y Triangular.
- Modulación opcional de colas por oficio (``LOTE-TIE``, ``LOTE-DRE``, ``LOTE-EST``, ...).
- Detección y tratamiento ingenieril de hamacas / LOE (no contaminan el Tornado de plazo
  y su coste escala proporcionalmente con el horizonte productivo simulado).
- Acoplamiento integrado plazo → coste (elasticidad + sobrecoste indirecto diario extra + JCL).
- Estadística completa: percentiles P10/P20/P50/P70/P80/P90/P95, fechas reales con calendario
  laboral, histogramas con curva S acumulada, Índice de Criticidad (CI %), correlación de
  Spearman exacta (con manejo de empates), Índice de Sensibilidad SSI, *swing* P10–P90,
  detección de amenazas subcríticas (*merge bias*) y recomendaciones ejecutivas.
"""

from __future__ import annotations

from datetime import date, datetime, time
import math
import random
import time as _time
import unicodedata
from typing import Any

from msproject_mcp.engineering_rules import _is_loe_name
from msproject_mcp.project_adapter import parse_wbs_predecessor_spec
from msproject_mcp.work_calendar import (
    MINUTES_PER_DAY,
    advance_work_minutes,
    count_working_days_between,
    next_workday_start,
    normalize_calendario_config,
    resolve_holidays_for_years,
)

RISK_PROFILES: dict[str, dict[str, Any]] = {
    "bajo": {
        "nombre": "Bajo (obra muy definida / repetitiva)",
        "dur": (0.92, 1.00, 1.18),
        "cost": (0.96, 1.00, 1.10),
    },
    "medio": {
        "nombre": "Medio (obra civil / edificación estándar)",
        "dur": (0.88, 1.00, 1.32),
        "cost": (0.94, 1.00, 1.16),
    },
    "alto": {
        "nombre": "Alto (subterránea / rehabilitación / servicios afectados)",
        "dur": (0.85, 1.00, 1.55),
        "cost": (0.92, 1.00, 1.28),
    },
    "personalizado": {
        "nombre": "Personalizado (factores manuales)",
        "dur": (0.88, 1.00, 1.32),
        "cost": (0.94, 1.00, 1.16),
    },
}

_LOT_UNCERTAINTY_SCALE: dict[str, float] = {
    "LOTE-TIE": 1.15,
    "LOTE-DRE": 1.12,
    "LOTE-DEM": 1.12,
    "LOTE-EST": 1.00,
    "LOTE-FIR": 1.00,
    "LOTE-MET": 0.98,
    "LOTE-INS": 0.92,
    "LOTE-URB": 0.90,
    "LOTE-SEG": 0.85,
}

_TRANSVERSAL_CHAPTER_KW: tuple[str, ...] = (
    "seguridad y salud",
    "estudio de seguridad",
    "gestion de residuos",
    "seguimiento ambiental",
    "control de calidad",
    "auscultacion",
)


def _norm_txt(text: str | None) -> str:
    dec = unicodedata.normalize("NFD", str(text or ""))
    return " ".join("".join(c for c in dec if unicodedata.category(c) != "Mn").lower().split())


def _safe_float(val: Any, default: float) -> float:
    try:
        out = float(val)
        return out if math.isfinite(out) else default
    except (TypeError, ValueError):
        return default


def _safe_opt_float(val: Any) -> float | None:
    if val is None or val == "":
        return None
    try:
        out = float(val)
        return out if math.isfinite(out) else None
    except (TypeError, ValueError):
        return None


def _clamp_triplet(
    opt: float,
    ml: float,
    pess: float,
    *,
    lo: float = 0.1,
    hi: float = 5.0,
) -> tuple[float, float, float]:
    o = min(max(opt, lo), hi)
    m = min(max(ml, lo), hi)
    p = min(max(pess, lo), hi)
    if m < o:
        o = m
    if p < m:
        p = m
    return round(o, 4), round(m, 4), round(p, 4)


def _is_pure_loe_el(el: dict[str, Any]) -> bool:
    """Equivalente autónomo a ``proposal_store._is_pure_loe_element`` sin import circular."""
    dets = el.get("partidas_detalle") or []
    if dets and all(
        str(d.get("modo_duracion_componente") or "").startswith("loe_hamaca")
        for d in dets
    ):
        return True
    if str(el.get("lot_code") or "").strip().upper() == "LOTE-SEG":
        return True
    if "seguridad, salud" in _norm_txt(str(el.get("subcontrata_o_lote") or "")):
        return True
    return False


def list_risk_profiles() -> list[dict[str, Any]]:
    """Devuelve la lista serializable de perfiles de incertidumbre soportados."""
    out: list[dict[str, Any]] = []
    for pid, meta in RISK_PROFILES.items():
        d_opt, d_ml, d_pess = meta["dur"]
        c_opt, c_ml, c_pess = meta["cost"]
        out.append(
            {
                "id": pid,
                "nombre": meta["nombre"],
                "factor_optimista_plazo": d_opt,
                "factor_mas_probable_plazo": d_ml,
                "factor_pesimista_plazo": d_pess,
                "factor_optimista_coste": c_opt,
                "factor_mas_probable_coste": c_ml,
                "factor_pesimista_coste": c_pess,
            }
        )
    return out


def default_riesgo_config() -> dict[str, Any]:
    """Devuelve la configuración por defecto para simulación Monte Carlo / PERT."""
    return {
        "perfil_incertidumbre": "medio",
        "distribucion": "pert",
        "lambda_pert": 4.0,
        "iteraciones": 2000,
        "semilla": 42,
        "modular_por_oficio": True,
        "excluir_hamacas_loe": True,
        "elasticidad_plazo_coste": 0.35,
        "coste_indirecto_diario_extra_eur": 0.0,
        "factor_optimista_plazo": 0.88,
        "factor_mas_probable_plazo": 1.00,
        "factor_pesimista_plazo": 1.32,
        "factor_optimista_coste": 0.94,
        "factor_mas_probable_coste": 1.00,
        "factor_pesimista_coste": 1.16,
        "plazo_objetivo_dias": None,
        "fecha_objetivo": None,
        "presupuesto_objetivo_eur": None,
        "overrides_elementos": {},
    }


def _normalize_element_override(raw_ov: Any) -> dict[str, Any] | None:
    if not isinstance(raw_ov, dict):
        return None
    out: dict[str, Any] = {}
    if "activo_riesgo" in raw_ov and raw_ov["activo_riesgo"] is not None:
        out["activo_riesgo"] = bool(raw_ov["activo_riesgo"])
    for key in (
        "optimista_dias",
        "mas_probable_dias",
        "pesimista_dias",
        "coste_optimista_eur",
        "coste_mas_probable_eur",
        "coste_pesimista_eur",
    ):
        val = _safe_opt_float(raw_ov.get(key))
        if val is not None and val >= 0.0:
            out[key] = round(val, 4)
    return out if out else None


def normalize_riesgo_config(raw: dict[str, Any] | None) -> dict[str, Any]:
    """Normaliza y valida una configuración de simulación de riesgo."""
    cfg = default_riesgo_config()
    if not isinstance(raw, dict):
        return cfg

    perfil = str(raw.get("perfil_incertidumbre") or cfg["perfil_incertidumbre"]).strip().lower()
    if perfil not in RISK_PROFILES:
        perfil = "medio"
    cfg["perfil_incertidumbre"] = perfil

    prof_dur = RISK_PROFILES[perfil]["dur"]
    prof_cost = RISK_PROFILES[perfil]["cost"]
    if perfil != "personalizado":
        d_opt = _safe_float(raw.get("factor_optimista_plazo"), prof_dur[0]) if "factor_optimista_plazo" in raw else prof_dur[0]
        d_ml = _safe_float(raw.get("factor_mas_probable_plazo"), prof_dur[1]) if "factor_mas_probable_plazo" in raw else prof_dur[1]
        d_pess = _safe_float(raw.get("factor_pesimista_plazo"), prof_dur[2]) if "factor_pesimista_plazo" in raw else prof_dur[2]
        c_opt = _safe_float(raw.get("factor_optimista_coste"), prof_cost[0]) if "factor_optimista_coste" in raw else prof_cost[0]
        c_ml = _safe_float(raw.get("factor_mas_probable_coste"), prof_cost[1]) if "factor_mas_probable_coste" in raw else prof_cost[1]
        c_pess = _safe_float(raw.get("factor_pesimista_coste"), prof_cost[2]) if "factor_pesimista_coste" in raw else prof_cost[2]
    else:
        d_opt = _safe_float(raw.get("factor_optimista_plazo"), cfg["factor_optimista_plazo"])
        d_ml = _safe_float(raw.get("factor_mas_probable_plazo"), cfg["factor_mas_probable_plazo"])
        d_pess = _safe_float(raw.get("factor_pesimista_plazo"), cfg["factor_pesimista_plazo"])
        c_opt = _safe_float(raw.get("factor_optimista_coste"), cfg["factor_optimista_coste"])
        c_ml = _safe_float(raw.get("factor_mas_probable_coste"), cfg["factor_mas_probable_coste"])
        c_pess = _safe_float(raw.get("factor_pesimista_coste"), cfg["factor_pesimista_coste"])

    cfg["factor_optimista_plazo"], cfg["factor_mas_probable_plazo"], cfg["factor_pesimista_plazo"] = (
        _clamp_triplet(d_opt, d_ml, d_pess)
    )
    cfg["factor_optimista_coste"], cfg["factor_mas_probable_coste"], cfg["factor_pesimista_coste"] = (
        _clamp_triplet(c_opt, c_ml, c_pess)
    )

    dist = str(raw.get("distribucion") or cfg["distribucion"]).strip().lower()
    cfg["distribucion"] = dist if dist in ("pert", "triangular") else "pert"

    lam = _safe_float(raw.get("lambda_pert"), cfg["lambda_pert"])
    cfg["lambda_pert"] = round(min(max(lam, 1.0), 8.0), 2)

    try:
        iters = int(raw.get("iteraciones", cfg["iteraciones"]))
    except (TypeError, ValueError):
        iters = cfg["iteraciones"]
    cfg["iteraciones"] = min(max(iters, 100), 15000)

    if "semilla" in raw:
        if raw["semilla"] is None or raw["semilla"] == "":
            cfg["semilla"] = None
        else:
            try:
                cfg["semilla"] = int(raw["semilla"])
            except (TypeError, ValueError):
                cfg["semilla"] = 42

    if "modular_por_oficio" in raw:
        cfg["modular_por_oficio"] = bool(raw["modular_por_oficio"])
    if "excluir_hamacas_loe" in raw:
        cfg["excluir_hamacas_loe"] = bool(raw["excluir_hamacas_loe"])

    elast = _safe_float(raw.get("elasticidad_plazo_coste"), cfg["elasticidad_plazo_coste"])
    cfg["elasticidad_plazo_coste"] = round(min(max(elast, 0.0), 1.0), 3)

    ci_extra = _safe_float(
        raw.get("coste_indirecto_diario_extra_eur"),
        cfg["coste_indirecto_diario_extra_eur"],
    )
    cfg["coste_indirecto_diario_extra_eur"] = round(max(0.0, ci_extra), 2)

    plazo_obj = _safe_opt_float(raw.get("plazo_objetivo_dias"))
    cfg["plazo_objetivo_dias"] = round(plazo_obj, 2) if (plazo_obj is not None and plazo_obj > 0.0) else None

    f_obj = raw.get("fecha_objetivo")
    if isinstance(f_obj, str) and f_obj.strip():
        cand = f_obj.strip()[:10]
        try:
            date.fromisoformat(cand)
            cfg["fecha_objetivo"] = cand
        except ValueError:
            cfg["fecha_objetivo"] = None
    else:
        cfg["fecha_objetivo"] = None

    pres_obj = _safe_opt_float(raw.get("presupuesto_objetivo_eur"))
    cfg["presupuesto_objetivo_eur"] = (
        round(pres_obj, 2) if (pres_obj is not None and pres_obj > 0.0) else None
    )

    raw_ovs = raw.get("overrides_elementos")
    clean_ovs: dict[str, dict[str, Any]] = {}
    if isinstance(raw_ovs, dict):
        for raw_k, raw_v in raw_ovs.items():
            code = str(raw_k or "").strip()
            if not code:
                continue
            norm_ov = _normalize_element_override(raw_v)
            if norm_ov:
                clean_ovs[code] = norm_ov
    cfg["overrides_elementos"] = clean_ovs
    return cfg


def _sample_beta_pert(
    rng: random.Random,
    opt: float,
    ml: float,
    pess: float,
    lam: float = 4.0,
) -> float:
    """Genera una muestra Beta-PERT en ``[opt, pess]`` con moda ``ml``."""
    if pess <= opt + 1e-9:
        return opt
    span = pess - opt
    ml_c = min(max(ml, opt), pess)
    alpha = max(1e-3, 1.0 + lam * (ml_c - opt) / span)
    beta = max(1e-3, 1.0 + lam * (pess - ml_c) / span)
    return opt + span * rng.betavariate(alpha, beta)


def _sample_triangular(
    rng: random.Random,
    opt: float,
    ml: float,
    pess: float,
) -> float:
    """Genera una muestra Triangular en ``[opt, pess]`` con moda ``ml``."""
    if pess <= opt + 1e-9:
        return opt
    ml_c = min(max(ml, opt), pess)
    return rng.triangular(opt, pess, ml_c)


def _percentile_sorted(sorted_vals: list[float], q: float) -> float:
    """Percentil lineal interpolado sobre una lista previamente ordenada."""
    if not sorted_vals:
        return 0.0
    n = len(sorted_vals)
    if n == 1:
        return sorted_vals[0]
    pos = (max(0.0, min(100.0, q)) / 100.0) * (n - 1)
    lo = int(math.floor(pos))
    hi = min(n - 1, lo + 1)
    frac = pos - lo
    return sorted_vals[lo] + (sorted_vals[hi] - sorted_vals[lo]) * frac


def _build_histogram(
    sorted_vals: list[float],
    num_bins: int = 18,
    unit_key: str = "dias",
) -> list[dict[str, Any]]:
    """Construye histograma uniforme y curva acumulada porcentual (0–100%)."""
    if not sorted_vals:
        return []
    n = len(sorted_vals)
    v_min = sorted_vals[0]
    v_max = sorted_vals[-1]
    decimals = 2 if unit_key == "dias" else 0
    if v_max <= v_min + 1e-9:
        return [
            {
                "bin_inicio": round(v_min, decimals),
                "bin_fin": round(v_max, decimals),
                "centro": round(v_min, decimals),
                "frecuencia": n,
                "porcentaje": 100.0,
                "acumulado_pct": 100.0,
            }
        ]
    bins = max(4, min(30, int(num_bins)))
    width = (v_max - v_min) / bins
    counts = [0] * bins
    for val in sorted_vals:
        idx = int((val - v_min) / width)
        if idx >= bins:
            idx = bins - 1
        elif idx < 0:
            idx = 0
        counts[idx] += 1

    out: list[dict[str, Any]] = []
    cum = 0
    for i, c in enumerate(counts):
        cum += c
        b0 = v_min + i * width
        b1 = v_max if i == bins - 1 else (b0 + width)
        out.append(
            {
                "bin_inicio": round(b0, decimals),
                "bin_fin": round(b1, decimals),
                "centro": round(0.5 * (b0 + b1), decimals),
                "frecuencia": c,
                "porcentaje": round((c / n) * 100.0, 2),
                "acumulado_pct": round((cum / n) * 100.0, 2),
            }
        )
    return out


def _rank_vector(vals: list[float]) -> list[float]:
    """Calcula rangos medios (1-based) con resolución exacta de empates en O(N log N)."""
    n = len(vals)
    if n == 0:
        return []
    order = sorted(range(n), key=vals.__getitem__)
    ranks = [0.0] * n
    i = 0
    while i < n:
        j = i + 1
        vi = vals[order[i]]
        while j < n and vals[order[j]] == vi:
            j += 1
        avg_rank = 0.5 * (i + j - 1) + 1.0
        for k in range(i, j):
            ranks[order[k]] = avg_rank
        i = j
    return ranks


def _spearman_rank_corr(
    xs: list[float],
    y_ranks: list[float],
    y_mean: float,
    y_ss: float,
) -> float:
    """Correlación de Spearman exacta entre ``xs`` y un vector ya rankeado ``y_ranks``."""
    n = len(xs)
    if n < 3 or y_ss <= 1e-12:
        return 0.0
    x_ranks = _rank_vector(xs)
    x_mean = sum(x_ranks) / n
    num = 0.0
    x_ss = 0.0
    for xr, yr in zip(x_ranks, y_ranks):
        dx = xr - x_mean
        x_ss += dx * dx
        num += dx * (yr - y_mean)
    if x_ss <= 1e-12:
        return 0.0
    r = num / math.sqrt(x_ss * y_ss)
    return max(-1.0, min(1.0, r))


def _pearson_corr(xs: list[float], ys: list[float]) -> float:
    n = len(xs)
    if n < 3:
        return 0.0
    mx = sum(xs) / n
    my = sum(ys) / n
    num = 0.0
    xx = 0.0
    yy = 0.0
    for x, y in zip(xs, ys):
        dx = x - mx
        dy = y - my
        num += dx * dy
        xx += dx * dx
        yy += dy * dy
    if xx <= 1e-12 or yy <= 1e-12:
        return 0.0
    return max(-1.0, min(1.0, num / math.sqrt(xx * yy)))


def _compute_swing(samples_x: list[float], totals_y: list[float]) -> float:
    """Diferencia media de ``totals_y`` entre el decil superior P90 y el inferior P10 de ``samples_x``."""
    n = len(samples_x)
    if n < 10:
        return 0.0
    k = max(1, n // 10)
    order = sorted(range(n), key=samples_x.__getitem__)
    low_mean = sum(totals_y[idx] for idx in order[:k]) / k
    high_mean = sum(totals_y[idx] for idx in order[-k:]) / k
    return high_mean - low_mean


def _resolve_task_bounds(
    base_val: float,
    *,
    f_opt: float,
    f_ml: float,
    f_pess: float,
    lot_scale: float,
    modular: bool,
    ov_opt: float | None,
    ov_ml: float | None,
    ov_pess: float | None,
    min_floor: float = 0.0,
) -> tuple[float, float, float, bool]:
    """Resuelve ``(opt, ml, pess, has_override)`` respetando invariante ``min_floor <= opt <= ml <= pess``."""
    has_ov = any(v is not None for v in (ov_opt, ov_ml, ov_pess))
    if has_ov:
        ml = ov_ml if ov_ml is not None else base_val
        opt = ov_opt if ov_opt is not None else min(ml, base_val * f_opt)
        pess = ov_pess if ov_pess is not None else max(ml, base_val * f_pess)
        opt = max(min_floor, opt)
        ml = max(min_floor, ml)
        pess = max(min_floor, pess)
        if opt > ml:
            ml = opt
        if pess < ml:
            pess = ml
        return opt, ml, pess, True

    if base_val <= 1e-9:
        return 0.0, 0.0, 0.0, False

    if modular:
        sc = max(0.3, float(lot_scale))
        eff_opt = max(0.2, f_ml - (f_ml - f_opt) * sc)
        eff_pess = max(f_ml, f_ml + (f_pess - f_ml) * sc)
    else:
        eff_opt = f_opt
        eff_pess = f_pess

    opt = max(min_floor, base_val * eff_opt)
    ml = max(opt, base_val * f_ml)
    pess = max(ml, base_val * eff_pess)
    return opt, ml, pess, False


def _merge_config_with_override(
    base_raw: dict[str, Any] | None,
    override_raw: dict[str, Any] | None,
) -> dict[str, Any]:
    merged = dict(base_raw) if isinstance(base_raw, dict) else {}
    if isinstance(override_raw, dict):
        base_ovs = dict(merged.get("overrides_elementos") or {})
        for k, v in override_raw.items():
            if k == "limpiar_overrides" and v:
                base_ovs = {}
            elif k == "overrides_elementos" and isinstance(v, dict):
                for ek, ev in v.items():
                    ek_clean = str(ek or "").strip()
                    if not ek_clean:
                        continue
                    if ev is None or (isinstance(ev, dict) and ev.get("limpiar")):
                        base_ovs.pop(ek_clean, None)
                    else:
                        base_ovs[ek_clean] = ev
            elif k == "perfil_incertidumbre":
                merged[k] = v
                # Si se cambia de perfil sin pasar factores explícitos, dejar que normalize aplique los del perfil
                prof_id = str(v or "").strip().lower()
                if prof_id in RISK_PROFILES and prof_id != "personalizado":
                    for fk in (
                        "factor_optimista_plazo",
                        "factor_mas_probable_plazo",
                        "factor_pesimista_plazo",
                        "factor_optimista_coste",
                        "factor_mas_probable_coste",
                        "factor_pesimista_coste",
                    ):
                        if fk not in override_raw:
                            merged.pop(fk, None)
            else:
                merged[k] = v
        merged["overrides_elementos"] = base_ovs
    return normalize_riesgo_config(merged)


def simulate_proposal_monte_carlo(
    prop: dict[str, Any],
    *,
    config_override: dict[str, Any] | None = None,
    fecha_inicio: str | None = None,
) -> dict[str, Any]:
    """Ejecuta una simulación integrada Monte Carlo (plazo + coste) sobre una propuesta."""
    t0 = _time.perf_counter()
    pid = str(prop.get("propuesta_id") or "PROP")
    version = int(prop.get("version") or 1)
    plan = prop.get("plan") or {}
    cfg_plan = prop.get("config") or {}
    nodos_wbs = list(plan.get("nodos_wbs") or [])
    elementos = list(plan.get("elementos") or [])
    el_by_code: dict[str, dict[str, Any]] = {
        str(e.get("codigo_elemento") or ""): e for e in elementos if e.get("codigo_elemento")
    }

    eff_cfg = _merge_config_with_override(prop.get("riesgo_config"), config_override)
    n_iter = int(eff_cfg["iteraciones"])
    use_pert = eff_cfg["distribucion"] == "pert"
    lam = float(eff_cfg["lambda_pert"])
    modular = bool(eff_cfg["modular_por_oficio"])
    excluir_loe = bool(eff_cfg["excluir_hamacas_loe"])
    elast = float(eff_cfg["elasticidad_plazo_coste"])
    ci_extra_dia = float(eff_cfg["coste_indirecto_diario_extra_eur"])
    overrides = eff_cfg["overrides_elementos"]

    eff_fecha_raw = str(
        fecha_inicio or prop.get("fecha_inicio_referencia") or "2027-01-11"
    ).strip()[:10]
    try:
        d0 = date.fromisoformat(eff_fecha_raw)
    except ValueError:
        d0 = date(2027, 1, 11)
    cal_norm = normalize_calendario_config(prop.get("calendario_config"))

    # --- 1. Construir topología de hojas idéntica a ProposalStore._build_audit_tasks_from_proposal ---
    default_type_en = str(cfg_plan.get("tipo_vinculo_en") or "FS").upper()
    if default_type_en not in ("FS", "SS", "FF", "SF"):
        default_type_en = "FS"
    default_lag = _safe_float(cfg_plan.get("retardo_dias"), 0.0)
    seq_link = bool(cfg_plan.get("vincular_elementos_secuencialmente", True)) and (
        str(cfg_plan.get("modo_red") or "constructiva").lower() != "ninguna"
    )

    summary_title_by_code: dict[str, str] = {}
    leaf_nodes: list[dict[str, Any]] = []
    leaf_codes: list[str] = []
    leaf_types: list[str] = []
    idx_by_code: dict[str, int] = {}
    normal_indices: list[int] = []

    for idx_wbs, node in enumerate(nodos_wbs, start=1):
        code = str(node.get("code") or f"N-{idx_wbs}")
        ttype = str(node.get("task_type") or "normal").lower()
        rel_lvl = int(node.get("relative_level") or 0)
        if ttype == "resumen":
            if rel_lvl > 0:
                summary_title_by_code[code] = _norm_txt(str(node.get("name") or ""))
            continue
        li = len(leaf_nodes)
        leaf_nodes.append(node)
        leaf_codes.append(code)
        leaf_types.append(ttype)
        idx_by_code[code] = li
        if ttype == "normal":
            normal_indices.append(li)

    # Fallback si una propuesta carece de nodos_wbs
    if not leaf_nodes and elementos:
        for idx_el, el in enumerate(elementos, start=1):
            code = str(el.get("codigo_elemento") or f"EE-{idx_el}")
            li = len(leaf_nodes)
            fake_node = {
                "code": code,
                "name": str(el.get("nombre_tarea") or code),
                "task_type": "normal",
                "duration_days": _safe_float(el.get("duracion_dias"), 0.0),
                "cost": _safe_float(el.get("bac_coste_con_ci"), 0.0),
                "predecessor_codes": list(el.get("predecesoras_internas") or []),
            }
            leaf_nodes.append(fake_node)
            leaf_codes.append(code)
            leaf_types.append("normal")
            idx_by_code[code] = li
            normal_indices.append(li)

    n_leaves = len(leaf_nodes)
    if n_leaves == 0:
        return {
            "status": "error",
            "error_code": "empty_proposal",
            "message": "La propuesta no contiene elementos ni nodos WBS simulables.",
        }

    _LT_CODE = {"FS": 0, "SS": 1, "FF": 2, "SF": 3}
    default_lt_int = _LT_CODE[default_type_en]

    has_explicit_normal_preds = any(
        bool(leaf_nodes[i].get("predecessor_codes")) for i in normal_indices
    )
    preds: list[list[tuple[int, int, float]]] = [[] for _ in range(n_leaves)]
    succs: list[list[tuple[int, int, float]]] = [[] for _ in range(n_leaves)]

    for i in range(n_leaves):
        for raw_p in leaf_nodes[i].get("predecessor_codes") or []:
            t_code, ltype, lag = parse_wbs_predecessor_spec(
                str(raw_p),
                known_codes=idx_by_code,
                default_type_en=default_type_en,  # type: ignore[arg-type]
                default_lag_days=default_lag,
            )
            pid_i = idx_by_code.get(t_code)
            if pid_i is not None and pid_i != i:
                edge = (pid_i, _LT_CODE[ltype], float(lag))
                if edge not in preds[i]:
                    preds[i].append(edge)
                    succs[pid_i].append((i, edge[1], edge[2]))

    if not has_explicit_normal_preds and seq_link and len(normal_indices) > 1:
        for prev_i, curr_i in zip(normal_indices, normal_indices[1:]):
            edge = (prev_i, default_lt_int, default_lag)
            if edge not in preds[curr_i]:
                preds[curr_i].append(edge)
                succs[prev_i].append((curr_i, default_lt_int, default_lag))

    for i in range(n_leaves):
        if leaf_types[i] == "hito" and not preds[i] and seq_link:
            sinks = [x for x in normal_indices if not succs[x]]
            if not sinks and normal_indices:
                sinks = [normal_indices[-1]]
            for sk in sinks:
                if sk != i:
                    preds[i].append((sk, 0, 0.0))
                    succs[sk].append((i, 0, 0.0))

    # Orden topológico (tolerante a ciclos)
    in_deg = [len(preds[i]) for i in range(n_leaves)]
    ready = [i for i in range(n_leaves) if in_deg[i] == 0]
    topo_order: list[int] = []
    seen_topo = [False] * n_leaves
    head = 0
    while head < len(ready):
        u = ready[head]
        head += 1
        seen_topo[u] = True
        topo_order.append(u)
        for v, _, _ in succs[u]:
            in_deg[v] -= 1
            if in_deg[v] == 0 and not seen_topo[v]:
                ready.append(v)
    if len(topo_order) < n_leaves:
        for i in range(n_leaves):
            if not seen_topo[i]:
                topo_order.append(i)

    # --- 2. Identificar Hamacas / LOE ---
    def _has_transversal_ancestor(code_str: str) -> bool:
        for s_code, s_title in summary_title_by_code.items():
            if not s_title:
                continue
            if code_str == s_code or code_str.startswith(s_code + "."):
                if any(kw in s_title for kw in _TRANSVERSAL_CHAPTER_KW):
                    return True
        return False

    has_non_hito_succ = [
        any(leaf_types[sid] != "hito" for sid, _, _ in succs[i])
        for i in range(n_leaves)
    ]
    is_hammock = [False] * n_leaves
    if excluir_loe:
        for i in normal_indices:
            code = leaf_codes[i]
            ov = overrides.get(code)
            if isinstance(ov, dict) and (
                ov.get("activo_riesgo") is True
                or ov.get("optimista_dias") is not None
                or ov.get("pesimista_dias") is not None
            ):
                continue
            el = el_by_code.get(code) or {}
            name_str = str(el.get("nombre_tarea") or leaf_nodes[i].get("name") or code)
            if _is_pure_loe_el(el):
                is_hammock[i] = True
            elif not has_non_hito_succ[i] and (
                _is_loe_name(name_str) or _has_transversal_ancestor(code)
            ):
                is_hammock[i] = True

    # Salvaguarda: no degenerar si todos los nodos normales resultasen hamaca
    if normal_indices and all(is_hammock[i] for i in normal_indices):
        is_hammock = [False] * n_leaves

    is_sink_hammock = [
        is_hammock[i]
        and not any(
            leaf_types[sid] != "hito" and not is_hammock[sid]
            for sid, _, _ in succs[i]
        )
        for i in range(n_leaves)
    ]
    is_anchor_loe = [is_hammock[i] and not is_sink_hammock[i] for i in range(n_leaves)]

    # --- 3. Pase determinista base (duraciones, BAC, holguras, criticidad determinista) ---
    d_base = [max(0.0, _safe_float(leaf_nodes[i].get("duration_days"), 0.0)) for i in range(n_leaves)]
    bac_by_leaf: list[float] = []
    for i in range(n_leaves):
        code = leaf_codes[i]
        el = el_by_code.get(code)
        if el is not None:
            bac_by_leaf.append(max(0.0, _safe_float(el.get("bac_coste_con_ci"), 0.0)))
        else:
            bac_by_leaf.append(max(0.0, _safe_float(leaf_nodes[i].get("cost"), 0.0)))

    def _forward_pass(durs: list[float], ignore_sinks: bool) -> tuple[list[float], list[float], float]:
        es = [0.0] * n_leaves
        ef = [0.0] * n_leaves
        t_end = 0.0
        for u in topo_order:
            if ignore_sinks and is_sink_hammock[u]:
                ef[u] = durs[u]
                continue
            du = durs[u]
            pe = preds[u]
            if pe:
                mx = 0.0
                for pid_i, lt, lag in pe:
                    if ignore_sinks and is_sink_hammock[pid_i]:
                        continue
                    if lt == 0:
                        cand = ef[pid_i] + lag
                    elif lt == 1:
                        cand = es[pid_i] + lag
                    elif lt == 2:
                        cand = ef[pid_i] + lag - du
                    else:
                        cand = es[pid_i] + lag - du
                    if cand > mx:
                        mx = cand
                es[u] = mx
            ef_u = es[u] + du
            ef[u] = ef_u
            if ef_u > t_end:
                t_end = ef_u
        return es, ef, t_end

    _es_all, _ef_all, t_det_all = _forward_pass(d_base, ignore_sinks=False)
    es_det, _ef_det, t_base_prod = _forward_pass(d_base, ignore_sinks=True)

    lf_det = [t_base_prod] * n_leaves
    ls_det = [t_base_prod - d_base[i] for i in range(n_leaves)]
    for u in reversed(topo_order):
        if is_sink_hammock[u]:
            continue
        du = d_base[u]
        mn = t_base_prod
        has_sc = False
        for sid, lt, lag in succs[u]:
            if is_sink_hammock[sid]:
                continue
            has_sc = True
            if lt == 0:
                cand = ls_det[sid] - lag
            elif lt == 1:
                cand = ls_det[sid] - lag + du
            elif lt == 2:
                cand = lf_det[sid] - lag
            else:
                cand = lf_det[sid] - lag + du
            if cand < mn:
                mn = cand
        lf_det[u] = min(t_base_prod, mn) if has_sc else t_base_prod
        ls_det[u] = lf_det[u] - du

    det_crit = [
        (not is_sink_hammock[i]) and (leaf_types[i] != "hito") and ((ls_det[i] - es_det[i]) <= 0.01)
        for i in range(n_leaves)
    ]

    # Pre-resolver parámetros de muestreo de cada hoja
    f_d_opt = float(eff_cfg["factor_optimista_plazo"])
    f_d_ml = float(eff_cfg["factor_mas_probable_plazo"])
    f_d_pess = float(eff_cfg["factor_pesimista_plazo"])
    f_c_opt = float(eff_cfg["factor_optimista_coste"])
    f_c_ml = float(eff_cfg["factor_mas_probable_coste"])
    f_c_pess = float(eff_cfg["factor_pesimista_coste"])

    dur_bounds: list[tuple[float, float, float]] = []
    cost_bounds_ratio: list[tuple[float, float, float]] = []
    has_ov_flag = [False] * n_leaves
    active_stoch = [False] * n_leaves
    has_cost_ov = [False] * n_leaves

    for i in range(n_leaves):
        code = leaf_codes[i]
        el = el_by_code.get(code) or {}
        lot = str(el.get("lot_code") or "").strip().upper()
        lot_scale = _LOT_UNCERTAINTY_SCALE.get(lot, 1.0)
        ov = overrides.get(code) if isinstance(overrides.get(code), dict) else None
        activo_ov = ov.get("activo_riesgo") if ov is not None else None

        ov_d_opt = ov.get("optimista_dias") if ov is not None else None
        ov_d_ml = ov.get("mas_probable_dias") if ov is not None else None
        ov_d_pess = ov.get("pesimista_dias") if ov is not None else None

        ov_c_opt = ov.get("coste_optimista_eur") if ov is not None else None
        ov_c_ml = ov.get("coste_mas_probable_eur") if ov is not None else None
        ov_c_pess = ov.get("coste_pesimista_eur") if ov is not None else None

        if leaf_types[i] == "hito" or d_base[i] <= 1e-9 or activo_ov is False or is_hammock[i]:
            d_o = d_m = d_p = d_base[i]
            d_has_ov = any(v is not None for v in (ov_d_opt, ov_d_ml, ov_d_pess)) or (activo_ov is False)
            is_st = False
        else:
            d_o, d_m, d_p, d_has_ov = _resolve_task_bounds(
                d_base[i],
                f_opt=f_d_opt,
                f_ml=f_d_ml,
                f_pess=f_d_pess,
                lot_scale=lot_scale,
                modular=modular,
                ov_opt=ov_d_opt,
                ov_ml=ov_d_ml,
                ov_pess=ov_d_pess,
                min_floor=0.0,
            )
            is_st = (d_p > d_o + 1e-9)

        dur_bounds.append((d_o, d_m, d_p))
        active_stoch[i] = is_st

        bac_u = bac_by_leaf[i]
        c_has_ov = any(v is not None for v in (ov_c_opt, ov_c_ml, ov_c_pess))
        has_cost_ov[i] = c_has_ov
        if bac_u <= 1e-9 or (activo_ov is False and not c_has_ov):
            cost_bounds_ratio.append((1.0, 1.0, 1.0))
        elif c_has_ov:
            co, cm, cp, _ = _resolve_task_bounds(
                bac_u,
                f_opt=f_c_opt,
                f_ml=f_c_ml,
                f_pess=f_c_pess,
                lot_scale=lot_scale,
                modular=modular,
                ov_opt=ov_c_opt,
                ov_ml=ov_c_ml,
                ov_pess=ov_c_pess,
                min_floor=0.0,
            )
            cost_bounds_ratio.append((co / bac_u, cm / bac_u, cp / bac_u))
        elif is_hammock[i]:
            # Coste LOE escala con T_sim / T_base_prod (sin ruido extra salvo override)
            cost_bounds_ratio.append((1.0, 1.0, 1.0))
        else:
            co, cm, cp, _ = _resolve_task_bounds(
                1.0,
                f_opt=f_c_opt,
                f_ml=f_c_ml,
                f_pess=f_c_pess,
                lot_scale=lot_scale,
                modular=modular,
                ov_opt=None,
                ov_ml=None,
                ov_pess=None,
                min_floor=0.1,
            )
            cost_bounds_ratio.append((co, cm, cp))

        has_ov_flag[i] = bool(d_has_ov or c_has_ov)

    bac_total = sum(bac_by_leaf)
    # T_base_det para sobrecoste indirecto extra y escala LOE
    t_base_det = t_base_prod if excluir_loe else t_det_all

    # Filtrar listas de predecesoras/sucesoras efectivas (excluyendo hamacas sumidero) para el bucle caliente
    active_topo = [u for u in topo_order if not is_sink_hammock[u]]
    eff_preds: list[list[tuple[int, int, float]]] = [
        [(pid_i, lt, lag) for pid_i, lt, lag in preds[i] if not is_sink_hammock[pid_i]]
        for i in range(n_leaves)
    ]
    eff_succs: list[list[tuple[int, int, float]]] = [
        [(sid, lt, lag) for sid, lt, lag in succs[i] if not is_sink_hammock[sid]]
        for i in range(n_leaves)
    ]

    # Precalcular parámetros beta/alpha para Beta-PERT
    pert_dur_params: list[tuple[float, float, float, float]] = []
    pert_cost_params: list[tuple[float, float, float, float]] = []
    for i in range(n_leaves):
        do, dm_v, dp = dur_bounds[i]
        if dp > do + 1e-9:
            sp = dp - do
            ml_c = min(max(dm_v, do), dp)
            pert_dur_params.append((do, sp, max(1e-3, 1.0 + lam * (ml_c - do) / sp), max(1e-3, 1.0 + lam * (dp - ml_c) / sp)))
        else:
            pert_dur_params.append((do, 0.0, 1.0, 1.0))

        co, cm_v, cp = cost_bounds_ratio[i]
        if cp > co + 1e-9:
            sp = cp - co
            ml_c = min(max(cm_v, co), cp)
            pert_cost_params.append((co, sp, max(1e-3, 1.0 + lam * (ml_c - co) / sp), max(1e-3, 1.0 + lam * (cp - ml_c) / sp)))
        else:
            pert_cost_params.append((co, 0.0, 1.0, 1.0))

    # --- 4. Bucle Monte Carlo ---
    rng = random.Random(eff_cfg["semilla"])
    betavariate = rng.betavariate
    triangular = rng.triangular

    t_totals = [0.0] * n_iter
    c_totals = [0.0] * n_iter
    crit_hits = [0] * n_leaves
    dur_samples: list[list[float]] = [[0.0] * n_iter if active_stoch[i] else [] for i in range(n_leaves)]
    cost_samples: list[list[float]] = [[0.0] * n_iter if bac_by_leaf[i] > 1e-9 else [] for i in range(n_leaves)]
    rev_active_topo = list(reversed(active_topo))
    normal_non_hammock = [i for i in normal_indices if not is_hammock[i]]
    hammock_indices = [i for i in range(n_leaves) if is_hammock[i]]

    es = [0.0] * n_leaves
    ef = [0.0] * n_leaves
    lf = [0.0] * n_leaves
    ls = [0.0] * n_leaves
    sim_d = [0.0] * n_leaves

    for k in range(n_iter):
        # Muestreo de duraciones
        for i in range(n_leaves):
            if active_stoch[i]:
                if use_pert:
                    o_v, sp_v, a_v, b_v = pert_dur_params[i]
                    val = o_v + sp_v * betavariate(a_v, b_v)
                else:
                    o_v, m_v, p_v = dur_bounds[i]
                    val = triangular(o_v, p_v, min(max(m_v, o_v), p_v))
                sim_d[i] = val
                dur_samples[i][k] = val
            else:
                sim_d[i] = d_base[i]

        # Pase hacia delante
        t_sim = 0.0
        for u in active_topo:
            du = sim_d[u]
            pe = eff_preds[u]
            if pe:
                mx = 0.0
                for pid_i, lt, lag in pe:
                    if lt == 0:
                        cand = ef[pid_i] + lag
                    elif lt == 1:
                        cand = es[pid_i] + lag
                    elif lt == 2:
                        cand = ef[pid_i] + lag - du
                    else:
                        cand = es[pid_i] + lag - du
                    if cand > mx:
                        mx = cand
                es[u] = mx
            else:
                es[u] = 0.0
            ef_u = es[u] + du
            ef[u] = ef_u
            if ef_u > t_sim:
                t_sim = ef_u

        t_totals[k] = t_sim

        # Pase hacia atrás para Índice de Criticidad
        for u in rev_active_topo:
            du = sim_d[u]
            sc = eff_succs[u]
            if sc:
                mn = t_sim
                for sid, lt, lag in sc:
                    if lt == 0:
                        cand = ls[sid] - lag
                    elif lt == 1:
                        cand = ls[sid] - lag + du
                    elif lt == 2:
                        cand = lf[sid] - lag
                    else:
                        cand = lf[sid] - lag + du
                    if cand < mn:
                        mn = cand
                lf[u] = mn
            else:
                lf[u] = t_sim
            ls[u] = lf[u] - du
            if (ls[u] - es[u]) <= 0.01 and not is_anchor_loe[u]:
                crit_hits[u] += 1

        # Coste integrado por tarea productiva + hamacas LOE + CI extra diario
        c_sum = 0.0
        for i in normal_non_hammock:
            bac_u = bac_by_leaf[i]
            if bac_u <= 1e-9:
                continue
            o_c, sp_c, a_c, b_c = pert_cost_params[i]
            if sp_c > 0.0:
                if use_pert:
                    c_ratio = o_c + sp_c * betavariate(a_c, b_c)
                else:
                    co_t, cm_t, cp_t = cost_bounds_ratio[i]
                    c_ratio = triangular(co_t, cp_t, min(max(cm_t, co_t), cp_t))
            else:
                c_ratio = o_c
            ratio_dur = (sim_d[i] / d_base[i]) if d_base[i] > 1e-6 else 1.0
            factor_dur = 1.0 + elast * (ratio_dur - 1.0)
            if factor_dur < 0.25:
                factor_dur = 0.25
            cu = bac_u * c_ratio * factor_dur
            c_sum += cu
            cost_samples[i][k] = cu

        # Hitos (normalmente coste 0, pero soportar si tienen BAC)
        for i in range(n_leaves):
            if leaf_types[i] == "hito" and bac_by_leaf[i] > 1e-9:
                bac_u = bac_by_leaf[i]
                o_c, sp_c, a_c, b_c = pert_cost_params[i]
                if sp_c > 0.0:
                    c_ratio = (
                        (o_c + sp_c * betavariate(a_c, b_c))
                        if use_pert
                        else triangular(
                            cost_bounds_ratio[i][0],
                            cost_bounds_ratio[i][2],
                            min(max(cost_bounds_ratio[i][1], cost_bounds_ratio[i][0]), cost_bounds_ratio[i][2]),
                        )
                    )
                else:
                    c_ratio = o_c
                cu = bac_u * c_ratio
                c_sum += cu
                cost_samples[i][k] = cu

        ratio_proj = (t_sim / t_base_det) if t_base_det > 1e-6 else 1.0
        for i in hammock_indices:
            bac_u = bac_by_leaf[i]
            if bac_u <= 1e-9:
                continue
            if has_cost_ov[i]:
                o_c, sp_c, a_c, b_c = pert_cost_params[i]
                if sp_c > 0.0:
                    c_ratio = (
                        (o_c + sp_c * betavariate(a_c, b_c))
                        if use_pert
                        else triangular(
                            cost_bounds_ratio[i][0],
                            cost_bounds_ratio[i][2],
                            min(max(cost_bounds_ratio[i][1], cost_bounds_ratio[i][0]), cost_bounds_ratio[i][2]),
                        )
                    )
                else:
                    c_ratio = o_c
                cu = bac_u * c_ratio
            else:
                cu = bac_u * ratio_proj
            c_sum += cu
            cost_samples[i][k] = cu

        if ci_extra_dia > 0.0:
            c_sum += ci_extra_dia * (t_sim - t_base_det)
        c_totals[k] = c_sum

    # --- 5. Estadística agregada de plazo y coste ---
    t_sorted = sorted(t_totals)
    c_sorted = sorted(c_totals)

    t_mean = sum(t_totals) / n_iter
    t_var = sum((x - t_mean) ** 2 for x in t_totals) / max(1, n_iter - 1)
    t_std = math.sqrt(t_var)

    c_mean = sum(c_totals) / n_iter
    c_var = sum((x - c_mean) ** 2 for x in c_totals) / max(1, n_iter - 1)
    c_std = math.sqrt(c_var)

    p10_d = _percentile_sorted(t_sorted, 10)
    p20_d = _percentile_sorted(t_sorted, 20)
    p50_d = _percentile_sorted(t_sorted, 50)
    p70_d = _percentile_sorted(t_sorted, 70)
    p80_d = _percentile_sorted(t_sorted, 80)
    p90_d = _percentile_sorted(t_sorted, 90)
    p95_d = _percentile_sorted(t_sorted, 95)

    p10_c = _percentile_sorted(c_sorted, 10)
    p20_c = _percentile_sorted(c_sorted, 20)
    p50_c = _percentile_sorted(c_sorted, 50)
    p70_c = _percentile_sorted(c_sorted, 70)
    p80_c = _percentile_sorted(c_sorted, 80)
    p90_c = _percentile_sorted(c_sorted, 90)
    p95_c = _percentile_sorted(c_sorted, 95)

    # --- 6. Proyección a fechas reales de calendario ---
    max_horizon = max(t_sorted[-1], t_base_det, 0.0)
    est_years = max(5, int(max_horizon / 160.0) + 5)
    hmap = resolve_holidays_for_years(cal_norm, range(d0.year, d0.year + est_years))
    start_dt = next_workday_start(datetime.combine(d0, time(8, 0)), cal_norm, hmap)

    def _day_to_iso(days_val: float) -> str:
        mins = max(0, int(round(max(0.0, days_val) * MINUTES_PER_DAY)))
        return advance_work_minutes(start_dt, mins, cal_norm, hmap).date().isoformat()

    fecha_det = _day_to_iso(t_base_det)
    fecha_p10 = _day_to_iso(p10_d)
    fecha_p50 = _day_to_iso(p50_d)
    fecha_p80 = _day_to_iso(p80_d)
    fecha_p90 = _day_to_iso(p90_d)
    fecha_p95 = _day_to_iso(p95_d)

    plazo_obj_d = eff_cfg["plazo_objetivo_dias"]
    fecha_obj = eff_cfg["fecha_objetivo"]
    if plazo_obj_d is None and fecha_obj:
        try:
            f_obj_dt = datetime.combine(date.fromisoformat(fecha_obj), time(17, 0))
            plazo_obj_d = round(max(0.0, count_working_days_between(start_dt, f_obj_dt, cal_norm, hmap)), 2)
        except ValueError:
            plazo_obj_d = None

    prob_det = sum(1 for x in t_totals if x <= t_base_det + 1e-6) * 100.0 / n_iter
    prob_obj_d = (
        round(sum(1 for x in t_totals if x <= float(plazo_obj_d) + 1e-6) * 100.0 / n_iter, 1)
        if plazo_obj_d is not None
        else None
    )

    pres_obj = eff_cfg["presupuesto_objetivo_eur"]
    prob_bac = sum(1 for x in c_totals if x <= bac_total + 1e-2) * 100.0 / n_iter
    prob_obj_c = (
        round(sum(1 for x in c_totals if x <= float(pres_obj) + 1e-2) * 100.0 / n_iter, 1)
        if pres_obj is not None
        else None
    )

    # --- 7. Acoplamiento JCL ---
    corr_tc = _pearson_corr(t_totals, c_totals)
    jcl_det = sum(
        1 for td, cc in zip(t_totals, c_totals) if td <= t_base_det + 1e-6 and cc <= bac_total + 1e-2
    ) * 100.0 / n_iter
    jcl_p50 = sum(
        1 for td, cc in zip(t_totals, c_totals) if td <= p50_d + 1e-6 and cc <= p50_c + 1e-2
    ) * 100.0 / n_iter
    jcl_p80 = sum(
        1 for td, cc in zip(t_totals, c_totals) if td <= p80_d + 1e-6 and cc <= p80_c + 1e-2
    ) * 100.0 / n_iter

    # --- 8. Tornado Spearman, SSI, Criticidad y Amenazas Subcríticas ---
    t_ranks = _rank_vector(t_totals)
    t_r_mean = sum(t_ranks) / n_iter
    t_r_ss = sum((r - t_r_mean) ** 2 for r in t_ranks)

    c_ranks = _rank_vector(c_totals)
    c_r_mean = sum(c_ranks) / n_iter
    c_r_ss = sum((r - c_r_mean) ** 2 for r in c_ranks)

    elementos_riesgo: list[dict[str, Any]] = []
    for idx_ord, i in enumerate(normal_indices, start=1):
        code = leaf_codes[i]
        el = el_by_code.get(code) or {}
        name_str = str(el.get("nombre_tarea") or leaf_nodes[i].get("name") or code)
        cap = str(el.get("capitulo_origen_wbs") or el.get("capitulo_padre_wbs") or "").strip()
        lot = str(el.get("lot_code") or "").strip().upper()
        do, dm_v, dp = dur_bounds[i]
        mean_pert = (do + lam * dm_v + dp) / (lam + 2.0) if use_pert else (do + dm_v + dp) / 3.0
        ci_pct = (crit_hits[i] * 100.0 / n_iter) if not is_hammock[i] else 0.0

        if dur_samples[i]:
            xs_d = dur_samples[i]
            rho_p = _spearman_rank_corr(xs_d, t_ranks, t_r_mean, t_r_ss)
            m_xd = sum(xs_d) / n_iter
            std_xd = math.sqrt(sum((x - m_xd) ** 2 for x in xs_d) / max(1, n_iter - 1))
            ssi = (ci_pct / 100.0) * (std_xd / t_std) if t_std > 1e-9 else 0.0
            swing_d = _compute_swing(xs_d, t_totals)
        else:
            rho_p = 0.0
            ssi = 0.0
            swing_d = 0.0

        if cost_samples[i]:
            xs_c = cost_samples[i]
            rho_c = _spearman_rank_corr(xs_c, c_ranks, c_r_mean, c_r_ss)
            swing_c = _compute_swing(xs_c, c_totals)
        else:
            rho_c = 0.0
            swing_c = 0.0

        amenaza = (not det_crit[i]) and (not is_hammock[i]) and (ci_pct >= 20.0)
        elementos_riesgo.append(
            {
                "orden": int(el.get("orden") or idx_ord),
                "codigo_elemento": code,
                "nombre_tarea": name_str,
                "capitulo": cap,
                "lote": lot,
                "duracion_base_dias": round(d_base[i], 2),
                "optimista_dias": round(do, 2),
                "mas_probable_dias": round(dm_v, 2),
                "pesimista_dias": round(dp, 2),
                "media_pert_dias": round(mean_pert, 2),
                "bac_eur": round(bac_by_leaf[i], 2),
                "es_hamaca_loe": bool(is_hammock[i]),
                "critica_determinista": bool(det_crit[i]),
                "indice_criticidad_pct": round(ci_pct, 1),
                "correlacion_plazo": round(rho_p, 3),
                "correlacion_coste": round(rho_c, 3),
                "indice_sensibilidad_ssi": round(ssi, 3),
                "impacto_swing_dias": round(swing_d, 2),
                "impacto_swing_eur": round(swing_c, 2),
                "amenaza_subcritica": bool(amenaza),
                "tiene_override": bool(has_ov_flag[i]),
            }
        )

    elementos_riesgo.sort(key=lambda x: (x["orden"], x["codigo_elemento"]))

    tornado_plazo = sorted(
        [e for e in elementos_riesgo if not e["es_hamaca_loe"] and abs(e["correlacion_plazo"]) > 0.0],
        key=lambda x: (abs(x["correlacion_plazo"]), x["indice_criticidad_pct"]),
        reverse=True,
    )[:12]
    tornado_coste = sorted(
        [e for e in elementos_riesgo if abs(e["correlacion_coste"]) > 0.0],
        key=lambda x: (abs(x["correlacion_coste"]), abs(x["impacto_swing_eur"])),
        reverse=True,
    )[:12]
    amenazas_subcriticas = sorted(
        [e for e in elementos_riesgo if e["amenaza_subcritica"]],
        key=lambda x: x["indice_criticidad_pct"],
        reverse=True,
    )

    # --- 9. Recomendaciones ejecutivas ---
    cont_p50_d = p50_d - t_base_det
    cont_p80_d = p80_d - t_base_det
    cont_p90_d = p90_d - t_base_det
    cont_p50_c = p50_c - bac_total
    cont_p80_c = p80_c - bac_total
    cont_p90_c = p90_c - bac_total
    cont_p50_pct = (cont_p50_c / bac_total * 100.0) if bac_total > 1e-9 else 0.0
    cont_p80_pct = (cont_p80_c / bac_total * 100.0) if bac_total > 1e-9 else 0.0
    cont_p90_pct = (cont_p90_c / bac_total * 100.0) if bac_total > 1e-9 else 0.0

    recs: list[str] = [
        (
            f"Colchón de plazo P80 recomendado: {cont_p80_d:+.1f} días laborables "
            f"(P80 = {p80_d:.1f} d, fecha estimada {fecha_p80}) frente al determinista "
            f"{t_base_det:.1f} d ({fecha_det}, prob. de cumplimiento {prob_det:.1f}%)."
        ),
        (
            f"Reserva de contingencia de coste P80: {cont_p80_c:+,.0f} € ({cont_p80_pct:+.1f}%) "
            f"sobre el BAC {bac_total:,.0f} € (P80 = {p80_c:,.0f} €, prob. de cumplir BAC {prob_bac:.1f}%)."
        ),
    ]
    if tornado_plazo:
        top3 = ", ".join(f"{e['codigo_elemento']} (ρ={e['correlacion_plazo']:+.2f})" for e in tornado_plazo[:3])
        recs.append(f"Principales impulsores del riesgo de plazo (Tornado Spearman): {top3}.")
    if tornado_coste:
        top3_c = ", ".join(f"{e['codigo_elemento']} (ρ={e['correlacion_coste']:+.2f})" for e in tornado_coste[:3])
        recs.append(f"Principales impulsores del riesgo de coste: {top3_c}.")
    if amenazas_subcriticas:
        ej = ", ".join(
            f"{e['codigo_elemento']} (CI={e['indice_criticidad_pct']:.0f}%)"
            for e in amenazas_subcriticas[:3]
        )
        recs.append(
            f"Alerta de merge bias: {len(amenazas_subcriticas)} tarea(s) NO crítica(s) "
            f"en el CPM determinista entran en ruta crítica ≥20% de las iteraciones ({ej})."
        )
    if prob_obj_d is not None and plazo_obj_d is not None:
        recs.append(
            f"Probabilidad de cumplir el plazo objetivo ({plazo_obj_d:.1f} d"
            + (f" / {fecha_obj}" if fecha_obj else "")
            + f"): {prob_obj_d:.1f}%."
        )
    if prob_obj_c is not None and pres_obj is not None:
        recs.append(
            f"Probabilidad de cumplir el presupuesto objetivo ({pres_obj:,.0f} €): {prob_obj_c:.1f}%."
        )

    elapsed_ms = round((_time.perf_counter() - t0) * 1000.0, 1)

    return {
        "status": "ok",
        "propuesta_id": pid,
        "version": version,
        "fecha_inicio_laboral": start_dt.date().isoformat(),
        "calendario_perfil": cal_norm["perfil"],
        "tiempo_calculo_ms": elapsed_ms,
        "config_aplicada": eff_cfg,
        "plazo": {
            "determinista_dias": round(t_base_det, 2),
            "fecha_fin_determinista": fecha_det,
            "media_dias": round(t_mean, 2),
            "desv_tipica_dias": round(t_std, 2),
            "min_dias": round(t_sorted[0], 2),
            "p10_dias": round(p10_d, 2),
            "p20_dias": round(p20_d, 2),
            "p50_dias": round(p50_d, 2),
            "p70_dias": round(p70_d, 2),
            "p80_dias": round(p80_d, 2),
            "p90_dias": round(p90_d, 2),
            "p95_dias": round(p95_d, 2),
            "max_dias": round(t_sorted[-1], 2),
            "fecha_fin_p10": fecha_p10,
            "fecha_fin_p50": fecha_p50,
            "fecha_fin_p80": fecha_p80,
            "fecha_fin_p90": fecha_p90,
            "fecha_fin_p95": fecha_p95,
            "contingencia_p50_dias": round(cont_p50_d, 2),
            "contingencia_p80_dias": round(cont_p80_d, 2),
            "contingencia_p90_dias": round(cont_p90_d, 2),
            "probabilidad_cumplir_determinista_pct": round(prob_det, 1),
            "plazo_objetivo_dias": round(float(plazo_obj_d), 2) if plazo_obj_d is not None else None,
            "fecha_objetivo": fecha_obj,
            "probabilidad_cumplir_objetivo_pct": prob_obj_d,
            "histograma": _build_histogram(t_sorted, num_bins=18, unit_key="dias"),
        },
        "coste": {
            "bac_determinista_eur": round(bac_total, 2),
            "media_eur": round(c_mean, 2),
            "desv_tipica_eur": round(c_std, 2),
            "min_eur": round(c_sorted[0], 2),
            "p10_eur": round(p10_c, 2),
            "p20_eur": round(p20_c, 2),
            "p50_eur": round(p50_c, 2),
            "p70_eur": round(p70_c, 2),
            "p80_eur": round(p80_c, 2),
            "p90_eur": round(p90_c, 2),
            "p95_eur": round(p95_c, 2),
            "max_eur": round(c_sorted[-1], 2),
            "contingencia_p50_eur": round(cont_p50_c, 2),
            "contingencia_p50_pct": round(cont_p50_pct, 2),
            "contingencia_p80_eur": round(cont_p80_c, 2),
            "contingencia_p80_pct": round(cont_p80_pct, 2),
            "contingencia_p90_eur": round(cont_p90_c, 2),
            "contingencia_p90_pct": round(cont_p90_pct, 2),
            "probabilidad_cumplir_bac_pct": round(prob_bac, 1),
            "presupuesto_objetivo_eur": round(float(pres_obj), 2) if pres_obj is not None else None,
            "probabilidad_cumplir_objetivo_pct": prob_obj_c,
            "histograma": _build_histogram(c_sorted, num_bins=18, unit_key="eur"),
        },
        "acoplamiento_jcl": {
            "correlacion_plazo_coste": round(corr_tc, 3),
            "probabilidad_conjunta_determinista_pct": round(jcl_det, 1),
            "probabilidad_conjunta_p50_pct": round(jcl_p50, 1),
            "probabilidad_conjunta_p80_pct": round(jcl_p80, 1),
        },
        "tornado_plazo": tornado_plazo,
        "tornado_coste": tornado_coste,
        "elementos_riesgo": elementos_riesgo,
        "amenazas_subcriticas": amenazas_subcriticas,
        "recomendaciones_riesgo": recs[:6],
    }
