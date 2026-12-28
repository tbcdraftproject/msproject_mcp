"""Planificador determinista de recursos, maquinaria y cuadrillas para propuestas BC3/Excel → EE.

Genera el catálogo de recursos desde el descompuesto APU nativo de archivos ``.bc3``
(``~C`` tipos 1/2/3 + ``~D``) con respaldo automático en el banco ingenieril de cuadrillas
por oficio, detecta sobreasignaciones temporales por barrido de intervalos CPM y prepara
asignaciones compatibles con Microsoft Project (sanitizando nombres para evitar COM 1101)
y conciliación de costes frente al BAC.
"""

from __future__ import annotations

import copy
import math
import re
import unicodedata
from typing import Any

from msproject_mcp.bc3_parser import BC3BudgetNode, BC3Document
from msproject_mcp.cbs_wbs_condenser import _TRADE_LOT_RULES
from msproject_mcp.engineering_rules import _TRADE_BANK
from msproject_mcp.project_adapter import parse_wbs_predecessor_spec

_INVALID_NAME_WS_RE = re.compile(r"\s+")
_MAX_RESOURCE_NAME_LEN = 90
_MAX_MATERIALS_PER_EE = 6


def _norm_txt(text: str | None) -> str:
    if not text:
        return ""
    decomposed = unicodedata.normalize("NFD", str(text))
    stripped = "".join(ch for ch in decomposed if unicodedata.category(ch) != "Mn")
    return " ".join(stripped.lower().split())


def _sanitize_msproject_resource_name(raw_name: str, fallback_code: str = "") -> str:
    """Elimina caracteres prohibidos por MS Project COM 1101 (``[ ] , ;``)."""
    txt = str(raw_name or "")
    txt = (
        txt.replace("[", "(")
        .replace("]", ")")
        .replace(",", " -")
        .replace(";", " -")
        .replace("\r", " ")
        .replace("\n", " ")
        .replace("\t", " ")
    )
    txt = _INVALID_NAME_WS_RE.sub(" ", txt).strip(" -")
    if not txt:
        clean_fb = str(fallback_code or "GEN").replace("[", "(").replace("]", ")").replace(",", "-")
        txt = f"Recurso {clean_fb}"
    if len(txt) > _MAX_RESOURCE_NAME_LEN:
        txt = txt[:_MAX_RESOURCE_NAME_LEN].rstrip(" -(")
    return txt


# Catálogo paramétrico alineado con engineering_rules._TRADE_BANK y cbs_wbs_condenser._TRADE_LOT_RULES
_TRADE_CREW_CATALOG: dict[str, list[dict[str, Any]]] = {
    "LOTE-DEM": [
        {
            "codigo_recurso": "CUAD-DEM",
            "nombre_recurso": "Cuadrilla demolición y peonaje",
            "grupo": "Mano de Obra",
            "subtipo": "mano_obra",
            "tipo_recurso": "trabajo",
            "tarifa_estandar": 52.0,
            "unidades_maximas": float(_TRADE_BANK["LOTE-DEM"][1]),
        },
        {
            "codigo_recurso": "MAQ-DEM",
            "nombre_recurso": "Retroexcavadora con martillo hidráulico",
            "grupo": "Maquinaria",
            "subtipo": "maquinaria",
            "tipo_recurso": "trabajo",
            "tarifa_estandar": 78.0,
            "unidades_maximas": float(_TRADE_BANK["LOTE-DEM"][1]),
        },
    ],
    "LOTE-TIE": [
        {
            "codigo_recurso": "CUAD-TIE",
            "nombre_recurso": "Cuadrilla movimiento de tierras",
            "grupo": "Mano de Obra",
            "subtipo": "mano_obra",
            "tipo_recurso": "trabajo",
            "tarifa_estandar": 46.0,
            "unidades_maximas": float(_TRADE_BANK["LOTE-TIE"][1]),
        },
        {
            "codigo_recurso": "MAQ-TIE",
            "nombre_recurso": "Equipo excavadora y camiones dumper",
            "grupo": "Maquinaria",
            "subtipo": "maquinaria",
            "tipo_recurso": "trabajo",
            "tarifa_estandar": 95.0,
            "unidades_maximas": float(_TRADE_BANK["LOTE-TIE"][1]),
        },
    ],
    "LOTE-DRE": [
        {
            "codigo_recurso": "CUAD-DRE",
            "nombre_recurso": "Cuadrilla drenaje y colectores",
            "grupo": "Mano de Obra",
            "subtipo": "mano_obra",
            "tipo_recurso": "trabajo",
            "tarifa_estandar": 54.0,
            "unidades_maximas": float(_TRADE_BANK["LOTE-DRE"][1]),
        },
        {
            "codigo_recurso": "MAQ-DRE",
            "nombre_recurso": "Retroexcavadora de zanja y compactador",
            "grupo": "Maquinaria",
            "subtipo": "maquinaria",
            "tipo_recurso": "trabajo",
            "tarifa_estandar": 72.0,
            "unidades_maximas": float(_TRADE_BANK["LOTE-DRE"][1]),
        },
    ],
    "LOTE-EST": [
        {
            "codigo_recurso": "CUAD-EST",
            "nombre_recurso": "Cuadrilla estructuras (encofrado - ferralla - hormigón)",
            "grupo": "Mano de Obra",
            "subtipo": "mano_obra",
            "tipo_recurso": "trabajo",
            "tarifa_estandar": 68.0,
            "unidades_maximas": float(_TRADE_BANK["LOTE-EST"][1]),
        },
        {
            "codigo_recurso": "MAQ-EST",
            "nombre_recurso": "Grúa torre y bomba de hormigón",
            "grupo": "Maquinaria",
            "subtipo": "maquinaria",
            "tipo_recurso": "trabajo",
            "tarifa_estandar": 88.0,
            "unidades_maximas": float(_TRADE_BANK["LOTE-EST"][1]),
        },
    ],
    "LOTE-MET": [
        {
            "codigo_recurso": "CUAD-MET",
            "nombre_recurso": "Cuadrilla montaje estructura metálica",
            "grupo": "Mano de Obra",
            "subtipo": "mano_obra",
            "tipo_recurso": "trabajo",
            "tarifa_estandar": 64.0,
            "unidades_maximas": float(_TRADE_BANK["LOTE-MET"][1]),
        },
        {
            "codigo_recurso": "MAQ-MET",
            "nombre_recurso": "Grúa autopropulsada de montaje",
            "grupo": "Maquinaria",
            "subtipo": "maquinaria",
            "tipo_recurso": "trabajo",
            "tarifa_estandar": 92.0,
            "unidades_maximas": float(_TRADE_BANK["LOTE-MET"][1]),
        },
    ],
    "LOTE-FIR": [
        {
            "codigo_recurso": "CUAD-FIR",
            "nombre_recurso": "Cuadrilla firmes y pavimentos",
            "grupo": "Mano de Obra",
            "subtipo": "mano_obra",
            "tipo_recurso": "trabajo",
            "tarifa_estandar": 58.0,
            "unidades_maximas": float(_TRADE_BANK["LOTE-FIR"][1]),
        },
        {
            "codigo_recurso": "MAQ-FIR",
            "nombre_recurso": "Tren extendedora y compactadores",
            "grupo": "Maquinaria",
            "subtipo": "maquinaria",
            "tipo_recurso": "trabajo",
            "tarifa_estandar": 115.0,
            "unidades_maximas": float(_TRADE_BANK["LOTE-FIR"][1]),
        },
    ],
    "LOTE-INS": [
        {
            "codigo_recurso": "CUAD-INS",
            "nombre_recurso": "Cuadrilla instalaciones eléctricas y sistemas",
            "grupo": "Mano de Obra",
            "subtipo": "mano_obra",
            "tipo_recurso": "trabajo",
            "tarifa_estandar": 62.0,
            "unidades_maximas": float(_TRADE_BANK["LOTE-INS"][1]),
        },
        {
            "codigo_recurso": "MAQ-INS",
            "nombre_recurso": "Plataforma elevadora y equipo tendido",
            "grupo": "Maquinaria",
            "subtipo": "maquinaria",
            "tipo_recurso": "trabajo",
            "tarifa_estandar": 48.0,
            "unidades_maximas": float(_TRADE_BANK["LOTE-INS"][1]),
        },
    ],
    "LOTE-SEG": [
        {
            "codigo_recurso": "EQ-SEG",
            "nombre_recurso": "Equipo seguridad - salud y control LOE",
            "grupo": "Soporte LOE",
            "subtipo": "mano_obra",
            "tipo_recurso": "trabajo",
            "tarifa_estandar": 38.0,
            "unidades_maximas": float(_TRADE_BANK["LOTE-SEG"][1]),
        },
    ],
    "LOTE-URB": [
        {
            "codigo_recurso": "CUAD-URB",
            "nombre_recurso": "Cuadrilla urbanización y remates",
            "grupo": "Mano de Obra",
            "subtipo": "mano_obra",
            "tipo_recurso": "trabajo",
            "tarifa_estandar": 50.0,
            "unidades_maximas": float(_TRADE_BANK["LOTE-URB"][1]),
        },
        {
            "codigo_recurso": "MAQ-URB",
            "nombre_recurso": "Minicargadora y camión grúa ligero",
            "grupo": "Maquinaria",
            "subtipo": "maquinaria",
            "tipo_recurso": "trabajo",
            "tarifa_estandar": 55.0,
            "unidades_maximas": float(_TRADE_BANK["LOTE-URB"][1]),
        },
    ],
}


def default_recursos_config() -> dict[str, Any]:
    """Configuración por defecto para la asignación automática de recursos."""
    return {
        "modo_recursos": "auto",
        "modo_coste_recursos": "conciliar_bac",
        "incluir_mano_obra": True,
        "incluir_maquinaria": True,
        "incluir_materiales_apu": False,
        "factor_tarifa": 1.0,
        "overrides_recursos": {},
    }


_SEG_TITLE_KEYWORDS: tuple[str, ...] = (
    "seguridad",
    "salud",
    "residuo",
    "ambiental",
    "auscult",
    "protecciones individuales",
    "protecciones colectivas",
    "higiene y bienestar",
    "prevencion",
    "primeros auxilios",
)


def _infer_lot_code_for_element(el: dict[str, Any]) -> str:
    header_haystack = _norm_txt(
        f"{el.get('nombre_tarea') or ''} {el.get('capitulo_origen_wbs') or ''} "
        f"{el.get('subcontrata_o_lote') or ''}"
    )
    if any(kw in header_haystack for kw in _SEG_TITLE_KEYWORDS):
        return "LOTE-SEG"
    raw_lot = str(el.get("lot_code") or "").strip().upper()
    if raw_lot in _TRADE_CREW_CATALOG and raw_lot != "LOTE-DEM":
        return raw_lot
    part_summaries = " ".join(
        str(d.get("resumen") or "") for d in (el.get("partidas_detalle") or [])[:12]
    )
    haystack = _norm_txt(
        f"{header_haystack} {el.get('sistema_constructivo') or ''} {part_summaries}"
    )
    for lot_code, _lot_name, keywords in _TRADE_LOT_RULES:
        eff_keywords = (
            tuple("desmonta" if kw == "desmont" else kw for kw in keywords)
            if lot_code == "LOTE-DEM"
            else keywords
        )
        if any(kw in haystack for kw in eff_keywords):
            return lot_code
    return "LOTE-URB"


def _unit_to_hours_factor(
    unidad: str,
    horas_jornada: float,
    dias_laborables_mes: float,
) -> float:
    u = _norm_txt(unidad)
    if u in ("d", "dia", "dias", "jornal", "jornales"):
        return horas_jornada
    if u in ("mes", "meses"):
        return dias_laborables_mes * horas_jornada
    if u in ("min", "minuto", "minutos"):
        return 1.0 / 60.0
    return 1.0


def _index_bc3_partidas(
    bc3_doc: BC3Document,
) -> tuple[dict[int, BC3BudgetNode], dict[tuple[str, str], BC3BudgetNode], dict[str, BC3BudgetNode]]:
    by_order: dict[int, BC3BudgetNode] = {}
    by_cap_code: dict[tuple[str, str], BC3BudgetNode] = {}
    by_code_unique: dict[str, BC3BudgetNode] = {}
    code_counts: dict[str, int] = {}
    ord_i = 0
    for node in bc3_doc.nodes:
        if node.naturaleza == "Capítulo":
            continue
        ord_i += 1
        by_order[ord_i] = node
        c_low = node.codigo.strip().lower()
        cap_low = str(node.capitulo_padre or "").strip().lower()
        by_cap_code[(cap_low, c_low)] = node
        code_counts[c_low] = code_counts.get(c_low, 0) + 1
        if code_counts[c_low] == 1:
            by_code_unique[c_low] = node
        else:
            by_code_unique.pop(c_low, None)
    return by_order, by_cap_code, by_code_unique


def _compute_sweep_peak(
    intervals: list[tuple[float, float, float, str]],
    max_units: float,
) -> dict[str, Any]:
    """Calcula el pico temporal evitando falsos positivos en fronteras ``FS+0d``."""
    events: list[tuple[float, int, float, str]] = []
    for es, ef, units, el_code in intervals:
        if units <= 0.0:
            continue
        eff_ef = ef if ef > es else es + 0.01
        # Salidas (order=0) se procesan antes que entradas (order=1) en el mismo instante t
        events.append((float(es), 1, float(units), el_code))
        events.append((float(eff_ef), 0, -float(units), el_code))

    if not events:
        return {
            "pico_unidades": 0.0,
            "dias_sobreasignado": 0.0,
            "sobreasignado": False,
            "ventana_pico": None,
        }

    events.sort(key=lambda x: (x[0], x[1]))
    active_by_code: dict[str, float] = {}
    active_total = 0.0
    peak_units = 0.0
    peak_window: dict[str, Any] | None = None
    overalloc_days = 0.0

    idx = 0
    n_ev = len(events)
    while idx < n_ev:
        t = events[idx][0]
        while idx < n_ev and abs(events[idx][0] - t) <= 1e-6:
            _et, order, delta, code = events[idx]
            active_total = max(0.0, active_total + delta)
            if order == 1:
                active_by_code[code] = active_by_code.get(code, 0.0) + delta
            else:
                rem = active_by_code.get(code, 0.0) + delta
                if rem <= 1e-6:
                    active_by_code.pop(code, None)
                else:
                    active_by_code[code] = rem
            idx += 1

        next_t = events[idx][0] if idx < n_ev else t
        span = max(0.0, next_t - t)
        if span > 1e-6:
            if active_total > peak_units + 1e-6:
                peak_units = active_total
                peak_window = {
                    "inicio_dias": round(t, 2),
                    "fin_dias": round(next_t, 2),
                    "elementos_concurrentes": sorted(active_by_code.keys()),
                }
            if active_total > max_units + 1e-4:
                overalloc_days += span

    peak_rounded = round(peak_units, 2)
    is_over = peak_rounded > float(max_units) + 1e-4
    return {
        "pico_unidades": peak_rounded,
        "dias_sobreasignado": round(overalloc_days, 2),
        "sobreasignado": is_over,
        "ventana_pico": peak_window if is_over else peak_window,
    }


def _resolve_effective_config(
    prop: dict[str, Any],
    config_override: dict[str, Any] | None = None,
) -> dict[str, Any]:
    eff = default_recursos_config()
    saved = prop.get("recursos_config")
    if isinstance(saved, dict):
        for k, v in saved.items():
            if k == "overrides_recursos" and isinstance(v, dict):
                eff["overrides_recursos"] = copy.deepcopy(v)
            elif v is not None:
                eff[k] = v
    if isinstance(config_override, dict):
        for k, v in config_override.items():
            if k == "overrides_recursos" and isinstance(v, dict):
                merged_ov = copy.deepcopy(eff["overrides_recursos"])
                for rk, rv in v.items():
                    if isinstance(rv, dict):
                        cur = dict(merged_ov.get(rk) or {})
                        cur.update(rv)
                        merged_ov[rk] = cur
                eff["overrides_recursos"] = merged_ov
            elif v is not None:
                eff[k] = v
    modo_r = str(eff.get("modo_recursos") or "auto").strip().lower()
    if modo_r not in ("auto", "banco_cuadrillas", "apu_bc3"):
        modo_r = "auto"
    eff["modo_recursos"] = modo_r
    modo_c = str(eff.get("modo_coste_recursos") or "conciliar_bac").strip().lower()
    if modo_c not in ("conciliar_bac", "solo_horas", "coste_recursos"):
        modo_c = "conciliar_bac"
    eff["modo_coste_recursos"] = modo_c
    eff["incluir_mano_obra"] = bool(eff.get("incluir_mano_obra", True))
    eff["incluir_maquinaria"] = bool(eff.get("incluir_maquinaria", True))
    eff["incluir_materiales_apu"] = bool(eff.get("incluir_materiales_apu", False))
    eff["factor_tarifa"] = max(0.01, float(eff.get("factor_tarifa") or 1.0))
    return eff


def build_proposal_resource_plan(
    prop: dict[str, Any],
    *,
    bc3_doc: BC3Document | None = None,
    cpm_by_code: dict[str, dict[str, Any]] | None = None,
    config_override: dict[str, Any] | None = None,
    bank: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Construye el plan completo de recursos, tarifas, conciliación BAC y sobreasignaciones."""
    plan = prop.get("plan") or {}
    cfg = prop.get("config") or {}
    eff_bank = bank if bank is not None else prop.get("banco_empresa_snapshot")
    crew_catalog_by_lot: dict[str, list[dict[str, Any]]] = dict(_TRADE_CREW_CATALOG)
    if isinstance(eff_bank, dict) and isinstance(eff_bank.get("recursos_cuadrillas"), list):
        grouped: dict[str, list[dict[str, Any]]] = {}
        for c_item in eff_bank["recursos_cuadrillas"]:
            if not isinstance(c_item, dict):
                continue
            l_code = str(c_item.get("lote") or "LOTE-URB").strip().upper()
            grouped.setdefault(l_code, []).append(
                {
                    "codigo_recurso": str(c_item.get("codigo_recurso") or "REC").strip().upper(),
                    "nombre_recurso": str(c_item.get("nombre_recurso") or "Recurso").strip(),
                    "grupo": str(c_item.get("grupo") or "Mano de Obra").strip(),
                    "subtipo": str(c_item.get("subtipo") or "mano_obra").strip().lower(),
                    "tipo_recurso": "trabajo",
                    "tarifa_estandar": float(c_item.get("tarifa_estandar") or 0.0),
                    "unidades_maximas": float(c_item.get("unidades_maximas") or 1.0),
                }
            )
        for l_code, items in grouped.items():
            if items:
                crew_catalog_by_lot[l_code] = items
    eff_rcfg = _resolve_effective_config(prop, config_override)
    modo_recursos: str = eff_rcfg["modo_recursos"]
    modo_coste: str = eff_rcfg["modo_coste_recursos"]
    inc_mo: bool = eff_rcfg["incluir_mano_obra"]
    inc_maq: bool = eff_rcfg["incluir_maquinaria"]
    inc_mat: bool = eff_rcfg["incluir_materiales_apu"]
    factor_tarifa: float = eff_rcfg["factor_tarifa"]
    overrides: dict[str, dict[str, Any]] = eff_rcfg["overrides_recursos"]

    horas_jornada = max(1.0, float(cfg.get("horas_jornada") or 8.0))
    dias_lab_mes = max(1.0, float(cfg.get("dias_laborables_mes") or 22.0))
    specs_by_code = {
        str(sp.get("codigo_elemento") or ""): sp for sp in (prop.get("elementos_spec") or [])
    }

    by_ord: dict[int, BC3BudgetNode] = {}
    by_cap_code: dict[tuple[str, str], BC3BudgetNode] = {}
    by_code_uniq: dict[str, BC3BudgetNode] = {}
    if bc3_doc is not None:
        by_ord, by_cap_code, by_code_uniq = _index_bc3_partidas(bc3_doc)

    # Catalog metadata keyed by res_key
    catalog_meta: dict[str, dict[str, Any]] = {}
    raw_asgs_by_el: dict[str, list[dict[str, Any]]] = {}
    ee_apu_used = 0
    ee_bank_used = 0

    def _register_catalog(
        res_key: str,
        *,
        codigo_recurso: str,
        raw_name: str,
        tipo_recurso: str,
        grupo: str,
        origen: str,
        tarifa_base: float,
        unidades_maximas_base: float | None,
        etiqueta_material: str = "",
    ) -> None:
        if res_key in catalog_meta:
            return
        catalog_meta[res_key] = {
            "res_key": res_key,
            "codigo_recurso": codigo_recurso,
            "raw_name": raw_name,
            "nombre_recurso": _sanitize_msproject_resource_name(raw_name, codigo_recurso),
            "tipo_recurso": tipo_recurso,
            "grupo": grupo,
            "origen": origen,
            "tarifa_base": round(max(0.0, float(tarifa_base)), 4),
            "unidades_maximas_base": (
                round(max(0.1, float(unidades_maximas_base)), 2)
                if unidades_maximas_base is not None
                else None
            ),
            "etiqueta_material": etiqueta_material[:12] if tipo_recurso == "material" else "",
        }

    elementos = plan.get("elementos") or []
    for el in elementos:
        code = str(el.get("codigo_elemento") or "")
        dur_dias = max(0.5, float(el.get("duracion_dias") or 0.5))
        horas_duracion = dur_dias * horas_jornada
        dets = el.get("partidas_detalle") or []
        el_asgs: list[dict[str, Any]] = []
        got_work_from_apu = False

        if modo_recursos in ("auto", "apu_bc3") and bc3_doc is not None:
            work_acc: dict[str, dict[str, Any]] = {}
            mat_acc: dict[str, dict[str, Any]] = {}
            for det in dets:
                ord_v = det.get("orden_origen")
                p_code_low = str(det.get("codigo") or "").strip().lower()
                cap_low = str(det.get("capitulo_origen") or "").strip().lower()
                node: BC3BudgetNode | None = None
                if ord_v is not None:
                    node = by_ord.get(int(ord_v))
                if node is None:
                    node = by_cap_code.get((cap_low, p_code_low)) or by_code_uniq.get(p_code_low)
                if node is None or not node.componentes_apu:
                    continue
                qty_asig = float(det.get("cantidad_asignada") or 0.0)
                if qty_asig <= 0.0:
                    continue
                for comp in node.componentes_apu:
                    nat = comp.naturaleza_apu
                    if nat == "mano_obra" and inc_mo:
                        h_fac = _unit_to_hours_factor(comp.unidad, horas_jornada, dias_lab_mes)
                        hrs = float(comp.cantidad_por_ud) * qty_asig * h_fac
                        if hrs <= 0.0:
                            continue
                        imp = float(comp.cantidad_por_ud) * qty_asig * float(comp.precio_unitario)
                        rk = f"APU:{comp.codigo}"
                        ent = work_acc.setdefault(
                            rk,
                            {
                                "codigo": comp.codigo,
                                "nombre": comp.resumen or comp.codigo,
                                "grupo": "Mano de Obra",
                                "horas": 0.0,
                                "importe": 0.0,
                            },
                        )
                        ent["horas"] += hrs
                        ent["importe"] += imp
                    elif nat == "maquinaria" and inc_maq:
                        h_fac = _unit_to_hours_factor(comp.unidad, horas_jornada, dias_lab_mes)
                        hrs = float(comp.cantidad_por_ud) * qty_asig * h_fac
                        if hrs <= 0.0:
                            continue
                        imp = float(comp.cantidad_por_ud) * qty_asig * float(comp.precio_unitario)
                        rk = f"APU:{comp.codigo}"
                        ent = work_acc.setdefault(
                            rk,
                            {
                                "codigo": comp.codigo,
                                "nombre": comp.resumen or comp.codigo,
                                "grupo": "Maquinaria",
                                "horas": 0.0,
                                "importe": 0.0,
                            },
                        )
                        ent["horas"] += hrs
                        ent["importe"] += imp
                    elif nat == "materiales" and inc_mat:
                        qty_m = float(comp.cantidad_por_ud) * qty_asig
                        if qty_m <= 0.0:
                            continue
                        imp = qty_m * float(comp.precio_unitario)
                        rk = f"MAT:{comp.codigo}"
                        ent = mat_acc.setdefault(
                            rk,
                            {
                                "codigo": comp.codigo,
                                "nombre": comp.resumen or comp.codigo,
                                "grupo": "Materiales APU",
                                "unidad": str(comp.unidad or "ud")[:12],
                                "cantidad": 0.0,
                                "importe": 0.0,
                            },
                        )
                        ent["cantidad"] += qty_m
                        ent["importe"] += imp

            if work_acc:
                got_work_from_apu = True
                for rk, ent in sorted(work_acc.items(), key=lambda x: -x[1]["importe"]):
                    hrs = max(0.01, float(ent["horas"]))
                    tarifa_h = float(ent["importe"]) / hrs if hrs > 0 else 0.0
                    units = round(max(0.05, hrs / horas_duracion), 4)
                    default_cap = max(2.0, round(units * 1.5, 1)) if ent["grupo"] == "Mano de Obra" else max(2.0, round(units * 1.25, 1))
                    _register_catalog(
                        rk,
                        codigo_recurso=ent["codigo"],
                        raw_name=ent["nombre"],
                        tipo_recurso="trabajo",
                        grupo=ent["grupo"],
                        origen="apu_bc3",
                        tarifa_base=tarifa_h,
                        unidades_maximas_base=default_cap,
                    )
                    el_asgs.append(
                        {
                            "res_key": rk,
                            "unidades": units,
                            "horas_cantidad": round(hrs, 2),
                            "origen_asignacion": "apu_bc3",
                        }
                    )

            if mat_acc and inc_mat:
                top_mats = sorted(mat_acc.items(), key=lambda x: -x[1]["importe"])[:_MAX_MATERIALS_PER_EE]
                for rk, ent in top_mats:
                    qty = round(max(0.01, float(ent["cantidad"])), 3)
                    pu_eff = float(ent["importe"]) / qty if qty > 0 else 0.0
                    _register_catalog(
                        rk,
                        codigo_recurso=ent["codigo"],
                        raw_name=ent["nombre"],
                        tipo_recurso="material",
                        grupo=ent["grupo"],
                        origen="apu_bc3",
                        tarifa_base=pu_eff,
                        unidades_maximas_base=None,
                        etiqueta_material=ent["unidad"],
                    )
                    el_asgs.append(
                        {
                            "res_key": rk,
                            "unidades": qty,
                            "horas_cantidad": qty,
                            "origen_asignacion": "apu_bc3",
                        }
                    )

        if got_work_from_apu:
            ee_apu_used += 1
        elif modo_recursos == "banco_cuadrillas" or (modo_recursos == "auto" and not got_work_from_apu):
            lot_code = _infer_lot_code_for_element(el)
            crew_defs = crew_catalog_by_lot.get(
                lot_code,
                crew_catalog_by_lot.get("LOTE-URB", _TRADE_CREW_CATALOG["LOTE-URB"]),
            )
            sp = specs_by_code.get(code) or {}
            gov_code = el.get("partida_conductora_codigo")
            gov_det = next((d for d in dets if d.get("codigo") == gov_code), None)
            if sp.get("num_equipos") is not None:
                eff_eq = float(sp["num_equipos"])
            elif gov_det is not None and str(gov_det.get("modo_duracion_componente") or "").startswith("loe_hamaca"):
                eff_eq = 1.0
            elif gov_det is not None and gov_det.get("num_equipos") is not None:
                eff_eq = float(gov_det["num_equipos"])
            else:
                eff_eq = 1.0
            units = round(max(0.1, eff_eq), 2)
            added_any = False
            for cdef in crew_defs:
                if cdef["subtipo"] == "mano_obra" and not inc_mo:
                    continue
                if cdef["subtipo"] == "maquinaria" and not inc_maq:
                    continue
                rk = f"BANK:{cdef['codigo_recurso']}"
                _register_catalog(
                    rk,
                    codigo_recurso=cdef["codigo_recurso"],
                    raw_name=cdef["nombre_recurso"],
                    tipo_recurso="trabajo",
                    grupo=cdef["grupo"],
                    origen="banco_cuadrillas",
                    tarifa_base=cdef["tarifa_estandar"],
                    unidades_maximas_base=cdef["unidades_maximas"],
                )
                el_asgs.append(
                    {
                        "res_key": rk,
                        "unidades": units,
                        "horas_cantidad": round(horas_duracion * units, 2),
                        "origen_asignacion": "banco_cuadrillas",
                    }
                )
                added_any = True
            if added_any:
                ee_bank_used += 1

        raw_asgs_by_el[code] = el_asgs

    # Desambiguar nombres sanitizados si colisionan dos claves distintas
    name_counts: dict[str, int] = {}
    for meta in catalog_meta.values():
        key_l = meta["nombre_recurso"].lower()
        name_counts[key_l] = name_counts.get(key_l, 0) + 1
    for meta in catalog_meta.values():
        if name_counts.get(meta["nombre_recurso"].lower(), 0) > 1:
            suffix = f" ({meta['codigo_recurso']})"
            base_n = meta["nombre_recurso"][: _MAX_RESOURCE_NAME_LEN - len(suffix)].rstrip()
            meta["nombre_recurso"] = _sanitize_msproject_resource_name(
                f"{base_n}{suffix}", meta["codigo_recurso"]
            )

    # Aplicar factor_tarifa + overrides_recursos por clave
    resolved_catalog: dict[str, dict[str, Any]] = {}
    for rk, meta in catalog_meta.items():
        ov = overrides.get(rk) or overrides.get(meta["codigo_recurso"]) or {}
        activo = bool(ov.get("activo", True))
        if ov.get("tarifa_estandar") is not None:
            tarifa_cat = round(max(0.0, float(ov["tarifa_estandar"])), 4)
        else:
            tarifa_cat = round(max(0.0, float(meta["tarifa_base"]) * factor_tarifa), 4)
        tarifa_extra = (
            round(max(0.0, float(ov["tarifa_horas_extra"])), 4)
            if ov.get("tarifa_horas_extra") is not None
            else None
        )
        coste_uso = (
            round(max(0.0, float(ov["coste_por_uso"])), 4)
            if ov.get("coste_por_uso") is not None
            else 0.0
        )
        if meta["tipo_recurso"] == "trabajo":
            if ov.get("unidades_maximas") is not None:
                max_u: float | None = round(max(0.1, float(ov["unidades_maximas"])), 2)
            else:
                max_u = meta["unidades_maximas_base"]
        else:
            max_u = None

        tarifa_volcado = 0.0 if modo_coste == "solo_horas" else tarifa_cat
        coste_uso_volcado = 0.0 if modo_coste == "solo_horas" else coste_uso

        resolved_catalog[rk] = {
            **meta,
            "activo": activo,
            "tarifa_estandar": tarifa_cat,
            "tarifa_efectiva_volcado": tarifa_volcado,
            "tarifa_horas_extra": tarifa_extra,
            "coste_por_uso": coste_uso,
            "coste_por_uso_efectivo": coste_uso_volcado,
            "unidades_maximas": max_u,
            "total_horas_o_cantidad": 0.0,
            "total_coste_estimado": 0.0,
            "elementos_asignados": 0,
            "_intervals": [],
        }

    # Calcular asignaciones y conciliación de costes por Elemento de Ejecución
    asignaciones_por_elemento: list[dict[str, Any]] = []
    wbs_assignments_by_code: dict[str, list[dict[str, Any]]] = {}
    total_horas_trabajo = 0.0
    total_coste_tarifas = 0.0
    total_coste_fijo_residual = 0.0
    total_bac_plan = 0.0
    excesos_tarifa_count = 0

    for idx_el, el in enumerate(elementos):
        code = str(el.get("codigo_elemento") or "")
        bac_ee = round(float(el.get("bac_coste_con_ci") or 0.0), 2)
        dur_dias = max(0.5, float(el.get("duracion_dias") or 0.5))
        total_bac_plan += bac_ee

        cpm_info = (cpm_by_code or {}).get(code)
        if cpm_info is not None:
            es_d = float(cpm_info.get("es_dias") or 0.0)
            ef_d = float(cpm_info.get("ef_dias") or (es_d + dur_dias))
        else:
            es_d = float(idx_el) * 0.0
            ef_d = dur_dias

        el_items_out: list[dict[str, Any]] = []
        wbs_specs: list[dict[str, Any]] = []
        ee_horas = 0.0
        ee_coste_rec = 0.0

        for asg in raw_asgs_by_el.get(code, []):
            rk = asg["res_key"]
            rc = resolved_catalog[rk]
            if not rc["activo"]:
                continue
            units = float(asg["unidades"])
            qty_or_hrs = float(asg["horas_cantidad"])
            if rc["tipo_recurso"] == "trabajo":
                cost_asg = round(
                    qty_or_hrs * rc["tarifa_efectiva_volcado"] + rc["coste_por_uso_efectivo"],
                    2,
                )
                ee_horas += qty_or_hrs
                rc["_intervals"].append((es_d, ef_d, units, code))
            else:
                cost_asg = round(
                    units * rc["tarifa_efectiva_volcado"] + rc["coste_por_uso_efectivo"],
                    2,
                )
            ee_coste_rec += cost_asg
            rc["total_horas_o_cantidad"] += qty_or_hrs
            rc["total_coste_estimado"] += cost_asg
            rc["elementos_asignados"] += 1

            el_items_out.append(
                {
                    "res_key": rk,
                    "nombre_recurso": rc["nombre_recurso"],
                    "tipo_recurso": rc["tipo_recurso"],
                    "grupo": rc["grupo"],
                    "unidades": units,
                    "horas_o_cantidad": round(qty_or_hrs, 2),
                    "unidad_etiqueta": rc["etiqueta_material"] or "h",
                    "tarifa_aplicada": rc["tarifa_efectiva_volcado"],
                    "coste_estimado": cost_asg,
                    "origen": asg["origen_asignacion"],
                }
            )

            spec_dict: dict[str, Any] = {
                "nombre_recurso": rc["nombre_recurso"],
                "tipo_recurso": rc["tipo_recurso"],
                "unidades": units,
                "grupo": rc["grupo"],
                "tarifa_estandar": rc["tarifa_efectiva_volcado"],
                "coste_por_uso": rc["coste_por_uso_efectivo"],
            }
            if rc["tipo_recurso"] == "trabajo" and rc["unidades_maximas"] is not None:
                spec_dict["unidades_maximas"] = rc["unidades_maximas"]
            if rc["tipo_recurso"] == "trabajo" and rc["tarifa_horas_extra"] is not None:
                spec_dict["tarifa_horas_extra"] = rc["tarifa_horas_extra"]
            if rc["tipo_recurso"] == "material" and rc["etiqueta_material"]:
                spec_dict["etiqueta_material"] = rc["etiqueta_material"]
            wbs_specs.append(spec_dict)

        ee_coste_rec = round(ee_coste_rec, 2)
        if modo_coste == "conciliar_bac":
            fijo_res = round(max(0.0, bac_ee - ee_coste_rec), 2)
            total_volcado_ee = round(ee_coste_rec + fijo_res, 2)
            exceso = ee_coste_rec > bac_ee + 0.05
        elif modo_coste == "solo_horas":
            fijo_res = bac_ee
            total_volcado_ee = round(bac_ee + ee_coste_rec, 2)
            exceso = False
        else:
            fijo_res = 0.0
            total_volcado_ee = ee_coste_rec
            exceso = False

        if exceso:
            excesos_tarifa_count += 1

        total_horas_trabajo += ee_horas
        total_coste_tarifas += ee_coste_rec
        total_coste_fijo_residual += fijo_res
        wbs_assignments_by_code[code] = wbs_specs
        asignaciones_por_elemento.append(
            {
                "codigo_elemento": code,
                "nombre_tarea": el.get("nombre_tarea"),
                "duracion_dias": el.get("duracion_dias"),
                "es_dias": round(es_d, 2),
                "ef_dias": round(ef_d, 2),
                "bac_coste_con_ci": bac_ee,
                "horas_trabajo_ee": round(ee_horas, 2),
                "coste_recursos_ee": ee_coste_rec,
                "coste_fijo_residual_ee": fijo_res,
                "coste_total_volcado_ee": total_volcado_ee,
                "exceso_tarifa_sobre_bac": exceso,
                "recursos": el_items_out,
            }
        )

    # Detección temporal de sobreasignaciones por barrido sweep-line
    catalogo_out: list[dict[str, Any]] = []
    sobreasignaciones: list[dict[str, Any]] = []
    for rk, rc in sorted(
        resolved_catalog.items(),
        key=lambda item: (
            0 if item[1]["tipo_recurso"] == "trabajo" else 1,
            item[1]["grupo"],
            item[1]["nombre_recurso"],
        ),
    ):
        intervals = rc.pop("_intervals", [])
        if rc["tipo_recurso"] == "trabajo" and rc["activo"] and rc["unidades_maximas"] is not None:
            sweep = _compute_sweep_peak(intervals, float(rc["unidades_maximas"]))
            pico = sweep["pico_unidades"]
            max_u = float(rc["unidades_maximas"])
            is_over = sweep["sobreasignado"]
            exceso_u = round(max(0.0, pico - max_u), 2)
            dias_over = sweep["dias_sobreasignado"]
            ventana = sweep["ventana_pico"]
        else:
            pico = 0.0
            max_u = rc["unidades_maximas"]
            is_over = False
            exceso_u = 0.0
            dias_over = 0.0
            ventana = None

        row = {
            "res_key": rk,
            "codigo_recurso": rc["codigo_recurso"],
            "nombre_recurso": rc["nombre_recurso"],
            "tipo_recurso": rc["tipo_recurso"],
            "grupo": rc["grupo"],
            "etiqueta_material": rc["etiqueta_material"],
            "origen": rc["origen"],
            "activo": rc["activo"],
            "tarifa_estandar": rc["tarifa_estandar"],
            "tarifa_efectiva_volcado": rc["tarifa_efectiva_volcado"],
            "tarifa_horas_extra": rc["tarifa_horas_extra"],
            "coste_por_uso": rc["coste_por_uso"],
            "unidades_maximas": max_u,
            "capacidad_pct": round(max_u * 100.0, 1) if max_u is not None else None,
            "pico_unidades": pico,
            "pico_pct": round(pico * 100.0, 1) if rc["tipo_recurso"] == "trabajo" else None,
            "sobreasignado": is_over,
            "exceso_unidades": exceso_u,
            "dias_sobreasignado": dias_over,
            "ventana_pico": ventana,
            "total_horas_o_cantidad": round(rc["total_horas_o_cantidad"], 2),
            "total_coste_estimado": round(rc["total_coste_estimado"], 2),
            "elementos_asignados": rc["elementos_asignados"],
        }
        catalogo_out.append(row)
        if is_over:
            sobreasignaciones.append(
                {
                    "res_key": rk,
                    "nombre_recurso": rc["nombre_recurso"],
                    "unidades_maximas": max_u,
                    "pico_unidades": pico,
                    "exceso_unidades": exceso_u,
                    "dias_sobreasignado": dias_over,
                    "ventana_pico": ventana,
                }
            )

    resumen = {
        "total_recursos_catalogo": len(catalogo_out),
        "total_recursos_activos": sum(1 for r in catalogo_out if r["activo"]),
        "elementos_desde_apu_bc3": ee_apu_used,
        "elementos_desde_banco": ee_bank_used,
        "total_asignaciones": sum(len(v) for v in wbs_assignments_by_code.values()),
        "total_horas_trabajo": round(total_horas_trabajo, 2),
        "bac_total_con_ci": round(total_bac_plan, 2),
        "coste_recursos_estimado": round(total_coste_tarifas, 2),
        "coste_fijo_residual_total": round(total_coste_fijo_residual, 2),
        "coste_total_volcado_estimado": round(total_coste_tarifas + total_coste_fijo_residual, 2),
        "excesos_tarifa_sobre_bac_count": excesos_tarifa_count,
        "sobreasignados_count": len(sobreasignaciones),
        "sobreasignaciones_nombres": [s["nombre_recurso"] for s in sobreasignaciones],
        "banco_id": (
            eff_bank.get("bank_id")
            if isinstance(eff_bank, dict) and eff_bank.get("bank_id")
            else "estandar_obra_civil"
        ),
        "banco_nombre": (
            eff_bank.get("nombre")
            if isinstance(eff_bank, dict) and eff_bank.get("nombre")
            else "Estándar Ingeniería (por defecto)"
        ),
    }

    return {
        "status": "ok",
        "propuesta_id": prop.get("propuesta_id"),
        "version": prop.get("version", 1),
        "fuente_presupuesto": plan.get("fuente"),
        "apu_bc3_disponible": bool(
            bc3_doc is not None and any(n.componentes_apu for n in bc3_doc.nodes if n.naturaleza != "Capítulo")
        ),
        "recursos_config": eff_rcfg,
        "resumen": resumen,
        "sobreasignaciones": sobreasignaciones,
        "catalogo_recursos": catalogo_out,
        "asignaciones_por_elemento": asignaciones_por_elemento,
        "wbs_assignments_by_code": wbs_assignments_by_code,
    }


def _can_reach(adj: dict[str, set[str]], start: str, target: str) -> bool:
    stack = [start]
    visited: set[str] = set()
    while stack:
        cur = stack.pop()
        if cur == target:
            return True
        if cur in visited:
            continue
        visited.add(cur)
        for nxt in adj.get(cur, ()):
            if nxt not in visited:
                stack.append(nxt)
    return False


def build_resource_leveling_operations(
    prop: dict[str, Any],
    resource_plan: dict[str, Any],
    cpm_by_code: dict[str, dict[str, Any]],
) -> list[dict[str, Any]]:
    """Genera operaciones ``modificar_elemento`` para escalonar con ``FC`` frentes sobreasignados."""
    specs = prop.get("elementos_spec") or []
    spec_by_code = {str(sp.get("codigo_elemento") or ""): sp for sp in specs}
    order_by_code = {
        str(el.get("codigo_elemento") or ""): int(el.get("orden") or i)
        for i, el in enumerate((prop.get("plan") or {}).get("elementos") or [], start=1)
    }

    known_codes = set(spec_by_code.keys())
    adj: dict[str, set[str]] = {c: set() for c in known_codes}
    preds_by_code: dict[str, list[str]] = {}
    for code, sp in spec_by_code.items():
        cur_preds = [str(p).strip() for p in (sp.get("predecesoras_internas") or []) if str(p).strip()]
        preds_by_code[code] = cur_preds
        for raw_p in cur_preds:
            p_code, _t, _lag = parse_wbs_predecessor_spec(raw_p, known_codes=known_codes)
            if p_code in known_codes and p_code != code:
                adj.setdefault(p_code, set()).add(code)

    modified_codes: set[str] = set()
    for over in resource_plan.get("sobreasignaciones") or []:
        win = over.get("ventana_pico") or {}
        concurrent = [
            str(c) for c in (win.get("elementos_concurrentes") or []) if str(c) in spec_by_code
        ]
        if len(concurrent) < 2:
            continue
        concurrent.sort(
            key=lambda c: (
                float((cpm_by_code.get(c) or {}).get("es_dias") or 0.0),
                0 if bool((cpm_by_code.get(c) or {}).get("critica")) else 1,
                order_by_code.get(c, 999999),
            )
        )
        for prev_c, succ_c in zip(concurrent, concurrent[1:]):
            if prev_c == succ_c:
                continue
            existing_pred_targets = {
                parse_wbs_predecessor_spec(p, known_codes=known_codes)[0]
                for p in preds_by_code.get(succ_c, [])
            }
            if prev_c in existing_pred_targets:
                continue
            # Evitar ciclos si succ_c ya alcanza a prev_c
            if _can_reach(adj, succ_c, prev_c):
                continue
            preds_by_code.setdefault(succ_c, []).append(f"{prev_c}:FC")
            adj.setdefault(prev_c, set()).add(succ_c)
            modified_codes.add(succ_c)

    ops: list[dict[str, Any]] = []
    for code in sorted(modified_codes, key=lambda c: order_by_code.get(c, 999999)):
        ops.append(
            {
                "accion": "modificar_elemento",
                "codigo_elemento": code,
                "predecesoras_internas": list(preds_by_code[code]),
            }
        )
    return ops


RCPSP_PRIORITY_RULES: dict[str, str] = {
    "auto_optima": "Automática multi-heurística (mínimo impacto en plazo)",
    "holgura_minima": "Holgura mínima / Inicio tardío (MINSLK)",
    "fin_temprano": "Fin más temprano (EFT)",
    "mayor_trabajo": "Mayor carga de recursos / duración (GRPW)",
    "mayor_bac": "Mayor peso económico BAC (MAXBAC)",
    "orden_edt": "Orden constructivo EDT / WBS (FCFS)",
}

_EVAL_PRIORITY_RULES: tuple[str, ...] = (
    "holgura_minima",
    "fin_temprano",
    "mayor_trabajo",
    "mayor_bac",
    "orden_edt",
)


def list_rcpsp_priority_rules() -> list[dict[str, str]]:
    """Devuelve el catálogo serializable de reglas de prioridad RCPSP."""
    return [{"id": k, "nombre": v} for k, v in RCPSP_PRIORITY_RULES.items()]


def _restricted_work_capacities(
    resource_plan: dict[str, Any],
    *,
    excluir_recursos_loe: bool = True,
) -> tuple[dict[str, float], dict[str, dict[str, Any]]]:
    caps: dict[str, float] = {}
    cat_by_rk: dict[str, dict[str, Any]] = {}
    for r in resource_plan.get("catalogo_recursos") or []:
        rk = str(r.get("res_key") or "")
        if not rk:
            continue
        cat_by_rk[rk] = r
        if not r.get("activo", True):
            continue
        if r.get("tipo_recurso") != "trabajo":
            continue
        if r.get("unidades_maximas") is None:
            continue
        if excluir_recursos_loe and str(r.get("grupo") or "") == "Soporte LOE":
            continue
        caps[rk] = max(0.05, float(r["unidades_maximas"]))
    return caps, cat_by_rk


def build_single_task_capacity_capping_ops(
    prop: dict[str, Any],
    resource_plan: dict[str, Any],
    *,
    excluir_recursos_loe: bool = True,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Genera ajustes para elementos cuya demanda individual ya supera la capacidad máxima."""
    caps, cat_by_rk = _restricted_work_capacities(
        resource_plan, excluir_recursos_loe=excluir_recursos_loe
    )
    if not caps:
        return [], []

    specs_by_code = {
        str(sp.get("codigo_elemento") or ""): sp for sp in (prop.get("elementos_spec") or [])
    }
    ops: list[dict[str, Any]] = []
    details: list[dict[str, Any]] = []

    for ae in resource_plan.get("asignaciones_por_elemento") or []:
        code = str(ae.get("codigo_elemento") or "")
        if not code:
            continue
        recs = list(ae.get("recursos") or [])
        work_recs = [r for r in recs if r.get("tipo_recurso") == "trabajo"]
        if not work_recs:
            continue
        if excluir_recursos_loe and all(
            str(r.get("grupo") or "") == "Soporte LOE" for r in work_recs
        ):
            continue

        exceeded: list[tuple[dict[str, Any], float, float]] = []
        for r in work_recs:
            rk = str(r.get("res_key") or "")
            if rk not in caps:
                continue
            u_val = float(r.get("unidades") or 0.0)
            c_val = caps[rk]
            if u_val > c_val + 1e-4:
                exceeded.append((r, u_val, c_val))
        if not exceeded:
            continue

        ratio_max = max(u_val / c_val for _, u_val, c_val in exceeded)
        lim_rec, lim_u, lim_cap = max(exceeded, key=lambda item: item[1] / item[2])
        lim_name = str(
            lim_rec.get("nombre_recurso")
            or (cat_by_rk.get(str(lim_rec.get("res_key") or "")) or {}).get("nombre_recurso")
            or lim_rec.get("res_key")
            or ""
        )
        dur_antes = max(0.5, float(ae.get("duracion_dias") or 0.5))
        has_apu_exceeded = any(str(r.get("origen") or "") == "apu_bc3" for r, _, _ in exceeded)
        sp = specs_by_code.get(code) or {}

        if has_apu_exceeded:
            nueva_dur = round(math.ceil(dur_antes * ratio_max * 100.0 + 1.0) / 100.0, 2)
            ops.append(
                {
                    "accion": "modificar_elemento",
                    "codigo_elemento": code,
                    "duracion_fija_dias": nueva_dur,
                }
            )
            details.append(
                {
                    "codigo_elemento": code,
                    "tipo_ajuste": "duracion_apu",
                    "equipos_antes": None,
                    "equipos_despues": None,
                    "duracion_antes_dias": round(dur_antes, 2),
                    "duracion_fija_despues_dias": nueva_dur,
                    "recurso_limitante": lim_name,
                    "unidades_antes": round(lim_u, 2),
                    "capacidad_maxima": round(lim_cap, 2),
                }
            )
        else:
            bank_exceeded = [(r, u_val, c_val) for r, u_val, c_val in exceeded]
            u_act = max(u_val for _, u_val, _ in bank_exceeded)
            cap_min_bank = min(c_val for _, _, c_val in bank_exceeded)
            nuevo_eq = round(
                min(cap_min_bank, max(0.1, math.floor((u_act / ratio_max) * 100.0) / 100.0)),
                2,
            )
            op_item: dict[str, Any] = {
                "accion": "modificar_elemento",
                "codigo_elemento": code,
                "num_equipos": nuevo_eq,
            }
            new_fix: float | None = None
            if sp.get("duracion_fija_dias") is not None:
                new_fix = round(float(sp["duracion_fija_dias"]) * ratio_max, 2)
                op_item["duracion_fija_dias"] = new_fix
            ops.append(op_item)
            details.append(
                {
                    "codigo_elemento": code,
                    "tipo_ajuste": "cuadrillas",
                    "equipos_antes": round(u_act, 2),
                    "equipos_despues": nuevo_eq,
                    "duracion_antes_dias": round(dur_antes, 2),
                    "duracion_fija_despues_dias": new_fix,
                    "recurso_limitante": lim_name,
                    "unidades_antes": round(lim_u, 2),
                    "capacidad_maxima": round(lim_cap, 2),
                }
            )

    return ops, details


def _resource_interval_fits(
    t_start: float,
    t_end: float,
    dem_j: dict[str, float],
    scheduled: list[str],
    S: dict[str, float],
    F: dict[str, float],
    demands: dict[str, dict[str, float]],
    caps: dict[str, float],
) -> bool:
    if not dem_j or t_end <= t_start + 1e-9:
        return True
    pts_set: set[float] = {t_start, t_end}
    active_rel: list[str] = []
    for m in scheduled:
        sm = S[m]
        fm = F[m]
        if fm <= t_start + 1e-7 or sm >= t_end - 1e-7:
            continue
        if any(rk in demands[m] for rk in dem_j):
            active_rel.append(m)
            if t_start < sm < t_end:
                pts_set.add(sm)
            if t_start < fm < t_end:
                pts_set.add(fm)
    if not active_rel:
        return all(uj <= caps[rk] + 1e-5 for rk, uj in dem_j.items())
    pts = sorted(pts_set)
    for a, b in zip(pts, pts[1:]):
        if b - a <= 1e-7:
            continue
        mid = 0.5 * (a + b)
        for rk, uj in dem_j.items():
            used = 0.0
            for m in active_rel:
                if S[m] <= mid < F[m]:
                    used += demands[m].get(rk, 0.0)
            if used + uj > caps[rk] + 1e-5:
                return False
    return True


def _compute_forward_cpm_codes(
    codes: list[str],
    durs: dict[str, float],
    preds_map: dict[str, list[tuple[str, str, float]]],
) -> tuple[dict[str, float], dict[str, float], float]:
    es_out: dict[str, float] = {}
    ef_out: dict[str, float] = {}
    remaining = list(codes)
    guard = len(remaining) * 2 + 5
    while remaining and guard > 0:
        guard -= 1
        progressed = False
        nxt_rem: list[str] = []
        for c in remaining:
            edges = preds_map.get(c) or []
            if all(pc in ef_out for pc, _, _ in edges):
                dc = durs[c]
                if not edges:
                    es_v = 0.0
                else:
                    cands: list[float] = []
                    for pc, lt, lag in edges:
                        if lt == "FS":
                            cands.append(ef_out[pc] + lag)
                        elif lt == "SS":
                            cands.append(es_out[pc] + lag)
                        elif lt == "FF":
                            cands.append(ef_out[pc] + lag - dc)
                        else:
                            cands.append(es_out[pc] + lag - dc)
                    es_v = max(0.0, max(cands))
                es_out[c] = es_v
                ef_out[c] = es_v + dc
                progressed = True
            else:
                nxt_rem.append(c)
        remaining = nxt_rem
        if not progressed:
            break
    for c in remaining:
        es_out[c] = 0.0
        ef_out[c] = durs[c]
    makespan = max(ef_out.values(), default=0.0)
    return es_out, ef_out, makespan


def _compute_resource_utilization_pct(
    intervals: list[tuple[float, float, float, str]],
    cap: float,
    horizon: float,
) -> float:
    if cap <= 1e-6 or horizon <= 1e-6:
        return 0.0
    total_unit_days = sum(max(0.0, ef - es) * max(0.0, u) for es, ef, u, _ in intervals)
    return round(min(999.9, (total_unit_days / (cap * horizon)) * 100.0), 1)


def solve_rcpsp_leveling(
    prop: dict[str, Any],
    resource_plan: dict[str, Any],
    cpm_by_code: dict[str, dict[str, Any]],
    *,
    regla_prioridad: str = "auto_optima",
    esquema_sgs: str = "auto",
    excluir_recursos_loe: bool = True,
) -> dict[str, Any]:
    """Resuelve la nivelación RCPSP multi-heurística (SSGS + PSGS) con tope duro de capacidad.

    Evalúa 5 reglas clásicas de prioridad y codifica la mejor planificación factible en
    vínculos nativos ``FC`` acíclicos compatibles con ``ProposalStore``, MSPDI y MS Project COM.
    """
    plan = prop.get("plan") or {}
    cfg = prop.get("config") or {}
    elementos = list(plan.get("elementos") or [])
    codes = [str(el.get("codigo_elemento") or "") for el in elementos if el.get("codigo_elemento")]
    known_codes = set(codes)
    if not codes:
        return {
            "operaciones_red": [],
            "overrides_loe_sugeridos": {},
            "regla_seleccionada": "auto_optima",
            "regla_etiqueta": RCPSP_PRIORITY_RULES["auto_optima"],
            "esquema_seleccionado": "serial",
            "plazo_antes_dias": 0.0,
            "plazo_despues_dias": 0.0,
            "impacto_plazo_dias": 0.0,
            "impacto_plazo_pct": 0.0,
            "tareas_desplazadas_count": 0,
            "retraso_maximo_tarea_dias": 0.0,
            "vinculos_fc_anadidos": [],
            "comparativa_reglas": [],
            "recursos_cuello_botella": [],
            "recursos_loe_ajustados": [],
        }

    default_type_en = str(cfg.get("tipo_vinculo_en") or "FS").upper()
    if default_type_en not in ("FS", "SS", "FF", "SF"):
        default_type_en = "FS"
    default_lag = float(cfg.get("retardo_dias") or 0.0)
    seq_link = bool(cfg.get("vincular_elementos_secuencialmente", True)) and (
        str(cfg.get("modo_red") or "constructiva").lower() != "ninguna"
    )

    durs = {
        str(el["codigo_elemento"]): max(0.0, float(el.get("duracion_dias") or 0.0))
        for el in elementos
        if el.get("codigo_elemento")
    }
    bacs = {
        str(el["codigo_elemento"]): max(0.0, float(el.get("bac_coste_con_ci") or 0.0))
        for el in elementos
        if el.get("codigo_elemento")
    }
    orders = {
        str(el["codigo_elemento"]): int(el.get("orden") or i)
        for i, el in enumerate(elementos, start=1)
        if el.get("codigo_elemento")
    }

    has_explicit_preds = any(bool(el.get("predecesoras_internas")) for el in elementos)
    tech_preds: dict[str, list[tuple[str, str, float]]] = {c: [] for c in codes}
    tech_succs: dict[str, list[tuple[str, str, float]]] = {c: [] for c in codes}
    raw_preds_by_code: dict[str, list[str]] = {c: [] for c in codes}

    for el in elementos:
        c = str(el.get("codigo_elemento") or "")
        if not c:
            continue
        raw_list = [str(p).strip() for p in (el.get("predecesoras_internas") or []) if str(p).strip()]
        raw_preds_by_code[c] = list(raw_list)
        for raw_p in raw_list:
            p_code, ltype, lag = parse_wbs_predecessor_spec(
                raw_p,
                known_codes=known_codes,
                default_type_en=default_type_en,  # type: ignore[arg-type]
                default_lag_days=default_lag,
            )
            if p_code in known_codes and p_code != c:
                edge = (p_code, ltype, float(lag))
                if edge not in tech_preds[c]:
                    tech_preds[c].append(edge)
                    tech_succs[p_code].append((c, ltype, float(lag)))

    if not has_explicit_preds and seq_link and len(codes) > 1:
        suf = default_type_en
        if abs(default_lag) > 1e-6:
            suf = f"{default_type_en}{default_lag:+g}d"
        for prev_c, curr_c in zip(codes, codes[1:]):
            edge = (prev_c, default_type_en, default_lag)
            tech_preds[curr_c].append(edge)
            tech_succs[prev_c].append((curr_c, default_type_en, default_lag))
            raw_preds_by_code[curr_c].append(f"{prev_c}:{suf}")

    caps, cat_by_rk = _restricted_work_capacities(
        resource_plan, excluir_recursos_loe=excluir_recursos_loe
    )

    # Registrar recursos Soporte LOE sobreasignados para ajustar su capacidad sin serializarlos
    overrides_loe_sugeridos: dict[str, dict[str, Any]] = {}
    recursos_loe_ajustados: list[dict[str, Any]] = []
    if excluir_recursos_loe:
        for over in resource_plan.get("sobreasignaciones") or []:
            rk = str(over.get("res_key") or "")
            cat_row = cat_by_rk.get(rk) or {}
            if str(cat_row.get("grupo") or "") == "Soporte LOE":
                peak_u = round(float(over.get("pico_unidades") or 1.0), 2)
                overrides_loe_sugeridos[rk] = {"unidades_maximas": peak_u}
                recursos_loe_ajustados.append(
                    {
                        "res_key": rk,
                        "nombre_recurso": str(over.get("nombre_recurso") or rk),
                        "capacidad_antes": round(float(over.get("unidades_maximas") or 1.0), 2),
                        "capacidad_ajustada_pico": peak_u,
                    }
                )

    demands: dict[str, dict[str, float]] = {c: {} for c in codes}
    for ae in resource_plan.get("asignaciones_por_elemento") or []:
        c = str(ae.get("codigo_elemento") or "")
        if c not in demands:
            continue
        for r in ae.get("recursos") or []:
            rk = str(r.get("res_key") or "")
            u_val = float(r.get("unidades") or 0.0)
            if rk in caps and u_val > 0.0:
                demands[c][rk] = demands[c].get(rk, 0.0) + u_val

    es0_map, ef0_map, plazo_antes_cpm = _compute_forward_cpm_codes(codes, durs, tech_preds)
    plazo_antes = max(
        plazo_antes_cpm,
        float(plan.get("duracion_estimada_red_dias") or 0.0),
    )

    def _prio_key(c: str, rule_key: str) -> tuple[Any, ...]:
        info = (cpm_by_code or {}).get(c) or {}
        es_v = float(info.get("es_dias", es0_map.get(c, 0.0)))
        ef_v = float(info.get("ef_dias", ef0_map.get(c, es_v + durs[c])))
        slack_v = float(info.get("holgura_total_dias", 0.0))
        ls_v = es_v + slack_v
        work_w = sum((u / caps[rk]) * durs[c] for rk, u in demands[c].items())
        if rule_key == "holgura_minima":
            return (ls_v, slack_v, es_v, -durs[c], orders[c])
        if rule_key == "fin_temprano":
            return (ef_v, slack_v, es_v, orders[c])
        if rule_key == "mayor_trabajo":
            return (-work_w, ls_v, -durs[c], orders[c])
        if rule_key == "mayor_bac":
            return (-bacs[c], ls_v, orders[c])
        return (es_v, orders[c])

    def _tech_bound(j: str, S: dict[str, float], F: dict[str, float]) -> float:
        dj = durs[j]
        rj = 0.0
        for pc, lt, lag in tech_preds[j]:
            if pc not in F:
                continue
            if lt == "FS":
                cand = F[pc] + lag
            elif lt == "SS":
                cand = S[pc] + lag
            elif lt == "FF":
                cand = F[pc] + lag - dj
            else:
                cand = S[pc] + lag - dj
            if cand > rj:
                rj = cand
        return rj

    def _encode_and_verify(
        rule_key: str,
        scheme: str,
        S: dict[str, float],
        F: dict[str, float],
        scheduled_order: list[str],
    ) -> dict[str, Any]:
        preds_out_str: dict[str, list[str]] = {c: list(raw_preds_by_code[c]) for c in codes}
        preds_out_edges: dict[str, list[tuple[str, str, float]]] = {
            c: list(tech_preds[c]) for c in codes
        }
        existing_pairs: dict[str, set[str]] = {
            c: {pc for pc, _, _ in tech_preds[c]} for c in codes
        }
        added_links: list[dict[str, Any]] = []
        modified_codes: set[str] = set()

        def _add_fc(src: str, dst: str, lag: float = 0.0) -> None:
            if src == dst or src in existing_pairs[dst]:
                return
            lag_r = round(max(0.0, lag), 2)
            tok = f"{src}:FC" if lag_r <= 1e-4 else f"{src}:FC+{lag_r:g}d"
            preds_out_str[dst].append(tok)
            preds_out_edges[dst].append((src, "FS", lag_r))
            existing_pairs[dst].add(src)
            modified_codes.add(dst)
            added_links.append({"desde": src, "hacia": dst, "vinculo": tok})

        # Paso A: transferir recursos de tareas previas en pi que terminan en S[j]
        for pos_j, j in enumerate(scheduled_order):
            prior_tasks = scheduled_order[:pos_j]
            if not prior_tasks:
                continue
            rj = _tech_bound(j, S, F)
            if S[j] <= rj + 1e-5:
                continue
            dem_j = demands[j]
            shared_cands = [
                m
                for m in prior_tasks
                if abs(F[m] - S[j]) <= 1e-2 and (set(demands[m]) & set(dem_j))
            ]
            if not shared_cands:
                shared_cands = [m for m in prior_tasks if abs(F[m] - S[j]) <= 1e-2]
            if shared_cands:
                p_star = max(
                    shared_cands,
                    key=lambda m: max(
                        (demands[m][rk] / caps[rk] for rk in (set(demands[m]) & set(dem_j))),
                        default=0.0,
                    ),
                )
                _add_fc(p_star, j, 0.0)
            else:
                # Si S[j] quedó ligeramente por encima de todo F[m], anclar con lag mínimo
                earlier = [m for m in prior_tasks if F[m] <= S[j] + 1e-4]
                if earlier:
                    p_anchor = max(earlier, key=lambda m: F[m])
                    _add_fc(p_anchor, j, S[j] - F[p_anchor])

        # Paso B: verificar pase CPM real y cerrar cualquier desfase residual por SS/FF o liberación parcial
        es_cpm, ef_cpm, mk_cpm = _compute_forward_cpm_codes(codes, durs, preds_out_edges)
        for pos_j, j in enumerate(scheduled_order):
            if S[j] - es_cpm[j] > 1e-2 and pos_j > 0:
                prior_tasks = scheduled_order[:pos_j]
                earlier = [m for m in prior_tasks if ef_cpm[m] <= S[j] + 1e-3]
                if earlier:
                    p_anc = max(earlier, key=lambda m: ef_cpm[m])
                    gap = max(0.0, S[j] - ef_cpm[p_anc])
                    _add_fc(p_anc, j, gap)
                    es_cpm, ef_cpm, mk_cpm = _compute_forward_cpm_codes(codes, durs, preds_out_edges)

        # Paso C: salvaguarda por barrido sweep-line en caso de liberación fraccionaria o solape residual
        pos_map = {c: i for i, c in enumerate(scheduled_order)}
        for _guard in range(max(4, len(codes) * 2)):
            fixed_any = False
            for rk, cap in caps.items():
                ivs = [
                    (es_cpm[c], ef_cpm[c], demands[c][rk], c)
                    for c in codes
                    if rk in demands[c] and durs[c] > 1e-9
                ]
                sw = _compute_sweep_peak(ivs, cap)
                if not sw["sobreasignado"]:
                    continue
                win = sw.get("ventana_pico") or {}
                conc = [c for c in (win.get("elementos_concurrentes") or []) if c in pos_map]
                if len(conc) < 2:
                    continue
                conc.sort(key=lambda c: (pos_map[c], orders[c]))
                later = conc[-1]
                # Buscar el antecesor más temprano en conc cuya liberación baje el pico
                for earlier_c in conc[:-1]:
                    if earlier_c not in existing_pairs[later]:
                        _add_fc(earlier_c, later, 0.0)
                        fixed_any = True
                        break
                if fixed_any:
                    break
            if not fixed_any:
                break
            es_cpm, ef_cpm, mk_cpm = _compute_forward_cpm_codes(codes, durs, preds_out_edges)

        overs_after = 0
        for rk, cap in caps.items():
            ivs = [
                (es_cpm[c], ef_cpm[c], demands[c][rk], c)
                for c in codes
                if rk in demands[c] and durs[c] > 1e-9
            ]
            if _compute_sweep_peak(ivs, cap)["sobreasignado"]:
                overs_after += 1

        delays = [max(0.0, es_cpm[c] - es0_map[c]) for c in codes]
        total_delay = sum(delays)
        displaced = sum(1 for d in delays if d > 0.01)
        max_delay = max(delays, default=0.0)

        ops: list[dict[str, Any]] = []
        for c in sorted(modified_codes, key=lambda x: orders[x]):
            ops.append(
                {
                    "accion": "modificar_elemento",
                    "codigo_elemento": c,
                    "predecesoras_internas": list(preds_out_str[c]),
                }
            )

        return {
            "regla": rule_key,
            "regla_etiqueta": RCPSP_PRIORITY_RULES[rule_key],
            "esquema": scheme,
            "plazo_despues_dias": round(mk_cpm, 2),
            "impacto_plazo_dias": round(mk_cpm - plazo_antes_cpm, 2),
            "tareas_desplazadas_count": displaced,
            "retraso_maximo_tarea_dias": round(max_delay, 2),
            "vinculos_fc_anadidos_count": len(added_links),
            "vinculos_fc_anadidos": added_links,
            "sobreasignados_restantes": overs_after,
            "total_delay": total_delay,
            "operaciones_red": ops,
            "es_cpm": es_cpm,
            "ef_cpm": ef_cpm,
            "makespan_cpm": mk_cpm,
        }

    def _run_ssgs(rule_key: str) -> dict[str, Any]:
        in_deg = {c: len(tech_preds[c]) for c in codes}
        eligible = [c for c in codes if in_deg[c] == 0]
        scheduled: list[str] = []
        S: dict[str, float] = {}
        F: dict[str, float] = {}
        seen: set[str] = set()
        while len(scheduled) < len(codes):
            if not eligible:
                rem = [c for c in codes if c not in seen]
                rem.sort(key=lambda c: _prio_key(c, rule_key))
                eligible.append(rem[0])
            eligible.sort(key=lambda c: _prio_key(c, rule_key))
            j = eligible.pop(0)
            if j in seen:
                continue
            seen.add(j)
            dj = durs[j]
            rj = _tech_bound(j, S, F)
            dem_j = demands[j]
            if not dem_j or dj <= 1e-9:
                sj = rj
            else:
                cand_times = sorted({rj} | {F[m] for m in scheduled if F[m] > rj + 1e-7})
                sj = cand_times[-1]
                for t in cand_times:
                    if _resource_interval_fits(t, t + dj, dem_j, scheduled, S, F, demands, caps):
                        sj = t
                        break
            S[j] = round(sj, 4)
            F[j] = round(sj + dj, 4)
            scheduled.append(j)
            for v, _, _ in tech_succs[j]:
                in_deg[v] -= 1
                if in_deg[v] <= 0 and v not in seen and v not in eligible:
                    eligible.append(v)
        return _encode_and_verify(rule_key, "serial", S, F, scheduled)

    def _run_psgs(rule_key: str) -> dict[str, Any]:
        in_deg = {c: len(tech_preds[c]) for c in codes}
        unscheduled = set(codes)
        scheduled: list[str] = []
        S: dict[str, float] = {}
        F: dict[str, float] = {}
        t_clock = 0.0
        guard = len(codes) * 10 + 50
        while unscheduled and guard > 0:
            guard -= 1
            avail = [c for c in codes if c in unscheduled and in_deg[c] <= 0]
            if not avail:
                avail = sorted(unscheduled, key=lambda c: _prio_key(c, rule_key))[:1]
            # Intentar programar en t_clock mientras se desbloqueen sucesoras con lag 0
            scheduled_any_at_t = False
            while True:
                avail = [c for c in codes if c in unscheduled and in_deg[c] <= 0]
                if not avail:
                    break
                ready = [c for c in avail if _tech_bound(c, S, F) <= t_clock + 1e-6]
                if not ready:
                    break
                ready.sort(key=lambda c: _prio_key(c, rule_key))
                placed = False
                for j in ready:
                    dj = durs[j]
                    dem_j = demands[j]
                    if not dem_j or dj <= 1e-9 or _resource_interval_fits(
                        t_clock, t_clock + dj, dem_j, scheduled, S, F, demands, caps
                    ):
                        S[j] = round(t_clock, 4)
                        F[j] = round(t_clock + dj, 4)
                        scheduled.append(j)
                        unscheduled.remove(j)
                        for v, _, _ in tech_succs[j]:
                            in_deg[v] -= 1
                        placed = True
                        scheduled_any_at_t = True
                        break
                if not placed:
                    break
            if not unscheduled:
                break
            next_times: set[float] = set()
            for m in scheduled:
                if F[m] > t_clock + 1e-6:
                    next_times.add(F[m])
            avail_after = [c for c in codes if c in unscheduled and in_deg[c] <= 0]
            for c in avail_after:
                rc_t = _tech_bound(c, S, F)
                if rc_t > t_clock + 1e-6:
                    next_times.add(rc_t)
            if next_times:
                t_clock = min(next_times)
            elif not scheduled_any_at_t:
                # Salvaguarda: forzar siguiente tarea elegible si todas tienen demanda > cap
                j_force = min(avail_after, key=lambda c: _prio_key(c, rule_key))
                rj = _tech_bound(j_force, S, F)
                t_start = max(t_clock, rj)
                S[j_force] = round(t_start, 4)
                F[j_force] = round(t_start + durs[j_force], 4)
                scheduled.append(j_force)
                unscheduled.remove(j_force)
                for v, _, _ in tech_succs[j_force]:
                    in_deg[v] -= 1
        return _encode_and_verify(rule_key, "paralelo", S, F, scheduled)

    eff_scheme = str(esquema_sgs or "auto").strip().lower()
    if eff_scheme not in ("auto", "serial", "paralelo"):
        eff_scheme = "auto"
    schemes = ("serial", "paralelo") if eff_scheme == "auto" else (eff_scheme,)

    eff_rule = str(regla_prioridad or "auto_optima").strip().lower()
    if eff_rule not in RCPSP_PRIORITY_RULES:
        eff_rule = "auto_optima"

    def _score(cand: dict[str, Any]) -> tuple[Any, ...]:
        return (
            int(cand["sobreasignados_restantes"]),
            round(float(cand["makespan_cpm"]), 3),
            round(float(cand["total_delay"]), 3),
            int(cand["vinculos_fc_anadidos_count"]),
        )

    best_by_rule: dict[str, dict[str, Any]] = {}
    all_candidates: list[dict[str, Any]] = []
    for rk_rule in _EVAL_PRIORITY_RULES:
        rule_cands: list[dict[str, Any]] = []
        for sch in schemes:
            cand = _run_ssgs(rk_rule) if sch == "serial" else _run_psgs(rk_rule)
            rule_cands.append(cand)
            all_candidates.append(cand)
        best_by_rule[rk_rule] = min(rule_cands, key=_score)

    winner = (
        min(all_candidates, key=_score)
        if eff_rule == "auto_optima"
        else best_by_rule[eff_rule]
    )

    comparativa_reglas = [
        {
            "regla": r_key,
            "regla_etiqueta": RCPSP_PRIORITY_RULES[r_key],
            "esquema": cand["esquema"],
            "plazo_despues_dias": cand["plazo_despues_dias"],
            "impacto_plazo_dias": cand["impacto_plazo_dias"],
            "tareas_desplazadas_count": cand["tareas_desplazadas_count"],
            "vinculos_fc_anadidos_count": cand["vinculos_fc_anadidos_count"],
            "sobreasignados_restantes": cand["sobreasignados_restantes"],
            "seleccionada": (
                r_key == winner["regla"] and cand["esquema"] == winner["esquema"]
            ),
        }
        for r_key in _EVAL_PRIORITY_RULES
        for cand in (best_by_rule[r_key],)
    ]

    # Métricas de recursos cuello de botella antes vs después
    recursos_cuello_botella: list[dict[str, Any]] = []
    mk_after = max(winner["makespan_cpm"], 0.0)
    for rk, cap in sorted(caps.items()):
        ivs_before = [
            (es0_map[c], ef0_map[c], demands[c][rk], c)
            for c in codes
            if rk in demands[c] and durs[c] > 1e-9
        ]
        if not ivs_before:
            continue
        ivs_after = [
            (winner["es_cpm"][c], winner["ef_cpm"][c], demands[c][rk], c)
            for c in codes
            if rk in demands[c] and durs[c] > 1e-9
        ]
        sw_b = _compute_sweep_peak(ivs_before, cap)
        sw_a = _compute_sweep_peak(ivs_after, cap)
        if sw_b["sobreasignado"] or sw_a["sobreasignado"] or sw_b["pico_unidades"] >= cap * 0.8:
            recursos_cuello_botella.append(
                {
                    "res_key": rk,
                    "nombre_recurso": str((cat_by_rk.get(rk) or {}).get("nombre_recurso") or rk),
                    "unidades_maximas": round(cap, 2),
                    "pico_antes": sw_b["pico_unidades"],
                    "pico_despues": sw_a["pico_unidades"],
                    "dias_sobreasignado_antes": sw_b["dias_sobreasignado"],
                    "dias_sobreasignado_despues": sw_a["dias_sobreasignado"],
                    "utilizacion_media_antes_pct": _compute_resource_utilization_pct(
                        ivs_before, cap, plazo_antes_cpm
                    ),
                    "utilizacion_media_despues_pct": _compute_resource_utilization_pct(
                        ivs_after, cap, mk_after
                    ),
                }
            )

    delta_plazo = round(mk_after - plazo_antes_cpm, 2)
    pct_plazo = round((delta_plazo / plazo_antes) * 100.0, 2) if plazo_antes > 1e-6 else 0.0

    return {
        "operaciones_red": winner["operaciones_red"],
        "overrides_loe_sugeridos": overrides_loe_sugeridos,
        "regla_seleccionada": winner["regla"],
        "regla_etiqueta": winner["regla_etiqueta"],
        "esquema_seleccionado": winner["esquema"],
        "plazo_antes_dias": round(plazo_antes_cpm, 2),
        "plazo_despues_dias": round(mk_after, 2),
        "impacto_plazo_dias": delta_plazo,
        "impacto_plazo_pct": pct_plazo,
        "tareas_desplazadas_count": winner["tareas_desplazadas_count"],
        "retraso_maximo_tarea_dias": winner["retraso_maximo_tarea_dias"],
        "vinculos_fc_anadidos": winner["vinculos_fc_anadidos"],
        "sobreasignados_restantes_restricciones": winner["sobreasignados_restantes"],
        "comparativa_reglas": comparativa_reglas,
        "recursos_cuello_botella": recursos_cuello_botella,
        "recursos_loe_ajustados": recursos_loe_ajustados,
    }

