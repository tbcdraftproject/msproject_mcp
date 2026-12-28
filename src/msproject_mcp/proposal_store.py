"""Almacén en memoria/JSON de propuestas editables CBS → Elementos de Ejecución ($E_k$).

Permite importar un presupuesto (``.bc3`` o libro Excel), inspeccionar y cuestionar
la propuesta generada (justificación ingenieril, partida conductora, contrafactuales
``MAX`` vs ``SUM``, hamacas LOE, alertas y partidas sin asignar), editarla de forma
atómica con deshacer y recalcularla determinísticamente mediante
``condensar_cbs_a_elementos_ejecucion`` (``formualizer``) antes de volcarla a MS Project.
"""

from __future__ import annotations

import copy
import json
import math
import re
import threading
import unicodedata
from datetime import date, datetime, timedelta, timezone
from pathlib import Path
from typing import Any, Literal

from msproject_mcp import configure_stderr_logging
from msproject_mcp.bc3_parser import BC3Document, parse_bc3_file
from msproject_mcp.cbs_wbs_condenser import condensar_cbs_a_elementos_ejecucion
from msproject_mcp.engineering_rules import (
    AuditTask,
    _grade,
    _is_loe_name,
    build_schedule_quality_audit_report,
)
from msproject_mcp.excel_engine import ExcelCalculationEngine
from msproject_mcp.project_adapter import (
    normalize_link_type,
    parse_wbs_predecessor_spec,
)
from msproject_mcp.resource_planner import (
    RCPSP_PRIORITY_RULES,
    build_proposal_resource_plan,
    build_resource_leveling_operations,
    build_single_task_capacity_capping_ops,
    default_recursos_config,
    solve_rcpsp_leveling,
)
from msproject_mcp.corporate_bank import CorporateBankStore, DEFAULT_BANK_ID
from msproject_mcp.work_calendar import (
    default_calendario_config,
    normalize_calendario_config,
    summarize_calendar_window,
)
from msproject_mcp.risk_simulator import (
    default_riesgo_config,
    normalize_riesgo_config,
    simulate_proposal_monte_carlo,
)

logger = configure_stderr_logging(logger_name="msproject_mcp.proposal_store")

_LINK_SUFFIX_RE = re.compile(
    r"^(FC|CC|FF|CF|FS|SS|SF)(?:[+-]\d+(?:\.\d+)?[dDhHwW]?)?$",
    re.IGNORECASE,
)
_MAX_UNDO_DEPTH = 20
_MAX_HISTORY_ENTRIES = 50


def _norm_txt(text: str | None) -> str:
    if not text:
        return ""
    decomposed = unicodedata.normalize("NFKD", str(text))
    stripped = "".join(ch for ch in decomposed if not unicodedata.combining(ch))
    return " ".join(stripped.lower().split())


def _utc_now_iso() -> str:
    return datetime.now(timezone.utc).replace(microsecond=0).isoformat()


def _parse_pred_token(raw: str) -> tuple[str, str]:
    """Separa ``'EE-01:FC+3d'`` en ``('EE-01', ':FC+3d')`` respetando códigos con ``:``."""
    clean = str(raw or "").strip()
    if ":" not in clean:
        return clean, ""
    head, _sep, tail = clean.rpartition(":")
    if _LINK_SUFFIX_RE.match(tail.strip()):
        return head.strip(), f":{tail.strip()}"
    return clean, ""


def _dedupe_preds(preds: list[str], self_code: str) -> list[str]:
    out: list[str] = []
    seen: set[str] = set()
    self_low = self_code.strip().lower()
    for p in preds:
        clean = str(p or "").strip()
        if not clean:
            continue
        target, _suf = _parse_pred_token(clean)
        if not target or target.lower() == self_low:
            continue
        key = clean.lower()
        if key not in seen:
            seen.add(key)
            out.append(clean)
    return out


def _rewire_predecessors(
    specs: list[dict[str, Any]],
    mapping: dict[str, list[str]],
) -> None:
    """Reescribe referencias de predecesoras según ``old_code -> [new_code, ...]``."""
    if not mapping:
        return
    map_low = {k.strip().lower(): list(v) for k, v in mapping.items()}
    for sp in specs:
        old_preds = sp.get("predecesoras_internas") or []
        if not old_preds:
            continue
        new_preds: list[str] = []
        for raw_p in old_preds:
            target, suffix = _parse_pred_token(raw_p)
            repls = map_low.get(target.lower())
            if repls is None:
                new_preds.append(str(raw_p).strip())
            else:
                for r_code in repls:
                    r_target, r_suf = _parse_pred_token(r_code)
                    if r_suf or not suffix:
                        new_preds.append(r_code)
                    else:
                        new_preds.append(f"{r_target}{suffix}")
        sp["predecesoras_internas"] = _dedupe_preds(new_preds, sp["codigo_elemento"])


def _unique_code(base: str, existing: set[str]) -> str:
    existing_low = {c.lower() for c in existing}
    clean = str(base or "EE-NEW").strip() or "EE-NEW"
    if clean.lower() not in existing_low:
        return clean
    idx = 2
    while f"{clean}-{idx}".lower() in existing_low:
        idx += 1
    return f"{clean}-{idx}"


def _find_spec(specs: list[dict[str, Any]], code: str | None) -> dict[str, Any] | None:
    if not code:
        return None
    needle = str(code).strip().lower()
    for sp in specs:
        if str(sp.get("codigo_elemento") or "").strip().lower() == needle:
            return sp
    return None


def _asig_key(item: dict[str, Any]) -> tuple[Any, ...]:
    if item.get("orden") is not None:
        return ("ord", int(item["orden"]))
    return (
        "cc",
        str(item.get("capitulo_origen") or "").strip().lower(),
        str(item.get("codigo") or "").strip().lower(),
    )


def _merge_assignment_into(dest_asigs: list[dict[str, Any]], entry: dict[str, Any]) -> None:
    key = _asig_key(entry)
    for cur in dest_asigs:
        if _asig_key(cur) == key:
            cur["factor"] = round(float(cur.get("factor", 1.0)) + float(entry.get("factor", 1.0)), 6)
            if cur.get("rendimiento") is None and entry.get("rendimiento") is not None:
                cur["rendimiento"] = entry["rendimiento"]
            if cur.get("num_equipos") is None and entry.get("num_equipos") is not None:
                cur["num_equipos"] = entry["num_equipos"]
            return
    dest_asigs.append(copy.deepcopy(entry))


def _match_assignment(
    asig: dict[str, Any],
    ordenes_set: set[int],
    codes_raw: list[str],
) -> bool:
    if ordenes_set and asig.get("orden") is not None and int(asig["orden"]) in ordenes_set:
        return True
    if not codes_raw:
        return False
    a_code = str(asig.get("codigo") or "").strip().lower()
    a_cap = str(asig.get("capitulo_origen") or "").strip().lower()
    a_ord = asig.get("orden")
    for tok in codes_raw:
        t = tok.strip()
        if not t:
            continue
        if t.startswith("#") and t[1:].isdigit():
            if a_ord is not None and int(a_ord) == int(t[1:]):
                return True
        elif "::" in t:
            c_part, p_part = t.split("::", 1)
            if a_cap == c_part.strip().lower() and a_code == p_part.strip().lower():
                return True
        elif a_code == t.lower():
            return True
    return False


def _inject_user_notes_into_wbs(
    nodos_wbs: list[dict[str, Any]],
    specs: list[dict[str, Any]],
) -> None:
    notes_by_code = {
        str(sp["codigo_elemento"]).strip(): str(sp.get("notas_usuario") or "").strip()
        for sp in specs
        if str(sp.get("notas_usuario") or "").strip()
    }
    if not notes_by_code:
        return
    for node in nodos_wbs:
        code = str(node.get("code") or "").strip()
        u_note = notes_by_code.get(code)
        if not u_note:
            continue
        cur = str(node.get("notes") or "")
        tag = f"Nota usuario: {u_note}"
        if tag in cur:
            continue
        marker = " [CBS_TRACE:"
        if marker in cur:
            head, tail = cur.split(marker, 1)
            node["notes"] = f"{head} | {tag}{marker}{tail}"
        else:
            node["notes"] = f"{cur} | {tag}" if cur else tag


def _build_catalog_from_bc3(
    doc: BC3Document,
    *,
    codigo_capitulo: str | None = None,
    codigos_capitulos: list[str] | None = None,
    codigos_partidas: list[str] | None = None,
    coef_ci: float | None = None,
) -> list[dict[str, Any]]:
    chapters = [n for n in doc.nodes if n.naturaleza == "Capítulo"]
    partidas = [n for n in doc.nodes if n.naturaleza != "Capítulo"]
    eff_ci = float(coef_ci) if coef_ci is not None else float(doc.coefficients.coef_costes_indirectos)

    def _desc(root_code: str) -> set[str]:
        res = {root_code}
        changed = True
        while changed:
            changed = False
            for ch in chapters:
                if ch.codigo not in res and (
                    ch.capitulo_padre in res
                    or ch.codigo.lower().startswith(f"{root_code.lower()}.")
                ):
                    res.add(ch.codigo)
                    changed = True
        return res

    cap_low = {c.codigo.lower(): c.codigo for c in chapters}
    allowed_caps: set[str] | None = None
    clean_caps = [str(c).strip() for c in (codigos_capitulos or []) if str(c).strip()]
    if clean_caps:
        allowed_caps = set()
        for cc in clean_caps:
            canon = cap_low.get(cc.lower())
            if canon:
                allowed_caps.update(_desc(canon))
    elif codigo_capitulo:
        canon = cap_low.get(str(codigo_capitulo).strip().lower())
        if canon:
            allowed_caps = _desc(canon)

    clean_parts = {str(p).strip().lower() for p in (codigos_partidas or []) if str(p).strip()}
    out: list[dict[str, Any]] = []
    ord_i = 0
    for p in partidas:
        ord_i += 1
        if allowed_caps is not None and p.capitulo_padre not in allowed_caps:
            continue
        if clean_parts and p.codigo.lower() not in clean_parts:
            continue
        coste_ci = round(float(p.coste_pem) * eff_ci, 2) if coef_ci is not None else float(p.coste_con_ci)
        out.append(
            {
                "orden": ord_i,
                "codigo": p.codigo,
                "capitulo_origen": p.capitulo_padre,
                "unidad": p.unidad,
                "resumen": p.resumen,
                "cantidad_original": float(p.cantidad),
                "precio_unitario_pem": float(p.precio_unitario_pem),
                "coste_pem": float(p.coste_pem),
                "coste_con_ci": coste_ci,
            }
        )
    return out


def _build_catalog_from_plan(plan: dict[str, Any]) -> list[dict[str, Any]]:
    by_key: dict[tuple[Any, ...], dict[str, Any]] = {}
    for el in plan.get("elementos") or []:
        for det in el.get("partidas_detalle") or []:
            ord_v = det.get("orden_origen")
            key: tuple[Any, ...] = (
                ("ord", int(ord_v))
                if ord_v is not None
                else (
                    "cc",
                    str(det.get("capitulo_origen") or "").lower(),
                    str(det.get("codigo") or "").lower(),
                )
            )
            if key in by_key:
                continue
            fac = float(det.get("factor_asignado") or 1.0)
            c_pem = float(det.get("coste_pem") or 0.0)
            c_ci = float(det.get("coste_con_ci") or 0.0)
            full_pem = round(c_pem / fac, 2) if fac > 1e-6 else c_pem
            full_ci = round(c_ci / fac, 2) if fac > 1e-6 else c_ci
            by_key[key] = {
                "orden": int(ord_v) if ord_v is not None else None,
                "codigo": str(det.get("codigo") or ""),
                "capitulo_origen": det.get("capitulo_origen"),
                "unidad": str(det.get("unidad") or ""),
                "resumen": str(det.get("resumen") or ""),
                "cantidad_original": float(det.get("cantidad_original") or 0.0),
                "precio_unitario_pem": float(det.get("precio_unitario_pem") or 0.0),
                "coste_pem": full_pem,
                "coste_con_ci": full_ci,
            }
    items = list(by_key.values())
    items.sort(key=lambda x: (x["orden"] if x["orden"] is not None else 999999, x["codigo"]))
    return items


def _is_pure_loe_element(el: dict[str, Any]) -> bool:
    """Determina si un EE corresponde a una hamaca LOE pura (ej. seguridad y salud / transversal)."""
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


def _compute_monthly_s_curve(
    elementos: list[dict[str, Any]],
    cpm_by_code: dict[str, dict[str, Any]],
    dias_laborables_mes: float,
    net_duration_days: float | None = None,
) -> dict[str, Any]:
    """Calcula determinísticamente la Curva S mensual y el histograma de producción (EUR/mes)."""
    dm = max(1.0, float(dias_laborables_mes or 22.0))
    if not elementos:
        return {
            "dias_laborables_mes": round(dm, 2),
            "total_meses": 0,
            "duracion_red_dias": 0.0,
            "bac_total_con_ci": 0.0,
            "coste_total_pem": 0.0,
            "coste_promedio_mensual": 0.0,
            "mes_pico": 0,
            "coste_pico_mensual": 0.0,
            "ratio_pico_promedio": 0.0,
            "alerta_concentracion_flujo": False,
            "aviso_flujo_caja": None,
            "serie_mensual": [],
        }

    max_ef = max(
        (
            float(
                (cpm_by_code.get(str(e.get("codigo_elemento") or "")) or {}).get(
                    "ef_dias",
                    float(e.get("duracion_dias") or 0.0),
                )
            )
            for e in elementos
        ),
        default=0.0,
    )
    eff_dur = max(float(net_duration_days or 0.0), max_ef)
    n_m = max(1, int(math.ceil(max(eff_dur, 0.01) / dm)))

    buckets_bac = [0.0] * n_m
    buckets_pem = [0.0] * n_m
    buckets_loe = [0.0] * n_m
    buckets_active = [0] * n_m

    total_bac = 0.0
    total_pem = 0.0

    for el in elementos:
        code = str(el.get("codigo_elemento") or "")
        cpm = cpm_by_code.get(code) or {}
        dur_el = max(0.0, float(el.get("duracion_dias") or 0.0))
        es0 = max(0.0, float(cpm.get("es_dias", 0.0)))
        ef0 = float(cpm.get("ef_dias", es0 + dur_el))
        span = max(0.0, ef0 - es0)

        bac = float(el.get("bac_coste_con_ci") or 0.0)
        pem = float(el.get("coste_pem") or 0.0)
        is_loe = _is_pure_loe_element(el)
        total_bac += bac
        total_pem += pem

        if span <= 1e-9:
            idx = min(n_m - 1, max(0, int(es0 // dm)))
            buckets_bac[idx] += bac
            buckets_pem[idx] += pem
            if is_loe:
                buckets_loe[idx] += bac
            buckets_active[idx] += 1
            continue

        for m_i in range(n_m):
            lo = m_i * dm
            hi = (m_i + 1) * dm
            ov = max(0.0, min(hi, ef0) - max(lo, es0))
            if ov > 1e-9:
                frac = ov / span
                buckets_bac[m_i] += bac * frac
                buckets_pem[m_i] += pem * frac
                if is_loe:
                    buckets_loe[m_i] += bac * frac
                buckets_active[m_i] += 1

    avg_b = total_bac / n_m if n_m > 0 else 0.0
    peak_idx = max(range(n_m), key=lambda i: buckets_bac[i]) if n_m > 0 else 0
    peak_cost = buckets_bac[peak_idx] if n_m > 0 else 0.0
    ratio = round(peak_cost / avg_b, 2) if avg_b > 0 else 0.0
    alerta_flujo = bool(n_m >= 6 and ratio > 2.5)
    aviso_flujo = (
        f"Pico mensual en Mes {peak_idx + 1} ({ratio:.2f}x el promedio): revisar escalonado de frentes."
        if alerta_flujo
        else None
    )

    acc_bac = 0.0
    serie: list[dict[str, Any]] = []
    for m_i in range(n_m):
        m_num = m_i + 1
        b_bac = buckets_bac[m_i]
        b_pem = buckets_pem[m_i]
        b_loe = buckets_loe[m_i]
        b_prod = max(0.0, b_bac - b_loe)
        acc_bac += b_bac
        pct_mes = (100.0 * b_bac / total_bac) if total_bac > 0 else 0.0
        pct_acc = 100.0 if (total_bac > 0 and m_num == n_m) else ((100.0 * acc_bac / total_bac) if total_bac > 0 else 0.0)
        serie.append(
            {
                "mes": m_num,
                "dia_inicio": round(m_i * dm, 1),
                "dia_fin": round(min(max(eff_dur, 0.0), (m_i + 1) * dm), 1) if eff_dur > 0 else round((m_i + 1) * dm, 1),
                "coste_mensual": round(b_bac, 2),
                "coste_pem_mensual": round(b_pem, 2),
                "coste_productivo_mensual": round(b_prod, 2),
                "coste_loe_mensual": round(b_loe, 2),
                "porcentaje_mensual": round(pct_mes, 2),
                "coste_acumulado": round(total_bac if m_num == n_m else acc_bac, 2),
                "acumulado_pct": round(pct_acc, 2),
                "elementos_activos": int(buckets_active[m_i]),
            }
        )

    return {
        "dias_laborables_mes": round(dm, 2),
        "total_meses": n_m,
        "duracion_red_dias": round(eff_dur, 2),
        "bac_total_con_ci": round(total_bac, 2),
        "coste_total_pem": round(total_pem, 2),
        "coste_promedio_mensual": round(avg_b, 2),
        "mes_pico": peak_idx + 1,
        "coste_pico_mensual": round(peak_cost, 2),
        "ratio_pico_promedio": ratio,
        "alerta_concentracion_flujo": alerta_flujo,
        "aviso_flujo_caja": aviso_flujo,
        "serie_mensual": serie,
    }


class ProposalStore:
    """Gestiona el ciclo de vida completo de propuestas editables BC3/Excel → EE."""

    def __init__(self, persist_dir: Path | None = None) -> None:
        self._lock = threading.RLock()
        self._persist_dir = Path(persist_dir) if persist_dir is not None else None
        self._proposals: dict[str, dict[str, Any]] = {}
        self._undo_stacks: dict[str, list[dict[str, Any]]] = {}
        self._active_id: str | None = None
        self._seq_counter: int = 0
        self._bc3_cache: dict[tuple[str, int], BC3Document] = {}
        self._excel_cache: dict[tuple[str, int, int], ExcelCalculationEngine] = {}
        self._loaded_from_disk: bool = False
        bank_dir = (self._persist_dir.parent / "bancos_empresa") if self._persist_dir is not None else None
        self._bank_store = CorporateBankStore(persist_dir=bank_dir)

    @property
    def bank_store(self) -> CorporateBankStore:
        return self._bank_store

    def _ensure_loaded_from_disk(self) -> None:
        if self._loaded_from_disk:
            return
        self._loaded_from_disk = True
        if self._persist_dir is None or not self._persist_dir.exists():
            return
        for path in sorted(self._persist_dir.glob("PROP-*.json")):
            try:
                data = json.loads(path.read_text(encoding="utf-8"))
                pid = str(data.get("propuesta_id") or "").strip()
                if not pid or pid in self._proposals:
                    continue
                data.setdefault("recursos_config", default_recursos_config())
                data.setdefault("calendario_config", default_calendario_config())
                data.setdefault("riesgo_config", default_riesgo_config())
                data.setdefault("ultima_simulacion_riesgo", None)
                data.setdefault("ultima_nivelacion_rcpsp", None)
                data.setdefault("fecha_inicio_referencia", "2027-01-11")
                data.setdefault("escenario_etiqueta", None)
                data.setdefault("clonado_de", None)
                self._proposals[pid] = data
                m = re.match(r"^PROP-(\d+)$", pid)
                if m:
                    self._seq_counter = max(self._seq_counter, int(m.group(1)))
            except Exception as exc:
                logger.warning("No se pudo cargar propuesta persistida %s: %s", path.name, exc)
        if self._active_id is None and self._proposals:
            self._active_id = sorted(self._proposals.keys())[-1]

    def _next_id(self) -> str:
        while True:
            self._seq_counter += 1
            cand = f"PROP-{self._seq_counter:04d}"
            if cand not in self._proposals:
                if self._persist_dir is None or not (self._persist_dir / f"{cand}.json").exists():
                    return cand

    def _persist(self, prop: dict[str, Any]) -> None:
        if self._persist_dir is None:
            return
        try:
            self._persist_dir.mkdir(parents=True, exist_ok=True)
            out_path = self._persist_dir / f"{prop['propuesta_id']}.json"
            out_path.write_text(
                json.dumps(prop, ensure_ascii=False, indent=2, default=str),
                encoding="utf-8",
            )
        except Exception as exc:
            logger.warning("No se pudo persistir propuesta %s: %s", prop.get("propuesta_id"), exc)

    def _load_bc3_cached(self, ruta_bc3: str) -> BC3Document:
        p = Path(ruta_bc3).expanduser().resolve()
        st = p.stat()
        key = (str(p), st.st_mtime_ns)
        cached = self._bc3_cache.get(key)
        if cached is not None:
            return cached
        doc = parse_bc3_file(p)
        # Limpiar versiones obsoletas del mismo fichero
        for old_k in [k for k in self._bc3_cache if k[0] == str(p) and k[1] != st.st_mtime_ns]:
            self._bc3_cache.pop(old_k, None)
        self._bc3_cache[key] = doc
        return doc

    def _load_excel_cached(self, ruta_excel: str) -> ExcelCalculationEngine:
        p = Path(ruta_excel).expanduser().resolve()
        st = p.stat()
        key = (str(p), st.st_mtime_ns, st.st_size)
        cached = self._excel_cache.get(key)
        if cached is not None:
            return cached
        eng = ExcelCalculationEngine(p)
        for old_k in [k for k in self._excel_cache if k[0] == str(p) and k[1:] != (st.st_mtime_ns, st.st_size)]:
            self._excel_cache.pop(old_k, None)
        self._excel_cache[key] = eng
        return eng

    def _get_proposal(self, propuesta_id: str | None) -> dict[str, Any] | None:
        self._ensure_loaded_from_disk()
        if propuesta_id:
            clean = str(propuesta_id).strip()
            return self._proposals.get(clean)
        if self._active_id:
            return self._proposals.get(self._active_id)
        if self._proposals:
            self._active_id = sorted(self._proposals.keys())[-1]
            return self._proposals.get(self._active_id)
        return None

    def get_proposal_snapshot(self, propuesta_id: str | None = None) -> dict[str, Any] | None:
        """Devuelve una copia del estado completo de la propuesta (para volcado a MS Project)."""
        with self._lock:
            prop = self._get_proposal(propuesta_id)
            return copy.deepcopy(prop) if prop is not None else None

    def record_dump_result(
        self,
        propuesta_id: str,
        dump_info: dict[str, Any],
    ) -> None:
        """Registra metadatos del último volcado confirmado a MS Project."""
        with self._lock:
            self._ensure_loaded_from_disk()
            prop = self._proposals.get(propuesta_id)
            if prop is None:
                return
            prop["ultimo_volcado"] = {
                "timestamp": _utc_now_iso(),
                "version_volcada": prop.get("version", 1),
                **dump_info,
            }
            prop["actualizado_en"] = _utc_now_iso()
            self._persist(prop)

    def _compute_unassigned_partidas(self, prop: dict[str, Any]) -> list[dict[str, Any]]:
        assigned_by_key: dict[tuple[Any, ...], float] = {}
        for sp in prop.get("elementos_spec") or []:
            for asig in sp.get("asignaciones_partidas") or []:
                k = _asig_key(asig)
                assigned_by_key[k] = assigned_by_key.get(k, 0.0) + float(asig.get("factor", 1.0))

        unassigned: list[dict[str, Any]] = []
        for cat in prop.get("catalogo_partidas_origen") or []:
            k: tuple[Any, ...] = (
                ("ord", int(cat["orden"]))
                if cat.get("orden") is not None
                else (
                    "cc",
                    str(cat.get("capitulo_origen") or "").strip().lower(),
                    str(cat.get("codigo") or "").strip().lower(),
                )
            )
            asig_fac = assigned_by_key.get(k, 0.0)
            pending = round(1.0 - asig_fac, 6)
            if pending > 0.0005:
                unassigned.append(
                    {
                        "orden": cat.get("orden"),
                        "codigo": cat.get("codigo"),
                        "capitulo_origen": cat.get("capitulo_origen"),
                        "resumen": cat.get("resumen"),
                        "unidad": cat.get("unidad"),
                        "factor_asignado": round(asig_fac, 4),
                        "factor_pendiente": round(pending, 4),
                        "coste_pendiente_con_ci": round(
                            float(cat.get("coste_con_ci") or 0.0) * pending, 2
                        ),
                    }
                )
        return unassigned

    def _compute_diagnostics(
        self,
        prop: dict[str, Any],
    ) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
        plan = prop.get("plan") or {}
        cfg = prop.get("config") or {}
        elementos = plan.get("elementos") or []
        bac_total = float(plan.get("bac_total_con_ci") or 0.0)
        d_max = float(cfg.get("duracion_maxima_tajo_dias") or 44.0)
        unassigned = self._compute_unassigned_partidas(prop)

        obs: list[dict[str, Any]] = []
        if unassigned:
            pend_cost = round(sum(float(u["coste_pendiente_con_ci"]) for u in unassigned), 2)
            obs.append(
                {
                    "tipo": "cobertura_parcial",
                    "severidad": "alta",
                    "codigo_elemento": None,
                    "mensaje": (
                        f"{len(unassigned)} partida(s) sin asignar totalmente "
                        f"({pend_cost:,.2f} EUR con CI pendientes)."
                    ),
                    "sugerencia": "Reasigna las partidas pendientes a un EE existente o crea un nuevo EE.",
                }
            )

        for el in elementos:
            code = el.get("codigo_elemento")
            dur = float(el.get("duracion_dias") or 0.0)
            bac = float(el.get("bac_coste_con_ci") or 0.0)
            n_parts = int(el.get("num_partidas_condensadas") or 0)
            dets = el.get("partidas_detalle") or []
            gov_code = el.get("partida_conductora_codigo")
            gov_det = next((d for d in dets if d.get("codigo") == gov_code), None)

            if dur > d_max:
                obs.append(
                    {
                        "tipo": "duracion_elevada",
                        "severidad": "media",
                        "codigo_elemento": code,
                        "mensaje": (
                            f"{code} dura {dur:g}d (> {d_max:g}d objetivo de tajo)."
                        ),
                        "sugerencia": "Considera aumentar cuadrillas, dividir el EE o revisar la partida conductora.",
                    }
                )
            if len(elementos) >= 4 and bac_total > 0 and bac > 0.15 * bac_total and n_parts >= 2:
                pct = round(100.0 * bac / bac_total, 1)
                obs.append(
                    {
                        "tipo": "concentracion_coste",
                        "severidad": "media",
                        "codigo_elemento": code,
                        "mensaje": (
                            f"{code} concentra el {pct}% del BAC ({bac:,.2f} EUR en {n_parts} partidas)."
                        ),
                        "sugerencia": "Evalúa dividirlo por frente, zona o lote para mejor control de avance.",
                    }
                )
            if gov_det is not None and gov_det.get("modo_duracion_componente") == "produccion_economica":
                obs.append(
                    {
                        "tipo": "fallback_produccion_eur",
                        "severidad": "baja",
                        "codigo_elemento": code,
                        "mensaje": (
                            f"{code} se gobierna por producción económica (EUR/día) en {gov_code}."
                        ),
                        "sugerencia": "Asigna un rendimiento físico real (ud/día) o confirma la ratio EUR/día.",
                    }
                )
            if any(str(d.get("modo_duracion_componente") or "").startswith("loe_hamaca") for d in dets):
                obs.append(
                    {
                        "tipo": "hamacas_loe",
                        "severidad": "info",
                        "codigo_elemento": code,
                        "mensaje": (
                            f"{code} contiene partidas LOE (hamaca) que no gobiernan el plazo productivo."
                        ),
                        "sugerencia": "Verifica si prefieres mantenerlas como hamaca transversal o aislarlas.",
                    }
                )
        return obs, unassigned

    def _explain_element(
        self,
        el: dict[str, Any],
        all_elements: list[dict[str, Any]],
        bac_total: float,
    ) -> dict[str, Any]:
        code = str(el.get("codigo_elemento") or "")
        dets = el.get("partidas_detalle") or []
        d_par = round(max((float(d.get("duracion_individual_dias") or 0.0) for d in dets), default=0.0), 2)
        d_seq = round(sum(float(d.get("duracion_individual_dias") or 0.0) for d in dets), 2)
        rel = str(el.get("relacion_interna") or "paralelo")
        dur_actual = float(el.get("duracion_dias") or 0.0)
        bac = float(el.get("bac_coste_con_ci") or 0.0)
        pct_bac = round((bac / bac_total) * 100.0, 2) if bac_total > 0 else 0.0

        gov_code = el.get("partida_conductora_codigo")
        gov = next((d for d in dets if d.get("codigo") == gov_code), None)
        loe_codes = [
            d.get("codigo")
            for d in dets
            if str(d.get("modo_duracion_componente") or "").startswith("loe_hamaca")
        ]

        sucesoras: list[str] = []
        code_low = code.lower()
        for other in all_elements:
            for pred_raw in other.get("predecesoras_internas") or []:
                t_code, suf = _parse_pred_token(pred_raw)
                if t_code.lower() == code_low:
                    sucesoras.append(f"{other.get('codigo_elemento')}{suf}")

        rel_txt = "MAX en paralelo" if rel == "paralelo" else "SUM en serie"
        parts_txt = [
            f"Cálculo {rel_txt} sobre {len(dets)} partida(s) ({pct_bac}% del BAC total).",
            f"Duración actual: {dur_actual:g}d (contrafactual paralelo: {d_par:g}d | secuencial: {d_seq:g}d).",
        ]
        if gov is not None:
            rend_txt = f", rend={gov['rendimiento_aplicado']}" if gov.get("rendimiento_aplicado") is not None else ""
            parts_txt.append(
                f"Partida conductora: {gov['codigo']} — {gov.get('resumen', '')[:80]} "
                f"(modo={gov.get('modo_duracion_componente')}{rend_txt}, "
                f"equipos={gov.get('num_equipos', 1)}, dur={gov.get('duracion_individual_dias', 0):g}d)."
            )
        if loe_codes:
            parts_txt.append(
                f"Partida(s) LOE (hamaca no conductora): {', '.join(str(c) for c in loe_codes[:5])}."
            )

        return {
            "relacion_interna": rel,
            "porcentaje_bac_total": pct_bac,
            "duracion_actual_dias": dur_actual,
            "duracion_si_paralelo_dias": d_par,
            "duracion_si_secuencial_dias": d_seq,
            "partida_conductora": gov,
            "partidas_loe": loe_codes,
            "sucesoras_internas": sucesoras,
            "justificacion_texto": " ".join(parts_txt),
        }

    def _compact_element_row(
        self,
        el: dict[str, Any],
        obs_by_code: dict[str, list[str]],
        incluir_partidas: bool = False,
        cpm_by_code: dict[str, dict[str, Any]] | None = None,
    ) -> dict[str, Any]:
        code = str(el.get("codigo_elemento") or "")
        cpm = (cpm_by_code or {}).get(code) or {}
        dur_val = float(el.get("duracion_dias") or 0.0)
        dets = el.get("partidas_detalle") or []
        tiene_loe = any(
            str(d.get("modo_duracion_componente") or "").startswith("loe_hamaca")
            for d in dets
        )
        row: dict[str, Any] = {
            "orden": el.get("orden"),
            "codigo_elemento": code,
            "nombre_tarea": el.get("nombre_tarea"),
            "capitulo_origen_wbs": el.get("capitulo_origen_wbs"),
            "capitulo_padre_wbs": el.get("capitulo_padre_wbs"),
            "subcontrata_o_lote": el.get("subcontrata_o_lote"),
            "zona": el.get("zona"),
            "relacion_interna": el.get("relacion_interna"),
            "num_partidas_condensadas": el.get("num_partidas_condensadas"),
            "partida_conductora_codigo": el.get("partida_conductora_codigo"),
            "partida_conductora_duracion_dias": el.get("partida_conductora_duracion_dias"),
            "duracion_dias": el.get("duracion_dias"),
            "es_dias": round(float(cpm.get("es_dias", 0.0)), 2),
            "ef_dias": round(float(cpm.get("ef_dias", dur_val)), 2),
            "holgura_total_dias": round(float(cpm.get("holgura_total_dias", 0.0)), 2),
            "critica": bool(cpm.get("critica", False)),
            "es_loe": _is_pure_loe_element(el),
            "tiene_loe": tiene_loe,
            "coste_pem": el.get("coste_pem"),
            "bac_coste_con_ci": el.get("bac_coste_con_ci"),
            "predecesoras_internas": list(el.get("predecesoras_internas") or []),
            "alertas": obs_by_code.get(code, []),
        }
        if incluir_partidas:
            row["partidas_detalle"] = dets
        return row

    def build_proposal_summary(
        self,
        prop: dict[str, Any],
        *,
        limite_elementos: int = 40,
        offset: int = 0,
        capitulo: str | None = None,
        texto: str | None = None,
        solo_cuestionables: bool = False,
        incluir_partidas: bool = False,
        fecha_inicio_referencia: str | None = None,
    ) -> dict[str, Any]:
        plan = prop.get("plan") or {}
        cfg = prop.get("config") or {}
        obs, unassigned = self._compute_diagnostics(prop)
        obs_by_code: dict[str, list[str]] = {}
        for o in obs:
            c = o.get("codigo_elemento")
            if c:
                obs_by_code.setdefault(str(c), []).append(str(o["tipo"]))

        all_els = plan.get("elementos") or []
        _tasks, cpm_by_code = self._build_audit_tasks_from_proposal(prop)
        dm = max(1.0, float(cfg.get("dias_laborables_mes") or 22.0))
        dur_net = float(plan.get("duracion_estimada_red_dias") or 0.0)
        eff_start = str(
            fecha_inicio_referencia or prop.get("fecha_inicio_referencia") or "2027-01-11"
        ).strip()[:10]
        calendario_summary = summarize_calendar_window(
            prop.get("calendario_config"),
            fecha_inicio=eff_start,
            duracion_red_dias=dur_net,
        )
        curva_s = _compute_monthly_s_curve(
            all_els,
            cpm_by_code,
            dm,
            net_duration_days=dur_net,
        )
        total_criticos = sum(
            1
            for e in all_els
            if (cpm_by_code.get(str(e.get("codigo_elemento") or "")) or {}).get("critica")
            and not _is_pure_loe_element(e)
        )

        cap_low = str(capitulo or "").strip().lower()
        needle = _norm_txt(texto)
        filtered: list[dict[str, Any]] = []
        caps_seen: list[str] = []
        caps_set: set[str] = set()
        for el in all_els:
            cap_val = str(el.get("capitulo_origen_wbs") or el.get("capitulo_padre_wbs") or "").strip()
            if cap_val and cap_val not in caps_set:
                caps_set.add(cap_val)
                caps_seen.append(cap_val)
            if cap_low:
                orig_l = str(el.get("capitulo_origen_wbs") or "").lower()
                pad_l = str(el.get("capitulo_padre_wbs") or "").lower()
                if not (
                    orig_l == cap_low
                    or orig_l.startswith(cap_low + ".")
                    or pad_l == cap_low
                    or pad_l.startswith(cap_low + ".")
                ):
                    continue
            if needle:
                hay = _norm_txt(
                    f"{el.get('codigo_elemento', '')} {el.get('nombre_tarea', '')} "
                    f"{el.get('subcontrata_o_lote', '')} {' '.join(el.get('codigos_partidas') or [])}"
                )
                if needle not in hay:
                    continue
            if solo_cuestionables and not obs_by_code.get(str(el.get("codigo_elemento") or "")):
                continue
            filtered.append(el)

        start = max(0, int(offset))
        lim = max(1, int(limite_elementos))
        sliced = filtered[start : start + lim]
        pid = prop["propuesta_id"]

        return {
            "status": "ok",
            "propuesta_id": pid,
            "version": prop.get("version", 1),
            "escenario_etiqueta": prop.get("escenario_etiqueta"),
            "clonado_de": prop.get("clonado_de"),
            "fuente": plan.get("fuente"),
            "origen_identificador": plan.get("origen_identificador"),
            "criterio_condensacion": cfg.get("criterio_condensacion"),
            "modo_red": cfg.get("modo_red"),
            "relacion_interna_defecto": plan.get("relacion_interna_defecto"),
            "aplicar_criterio_ingenieril": bool(cfg.get("aplicar_criterio_ingenieril", True)),
            "total_partidas_alcance_origen": plan.get("total_partidas_alcance_origen"),
            "total_elementos_ejecucion": plan.get("total_elementos_ejecucion"),
            "total_elementos_criticos": total_criticos,
            "ratio_condensacion": plan.get("ratio_condensacion"),
            "total_nodos_wbs": plan.get("total_nodos_wbs"),
            "total_resumenes": plan.get("total_resumenes"),
            "total_hitos": plan.get("total_hitos"),
            "coste_alcance_origen_con_ci": plan.get("coste_alcance_origen_con_ci"),
            "coste_total_pem": plan.get("coste_total_pem"),
            "bac_total_con_ci": plan.get("bac_total_con_ci"),
            "cobertura_presupuestaria_pct": plan.get("cobertura_presupuestaria_pct"),
            "duracion_estimada_red_dias": dur_net,
            "duracion_estimada_meses": round(dur_net / dm, 2),
            "fecha_inicio_referencia": eff_start,
            "banco_id": (
                (prop.get("banco_empresa_snapshot") or {}).get("bank_id")
                or cfg.get("banco_id")
                or DEFAULT_BANK_ID
            ),
            "banco_nombre": (
                (prop.get("banco_empresa_snapshot") or {}).get("nombre")
                or "Estándar Ingeniería (por defecto)"
            ),
            "calendario": calendario_summary,
            "riesgo_config": normalize_riesgo_config(prop.get("riesgo_config")),
            "riesgo_resumen": (
                {
                    "p50_dias": (prop["ultima_simulacion_riesgo"].get("plazo") or {}).get("p50_dias"),
                    "p80_dias": (prop["ultima_simulacion_riesgo"].get("plazo") or {}).get("p80_dias"),
                    "p90_dias": (prop["ultima_simulacion_riesgo"].get("plazo") or {}).get("p90_dias"),
                    "fecha_fin_p80": (prop["ultima_simulacion_riesgo"].get("plazo") or {}).get("fecha_fin_p80"),
                    "p50_eur": (prop["ultima_simulacion_riesgo"].get("coste") or {}).get("p50_eur"),
                    "p80_eur": (prop["ultima_simulacion_riesgo"].get("coste") or {}).get("p80_eur"),
                    "p90_eur": (prop["ultima_simulacion_riesgo"].get("coste") or {}).get("p90_eur"),
                    "contingencia_p80_pct": (prop["ultima_simulacion_riesgo"].get("coste") or {}).get(
                        "contingencia_p80_pct"
                    ),
                }
                if isinstance(prop.get("ultima_simulacion_riesgo"), dict)
                and int(prop["ultima_simulacion_riesgo"].get("version") or -1) == int(prop.get("version", 1))
                and prop["ultima_simulacion_riesgo"].get("status") == "ok"
                else None
            ),
            "rcpsp_resumen": (
                {
                    "regla_seleccionada": prop["ultima_nivelacion_rcpsp"].get("regla_seleccionada"),
                    "esquema_seleccionado": prop["ultima_nivelacion_rcpsp"].get("esquema_seleccionado"),
                    "plazo_antes_dias": prop["ultima_nivelacion_rcpsp"].get("plazo_antes_dias"),
                    "plazo_despues_dias": prop["ultima_nivelacion_rcpsp"].get("plazo_despues_dias"),
                    "impacto_plazo_dias": prop["ultima_nivelacion_rcpsp"].get("impacto_plazo_dias"),
                    "sobreasignados_despues_count": prop["ultima_nivelacion_rcpsp"].get("sobreasignados_despues_count"),
                }
                if isinstance(prop.get("ultima_nivelacion_rcpsp"), dict)
                and int(prop["ultima_nivelacion_rcpsp"].get("version") or -1) == int(prop.get("version", 1))
                else None
            ),
            "curva_s": curva_s,
            "supuestos_ingenieriles": plan.get("supuestos_ingenieriles") or {},
            "observaciones_cuestionables": obs[:40],
            "total_observaciones_cuestionables": len(obs),
            "partidas_sin_asignar_count": len(unassigned),
            "partidas_sin_asignar_vista_previa": unassigned[:30],
            "puede_deshacer": bool(self._undo_stacks.get(pid)),
            "ultimo_volcado": prop.get("ultimo_volcado"),
            "historial_cambios_recientes": (prop.get("historial_cambios") or [])[-10:],
            "capitulos_disponibles": sorted(caps_seen),
            "total_filtrados": len(filtered),
            "offset": start,
            "elementos_vista_previa": [
                self._compact_element_row(
                    e,
                    obs_by_code,
                    incluir_partidas=incluir_partidas,
                    cpm_by_code=cpm_by_code,
                )
                for e in sliced
            ],
            "elementos_truncados": len(filtered) > (start + lim),
        }

    def _run_condensation(
        self,
        *,
        cfg: dict[str, Any],
        excel_engine: ExcelCalculationEngine | None,
        elementos_spec: list[dict[str, Any]] | None = None,
        conservar_alcance_origen: bool = False,
        banco_empresa: dict[str, Any] | None = None,
    ) -> dict[str, Any]:
        ruta_bc3 = cfg.get("ruta_bc3")
        ruta_excel = cfg.get("ruta_excel")
        bc3_doc: BC3Document | None = None
        eff_excel: ExcelCalculationEngine | None = excel_engine
        if ruta_bc3:
            bc3_doc = self._load_bc3_cached(str(ruta_bc3))
            eff_excel = None
        elif ruta_excel:
            expected_xl = Path(str(ruta_excel)).expanduser().resolve()
            if eff_excel is None or eff_excel.workbook_path.resolve() != expected_xl:
                eff_excel = self._load_excel_cached(str(expected_xl))

        kwargs: dict[str, Any] = {
            "excel_engine": eff_excel,
            "hoja": cfg.get("hoja"),
            "ruta_bc3": ruta_bc3 if bc3_doc is None else None,
            "bc3_doc": bc3_doc,
            "codigo_capitulo": cfg.get("codigo_capitulo"),
            "nombre_capitulo": cfg.get("nombre_capitulo"),
            "codigos_capitulos": cfg.get("codigos_capitulos"),
            "codigos_partidas": cfg.get("codigos_partidas"),
            "criterio_condensacion": (
                "personalizado" if elementos_spec is not None else cfg.get("criterio_condensacion", "subcapitulos_y_lotes")
            ),
            "elementos_ejecucion": elementos_spec,
            "zonas": cfg.get("zonas"),
            "relacion_interna": cfg.get("relacion_interna", "paralelo"),
            "conservar_jerarquia_capitulos": bool(cfg.get("conservar_jerarquia_capitulos", True)),
            "incluir_hito_fin": bool(cfg.get("incluir_hito_fin", True)),
            "vincular_elementos_secuencialmente": bool(cfg.get("vincular_elementos_secuencialmente", True)),
            "tipo_vinculo": cfg.get("tipo_vinculo_en", "FS"),
            "retardo_dias": float(cfg.get("retardo_dias", 0.0)),
            "objetivo_lineas": cfg.get("objetivo_lineas"),
            "modo_red": cfg.get("modo_red", "constructiva"),
            "incluir_hitos_por_capitulo": cfg.get("incluir_hitos_por_capitulo"),
            "decalaje_frentes_dias": float(cfg.get("decalaje_frentes_dias", 3.0)),
            "produccion_diaria_eur": float(cfg.get("produccion_diaria_eur", 5000.0)),
            "num_equipos": float(cfg.get("num_equipos", 1.0)),
            "horas_jornada": float(cfg.get("horas_jornada", 8.0)),
            "dias_laborables_mes": float(cfg.get("dias_laborables_mes", 22.0)),
            "duracion_minima_dias": float(cfg.get("duracion_minima_dias", 0.5)),
            "usar_rendimiento_apu_bc3": bool(cfg.get("usar_rendimiento_apu_bc3", True)),
            "coef_costes_indirectos": cfg.get("coef_costes_indirectos"),
            "rendimientos_por_partida": cfg.get("rendimientos_por_partida"),
            "equipos_por_partida": cfg.get("equipos_por_partida"),
            "cantidades_por_partida": cfg.get("cantidades_por_partida"),
            "precios_por_partida": cfg.get("precios_por_partida"),
            "nombre_resumen_raiz": cfg.get("nombre_resumen_raiz"),
            "permitir_exceso_medicion": bool(cfg.get("permitir_exceso_medicion", False)),
            "conservar_alcance_origen": conservar_alcance_origen,
            "aplicar_criterio_ingenieril": cfg.get("aplicar_criterio_ingenieril", True),
            "plazo_objetivo_meses": cfg.get("plazo_objetivo_meses"),
            "duracion_maxima_tajo_dias": float(cfg.get("duracion_maxima_tajo_dias", 44.0)),
            "dias_curado_hormigon": float(cfg.get("dias_curado_hormigon", 7.0)),
            "factor_climatico_pct": float(cfg.get("factor_climatico_pct", 0.0)),
            "turnos_por_dia": float(cfg.get("turnos_por_dia", 1.0)),
            "banco_empresa": banco_empresa,
        }
        return condensar_cbs_a_elementos_ejecucion(**kwargs)

    def crear_propuesta(
        self,
        *,
        excel_engine: ExcelCalculationEngine | None = None,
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
        """Genera una nueva propuesta editable sin modificar Microsoft Project."""
        eng_link, spa_link = normalize_link_type(tipo_vinculo)
        resolved_bc3: str | None = None
        if ruta_bc3:
            clean_bc3 = str(ruta_bc3).strip().strip('"').strip("'")
            if clean_bc3:
                resolved_bc3 = str(Path(clean_bc3).expanduser().resolve())
        resolved_excel: str | None = None
        if not resolved_bc3 and ruta_excel:
            clean_xl = str(ruta_excel).strip().strip('"').strip("'")
            if clean_xl:
                resolved_excel = str(Path(clean_xl).expanduser().resolve())

        cfg: dict[str, Any] = {
            "ruta_bc3": resolved_bc3,
            "hoja": hoja,
            "codigo_capitulo": codigo_capitulo,
            "nombre_capitulo": nombre_capitulo,
            "codigos_capitulos": list(codigos_capitulos) if codigos_capitulos else None,
            "codigos_partidas": list(codigos_partidas) if codigos_partidas else None,
            "criterio_condensacion": criterio_condensacion,
            "zonas": copy.deepcopy(zonas) if zonas else None,
            "relacion_interna": relacion_interna,
            "conservar_jerarquia_capitulos": bool(conservar_jerarquia_capitulos),
            "incluir_hito_fin": bool(incluir_hito_fin),
            "vincular_elementos_secuencialmente": bool(vincular_elementos_secuencialmente),
            "tipo_vinculo_en": eng_link,
            "tipo_vinculo_es": spa_link,
            "retardo_dias": float(retardo_dias),
            "objetivo_lineas": int(objetivo_lineas) if objetivo_lineas is not None else None,
            "modo_red": modo_red,
            "incluir_hitos_por_capitulo": incluir_hitos_por_capitulo,
            "decalaje_frentes_dias": float(decalaje_frentes_dias),
            "produccion_diaria_eur": float(produccion_diaria_eur),
            "num_equipos": float(num_equipos),
            "horas_jornada": float(horas_jornada),
            "dias_laborables_mes": float(dias_laborables_mes),
            "duracion_minima_dias": float(duracion_minima_dias),
            "usar_rendimiento_apu_bc3": bool(usar_rendimiento_apu_bc3),
            "coef_costes_indirectos": coef_costes_indirectos,
            "rendimientos_por_partida": dict(rendimientos_por_partida) if rendimientos_por_partida else None,
            "equipos_por_partida": dict(equipos_por_partida) if equipos_por_partida else None,
            "cantidades_por_partida": dict(cantidades_por_partida) if cantidades_por_partida else None,
            "precios_por_partida": dict(precios_por_partida) if precios_por_partida else None,
            "nombre_resumen_raiz": nombre_resumen_raiz,
            "permitir_exceso_medicion": bool(permitir_exceso_medicion),
            "aplicar_criterio_ingenieril": aplicar_criterio_ingenieril,
            "plazo_objetivo_meses": plazo_objetivo_meses,
            "duracion_maxima_tajo_dias": float(duracion_maxima_tajo_dias),
            "dias_curado_hormigon": float(dias_curado_hormigon),
            "factor_climatico_pct": float(factor_climatico_pct),
            "turnos_por_dia": float(turnos_por_dia),
        }
        if resolved_excel is not None:
            cfg["ruta_excel"] = resolved_excel

        with self._lock:
            self._ensure_loaded_from_disk()
            bank_snap: dict[str, Any] | None = None
            try:
                if banco_id and str(banco_id).strip():
                    chosen = self._bank_store.get_bank(str(banco_id).strip())
                    bank_snap = None if chosen["bank_id"] == DEFAULT_BANK_ID else chosen
                elif self._bank_store.active_bank_id != DEFAULT_BANK_ID:
                    bank_snap = self._bank_store.get_bank(None)
            except ValueError as exc:
                return {
                    "status": "error",
                    "error_code": "bank_not_found",
                    "message": str(exc),
                }
            cfg["banco_id"] = bank_snap["bank_id"] if bank_snap is not None else DEFAULT_BANK_ID
            try:
                plan = self._run_condensation(
                    cfg=cfg,
                    excel_engine=excel_engine,
                    banco_empresa=bank_snap,
                )
            except Exception as exc:
                return {
                    "status": "error",
                    "error_code": "cbs_condensation_error",
                    "message": str(exc),
                }
            if plan.get("status") != "ok":
                err_out = dict(plan)
                err_out.setdefault("error_code", "cbs_condensation_error")
                err_out.setdefault("message", err_out.get("mensaje", "Error generando propuesta."))
                return err_out

            # Sembrar especificaciones editables desde el plan inicial determinista
            elementos_spec: list[dict[str, Any]] = []
            for el in plan.get("elementos") or []:
                asigs = [
                    {
                        "orden": det.get("orden_origen"),
                        "codigo": det.get("codigo"),
                        "capitulo_origen": det.get("capitulo_origen"),
                        "factor": float(det.get("factor_asignado") or 1.0),
                        "rendimiento": None,
                        "num_equipos": None,
                    }
                    for det in (el.get("partidas_detalle") or [])
                ]
                elementos_spec.append(
                    {
                        "codigo_elemento": el.get("codigo_elemento"),
                        "nombre": el.get("nombre_tarea"),
                        "relacion_interna": el.get("relacion_interna", "paralelo"),
                        "subcontrata_o_lote": el.get("subcontrata_o_lote"),
                        "zona": el.get("zona"),
                        "sistema_constructivo": el.get("sistema_constructivo"),
                        "capitulo_padre_wbs": el.get("capitulo_padre_wbs"),
                        "capitulo_origen_wbs": el.get("capitulo_origen_wbs"),
                        "es_subdivision_lote": bool(el.get("es_subdivision_lote", False)),
                        "lot_code": el.get("lot_code"),
                        "predecesoras_internas": list(el.get("predecesoras_internas") or []),
                        "num_equipos": None,
                        "produccion_diaria_eur": None,
                        "duracion_fija_dias": None,
                        "notas_usuario": "",
                        "asignaciones_partidas": asigs,
                    }
                )

            catalog = _build_catalog_from_plan(plan)
            if resolved_bc3 and float(plan.get("cobertura_presupuestaria_pct") or 0.0) < 99.95:
                try:
                    doc = self._load_bc3_cached(resolved_bc3)
                    catalog = _build_catalog_from_bc3(
                        doc,
                        codigo_capitulo=codigo_capitulo,
                        codigos_capitulos=codigos_capitulos,
                        codigos_partidas=codigos_partidas,
                        coef_ci=coef_costes_indirectos,
                    )
                except Exception:
                    pass

            pid = self._next_id()
            now_iso = _utc_now_iso()
            prop: dict[str, Any] = {
                "propuesta_id": pid,
                "version": 1,
                "escenario_etiqueta": None,
                "clonado_de": None,
                "creado_en": now_iso,
                "actualizado_en": now_iso,
                "config": cfg,
                "banco_empresa_snapshot": copy.deepcopy(bank_snap),
                "calendario_config": default_calendario_config(),
                "fecha_inicio_referencia": "2027-01-11",
                "recursos_config": default_recursos_config(),
                "riesgo_config": default_riesgo_config(),
                "ultima_simulacion_riesgo": None,
                "ultima_nivelacion_rcpsp": None,
                "catalogo_partidas_origen": catalog,
                "elementos_spec": elementos_spec,
                "plan": plan,
                "historial_cambios": [
                    {
                        "version": 1,
                        "timestamp": now_iso,
                        "resumen": (
                            f"Propuesta inicial creada desde {plan.get('origen_identificador')} "
                            f"({criterio_condensacion}, {plan.get('total_elementos_ejecucion')} EE)."
                        ),
                    }
                ],
                "ultimo_volcado": None,
            }
            self._proposals[pid] = prop
            self._undo_stacks[pid] = []
            self._active_id = pid
            self._persist(prop)
            return self.build_proposal_summary(prop, limite_elementos=40)

    def consultar_propuesta(
        self,
        *,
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
        fecha_inicio_referencia: str | None = None,
        simular_riesgo: bool = False,
    ) -> dict[str, Any]:
        """Consulta el listado de propuestas, un filtro de EEs, una comparativa What-If, simulación Monte Carlo o el detalle de un EE."""
        with self._lock:
            self._ensure_loaded_from_disk()
            if listar_propuestas:
                items = [
                    {
                        "propuesta_id": p["propuesta_id"],
                        "version": p.get("version", 1),
                        "escenario_etiqueta": p.get("escenario_etiqueta"),
                        "clonado_de": p.get("clonado_de"),
                        "banco_id": (
                            (p.get("banco_empresa_snapshot") or {}).get("bank_id")
                            or (p.get("config") or {}).get("banco_id")
                            or DEFAULT_BANK_ID
                        ),
                        "calendario_perfil": normalize_calendario_config(p.get("calendario_config"))["perfil"],
                        "fuente": (p.get("plan") or {}).get("fuente"),
                        "origen_identificador": (p.get("plan") or {}).get("origen_identificador"),
                        "criterio_condensacion": (p.get("config") or {}).get("criterio_condensacion"),
                        "total_elementos_ejecucion": (p.get("plan") or {}).get("total_elementos_ejecucion"),
                        "bac_total_con_ci": (p.get("plan") or {}).get("bac_total_con_ci"),
                        "cobertura_presupuestaria_pct": (p.get("plan") or {}).get("cobertura_presupuestaria_pct"),
                        "duracion_estimada_red_dias": (p.get("plan") or {}).get("duracion_estimada_red_dias"),
                        "activa": p["propuesta_id"] == self._active_id,
                        "actualizado_en": p.get("actualizado_en"),
                        "ultimo_volcado": p.get("ultimo_volcado"),
                    }
                    for p in sorted(self._proposals.values(), key=lambda x: x["propuesta_id"])
                ]
                return {
                    "status": "ok",
                    "propuesta_activa_id": self._active_id,
                    "total_propuestas": len(items),
                    "propuestas": items,
                }

            prop = self._get_proposal(propuesta_id)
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

            if simular_riesgo:
                eff_fecha = (
                    str(fecha_inicio_referencia).strip()[:10]
                    if fecha_inicio_referencia
                    else str(prop.get("fecha_inicio_referencia") or "2027-01-11")
                )
                return self.simular_riesgo_propuesta(
                    propuesta_id=prop["propuesta_id"],
                    fecha_inicio=eff_fecha,
                )

            if comparar_con_propuesta_id:
                eff_fecha = (
                    str(fecha_inicio_referencia).strip()[:10]
                    if fecha_inicio_referencia
                    else str(prop.get("fecha_inicio_referencia") or "2027-01-11")
                )
                return self.comparar_propuestas(
                    propuesta_base_id=prop["propuesta_id"],
                    propuesta_comparada_id=comparar_con_propuesta_id,
                    fecha_inicio=eff_fecha,
                )

            if solo_sin_asignar:
                unassigned = self._compute_unassigned_partidas(prop)
                return {
                    "status": "ok",
                    "propuesta_id": prop["propuesta_id"],
                    "version": prop.get("version", 1),
                    "cobertura_presupuestaria_pct": (prop.get("plan") or {}).get("cobertura_presupuestaria_pct"),
                    "total_sin_asignar": len(unassigned),
                    "partidas_sin_asignar": unassigned[max(0, int(offset)) : max(0, int(offset)) + max(1, int(limite))],
                }

            if codigo_elemento:
                plan = prop.get("plan") or {}
                all_els = plan.get("elementos") or []
                needle = str(codigo_elemento).strip().lower()
                el = next(
                    (e for e in all_els if str(e.get("codigo_elemento") or "").strip().lower() == needle),
                    None,
                )
                if el is None:
                    return {
                        "status": "error",
                        "error_code": "proposal_element_not_found",
                        "message": f"No se encontró el Elemento de Ejecución {codigo_elemento!r} en {prop['propuesta_id']}.",
                    }
                spec = _find_spec(prop.get("elementos_spec") or [], codigo_elemento) or {}
                obs, _unassigned = self._compute_diagnostics(prop)
                el_obs = [
                    o for o in obs if str(o.get("codigo_elemento") or "").strip().lower() == needle
                ]
                justificacion = self._explain_element(
                    el,
                    all_els,
                    float(plan.get("bac_total_con_ci") or 0.0),
                )
                cpm_map: dict[str, dict[str, Any]] = {}
                try:
                    _, cpm_map = self._build_audit_tasks_from_proposal(prop)
                except Exception as exc:
                    logger.debug("No se pudo calcular CPM para %s: %s", codigo_elemento, exc)
                el_code_str = str(el.get("codigo_elemento") or "")
                el_cpm_info = dict(cpm_map.get(el_code_str) or {})
                el_cpm_info["es_loe"] = _is_pure_loe_element(el)
                recursos_previstos: dict[str, Any] = {}
                try:
                    bc3_doc = self._load_bc3_cached_if_applicable(prop)
                    r_plan = build_proposal_resource_plan(
                        prop, bc3_doc=bc3_doc, cpm_by_code=cpm_map
                    )
                    el_r = next(
                        (
                            item
                            for item in (r_plan.get("asignaciones_por_elemento") or [])
                            if str(item.get("codigo_elemento") or "").strip().lower() == needle
                        ),
                        None,
                    )
                    if el_r is not None:
                        recursos_previstos = el_r
                except Exception as exc:
                    logger.debug("No se pudieron calcular recursos previstos para %s: %s", codigo_elemento, exc)
                return {
                    "status": "ok",
                    "propuesta_id": prop["propuesta_id"],
                    "version": prop.get("version", 1),
                    "elemento": copy.deepcopy(el),
                    "overrides_usuario": {
                        "num_equipos": spec.get("num_equipos"),
                        "produccion_diaria_eur": spec.get("produccion_diaria_eur"),
                        "duracion_fija_dias": spec.get("duracion_fija_dias"),
                        "notas_usuario": spec.get("notas_usuario") or "",
                        "asignaciones_partidas": copy.deepcopy(spec.get("asignaciones_partidas") or []),
                    },
                    "justificacion_ingenieril": justificacion,
                    "observaciones_cuestionables": el_obs,
                    "cpm": el_cpm_info,
                    "recursos_previstos": recursos_previstos,
                }

            return self.build_proposal_summary(
                prop,
                limite_elementos=limite,
                offset=offset,
                capitulo=capitulo,
                texto=texto,
                solo_cuestionables=solo_cuestionables,
                incluir_partidas=incluir_partidas,
                fecha_inicio_referencia=fecha_inicio_referencia,
            )

    def _apply_single_op(
        self,
        op: dict[str, Any],
        specs: list[dict[str, Any]],
        cfg: dict[str, Any],
        prop: dict[str, Any],
    ) -> tuple[str, bool]:
        """Aplica una operación de edición in-place sobre ``specs`` / ``cfg``.

        Devuelve ``(descripcion, necesita_regenerar_red)``.
        """
        accion = str(op.get("accion") or "").strip().lower()
        catalog = prop.get("catalogo_partidas_origen") or []
        if not accion:
            raise ValueError("Cada operación requiere el campo 'accion'.")

        if accion in ("renombrar", "modificar_elemento"):
            el_code = op.get("codigo_elemento")
            sp = _find_spec(specs, el_code)
            if sp is None:
                raise ValueError(f"No existe el Elemento de Ejecución {el_code!r}.")
            changes: list[str] = []
            if op.get("nuevo_nombre") is not None and str(op["nuevo_nombre"]).strip():
                sp["nombre"] = str(op["nuevo_nombre"]).strip()
                changes.append("nombre")
            if op.get("nuevo_codigo") is not None and str(op["nuevo_codigo"]).strip():
                old_code = str(sp["codigo_elemento"])
                new_code = str(op["nuevo_codigo"]).strip()
                if new_code.lower() != old_code.lower():
                    if _find_spec(specs, new_code) is not None:
                        raise ValueError(f"Ya existe otro Elemento de Ejecución con código {new_code!r}.")
                    sp["codigo_elemento"] = new_code
                    _rewire_predecessors(specs, {old_code: [new_code]})
                    changes.append(f"código {old_code}→{new_code}")
            if op.get("relacion_interna") is not None:
                rel_raw = str(op["relacion_interna"]).strip().lower()
                if rel_raw in ("paralelo", "max"):
                    sp["relacion_interna"] = "paralelo"
                elif rel_raw in ("secuencial", "sum"):
                    sp["relacion_interna"] = "secuencial"
                else:
                    raise ValueError(f"relacion_interna inválida: {op['relacion_interna']!r}.")
                changes.append(f"relación={sp['relacion_interna']}")
            if op.get("predecesoras_internas") is not None:
                sp["predecesoras_internas"] = _dedupe_preds(
                    list(op["predecesoras_internas"]), sp["codigo_elemento"]
                )
                changes.append("predecesoras")
            if op.get("num_equipos") is not None:
                n_eq = float(op["num_equipos"])
                if n_eq <= 0:
                    raise ValueError("num_equipos debe ser > 0.")
                sp["num_equipos"] = n_eq
                changes.append(f"equipos={n_eq:g}")
            if op.get("produccion_diaria_eur") is not None:
                p_eur = float(op["produccion_diaria_eur"])
                if p_eur <= 0:
                    raise ValueError("produccion_diaria_eur debe ser > 0.")
                sp["produccion_diaria_eur"] = p_eur
                changes.append(f"prod_eur={p_eur:g}")
            if op.get("limpiar_duracion_fija"):
                sp["duracion_fija_dias"] = None
                changes.append("duración fija eliminada")
            elif op.get("duracion_fija_dias") is not None:
                d_fix = float(op["duracion_fija_dias"])
                if d_fix < 0:
                    raise ValueError("duracion_fija_dias no puede ser negativa.")
                sp["duracion_fija_dias"] = d_fix
                changes.append(f"duración_fija={d_fix:g}d")
            if op.get("notas_usuario") is not None:
                sp["notas_usuario"] = str(op["notas_usuario"]).strip()
                changes.append("notas")
            if op.get("capitulo_padre_wbs") is not None:
                cp = str(op["capitulo_padre_wbs"]).strip() or None
                sp["capitulo_padre_wbs"] = cp
                sp["capitulo_origen_wbs"] = cp
                changes.append(f"capítulo={cp}")
            if not changes:
                raise ValueError(f"No se indicó ningún campo a modificar para {el_code!r}.")
            return f"Modificado {sp['codigo_elemento']} ({', '.join(changes)})", False

        if accion == "mover_partidas":
            dest = _find_spec(specs, op.get("destino_codigo_elemento"))
            if dest is None:
                raise ValueError(f"No existe el EE destino {op.get('destino_codigo_elemento')!r}.")
            ordenes_set = {int(x) for x in (op.get("ordenes_partidas") or [])}
            codes_raw = [str(x).strip() for x in (op.get("codigos_partidas") or []) if str(x).strip()]
            if not ordenes_set and not codes_raw:
                raise ValueError("mover_partidas requiere 'ordenes_partidas' o 'codigos_partidas'.")
            req_factor = float(op["factor"]) if op.get("factor") is not None else None
            if req_factor is not None and req_factor <= 0.0:
                raise ValueError("El factor a mover debe ser > 0.")

            src_code = op.get("origen_codigo_elemento")
            moved_count = 0
            emptied_codes: list[str] = []

            if src_code:
                src = _find_spec(specs, src_code)
                if src is None:
                    raise ValueError(f"No existe el EE origen {src_code!r}.")
                if src["codigo_elemento"].lower() == dest["codigo_elemento"].lower():
                    raise ValueError("El EE origen y destino son iguales.")
                remaining_asigs: list[dict[str, Any]] = []
                for asig in src.get("asignaciones_partidas") or []:
                    if _match_assignment(asig, ordenes_set, codes_raw):
                        cur_fac = float(asig.get("factor", 1.0))
                        move_fac = min(cur_fac, req_factor) if req_factor is not None else cur_fac
                        rem_fac = round(cur_fac - move_fac, 6)
                        moved = copy.deepcopy(asig)
                        moved["factor"] = round(move_fac, 6)
                        _merge_assignment_into(dest["asignaciones_partidas"], moved)
                        moved_count += 1
                        if rem_fac > 0.0005:
                            keep = copy.deepcopy(asig)
                            keep["factor"] = rem_fac
                            remaining_asigs.append(keep)
                    else:
                        remaining_asigs.append(asig)
                src["asignaciones_partidas"] = remaining_asigs
                if not remaining_asigs:
                    emptied_codes.append(src["codigo_elemento"])
                    _rewire_predecessors(specs, {src["codigo_elemento"]: list(src.get("predecesoras_internas") or [])})
                    specs[:] = [x for x in specs if x is not src]
            else:
                # Primero asignar desde partidas sin asignar del catálogo
                assigned_by_key: dict[tuple[Any, ...], float] = {}
                for sp_x in specs:
                    for asig in sp_x.get("asignaciones_partidas") or []:
                        k = _asig_key(asig)
                        assigned_by_key[k] = assigned_by_key.get(k, 0.0) + float(asig.get("factor", 1.0))
                fulfilled_keys: set[tuple[Any, ...]] = set()
                for cat in catalog:
                    probe = {
                        "orden": cat.get("orden"),
                        "codigo": cat.get("codigo"),
                        "capitulo_origen": cat.get("capitulo_origen"),
                    }
                    if not _match_assignment(probe, ordenes_set, codes_raw):
                        continue
                    k = _asig_key(probe)
                    pending = round(1.0 - assigned_by_key.get(k, 0.0), 6)
                    if pending > 0.0005:
                        take = min(pending, req_factor) if req_factor is not None else pending
                        _merge_assignment_into(
                            dest["asignaciones_partidas"],
                            {
                                "orden": cat.get("orden"),
                                "codigo": cat.get("codigo"),
                                "capitulo_origen": cat.get("capitulo_origen"),
                                "factor": round(take, 6),
                                "rendimiento": None,
                                "num_equipos": None,
                            },
                        )
                        assigned_by_key[k] = assigned_by_key.get(k, 0.0) + take
                        fulfilled_keys.add(k)
                        moved_count += 1
                # Mover también cualquier partida coincidente aún no cubierta desde otros EEs existentes
                for sp_x in list(specs):
                    if sp_x is dest:
                        continue
                    rem_asigs: list[dict[str, Any]] = []
                    for asig in sp_x.get("asignaciones_partidas") or []:
                        if _asig_key(asig) not in fulfilled_keys and _match_assignment(asig, ordenes_set, codes_raw):
                            cur_fac = float(asig.get("factor", 1.0))
                            move_fac = min(cur_fac, req_factor) if req_factor is not None else cur_fac
                            rem_fac = round(cur_fac - move_fac, 6)
                            moved = copy.deepcopy(asig)
                            moved["factor"] = round(move_fac, 6)
                            _merge_assignment_into(dest["asignaciones_partidas"], moved)
                            moved_count += 1
                            if rem_fac > 0.0005:
                                keep = copy.deepcopy(asig)
                                keep["factor"] = rem_fac
                                rem_asigs.append(keep)
                        else:
                            rem_asigs.append(asig)
                    sp_x["asignaciones_partidas"] = rem_asigs
                    if not rem_asigs:
                        emptied_codes.append(sp_x["codigo_elemento"])
                        _rewire_predecessors(
                            specs,
                            {sp_x["codigo_elemento"]: list(sp_x.get("predecesoras_internas") or [])},
                        )
                        specs.remove(sp_x)

            if moved_count == 0:
                raise ValueError("No se encontraron partidas coincidentes para mover.")
            extra = f" (eliminados por quedar vacíos: {', '.join(emptied_codes)})" if emptied_codes else ""
            return f"Movida(s) {moved_count} partida(s) → {dest['codigo_elemento']}{extra}", False

        if accion == "fusionar":
            codes = [str(c).strip() for c in (op.get("codigos_elementos") or []) if str(c).strip()]
            if len(codes) < 2:
                raise ValueError("fusionar requiere al menos 2 elementos en 'codigos_elementos'.")
            targets: list[dict[str, Any]] = []
            seen_ids: set[str] = set()
            for c in codes:
                sp = _find_spec(specs, c)
                if sp is None:
                    raise ValueError(f"No existe el Elemento de Ejecución {c!r}.")
                if sp["codigo_elemento"].lower() not in seen_ids:
                    seen_ids.add(sp["codigo_elemento"].lower())
                    targets.append(sp)
            if len(targets) < 2:
                raise ValueError("fusionar requiere al menos 2 elementos distintos.")

            primary = targets[0]
            old_codes = [t["codigo_elemento"] for t in targets]
            old_low = {c.lower() for c in old_codes}
            new_code = str(op.get("nuevo_codigo") or primary["codigo_elemento"]).strip()
            if new_code.lower() not in old_low and _find_spec(specs, new_code) is not None:
                raise ValueError(f"Ya existe otro elemento con código {new_code!r}.")

            merged_asigs: list[dict[str, Any]] = []
            merged_preds: list[str] = []
            merged_notes: list[str] = []
            for t in targets:
                for asig in t.get("asignaciones_partidas") or []:
                    _merge_assignment_into(merged_asigs, asig)
                for pr in t.get("predecesoras_internas") or []:
                    t_c, _s = _parse_pred_token(pr)
                    if t_c.lower() not in old_low:
                        merged_preds.append(pr)
                nu = str(t.get("notas_usuario") or "").strip()
                if nu:
                    merged_notes.append(nu)

            primary["codigo_elemento"] = new_code
            if op.get("nuevo_nombre"):
                primary["nombre"] = str(op["nuevo_nombre"]).strip()
            else:
                primary["nombre"] = f"{primary['nombre']} + {len(targets) - 1} fusionado(s)"
            if op.get("relacion_interna"):
                rel_raw = str(op["relacion_interna"]).strip().lower()
                primary["relacion_interna"] = "secuencial" if rel_raw in ("secuencial", "sum") else "paralelo"
            primary["asignaciones_partidas"] = merged_asigs
            primary["predecesoras_internas"] = _dedupe_preds(merged_preds, new_code)
            if merged_notes:
                primary["notas_usuario"] = " | ".join(merged_notes)
            # Si mezclan capítulos distintos, mantener el capítulo común o el primero
            orig_caps = {str(t.get("capitulo_origen_wbs") or "") for t in targets if t.get("capitulo_origen_wbs")}
            if len(orig_caps) > 1:
                primary["es_subdivision_lote"] = True

            rewire_map = {c: [new_code] for c in old_codes if c.lower() != new_code.lower()}
            others = set(id(t) for t in targets[1:])
            specs[:] = [x for x in specs if id(x) not in others]
            _rewire_predecessors(specs, rewire_map)
            return f"Fusionados {', '.join(old_codes)} → {new_code}", False

        if accion == "dividir":
            src = _find_spec(specs, op.get("codigo_elemento"))
            if src is None:
                raise ValueError(f"No existe el Elemento de Ejecución {op.get('codigo_elemento')!r}.")
            src_code = src["codigo_elemento"]
            existing_codes = {s["codigo_elemento"] for s in specs}
            new_code = str(op.get("nuevo_codigo") or "").strip()
            if new_code:
                if _find_spec(specs, new_code) is not None:
                    raise ValueError(f"Ya existe un Elemento de Ejecución con código {new_code!r}.")
            else:
                new_code = _unique_code(f"{src_code}-B", existing_codes)
            new_name = str(op.get("nuevo_nombre") or f"{src['nombre']} (Parte 2)").strip()
            vinculo = str(op.get("vinculo_division") or "FC").strip().upper()
            if vinculo not in ("FC", "CC", "FF", "CF", "FS", "SS", "PARALELO"):
                raise ValueError(f"vinculo_division inválido: {vinculo!r}. Usa 'FC', 'CC' o 'paralelo'.")

            ordenes_set = {int(x) for x in (op.get("ordenes_partidas") or [])}
            codes_raw = [str(x).strip() for x in (op.get("codigos_partidas") or []) if str(x).strip()]
            fac_div = op.get("factor_division")

            keep_asigs: list[dict[str, Any]] = []
            new_asigs: list[dict[str, Any]] = []
            if ordenes_set or codes_raw:
                for asig in src.get("asignaciones_partidas") or []:
                    if _match_assignment(asig, ordenes_set, codes_raw):
                        new_asigs.append(copy.deepcopy(asig))
                    else:
                        keep_asigs.append(copy.deepcopy(asig))
                if not new_asigs or not keep_asigs:
                    raise ValueError(
                        "La división por partidas debe dejar al menos 1 partida en cada elemento resultante."
                    )
            elif fac_div is not None:
                ratio = float(fac_div)
                if not (0.0 < ratio < 1.0):
                    raise ValueError("factor_division debe estar estrictamente entre 0 y 1.")
                for asig in src.get("asignaciones_partidas") or []:
                    f_orig = float(asig.get("factor", 1.0))
                    f_new = round(f_orig * ratio, 6)
                    f_keep = round(f_orig - f_new, 6)
                    if f_keep > 0.0:
                        k_a = copy.deepcopy(asig)
                        k_a["factor"] = f_keep
                        keep_asigs.append(k_a)
                    if f_new > 0.0:
                        n_a = copy.deepcopy(asig)
                        n_a["factor"] = f_new
                        new_asigs.append(n_a)
            else:
                raise ValueError(
                    "dividir requiere 'ordenes_partidas'/'codigos_partidas' o 'factor_division' entre 0 y 1."
                )

            src["asignaciones_partidas"] = keep_asigs
            src["es_subdivision_lote"] = True
            new_spec = {
                "codigo_elemento": new_code,
                "nombre": new_name,
                "relacion_interna": src.get("relacion_interna", "paralelo"),
                "subcontrata_o_lote": src.get("subcontrata_o_lote"),
                "zona": src.get("zona"),
                "sistema_constructivo": src.get("sistema_constructivo"),
                "capitulo_padre_wbs": src.get("capitulo_padre_wbs"),
                "capitulo_origen_wbs": src.get("capitulo_origen_wbs"),
                "es_subdivision_lote": True,
                "lot_code": src.get("lot_code"),
                "predecesoras_internas": [],
                "num_equipos": src.get("num_equipos"),
                "produccion_diaria_eur": src.get("produccion_diaria_eur"),
                "duracion_fija_dias": None,
                "notas_usuario": "",
                "asignaciones_partidas": new_asigs,
            }
            if vinculo == "PARALELO":
                new_spec["predecesoras_internas"] = list(src.get("predecesoras_internas") or [])
            else:
                link_tok = "CC" if vinculo in ("CC", "SS") else ("FF" if vinculo == "FF" else ("CF" if vinculo == "CF" else "FC"))
                if link_tok == "FC":
                    _rewire_predecessors(specs, {src_code: [new_code]})
                new_spec["predecesoras_internas"] = [f"{src_code}:{link_tok}"]

            idx = specs.index(src)
            specs.insert(idx + 1, new_spec)
            return f"Dividido {src_code} → {src_code} + {new_code} (vínculo {vinculo})", False

        if accion == "crear_elemento":
            nombre = str(op.get("nuevo_nombre") or op.get("nombre") or "").strip()
            if not nombre:
                raise ValueError("crear_elemento requiere 'nuevo_nombre'.")
            existing_codes = {s["codigo_elemento"] for s in specs}
            el_code = str(op.get("nuevo_codigo") or op.get("codigo_elemento") or "").strip()
            if el_code:
                if _find_spec(specs, el_code) is not None:
                    raise ValueError(f"Ya existe un Elemento de Ejecución con código {el_code!r}.")
            else:
                el_code = _unique_code(f"EE-{len(specs) + 1:02d}", existing_codes)

            ordenes_set = {int(x) for x in (op.get("ordenes_partidas") or [])}
            codes_raw = [str(x).strip() for x in (op.get("codigos_partidas") or []) if str(x).strip()]
            if not ordenes_set and not codes_raw:
                raise ValueError("crear_elemento requiere 'ordenes_partidas' o 'codigos_partidas'.")

            extraer = bool(op.get("extraer_de_existentes", True))
            req_factor = float(op["factor"]) if op.get("factor") is not None else None
            if req_factor is not None and req_factor <= 0.0:
                raise ValueError("factor debe ser > 0.")

            new_asigs: list[dict[str, Any]] = []
            # 1. Tomar primero de partidas sin asignar en catálogo
            assigned_by_key: dict[tuple[Any, ...], float] = {}
            for sp_x in specs:
                for asig in sp_x.get("asignaciones_partidas") or []:
                    k = _asig_key(asig)
                    assigned_by_key[k] = assigned_by_key.get(k, 0.0) + float(asig.get("factor", 1.0))

            fulfilled_keys: set[tuple[Any, ...]] = set()
            for cat in catalog:
                probe = {
                    "orden": cat.get("orden"),
                    "codigo": cat.get("codigo"),
                    "capitulo_origen": cat.get("capitulo_origen"),
                }
                if not _match_assignment(probe, ordenes_set, codes_raw):
                    continue
                k = _asig_key(probe)
                pending = round(1.0 - assigned_by_key.get(k, 0.0), 6)
                if pending > 0.0005 or not extraer:
                    take = (
                        min(pending, req_factor)
                        if (pending > 0.0005 and req_factor is not None)
                        else (pending if pending > 0.0005 else (req_factor or 1.0))
                    )
                    _merge_assignment_into(
                        new_asigs,
                        {
                            "orden": cat.get("orden"),
                            "codigo": cat.get("codigo"),
                            "capitulo_origen": cat.get("capitulo_origen"),
                            "factor": round(take, 6),
                            "rendimiento": None,
                            "num_equipos": None,
                        },
                    )
                    assigned_by_key[k] = assigned_by_key.get(k, 0.0) + take
                    fulfilled_keys.add(k)

            # 2. Extraer de existentes si procede (saltando las ya cubiertas desde catálogo)
            emptied: list[str] = []
            if extraer:
                for sp_x in list(specs):
                    rem_asigs: list[dict[str, Any]] = []
                    for asig in sp_x.get("asignaciones_partidas") or []:
                        if _asig_key(asig) not in fulfilled_keys and _match_assignment(asig, ordenes_set, codes_raw):
                            cur_fac = float(asig.get("factor", 1.0))
                            take = min(cur_fac, req_factor) if req_factor is not None else cur_fac
                            rem_fac = round(cur_fac - take, 6)
                            mv = copy.deepcopy(asig)
                            mv["factor"] = round(take, 6)
                            _merge_assignment_into(new_asigs, mv)
                            if rem_fac > 0.0005:
                                kp = copy.deepcopy(asig)
                                kp["factor"] = rem_fac
                                rem_asigs.append(kp)
                        else:
                            rem_asigs.append(asig)
                    sp_x["asignaciones_partidas"] = rem_asigs
                    if not rem_asigs:
                        emptied.append(sp_x["codigo_elemento"])
                        _rewire_predecessors(
                            specs,
                            {sp_x["codigo_elemento"]: list(sp_x.get("predecesoras_internas") or [])},
                        )
                        specs.remove(sp_x)

            if not new_asigs:
                raise ValueError("No se encontraron partidas coincidentes para crear el nuevo EE.")

            caps = {str(a.get("capitulo_origen") or "") for a in new_asigs if a.get("capitulo_origen")}
            cap_orig = op.get("capitulo_padre_wbs") or (next(iter(caps)) if len(caps) == 1 else None)
            rel_raw = str(op.get("relacion_interna") or cfg.get("relacion_interna") or "paralelo").lower()
            specs.append(
                {
                    "codigo_elemento": el_code,
                    "nombre": nombre,
                    "relacion_interna": "secuencial" if rel_raw in ("secuencial", "sum") else "paralelo",
                    "subcontrata_o_lote": None,
                    "zona": None,
                    "sistema_constructivo": None,
                    "capitulo_padre_wbs": cap_orig,
                    "capitulo_origen_wbs": cap_orig,
                    "es_subdivision_lote": True if cap_orig else False,
                    "lot_code": None,
                    "predecesoras_internas": _dedupe_preds(list(op.get("predecesoras_internas") or []), el_code),
                    "num_equipos": float(op["num_equipos"]) if op.get("num_equipos") is not None else None,
                    "produccion_diaria_eur": (
                        float(op["produccion_diaria_eur"]) if op.get("produccion_diaria_eur") is not None else None
                    ),
                    "duracion_fija_dias": (
                        float(op["duracion_fija_dias"]) if op.get("duracion_fija_dias") is not None else None
                    ),
                    "notas_usuario": str(op.get("notas_usuario") or "").strip(),
                    "asignaciones_partidas": new_asigs,
                }
            )
            extra = f" (eliminados por quedar vacíos: {', '.join(emptied)})" if emptied else ""
            return f"Creado {el_code} ({len(new_asigs)} partida(s)){extra}", False

        if accion == "eliminar_elemento":
            targets_codes: list[str] = []
            if op.get("codigo_elemento"):
                targets_codes.append(str(op["codigo_elemento"]).strip())
            for c in op.get("codigos_elementos") or []:
                c_clean = str(c).strip()
                if c_clean and c_clean not in targets_codes:
                    targets_codes.append(c_clean)
            if not targets_codes:
                raise ValueError("eliminar_elemento requiere 'codigo_elemento' o 'codigos_elementos'.")
            removed: list[str] = []
            for tc in targets_codes:
                sp = _find_spec(specs, tc)
                if sp is None:
                    raise ValueError(f"No existe el Elemento de Ejecución {tc!r}.")
                _rewire_predecessors(
                    specs,
                    {sp["codigo_elemento"]: list(sp.get("predecesoras_internas") or [])},
                )
                specs.remove(sp)
                removed.append(sp["codigo_elemento"])
            return f"Eliminado(s): {', '.join(removed)}", False

        if accion in ("ajustar_partidas", "ajustar_parametros"):
            el_code = op.get("codigo_elemento")
            rends = op.get("rendimientos_por_partida")
            eqs = op.get("equipos_por_partida")
            regen = bool(op.get("regenerar_red", False))
            changes = []

            if el_code and (rends or eqs):
                sp = _find_spec(specs, el_code)
                if sp is None:
                    raise ValueError(f"No existe el Elemento de Ejecución {el_code!r}.")
                rends_low = {str(k).strip().lower(): float(v) for k, v in (rends or {}).items()}
                eqs_low = {str(k).strip().lower(): float(v) for k, v in (eqs or {}).items()}
                hit_r = 0
                hit_e = 0
                for asig in sp.get("asignaciones_partidas") or []:
                    a_code_l = str(asig.get("codigo") or "").strip().lower()
                    a_ord_s = f"#{asig['orden']}" if asig.get("orden") is not None else ""
                    if a_ord_s and a_ord_s in rends_low:
                        val = rends_low[a_ord_s]
                        if val <= 0:
                            raise ValueError("El rendimiento debe ser > 0.")
                        asig["rendimiento"] = val
                        hit_r += 1
                    elif a_code_l in rends_low:
                        val = rends_low[a_code_l]
                        if val <= 0:
                            raise ValueError("El rendimiento debe ser > 0.")
                        asig["rendimiento"] = val
                        hit_r += 1
                    if a_ord_s and a_ord_s in eqs_low:
                        val = eqs_low[a_ord_s]
                        if val <= 0:
                            raise ValueError("El número de equipos debe ser > 0.")
                        asig["num_equipos"] = val
                        hit_e += 1
                    elif a_code_l in eqs_low:
                        val = eqs_low[a_code_l]
                        if val <= 0:
                            raise ValueError("El número de equipos debe ser > 0.")
                        asig["num_equipos"] = val
                        hit_e += 1
                if hit_r == 0 and hit_e == 0:
                    raise ValueError(f"Ninguna partida coincidió en {sp['codigo_elemento']}.")
                changes.append(f"overrides en {sp['codigo_elemento']} (rend={hit_r}, eq={hit_e})")
            else:
                if rends:
                    cur_r = dict(cfg.get("rendimientos_por_partida") or {})
                    for k, v in rends.items():
                        fv = float(v)
                        if fv <= 0:
                            raise ValueError(f"Rendimiento inválido para {k!r}.")
                        cur_r[str(k)] = fv
                    cfg["rendimientos_por_partida"] = cur_r
                    changes.append(f"rendimientos globales ({len(rends)})")
                if eqs:
                    cur_e = dict(cfg.get("equipos_por_partida") or {})
                    for k, v in eqs.items():
                        fv = float(v)
                        if fv <= 0:
                            raise ValueError(f"num_equipos inválido para {k!r}.")
                        cur_e[str(k)] = fv
                    cfg["equipos_por_partida"] = cur_e
                    changes.append(f"equipos globales ({len(eqs)})")

            if op.get("plazo_objetivo_meses") is not None:
                cfg["plazo_objetivo_meses"] = float(op["plazo_objetivo_meses"])
                changes.append(f"plazo_objetivo={cfg['plazo_objetivo_meses']:g}m")
            if op.get("modo_red") is not None:
                cfg["modo_red"] = str(op["modo_red"]).strip().lower()
                changes.append(f"modo_red={cfg['modo_red']}")
            if op.get("aplicar_criterio_ingenieril") is not None:
                cfg["aplicar_criterio_ingenieril"] = bool(op["aplicar_criterio_ingenieril"])
                changes.append(f"criterio_ing={cfg['aplicar_criterio_ingenieril']}")
            if op.get("dias_curado_hormigon") is not None:
                cfg["dias_curado_hormigon"] = float(op["dias_curado_hormigon"])
                changes.append(f"curado={cfg['dias_curado_hormigon']:g}d")
            if op.get("factor_climatico_pct") is not None:
                cfg["factor_climatico_pct"] = float(op["factor_climatico_pct"])
                changes.append(f"clima={cfg['factor_climatico_pct']:g}%")
            if op.get("turnos_por_dia") is not None:
                cfg["turnos_por_dia"] = float(op["turnos_por_dia"])
                changes.append(f"turnos={cfg['turnos_por_dia']:g}")
            if regen:
                for sp_x in specs:
                    sp_x["predecesoras_internas"] = []
                changes.append("red regenerada")
            if not changes:
                raise ValueError("No se indicaron ajustes en ajustar_partidas/ajustar_parametros.")
            return f"Ajustes aplicados: {', '.join(changes)}", regen

        raise ValueError(
            f"Acción desconocida: {accion!r}. Acciones válidas: renombrar, modificar_elemento, "
            "mover_partidas, fusionar, dividir, crear_elemento, eliminar_elemento, "
            "ajustar_partidas, ajustar_parametros, deshacer."
        )

    def configurar_calendario(
        self,
        *,
        propuesta_id: str | None = None,
        calendario_config: dict[str, Any] | None = None,
        fecha_inicio_referencia: str | None = None,
    ) -> dict[str, Any]:
        """Actualiza el calendario laboral de obra y/o fecha de inicio de referencia de una propuesta."""
        with self._lock:
            self._ensure_loaded_from_disk()
            prop = self._get_proposal(propuesta_id)
            if prop is None:
                return {
                    "status": "error",
                    "error_code": "proposal_not_found",
                    "message": (
                        f"No existe la propuesta {propuesta_id!r}."
                        if propuesta_id
                        else "No hay ninguna propuesta activa."
                    ),
                }
            current = normalize_calendario_config(prop.get("calendario_config"))
            merged = dict(current)
            if calendario_config is not None:
                if not isinstance(calendario_config, dict):
                    return {
                        "status": "error",
                        "error_code": "invalid_calendar_config",
                        "message": "calendario_config debe ser un diccionario.",
                    }
                merged.update(calendario_config)
            try:
                norm_cal = normalize_calendario_config(merged)
            except ValueError as exc:
                return {
                    "status": "error",
                    "error_code": "invalid_calendar_config",
                    "message": str(exc),
                }

            prop["calendario_config"] = norm_cal
            if fecha_inicio_referencia and str(fecha_inicio_referencia).strip():
                raw_fi = str(fecha_inicio_referencia).strip()[:10]
                try:
                    _ = date.fromisoformat(raw_fi)
                    prop["fecha_inicio_referencia"] = raw_fi
                except ValueError:
                    return {
                        "status": "error",
                        "error_code": "invalid_start_date",
                        "message": f"Fecha de inicio inválida: {fecha_inicio_referencia!r}. Usa YYYY-MM-DD.",
                    }
            else:
                prop.setdefault("fecha_inicio_referencia", "2027-01-11")

            prop["ultima_simulacion_riesgo"] = None
            prop["ultima_nivelacion_rcpsp"] = None
            prop["actualizado_en"] = _utc_now_iso()
            hist = list(prop.get("historial_cambios") or [])
            hist.append(
                {
                    "version": prop.get("version", 1),
                    "timestamp": prop["actualizado_en"],
                    "resumen": (
                        f"Calendario actualizado: perfil={norm_cal['perfil']}, "
                        f"verano={norm_cal['jornada_verano']}, "
                        f"convenio_24_31={norm_cal['incluir_puentes_convenio']}, "
                        f"extras={len(norm_cal['festivos_extra'])}."
                    ),
                }
            )
            prop["historial_cambios"] = hist[-_MAX_HISTORY_ENTRIES:]
            self._persist(prop)
            return self.build_proposal_summary(
                prop,
                limite_elementos=40,
                fecha_inicio_referencia=prop.get("fecha_inicio_referencia"),
            )

    def configurar_riesgo(
        self,
        *,
        propuesta_id: str | None = None,
        riesgo_config: dict[str, Any] | None = None,
    ) -> dict[str, Any]:
        """Actualiza de forma incremental la configuración Monte Carlo / PERT y overrides de una propuesta."""
        with self._lock:
            self._ensure_loaded_from_disk()
            prop = self._get_proposal(propuesta_id)
            if prop is None:
                return {
                    "status": "error",
                    "error_code": "proposal_not_found",
                    "message": (
                        f"No existe la propuesta {propuesta_id!r}."
                        if propuesta_id
                        else "No hay ninguna propuesta activa."
                    ),
                }
            if riesgo_config is not None and not isinstance(riesgo_config, dict):
                return {
                    "status": "error",
                    "error_code": "invalid_risk_config",
                    "message": "riesgo_config debe ser un diccionario.",
                }
            pid = prop["propuesta_id"]
            current = normalize_riesgo_config(prop.get("riesgo_config"))
            merged = copy.deepcopy(current)
            raw_in = riesgo_config or {}
            cur_ovs = dict(merged.get("overrides_elementos") or {})
            for k, v in raw_in.items():
                if k == "limpiar_overrides" and v:
                    cur_ovs = {}
                elif k == "overrides_elementos" and isinstance(v, dict):
                    for ek, ev in v.items():
                        ek_clean = str(ek or "").strip()
                        if not ek_clean:
                            continue
                        if ev is None or (isinstance(ev, dict) and ev.get("limpiar")):
                            cur_ovs.pop(ek_clean, None)
                        else:
                            cur_ovs[ek_clean] = ev
                elif k == "perfil_incertidumbre":
                    merged[k] = v
                    prof_id = str(v or "").strip().lower()
                    if prof_id != "personalizado":
                        for fk in (
                            "factor_optimista_plazo",
                            "factor_mas_probable_plazo",
                            "factor_pesimista_plazo",
                            "factor_optimista_coste",
                            "factor_mas_probable_coste",
                            "factor_pesimista_coste",
                        ):
                            if fk not in raw_in:
                                merged.pop(fk, None)
                else:
                    merged[k] = v
            merged["overrides_elementos"] = cur_ovs
            try:
                norm_cfg = normalize_riesgo_config(merged)
            except ValueError as exc:
                return {
                    "status": "error",
                    "error_code": "invalid_risk_config",
                    "message": str(exc),
                }

            prev_snapshot = {
                "config": copy.deepcopy(prop["config"]),
                "elementos_spec": copy.deepcopy(prop["elementos_spec"]),
                "recursos_config": copy.deepcopy(
                    prop.get("recursos_config") or default_recursos_config()
                ),
                "banco_empresa_snapshot": copy.deepcopy(prop.get("banco_empresa_snapshot")),
                "riesgo_config": copy.deepcopy(current),
            }
            stack = self._undo_stacks.setdefault(pid, [])
            stack.append(prev_snapshot)
            if len(stack) > _MAX_UNDO_DEPTH:
                del stack[0 : len(stack) - _MAX_UNDO_DEPTH]

            prop["riesgo_config"] = norm_cfg
            prop["ultima_simulacion_riesgo"] = None
            prop["version"] = int(prop.get("version", 1)) + 1
            prop["actualizado_en"] = _utc_now_iso()
            hist = list(prop.get("historial_cambios") or [])
            hist.append(
                {
                    "version": prop["version"],
                    "timestamp": prop["actualizado_en"],
                    "resumen": (
                        f"Riesgo Monte Carlo configurado: perfil={norm_cfg['perfil_incertidumbre']}, "
                        f"dist={norm_cfg['distribucion']}, iter={norm_cfg['iteraciones']}, "
                        f"overrides={len(norm_cfg['overrides_elementos'])}."
                    ),
                }
            )
            prop["historial_cambios"] = hist[-_MAX_HISTORY_ENTRIES:]
            self._persist(prop)
            return {
                "status": "ok",
                "propuesta_id": pid,
                "version": prop["version"],
                "riesgo_config": norm_cfg,
                "puede_deshacer": True,
            }

    def simular_riesgo_propuesta(
        self,
        *,
        propuesta_id: str | None = None,
        config_override: dict[str, Any] | None = None,
        fecha_inicio: str | None = None,
        persistir: bool = True,
    ) -> dict[str, Any]:
        """Ejecuta simulación Monte Carlo / PERT integrada de plazo y coste sobre una propuesta."""
        with self._lock:
            self._ensure_loaded_from_disk()
            prop = self._get_proposal(propuesta_id)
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
            eff_fecha = (
                str(fecha_inicio).strip()[:10]
                if fecha_inicio and str(fecha_inicio).strip()
                else str(prop.get("fecha_inicio_referencia") or "2027-01-11")
            )
            result = simulate_proposal_monte_carlo(
                prop,
                config_override=config_override,
                fecha_inicio=eff_fecha,
            )
            if result.get("status") == "ok" and persistir and not config_override:
                prop["ultima_simulacion_riesgo"] = result
                self._persist(prop)
            return result

    def clonar_propuesta(
        self,
        *,
        propuesta_id: str | None = None,
        etiqueta_escenario: str | None = None,
        activar: bool = True,
        excel_engine: ExcelCalculationEngine | None = None,
        factor_equipos: float | None = None,
        turnos_por_dia: float | None = None,
        plazo_objetivo_meses: float | None = None,
        modo_red: str | None = None,
        calendario_config: dict[str, Any] | None = None,
        regenerar_red: bool = False,
    ) -> dict[str, Any]:
        """Clona una propuesta en un nuevo escenario What-If editable sin alterar la original."""
        with self._lock:
            self._ensure_loaded_from_disk()
            src_prop = self._get_proposal(propuesta_id)
            if src_prop is None:
                return {
                    "status": "error",
                    "error_code": "proposal_not_found",
                    "message": (
                        f"No existe la propuesta {propuesta_id!r}."
                        if propuesta_id
                        else "No hay ninguna propuesta activa para clonar."
                    ),
                }

            src_pid = str(src_prop["propuesta_id"])
            if factor_equipos is not None and float(factor_equipos) <= 0.0:
                return {
                    "status": "error",
                    "error_code": "invalid_scenario_parameter",
                    "message": "factor_equipos debe ser > 0.",
                }
            if turnos_por_dia is not None and float(turnos_por_dia) <= 0.0:
                return {
                    "status": "error",
                    "error_code": "invalid_scenario_parameter",
                    "message": "turnos_por_dia debe ser > 0.",
                }
            if plazo_objetivo_meses is not None and float(plazo_objetivo_meses) <= 0.0:
                return {
                    "status": "error",
                    "error_code": "invalid_scenario_parameter",
                    "message": "plazo_objetivo_meses debe ser > 0.",
                }

            new_pid = self._next_id()
            now_iso = _utc_now_iso()
            new_prop = copy.deepcopy(src_prop)
            new_prop["propuesta_id"] = new_pid
            new_prop["version"] = 1
            new_prop["clonado_de"] = src_pid
            clean_label = str(etiqueta_escenario or "").strip()
            new_prop["escenario_etiqueta"] = clean_label or f"Escenario clon de {src_pid}"
            new_prop["creado_en"] = now_iso
            new_prop["actualizado_en"] = now_iso
            new_prop["ultimo_volcado"] = None
            new_prop["riesgo_config"] = copy.deepcopy(
                normalize_riesgo_config(src_prop.get("riesgo_config"))
            )
            new_prop["ultima_simulacion_riesgo"] = None
            new_prop["ultima_nivelacion_rcpsp"] = None

            base_cal = normalize_calendario_config(src_prop.get("calendario_config"))
            if calendario_config is not None:
                merged_cal = dict(base_cal)
                merged_cal.update(calendario_config)
                try:
                    new_prop["calendario_config"] = normalize_calendario_config(merged_cal)
                except ValueError as exc:
                    return {
                        "status": "error",
                        "error_code": "invalid_calendar_config",
                        "message": str(exc),
                    }
            else:
                new_prop["calendario_config"] = base_cal

            cfg = new_prop.get("config") or {}
            specs = new_prop.get("elementos_spec") or []
            needs_recalc = bool(regenerar_red)
            changes_desc: list[str] = [f"clon de {src_pid}"]

            if factor_equipos is not None and abs(float(factor_equipos) - 1.0) > 1e-6:
                feq = float(factor_equipos)
                cfg["num_equipos"] = round(max(0.25, float(cfg.get("num_equipos") or 1.0) * feq), 2)

                src_els = (src_prop.get("plan") or {}).get("elementos") or []
                eff_eq_map: dict[tuple[str, Any, str], float] = {}
                pure_loe_codes: set[str] = set()
                for el in src_els:
                    ec = str(el.get("codigo_elemento") or "").strip().lower()
                    if _is_pure_loe_element(el):
                        pure_loe_codes.add(ec)
                        continue
                    for det in el.get("partidas_detalle") or []:
                        if str(det.get("modo_duracion_componente") or "").startswith("loe_hamaca"):
                            continue
                        ord_val = det.get("orden_origen")
                        p_code = str(det.get("codigo") or "").strip().lower()
                        eff_eq_map[(ec, ord_val, p_code)] = float(det.get("num_equipos") or 1.0)

                for sp in specs:
                    sc = str(sp.get("codigo_elemento") or "").strip().lower()
                    if sc in pure_loe_codes:
                        continue
                    if sp.get("num_equipos") is not None:
                        sp["num_equipos"] = round(max(0.25, float(sp["num_equipos"]) * feq), 2)
                    for asig in sp.get("asignaciones_partidas") or []:
                        key = (
                            sc,
                            asig.get("orden"),
                            str(asig.get("codigo") or "").strip().lower(),
                        )
                        if key in eff_eq_map:
                            asig["num_equipos"] = round(max(0.25, eff_eq_map[key] * feq), 2)
                needs_recalc = True
                changes_desc.append(f"equipos x{feq:g}")

            if turnos_por_dia is not None:
                cfg["turnos_por_dia"] = float(turnos_por_dia)
                needs_recalc = True
                changes_desc.append(f"turnos={cfg['turnos_por_dia']:g}")

            if plazo_objetivo_meses is not None:
                cfg["plazo_objetivo_meses"] = float(plazo_objetivo_meses)
                needs_recalc = True
                changes_desc.append(f"plazo_objetivo={cfg['plazo_objetivo_meses']:g}m")

            if modo_red is not None and str(modo_red).strip():
                cfg["modo_red"] = str(modo_red).strip().lower()
                needs_recalc = True
                changes_desc.append(f"modo_red={cfg['modo_red']}")

            if regenerar_red:
                for sp_x in specs:
                    sp_x["predecesoras_internas"] = []
                changes_desc.append("red regenerada")

            if needs_recalc:
                try:
                    new_plan = self._run_condensation(
                        cfg=cfg,
                        excel_engine=excel_engine,
                        elementos_spec=specs,
                        conservar_alcance_origen=True,
                        banco_empresa=new_prop.get("banco_empresa_snapshot"),
                    )
                except Exception as exc:
                    return {
                        "status": "error",
                        "error_code": "cbs_condensation_error",
                        "message": str(exc),
                    }
                if new_plan.get("status") != "ok":
                    err_out = dict(new_plan)
                    err_out.setdefault("error_code", "cbs_condensation_error")
                    err_out.setdefault("message", err_out.get("mensaje", "Error recalculando escenario clonado."))
                    return err_out
                _inject_user_notes_into_wbs(new_plan.get("nodos_wbs") or [], specs)
                new_prop["plan"] = new_plan

            new_prop["config"] = cfg
            new_prop["elementos_spec"] = specs
            new_prop["historial_cambios"] = [
                {
                    "version": 1,
                    "timestamp": now_iso,
                    "resumen": f"Escenario '{new_prop['escenario_etiqueta']}' ({', '.join(changes_desc)}).",
                }
            ]
            self._proposals[new_pid] = new_prop
            self._undo_stacks[new_pid] = []
            if activar:
                self._active_id = new_pid
            self._persist(new_prop)

            out = self.build_proposal_summary(
                new_prop,
                limite_elementos=40,
                fecha_inicio_referencia=new_prop.get("fecha_inicio_referencia"),
            )
            out["clonado_desde"] = src_pid
            return out

    def _build_scenario_metrics(
        self,
        prop: dict[str, Any],
        fecha_inicio: str,
    ) -> tuple[dict[str, Any], dict[str, Any], dict[str, dict[str, Any]]]:
        pid = str(prop["propuesta_id"])
        plan = prop.get("plan") or {}
        cfg = prop.get("config") or {}
        els = plan.get("elementos") or []
        _tasks, cpm_by_code = self._build_audit_tasks_from_proposal(prop)
        dm = max(1.0, float(cfg.get("dias_laborables_mes") or 22.0))
        dur_net = float(plan.get("duracion_estimada_red_dias") or 0.0)
        curva_s = _compute_monthly_s_curve(els, cpm_by_code, dm, net_duration_days=dur_net)
        cal_win = summarize_calendar_window(
            prop.get("calendario_config"),
            fecha_inicio=fecha_inicio,
            duracion_red_dias=dur_net,
        )
        crit_count = sum(
            1
            for e in els
            if (cpm_by_code.get(str(e.get("codigo_elemento") or "")) or {}).get("critica")
            and not _is_pure_loe_element(e)
        )
        dcma_score = 0.0
        dcma_grade = "—"
        try:
            audit_res = self.auditar_propuesta(propuesta_id=pid)
            if audit_res.get("status") == "ok":
                dcma_score = float(audit_res.get("indice_calidad_global") or 0.0)
                dcma_grade = str(audit_res.get("calificacion") or "—")
        except Exception:
            pass

        total_horas = 0.0
        recursos_activos = 0
        sobreasignados = 0
        try:
            bc3_doc = self._load_bc3_cached_if_applicable(prop)
            r_plan = build_proposal_resource_plan(prop, bc3_doc=bc3_doc, cpm_by_code=cpm_by_code)
            r_sum = r_plan.get("resumen") or {}
            total_horas = float(r_sum.get("total_horas_trabajo") or 0.0)
            recursos_activos = int(r_sum.get("total_recursos_activos") or 0)
            sobreasignados = int(r_sum.get("sobreasignados_count") or 0)
        except Exception:
            pass

        metrics = {
            "propuesta_id": pid,
            "version": int(prop.get("version") or 1),
            "escenario_etiqueta": prop.get("escenario_etiqueta") or f"Escenario {pid}",
            "clonado_de": prop.get("clonado_de"),
            "duracion_dias": round(dur_net, 2),
            "duracion_meses": round(dur_net / dm, 2),
            "fecha_inicio_laboral": cal_win["fecha_inicio_laboral"],
            "fecha_fin_estimada": cal_win["fecha_fin_estimada"],
            "dias_naturales": int(cal_win["dias_naturales"]),
            "festivos_en_plazo_count": int(cal_win["festivos_en_plazo_count"]),
            "calendario_perfil": cal_win["config"]["perfil"],
            "calendario_nombre": cal_win["perfil_nombre"],
            "bac_total_con_ci": round(float(plan.get("bac_total_con_ci") or 0.0), 2),
            "total_elementos": len(els),
            "elementos_criticos": crit_count,
            "mes_pico": int(curva_s.get("mes_pico") or 0),
            "coste_pico_mensual": round(float(curva_s.get("coste_pico_mensual") or 0.0), 2),
            "ratio_pico_promedio": round(float(curva_s.get("ratio_pico_promedio") or 0.0), 2),
            "dcma_score": round(dcma_score, 1),
            "dcma_calificacion": dcma_grade,
            "total_horas_trabajo": round(total_horas, 2),
            "recursos_activos": recursos_activos,
            "sobreasignados_count": sobreasignados,
            "modo_red": cfg.get("modo_red"),
            "turnos_por_dia": float(cfg.get("turnos_por_dia") or 1.0),
        }
        return metrics, curva_s, cpm_by_code

    def comparar_propuestas(
        self,
        *,
        propuesta_base_id: str,
        propuesta_comparada_id: str | None = None,
        fecha_inicio: str = "2027-01-11",
    ) -> dict[str, Any]:
        """Compara dos escenarios What-If lado a lado (KPIs, Curva S superpuesta y deltas por EE)."""
        with self._lock:
            self._ensure_loaded_from_disk()
            base_prop = self._get_proposal(propuesta_base_id)
            if base_prop is None:
                return {
                    "status": "error",
                    "error_code": "proposal_not_found",
                    "message": f"No existe la propuesta base {propuesta_base_id!r}.",
                }
            comp_prop = self._get_proposal(propuesta_comparada_id)
            if comp_prop is None:
                return {
                    "status": "error",
                    "error_code": "proposal_not_found",
                    "message": (
                        f"No existe la propuesta comparada {propuesta_comparada_id!r}."
                        if propuesta_comparada_id
                        else "No hay propuesta activa para comparar."
                    ),
                }

            eff_fi = str(fecha_inicio or base_prop.get("fecha_inicio_referencia") or "2027-01-11").strip()[:10]
            base_m, base_cs, base_cpm = self._build_scenario_metrics(base_prop, eff_fi)
            comp_m, comp_cs, comp_cpm = self._build_scenario_metrics(comp_prop, eff_fi)

            dur_b = base_m["duracion_dias"]
            dur_diff = round(comp_m["duracion_dias"] - dur_b, 2)
            dur_pct = round((dur_diff / dur_b) * 100.0, 2) if dur_b > 0 else 0.0

            deltas = {
                "duracion_dias": dur_diff,
                "duracion_dias_pct": dur_pct,
                "dias_naturales": int(comp_m["dias_naturales"] - base_m["dias_naturales"]),
                "bac_total_con_ci": round(comp_m["bac_total_con_ci"] - base_m["bac_total_con_ci"], 2),
                "elementos_criticos": int(comp_m["elementos_criticos"] - base_m["elementos_criticos"]),
                "coste_pico_mensual": round(comp_m["coste_pico_mensual"] - base_m["coste_pico_mensual"], 2),
                "ratio_pico_promedio": round(comp_m["ratio_pico_promedio"] - base_m["ratio_pico_promedio"], 2),
                "dcma_score": round(comp_m["dcma_score"] - base_m["dcma_score"], 1),
                "total_horas_trabajo": round(comp_m["total_horas_trabajo"] - base_m["total_horas_trabajo"], 2),
                "sobreasignados_count": int(comp_m["sobreasignados_count"] - base_m["sobreasignados_count"]),
            }

            b_serie = {int(x["mes"]): x for x in (base_cs.get("serie_mensual") or [])}
            c_serie = {int(x["mes"]): x for x in (comp_cs.get("serie_mensual") or [])}
            max_m = max(max(b_serie.keys(), default=0), max(c_serie.keys(), default=0))
            curva_comp: list[dict[str, Any]] = []
            for m_idx in range(1, max_m + 1):
                bi = b_serie.get(m_idx)
                ci = c_serie.get(m_idx)
                curva_comp.append(
                    {
                        "mes_indice": m_idx,
                        "etiqueta": f"M{m_idx:02d}",
                        "base_mensual": round(float(bi["coste_mensual"]), 2) if bi else 0.0,
                        "comp_mensual": round(float(ci["coste_mensual"]), 2) if ci else 0.0,
                        "base_acum_pct": round(float(bi["acumulado_pct"]), 2) if bi else (100.0 if max_m > 0 and b_serie else 0.0),
                        "comp_acum_pct": round(float(ci["acumulado_pct"]), 2) if ci else (100.0 if max_m > 0 and c_serie else 0.0),
                    }
                )

            base_els = {
                str(e.get("codigo_elemento") or ""): e
                for e in ((base_prop.get("plan") or {}).get("elementos") or [])
            }
            comp_els = {
                str(e.get("codigo_elemento") or ""): e
                for e in ((comp_prop.get("plan") or {}).get("elementos") or [])
            }
            all_codes = sorted(set(base_els.keys()) | set(comp_els.keys()))
            diffs: list[dict[str, Any]] = []
            for code in all_codes:
                be = base_els.get(code)
                ce = comp_els.get(code)
                dur_el_b = round(float(be.get("duracion_dias") or 0.0), 2) if be else 0.0
                dur_el_c = round(float(ce.get("duracion_dias") or 0.0), 2) if ce else 0.0
                bac_el_b = round(float(be.get("bac_coste_con_ci") or 0.0), 2) if be else 0.0
                bac_el_c = round(float(ce.get("bac_coste_con_ci") or 0.0), 2) if ce else 0.0
                cr_b = bool((base_cpm.get(code) or {}).get("critica", False)) if be else False
                cr_c = bool((comp_cpm.get(code) or {}).get("critica", False)) if ce else False
                d_dur = round(dur_el_c - dur_el_b, 2)
                d_bac = round(bac_el_c - bac_el_b, 2)
                if abs(d_dur) > 0.01 or abs(d_bac) > 0.01 or cr_b != cr_c or (be is None) != (ce is None):
                    diffs.append(
                        {
                            "codigo_elemento": code,
                            "nombre_tarea": str((ce or be or {}).get("nombre_tarea") or code),
                            "dur_base": dur_el_b,
                            "dur_comp": dur_el_c,
                            "delta_duracion_dias": d_dur,
                            "critica_base": cr_b,
                            "critica_comp": cr_c,
                            "cambio_critica": cr_b != cr_c,
                            "bac_base": bac_el_b,
                            "bac_comp": bac_el_c,
                            "delta_bac": d_bac,
                        }
                    )
            diffs.sort(key=lambda r: (-abs(r["delta_duracion_dias"]), -abs(r["delta_bac"]), r["codigo_elemento"]))

            return {
                "status": "ok",
                "fecha_inicio_referencia": eff_fi,
                "base": base_m,
                "comparada": comp_m,
                "deltas": deltas,
                "curva_s_comparada": curva_comp,
                "diferencias_elementos": diffs,
            }

    def aplicar_banco_empresa(
        self,
        *,
        propuesta_id: str | None = None,
        banco_id: str,
        excel_engine: ExcelCalculationEngine | None = None,
    ) -> dict[str, Any]:
        """Aplica un banco corporativo de rendimientos/cuadrillas/tarifas y recalcula la propuesta."""
        with self._lock:
            self._ensure_loaded_from_disk()
            prop = self._get_proposal(propuesta_id)
            if prop is None:
                return {
                    "status": "error",
                    "error_code": "proposal_not_found",
                    "message": (
                        f"No existe la propuesta {propuesta_id!r}."
                        if propuesta_id
                        else "No hay ninguna propuesta activa."
                    ),
                }
            pid = prop["propuesta_id"]
            try:
                bank = self._bank_store.get_bank(banco_id)
            except ValueError as exc:
                return {
                    "status": "error",
                    "error_code": "bank_not_found",
                    "message": str(exc),
                }

            bank_snap: dict[str, Any] | None = (
                None if bank["bank_id"] == DEFAULT_BANK_ID else copy.deepcopy(bank)
            )
            cand_cfg = copy.deepcopy(prop["config"])
            cand_cfg["banco_id"] = bank["bank_id"]
            cand_specs = copy.deepcopy(prop["elementos_spec"])

            try:
                new_plan = self._run_condensation(
                    cfg=cand_cfg,
                    excel_engine=excel_engine,
                    elementos_spec=cand_specs,
                    conservar_alcance_origen=True,
                    banco_empresa=bank_snap,
                )
            except Exception as exc:
                return {
                    "status": "error",
                    "error_code": "cbs_condensation_error",
                    "message": str(exc),
                }
            if new_plan.get("status") != "ok":
                err_out = dict(new_plan)
                err_out.setdefault("error_code", "cbs_condensation_error")
                err_out.setdefault("message", err_out.get("mensaje", "Error aplicando banco corporativo."))
                return err_out
            _inject_user_notes_into_wbs(new_plan.get("nodos_wbs") or [], cand_specs)

            prev_snapshot = {
                "config": copy.deepcopy(prop["config"]),
                "elementos_spec": copy.deepcopy(prop["elementos_spec"]),
                "recursos_config": copy.deepcopy(
                    prop.get("recursos_config") or default_recursos_config()
                ),
                "banco_empresa_snapshot": copy.deepcopy(prop.get("banco_empresa_snapshot")),
                "riesgo_config": copy.deepcopy(
                    prop.get("riesgo_config") or default_riesgo_config()
                ),
            }
            stack = self._undo_stacks.setdefault(pid, [])
            stack.append(prev_snapshot)
            if len(stack) > _MAX_UNDO_DEPTH:
                del stack[0 : len(stack) - _MAX_UNDO_DEPTH]

            prop["config"] = cand_cfg
            prop["banco_empresa_snapshot"] = bank_snap
            prop["plan"] = new_plan
            prop["ultima_simulacion_riesgo"] = None
            prop["ultima_nivelacion_rcpsp"] = None
            prop["version"] = int(prop.get("version", 1)) + 1
            prop["actualizado_en"] = _utc_now_iso()
            hist = list(prop.get("historial_cambios") or [])
            hist.append(
                {
                    "version": prop["version"],
                    "timestamp": prop["actualizado_en"],
                    "resumen": f"Banco corporativo aplicado: {bank['nombre']} ({bank['bank_id']}).",
                }
            )
            prop["historial_cambios"] = hist[-_MAX_HISTORY_ENTRIES:]
            self._persist(prop)
            out = self.build_proposal_summary(prop, limite_elementos=40)
            out["cambio_aplicado"] = f"Banco corporativo aplicado: {bank['nombre']}."
            return out

    def zonificar_elementos(
        self,
        *,
        propuesta_id: str | None = None,
        tramos: list[dict[str, Any]],
        alcance: Literal["seleccion", "capitulo", "todos_productivos"] = "seleccion",
        codigos_elementos: list[str] | None = None,
        capitulo: str | None = None,
        vinculo_entre_tramos: str = "CC",
        decalaje_dias: float = 0.0,
        excel_engine: ExcelCalculationEngine | None = None,
    ) -> dict[str, Any]:
        """Reparte elementos productivos en frentes/tramos/fases conservando 100% del BAC y secuencia por tramo."""
        with self._lock:
            self._ensure_loaded_from_disk()
            prop = self._get_proposal(propuesta_id)
            if prop is None:
                return {
                    "status": "error",
                    "error_code": "proposal_not_found",
                    "message": (
                        f"No existe la propuesta {propuesta_id!r}."
                        if propuesta_id
                        else "No hay ninguna propuesta activa."
                    ),
                }
            pid = prop["propuesta_id"]

            if not isinstance(tramos, list) or len(tramos) < 2:
                return {
                    "status": "error",
                    "error_code": "invalid_zoning_config",
                    "message": "Debes definir al menos 2 tramos/fases con peso > 0.",
                }
            cleaned_tramos: list[dict[str, Any]] = []
            for idx, tr in enumerate(tramos, start=1):
                if not isinstance(tr, dict):
                    continue
                t_name = str(tr.get("nombre") or f"Tramo {idx}").strip()
                t_code_raw = str(tr.get("codigo") or f"T{idx}").strip().upper()
                t_code = re.sub(r"[^A-Z0-9_-]+", "", t_code_raw) or f"T{idx}"
                peso_raw = float(tr.get("peso") or 0.0)
                if peso_raw <= 0.0:
                    return {
                        "status": "error",
                        "error_code": "invalid_zoning_config",
                        "message": f"El peso del tramo {t_name!r} debe ser > 0.",
                    }
                cleaned_tramos.append({"codigo": t_code, "nombre": t_name, "peso": peso_raw})
            if len(cleaned_tramos) < 2:
                return {
                    "status": "error",
                    "error_code": "invalid_zoning_config",
                    "message": "Debes definir al menos 2 tramos válidos.",
                }
            total_peso = sum(t["peso"] for t in cleaned_tramos)
            weights = [t["peso"] / total_peso for t in cleaned_tramos]

            v_raw = str(vinculo_entre_tramos or "CC").strip().upper()
            if v_raw in ("PARALELO", "PARALLEL", "NINGUNA"):
                vinculo_mode = "PARALELO"
                link_tok = "CC"
            elif v_raw in ("FC", "FS"):
                vinculo_mode = "FC"
                link_tok = "FC"
            elif v_raw in ("CC", "SS"):
                vinculo_mode = "CC"
                link_tok = "CC"
            elif v_raw == "FF":
                vinculo_mode = "FF"
                link_tok = "FF"
            else:
                return {
                    "status": "error",
                    "error_code": "invalid_zoning_config",
                    "message": f"vinculo_entre_tramos inválido: {vinculo_entre_tramos!r}. Usa 'CC', 'FC', 'FF' o 'paralelo'.",
                }
            lag_val = float(decalaje_dias or 0.0)
            lag_str = f"+{lag_val:g}d" if lag_val > 0 else (f"{lag_val:g}d" if lag_val < 0 else "")

            plan_els = (prop.get("plan") or {}).get("elementos") or []
            pure_loe_low = {
                str(e.get("codigo_elemento") or "").strip().lower()
                for e in plan_els
                if _is_pure_loe_element(e)
            }
            specs = prop.get("elementos_spec") or []
            alc_clean = str(alcance or "seleccion").strip().lower()
            selected_low = {str(c).strip().lower() for c in (codigos_elementos or []) if str(c).strip()}
            cap_low = str(capitulo or "").strip().lower()

            target_codes: list[str] = []
            target_low_set: set[str] = set()
            for sp in specs:
                sc = str(sp.get("codigo_elemento") or "")
                sc_l = sc.strip().lower()
                if sc_l in pure_loe_low:
                    continue
                hit = False
                if alc_clean == "todos_productivos":
                    hit = True
                elif alc_clean == "capitulo":
                    orig_c = str(sp.get("capitulo_origen_wbs") or "").lower()
                    pad_c = str(sp.get("capitulo_padre_wbs") or "").lower()
                    if cap_low and (
                        orig_c == cap_low
                        or orig_c.startswith(cap_low + ".")
                        or pad_c == cap_low
                        or pad_c.startswith(cap_low + ".")
                    ):
                        hit = True
                else:
                    if sc_l in selected_low:
                        hit = True
                if hit:
                    target_codes.append(sc)
                    target_low_set.add(sc_l)

            if not target_codes:
                return {
                    "status": "error",
                    "error_code": "invalid_zoning_config",
                    "message": "No se encontraron Elementos de Ejecución productivos para zonificar con el alcance indicado.",
                }

            reserved_codes = {str(sp.get("codigo_elemento") or "") for sp in specs}
            zone_codes: dict[str, list[str]] = {}
            zone_codes_low: dict[str, list[str]] = {}
            for orig_c in target_codes:
                zc_list: list[str] = []
                for tr in cleaned_tramos:
                    cand = _unique_code(f"{orig_c}-{tr['codigo']}", reserved_codes)
                    reserved_codes.add(cand)
                    zc_list.append(cand)
                zone_codes[orig_c] = zc_list
                zone_codes_low[orig_c.strip().lower()] = zc_list

            new_specs: list[dict[str, Any]] = []
            for sp in specs:
                orig_c = str(sp.get("codigo_elemento") or "")
                orig_l = orig_c.strip().lower()
                if orig_l not in target_low_set:
                    sp_copy = copy.deepcopy(sp)
                    new_preds: list[str] = []
                    for p_raw in sp_copy.get("predecesoras_internas") or []:
                        p_base, suf = _parse_pred_token(str(p_raw))
                        pb_l = p_base.strip().lower()
                        if pb_l in zone_codes_low:
                            if vinculo_mode == "FC" and lag_val >= 0:
                                new_preds.append(f"{zone_codes_low[pb_l][-1]}{suf}")
                            else:
                                for zc in zone_codes_low[pb_l]:
                                    new_preds.append(f"{zc}{suf}")
                        else:
                            new_preds.append(str(p_raw))
                    sp_copy["predecesoras_internas"] = _dedupe_preds(new_preds, orig_c)
                    new_specs.append(sp_copy)
                    continue

                orig_asigs = sp.get("asignaciones_partidas") or []
                orig_preds = list(sp.get("predecesoras_internas") or [])
                running_factors = [0.0 for _ in orig_asigs]
                n_z = len(cleaned_tramos)
                for k, tr in enumerate(cleaned_tramos):
                    wk = weights[k]
                    zc = zone_codes[orig_c][k]
                    z_asigs: list[dict[str, Any]] = []
                    for a_i, asig in enumerate(orig_asigs):
                        f_orig = float(asig.get("factor", 1.0))
                        if k < n_z - 1:
                            fk = round(f_orig * wk, 6)
                            running_factors[a_i] += fk
                        else:
                            fk = round(max(0.0, f_orig - running_factors[a_i]), 6)
                        if fk > 0.0:
                            ac = copy.deepcopy(asig)
                            ac["factor"] = fk
                            z_asigs.append(ac)

                    z_preds: list[str] = []
                    for p_raw in orig_preds:
                        p_base, suf = _parse_pred_token(str(p_raw))
                        pb_l = p_base.strip().lower()
                        if pb_l in zone_codes_low:
                            z_preds.append(f"{zone_codes_low[pb_l][k]}{suf}")
                        elif k == 0 or vinculo_mode in ("PARALELO", "CC"):
                            z_preds.append(str(p_raw))
                    if k > 0 and vinculo_mode != "PARALELO":
                        prev_zc = zone_codes[orig_c][k - 1]
                        z_preds.append(f"{prev_zc}:{link_tok}{lag_str}")

                    dur_fija = sp.get("duracion_fija_dias")
                    new_dur_fija = (
                        round(max(0.5, float(dur_fija) * wk), 2)
                        if dur_fija is not None
                        else None
                    )
                    new_specs.append(
                        {
                            "codigo_elemento": zc,
                            "nombre": f"{sp.get('nombre') or orig_c} [{tr['nombre']}]",
                            "relacion_interna": sp.get("relacion_interna", "paralelo"),
                            "subcontrata_o_lote": sp.get("subcontrata_o_lote"),
                            "zona": tr["nombre"],
                            "sistema_constructivo": sp.get("sistema_constructivo"),
                            "capitulo_padre_wbs": sp.get("capitulo_padre_wbs"),
                            "capitulo_origen_wbs": sp.get("capitulo_origen_wbs"),
                            "es_subdivision_lote": True,
                            "lot_code": sp.get("lot_code"),
                            "predecesoras_internas": _dedupe_preds(z_preds, zc),
                            "num_equipos": sp.get("num_equipos"),
                            "produccion_diaria_eur": sp.get("produccion_diaria_eur"),
                            "duracion_fija_dias": new_dur_fija,
                            "notas_usuario": sp.get("notas_usuario") or "",
                            "asignaciones_partidas": z_asigs,
                        }
                    )

            cand_cfg = copy.deepcopy(prop["config"])
            bank_snap = prop.get("banco_empresa_snapshot")
            try:
                new_plan = self._run_condensation(
                    cfg=cand_cfg,
                    excel_engine=excel_engine,
                    elementos_spec=new_specs,
                    conservar_alcance_origen=True,
                    banco_empresa=bank_snap,
                )
            except Exception as exc:
                return {
                    "status": "error",
                    "error_code": "cbs_condensation_error",
                    "message": str(exc),
                }
            if new_plan.get("status") != "ok":
                err_out = dict(new_plan)
                err_out.setdefault("error_code", "cbs_condensation_error")
                err_out.setdefault("message", err_out.get("mensaje", "Error aplicando zonificación."))
                return err_out
            _inject_user_notes_into_wbs(new_plan.get("nodos_wbs") or [], new_specs)

            prev_snapshot = {
                "config": copy.deepcopy(prop["config"]),
                "elementos_spec": copy.deepcopy(prop["elementos_spec"]),
                "recursos_config": copy.deepcopy(
                    prop.get("recursos_config") or default_recursos_config()
                ),
                "banco_empresa_snapshot": copy.deepcopy(bank_snap),
                "riesgo_config": copy.deepcopy(
                    prop.get("riesgo_config") or default_riesgo_config()
                ),
            }
            stack = self._undo_stacks.setdefault(pid, [])
            stack.append(prev_snapshot)
            if len(stack) > _MAX_UNDO_DEPTH:
                del stack[0 : len(stack) - _MAX_UNDO_DEPTH]

            prop["config"] = cand_cfg
            prop["elementos_spec"] = new_specs
            prop["plan"] = new_plan
            prop["ultima_simulacion_riesgo"] = None
            prop["ultima_nivelacion_rcpsp"] = None
            prop["version"] = int(prop.get("version", 1)) + 1
            prop["actualizado_en"] = _utc_now_iso()
            tr_summary = "/".join(f"{t['codigo']}({round(w * 100)}%)" for t, w in zip(cleaned_tramos, weights))
            hist = list(prop.get("historial_cambios") or [])
            hist.append(
                {
                    "version": prop["version"],
                    "timestamp": prop["actualizado_en"],
                    "resumen": (
                        f"Zonificación aplicada sobre {len(target_codes)} EE en {len(cleaned_tramos)} tramo(s): "
                        f"{tr_summary} ({vinculo_mode}{lag_str})."
                    ),
                }
            )
            prop["historial_cambios"] = hist[-_MAX_HISTORY_ENTRIES:]
            self._persist(prop)
            out = self.build_proposal_summary(prop, limite_elementos=120)
            out["zonificacion_aplicada"] = {
                "elementos_origen": len(target_codes),
                "tramos": len(cleaned_tramos),
                "elementos_generados": len(target_codes) * len(cleaned_tramos),
                "vinculo_entre_tramos": vinculo_mode,
                "decalaje_dias": lag_val,
            }
            return out

    def editar_propuesta(
        self,
        *,
        propuesta_id: str | None = None,
        excel_engine: ExcelCalculationEngine | None = None,
        operaciones: list[dict[str, Any]] | None = None,
        accion: str | None = None,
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
        """Aplica una o varias ediciones atómicas y recalcula determinísticamente con formualizer."""
        if not operaciones and accion:
            acc_l = str(accion).strip().lower()
            if acc_l == "clonar":
                return self.clonar_propuesta(
                    propuesta_id=propuesta_id,
                    etiqueta_escenario=nuevo_nombre,
                    activar=True,
                    excel_engine=excel_engine,
                    factor_equipos=num_equipos,
                    turnos_por_dia=turnos_por_dia,
                    plazo_objetivo_meses=plazo_objetivo_meses,
                    modo_red=modo_red,
                    calendario_config=calendario_config,
                    regenerar_red=regenerar_red,
                )
            if acc_l == "configurar_calendario":
                return self.configurar_calendario(
                    propuesta_id=propuesta_id,
                    calendario_config=calendario_config,
                )
            if acc_l == "configurar_riesgo":
                return self.configurar_riesgo(
                    propuesta_id=propuesta_id,
                    riesgo_config=riesgo_config,
                )
            if acc_l == "aplicar_banco":
                return self.aplicar_banco_empresa(
                    propuesta_id=propuesta_id,
                    banco_id=str(banco_id or nuevo_nombre or ""),
                    excel_engine=excel_engine,
                )
            if acc_l == "zonificar":
                alc: Literal["seleccion", "capitulo", "todos_productivos"]
                if codigos_elementos or codigo_elemento:
                    alc = "seleccion"
                elif capitulo_padre_wbs:
                    alc = "capitulo"
                else:
                    alc = "todos_productivos"
                return self.zonificar_elementos(
                    propuesta_id=propuesta_id,
                    tramos=list(zonas or []),
                    alcance=alc,
                    codigos_elementos=codigos_elementos or ([codigo_elemento] if codigo_elemento else None),
                    capitulo=capitulo_padre_wbs,
                    vinculo_entre_tramos=vinculo_division or "CC",
                    decalaje_dias=float(retardo_dias or 0.0),
                    excel_engine=excel_engine,
                )
        if not operaciones and not accion and calendario_config is not None:
            return self.configurar_calendario(
                propuesta_id=propuesta_id,
                calendario_config=calendario_config,
            )
        if not operaciones and not accion and riesgo_config is not None:
            return self.configurar_riesgo(
                propuesta_id=propuesta_id,
                riesgo_config=riesgo_config,
            )

        with self._lock:
            self._ensure_loaded_from_disk()
            prop = self._get_proposal(propuesta_id)
            if prop is None:
                return {
                    "status": "error",
                    "error_code": "proposal_not_found",
                    "message": (
                        f"No existe la propuesta {propuesta_id!r}."
                        if propuesta_id
                        else "No hay ninguna propuesta activa."
                    ),
                }
            pid = prop["propuesta_id"]
            old_plan = prop.get("plan") or {}
            antes_metrics = {
                "version": prop.get("version", 1),
                "total_elementos_ejecucion": old_plan.get("total_elementos_ejecucion"),
                "bac_total_con_ci": old_plan.get("bac_total_con_ci"),
                "cobertura_presupuestaria_pct": old_plan.get("cobertura_presupuestaria_pct"),
                "duracion_estimada_red_dias": old_plan.get("duracion_estimada_red_dias"),
            }

            ops_list: list[dict[str, Any]]
            if operaciones:
                ops_list = [dict(o) for o in operaciones]
            elif accion:
                single_op: dict[str, Any] = {
                    "accion": accion,
                    "codigo_elemento": codigo_elemento,
                    "codigos_elementos": codigos_elementos,
                    "nuevo_nombre": nuevo_nombre,
                    "nuevo_codigo": nuevo_codigo,
                    "relacion_interna": relacion_interna,
                    "predecesoras_internas": predecesoras_internas,
                    "num_equipos": num_equipos,
                    "produccion_diaria_eur": produccion_diaria_eur,
                    "duracion_fija_dias": duracion_fija_dias,
                    "limpiar_duracion_fija": limpiar_duracion_fija,
                    "notas_usuario": notas_usuario,
                    "origen_codigo_elemento": origen_codigo_elemento,
                    "destino_codigo_elemento": destino_codigo_elemento,
                    "codigos_partidas": codigos_partidas,
                    "ordenes_partidas": ordenes_partidas,
                    "factor": factor,
                    "factor_division": factor_division,
                    "vinculo_division": vinculo_division,
                    "capitulo_padre_wbs": capitulo_padre_wbs,
                    "extraer_de_existentes": extraer_de_existentes,
                    "rendimientos_por_partida": rendimientos_por_partida,
                    "equipos_por_partida": equipos_por_partida,
                    "plazo_objetivo_meses": plazo_objetivo_meses,
                    "modo_red": modo_red,
                    "aplicar_criterio_ingenieril": aplicar_criterio_ingenieril,
                    "dias_curado_hormigon": dias_curado_hormigon,
                    "factor_climatico_pct": factor_climatico_pct,
                    "turnos_por_dia": turnos_por_dia,
                    "regenerar_red": regenerar_red,
                }
                ops_list = [{k: v for k, v in single_op.items() if v is not None}]
            else:
                return {
                    "status": "error",
                    "error_code": "invalid_proposal_edit",
                    "message": "Debes indicar 'accion' o la lista 'operaciones'.",
                }

            # Caso especial: deshacer
            if len(ops_list) == 1 and str(ops_list[0].get("accion") or "").strip().lower() == "deshacer":
                stack = self._undo_stacks.get(pid) or []
                if not stack:
                    return {
                        "status": "error",
                        "error_code": "nothing_to_undo",
                        "message": f"No hay cambios previos para deshacer en {pid}.",
                    }
                snap = stack.pop()
                same_plan_inputs = (
                    snap.get("config") == prop.get("config")
                    and snap.get("elementos_spec") == prop.get("elementos_spec")
                    and snap.get("banco_empresa_snapshot", prop.get("banco_empresa_snapshot")) == prop.get("banco_empresa_snapshot")
                    and prop.get("plan") is not None
                )
                snap_bank = (
                    snap["banco_empresa_snapshot"]
                    if "banco_empresa_snapshot" in snap
                    else prop.get("banco_empresa_snapshot")
                )
                if same_plan_inputs:
                    new_plan = prop["plan"]
                else:
                    try:
                        new_plan = self._run_condensation(
                            cfg=snap["config"],
                            excel_engine=excel_engine,
                            elementos_spec=snap["elementos_spec"],
                            conservar_alcance_origen=True,
                            banco_empresa=snap_bank,
                        )
                    except Exception as exc:
                        stack.append(snap)
                        return {"status": "error", "error_code": "cbs_condensation_error", "message": str(exc)}
                    if new_plan.get("status") != "ok":
                        stack.append(snap)
                        err_out = dict(new_plan)
                        err_out.setdefault("message", err_out.get("mensaje", "Error deshaciendo cambio."))
                        return err_out
                    _inject_user_notes_into_wbs(new_plan.get("nodos_wbs") or [], snap["elementos_spec"])

                prop["config"] = snap["config"]
                prop["elementos_spec"] = snap["elementos_spec"]
                if "recursos_config" in snap:
                    prop["recursos_config"] = copy.deepcopy(snap["recursos_config"])
                if "banco_empresa_snapshot" in snap:
                    prop["banco_empresa_snapshot"] = copy.deepcopy(snap["banco_empresa_snapshot"])
                if "riesgo_config" in snap:
                    prop["riesgo_config"] = copy.deepcopy(snap["riesgo_config"])
                prop["ultima_simulacion_riesgo"] = None
                prop["ultima_nivelacion_rcpsp"] = None
                prop["plan"] = new_plan
                prop["version"] = int(prop.get("version", 1)) + 1
                prop["actualizado_en"] = _utc_now_iso()
                hist = list(prop.get("historial_cambios") or [])
                hist.append(
                    {
                        "version": prop["version"],
                        "timestamp": prop["actualizado_en"],
                        "resumen": "Deshacer último cambio aplicado.",
                    }
                )
                prop["historial_cambios"] = hist[-_MAX_HISTORY_ENTRIES:]
                self._persist(prop)
                summary = self.build_proposal_summary(prop, limite_elementos=40)
                summary["cambio_aplicado"] = {
                    "operaciones": ["Deshacer último cambio"],
                    "antes": antes_metrics,
                    "despues": {
                        "version": prop["version"],
                        "total_elementos_ejecucion": new_plan.get("total_elementos_ejecucion"),
                        "bac_total_con_ci": new_plan.get("bac_total_con_ci"),
                        "cobertura_presupuestaria_pct": new_plan.get("cobertura_presupuestaria_pct"),
                        "duracion_estimada_red_dias": new_plan.get("duracion_estimada_red_dias"),
                    },
                }
                return summary

            prev_snapshot = {
                "config": copy.deepcopy(prop["config"]),
                "elementos_spec": copy.deepcopy(prop["elementos_spec"]),
                "recursos_config": copy.deepcopy(
                    prop.get("recursos_config") or default_recursos_config()
                ),
                "banco_empresa_snapshot": copy.deepcopy(prop.get("banco_empresa_snapshot")),
                "riesgo_config": copy.deepcopy(
                    prop.get("riesgo_config") or default_riesgo_config()
                ),
            }
            cand_cfg = copy.deepcopy(prop["config"])
            cand_specs = copy.deepcopy(prop["elementos_spec"])
            descriptions: list[str] = []
            try:
                for op in ops_list:
                    desc, _regen = self._apply_single_op(op, cand_specs, cand_cfg, prop)
                    descriptions.append(desc)
            except ValueError as exc:
                return {
                    "status": "error",
                    "error_code": "invalid_proposal_edit",
                    "message": str(exc),
                }

            # Recalcular determinísticamente preservando alcance origen completo
            try:
                new_plan = self._run_condensation(
                    cfg=cand_cfg,
                    excel_engine=excel_engine,
                    elementos_spec=cand_specs,
                    conservar_alcance_origen=True,
                    banco_empresa=prop.get("banco_empresa_snapshot"),
                )
            except Exception as exc:
                return {
                    "status": "error",
                    "error_code": "cbs_condensation_error",
                    "message": str(exc),
                }

            if new_plan.get("status") != "ok":
                # Rollback automático: prop permanece intacto
                err_out = dict(new_plan)
                err_out.setdefault("error_code", "cbs_condensation_error")
                err_out.setdefault(
                    "message",
                    err_out.get("mensaje", "La edición no superó la validación determinista."),
                )
                return err_out

            # Sincronizar predecesoras generadas si se regeneró la red
            if any(bool(op.get("regenerar_red")) for op in ops_list):
                plan_preds_by_code = {
                    str(e.get("codigo_elemento")): list(e.get("predecesoras_internas") or [])
                    for e in (new_plan.get("elementos") or [])
                }
                for sp_x in cand_specs:
                    sp_x["predecesoras_internas"] = plan_preds_by_code.get(
                        str(sp_x.get("codigo_elemento")), []
                    )

            _inject_user_notes_into_wbs(new_plan.get("nodos_wbs") or [], cand_specs)

            stack = self._undo_stacks.setdefault(pid, [])
            stack.append(prev_snapshot)
            if len(stack) > _MAX_UNDO_DEPTH:
                del stack[0 : len(stack) - _MAX_UNDO_DEPTH]

            prop["config"] = cand_cfg
            prop["elementos_spec"] = cand_specs
            prop["plan"] = new_plan
            prop["ultima_simulacion_riesgo"] = None
            prop["ultima_nivelacion_rcpsp"] = None
            prop["version"] = int(prop.get("version", 1)) + 1
            prop["actualizado_en"] = _utc_now_iso()
            hist = list(prop.get("historial_cambios") or [])
            hist.append(
                {
                    "version": prop["version"],
                    "timestamp": prop["actualizado_en"],
                    "resumen": " | ".join(descriptions),
                }
            )
            prop["historial_cambios"] = hist[-_MAX_HISTORY_ENTRIES:]
            self._persist(prop)

            despues_metrics = {
                "version": prop["version"],
                "total_elementos_ejecucion": new_plan.get("total_elementos_ejecucion"),
                "bac_total_con_ci": new_plan.get("bac_total_con_ci"),
                "cobertura_presupuestaria_pct": new_plan.get("cobertura_presupuestaria_pct"),
                "duracion_estimada_red_dias": new_plan.get("duracion_estimada_red_dias"),
            }
            summary = self.build_proposal_summary(prop, limite_elementos=40)
            summary["cambio_aplicado"] = {
                "operaciones": descriptions,
                "antes": antes_metrics,
                "despues": despues_metrics,
                "delta_elementos": int(despues_metrics["total_elementos_ejecucion"] or 0)
                - int(antes_metrics["total_elementos_ejecucion"] or 0),
                "delta_bac_eur": round(
                    float(despues_metrics["bac_total_con_ci"] or 0.0)
                    - float(antes_metrics["bac_total_con_ci"] or 0.0),
                    2,
                ),
                "delta_duracion_dias": round(
                    float(despues_metrics["duracion_estimada_red_dias"] or 0.0)
                    - float(antes_metrics["duracion_estimada_red_dias"] or 0.0),
                    2,
                ),
            }
            return summary

    def _validate_ops_on_prop(
        self,
        prop: dict[str, Any],
        operaciones: list[dict[str, Any]],
    ) -> tuple[bool, list[str], str]:
        """Valida en seco un lote de operaciones sobre una copia de la propuesta."""
        if not isinstance(operaciones, list) or not operaciones:
            return False, [], "La lista de operaciones debe ser no vacía."
        cand_cfg = copy.deepcopy(prop.get("config") or {})
        cand_specs = copy.deepcopy(prop.get("elementos_spec") or [])
        descriptions: list[str] = []
        for idx, raw_op in enumerate(operaciones):
            if not isinstance(raw_op, dict):
                return False, [], f"Operación #{idx + 1} inválida (no es un objeto)."
            accion = str(raw_op.get("accion") or "").strip().lower()
            if not accion:
                return False, [], f"Operación #{idx + 1} sin campo 'accion'."
            if accion == "deshacer":
                return False, [], "No se permite sugerir 'deshacer'."
            try:
                desc, _regen = self._apply_single_op(raw_op, cand_specs, cand_cfg, prop)
                descriptions.append(desc)
            except Exception as exc:
                return False, [], str(exc)

        if not cand_specs:
            return False, [], "Las operaciones dejarían la propuesta sin Elementos de Ejecución."

        # Verificar que las predecesoras modificadas existan entre los elementos resultantes
        valid_codes_low = {
            str(sp.get("codigo_elemento") or "").strip().lower() for sp in cand_specs
        }
        for raw_op in operaciones:
            if str(raw_op.get("accion") or "").strip().lower() in ("renombrar", "modificar_elemento"):
                preds = raw_op.get("predecesoras_internas")
                if isinstance(preds, list):
                    for p_raw in preds:
                        t_code, _suf = _parse_pred_token(str(p_raw))
                        if t_code and t_code.lower() not in valid_codes_low:
                            return (
                                False,
                                [],
                                f"La predecesora sugerida {t_code!r} no existe en la propuesta.",
                            )

        # Verificar que no haya sobreasignación > 100% si no está permitida
        if not bool(cand_cfg.get("permitir_exceso_medicion", False)):
            factor_by_key: dict[tuple[Any, ...], float] = {}
            for sp in cand_specs:
                for asig in sp.get("asignaciones_partidas") or []:
                    k = _asig_key(asig)
                    factor_by_key[k] = factor_by_key.get(k, 0.0) + float(
                        asig.get("factor", 1.0)
                    )
            for k, total_fac in factor_by_key.items():
                if total_fac > 1.0005:
                    return (
                        False,
                        [],
                        f"Sobreasignación presupuestaria detectada ({total_fac * 100:.1f}%) en {k}.",
                    )

        return True, descriptions, ""

    def validate_suggested_operations(
        self,
        propuesta_id: str | None,
        operaciones: list[dict[str, Any]],
    ) -> tuple[bool, str]:
        """Valida si una lista de operaciones sugeridas es aplicable sin error."""
        with self._lock:
            prop = self._get_proposal(propuesta_id)
            if prop is None:
                return False, "Propuesta no encontrada."
            ok, _descs, reason = self._validate_ops_on_prop(prop, operaciones)
            return ok, reason

    def _build_audit_tasks_from_proposal(
        self,
        prop: dict[str, Any],
    ) -> tuple[list[AuditTask], dict[str, dict[str, Any]]]:
        """Proyecta ``nodos_wbs`` a ``AuditTask`` con pase CPM hacia delante y hacia atrás."""
        plan = prop.get("plan") or {}
        cfg = prop.get("config") or {}
        nodos_wbs = plan.get("nodos_wbs") or []
        elementos = plan.get("elementos") or []
        el_by_code = {str(e.get("codigo_elemento") or ""): e for e in elementos}

        default_type_en = str(cfg.get("tipo_vinculo_en") or "FS").upper()
        if default_type_en not in ("FS", "SS", "FF", "SF"):
            default_type_en = "FS"
        default_lag = float(cfg.get("retardo_dias") or 0.0)
        seq_link = bool(cfg.get("vincular_elementos_secuencialmente", True)) and (
            str(cfg.get("modo_red") or "constructiva").lower() != "ninguna"
        )

        id_by_code: dict[str, int] = {}
        node_by_id: dict[int, dict[str, Any]] = {}
        leaf_ids: list[int] = []
        normal_ids: list[int] = []
        for idx, node in enumerate(nodos_wbs, start=1):
            code = str(node.get("code") or f"N-{idx}")
            id_by_code[code] = idx
            node_by_id[idx] = node
            ttype = str(node.get("task_type") or "normal").lower()
            if ttype != "resumen":
                leaf_ids.append(idx)
                if ttype == "normal":
                    normal_ids.append(idx)

        leaf_id_set = set(leaf_ids)
        has_explicit_normal_preds = any(
            bool(node_by_id[nid].get("predecessor_codes")) for nid in normal_ids
        )

        pred_edges: dict[int, list[tuple[int, str, float]]] = {nid: [] for nid in leaf_ids}
        succ_edges: dict[int, list[tuple[int, str, float]]] = {nid: [] for nid in leaf_ids}

        for nid in leaf_ids:
            node = node_by_id[nid]
            for raw_p in node.get("predecessor_codes") or []:
                t_code, ltype, lag = parse_wbs_predecessor_spec(
                    str(raw_p),
                    known_codes=id_by_code,
                    default_type_en=default_type_en,  # type: ignore[arg-type]
                    default_lag_days=default_lag,
                )
                pid = id_by_code.get(t_code)
                if pid is not None and pid != nid and pid in leaf_id_set:
                    edge = (pid, ltype, float(lag))
                    if edge not in pred_edges[nid]:
                        pred_edges[nid].append(edge)
                        succ_edges[pid].append((nid, ltype, float(lag)))

        if not has_explicit_normal_preds and seq_link and len(normal_ids) > 1:
            for prev_id, curr_id in zip(normal_ids, normal_ids[1:]):
                edge = (prev_id, default_type_en, default_lag)
                if edge not in pred_edges[curr_id]:
                    pred_edges[curr_id].append(edge)
                    succ_edges[prev_id].append((curr_id, default_type_en, default_lag))

        # Si hay hito de cierre sin predecesoras explícitas y sí red secuencial, enlazar sumideros
        for nid in leaf_ids:
            node = node_by_id[nid]
            if str(node.get("task_type") or "").lower() == "hito" and not pred_edges[nid] and seq_link:
                sinks = [
                    x for x in normal_ids if not any(s in leaf_id_set for s, _, _ in succ_edges[x])
                ]
                if not sinks and normal_ids:
                    sinks = [normal_ids[-1]]
                for sk in sinks:
                    if sk != nid:
                        pred_edges[nid].append((sk, "FS", 0.0))
                        succ_edges[sk].append((nid, "FS", 0.0))

        # Pase CPM hacia delante (tolerante a ciclos)
        dur_by_id = {
            nid: max(0.0, float(node_by_id[nid].get("duration_days") or 0.0))
            for nid in leaf_ids
        }
        es_map: dict[int, float] = {}
        ef_map: dict[int, float] = {}
        topo_order: list[int] = []
        remaining = list(leaf_ids)
        guard = len(remaining) * 2 + 5
        while remaining and guard > 0:
            guard -= 1
            progressed = False
            next_rem: list[int] = []
            for nid in remaining:
                edges = pred_edges[nid]
                if all(pid in ef_map for pid, _, _ in edges):
                    if not edges:
                        es = 0.0
                    else:
                        cands: list[float] = []
                        for pid, ltype, lag in edges:
                            if ltype == "FS":
                                cands.append(ef_map[pid] + lag)
                            elif ltype == "SS":
                                cands.append(es_map[pid] + lag)
                            elif ltype == "FF":
                                cands.append(ef_map[pid] + lag - dur_by_id[nid])
                            else:
                                cands.append(es_map[pid] + lag - dur_by_id[nid])
                        es = max(0.0, max(cands))
                    es_map[nid] = es
                    ef_map[nid] = es + dur_by_id[nid]
                    topo_order.append(nid)
                    progressed = True
                else:
                    next_rem.append(nid)
            remaining = next_rem
            if not progressed:
                break
        for nid in remaining:
            es_map[nid] = 0.0
            ef_map[nid] = dur_by_id[nid]
            topo_order.append(nid)

        t_end = max(ef_map.values(), default=0.0)
        lf_map: dict[int, float] = {nid: t_end for nid in leaf_ids}
        ls_map: dict[int, float] = {nid: t_end - dur_by_id[nid] for nid in leaf_ids}
        for nid in reversed(topo_order):
            dur_u = dur_by_id[nid]
            succs = succ_edges[nid]
            if succs:
                cand_lfs: list[float] = []
                for sid, ltype, lag in succs:
                    if ltype == "FS":
                        cand_lfs.append(ls_map[sid] - lag)
                    elif ltype == "SS":
                        cand_lfs.append((ls_map[sid] - lag) + dur_u)
                    elif ltype == "FF":
                        cand_lfs.append(lf_map[sid] - lag)
                    else:
                        cand_lfs.append((lf_map[sid] - lag) + dur_u)
                lf_map[nid] = min(t_end, min(cand_lfs))
            else:
                lf_map[nid] = t_end
            ls_map[nid] = lf_map[nid] - dur_u

        dm = max(1.0, float(cfg.get("dias_laborables_mes") or 22.0))
        scale = 30.4 / dm
        base_dt = date(2027, 1, 11)
        tasks: list[AuditTask] = []
        cpm_by_code: dict[str, dict[str, Any]] = {}

        for idx, node in enumerate(nodos_wbs, start=1):
            code = str(node.get("code") or f"N-{idx}")
            ttype = str(node.get("task_type") or "normal").lower()
            is_summary = ttype == "resumen"
            is_milestone = ttype == "hito"
            outline_level = int(node.get("relative_level") or 0) + 1
            dur_val = float(node.get("duration_days") or 0.0)
            cost_val = float(node.get("cost") or 0.0)
            notes_val = str(node.get("notes") or "")

            if is_summary:
                tasks.append(
                    AuditTask(
                        task_id=idx,
                        name=str(node.get("name") or code),
                        wbs=code,
                        outline_level=outline_level,
                        is_summary=True,
                        is_milestone=False,
                        duration_days=0.0,
                        cost=cost_val,
                        notes=notes_val,
                    )
                )
                continue

            es_u = es_map.get(idx, 0.0)
            ef_u = ef_map.get(idx, dur_val)
            slack = round(ls_map.get(idx, es_u) - es_u, 2)
            critical = abs(slack) <= 0.01
            start_dt = base_dt + timedelta(days=int(round(es_u * scale)))
            if is_milestone:
                finish_dt = start_dt
            else:
                span_cal = max(1, int(round(max(dur_val, 0.5) * scale)))
                finish_dt = start_dt + timedelta(days=max(0, span_cal - 1))

            pred_tokens: list[str] = []
            for pid, ltype, lag in pred_edges.get(idx, []):
                if abs(lag) < 1e-6:
                    pred_tokens.append(f"{pid}{ltype}")
                else:
                    pred_tokens.append(f"{pid}{ltype}{lag:+g}d")

            tasks.append(
                AuditTask(
                    task_id=idx,
                    name=str(node.get("name") or code),
                    wbs=code,
                    outline_level=outline_level,
                    is_summary=False,
                    is_milestone=is_milestone,
                    duration_days=dur_val,
                    cost=cost_val,
                    start=start_dt.isoformat(),
                    finish=finish_dt.isoformat(),
                    predecessors=",".join(pred_tokens),
                    critical_flag=critical,
                    total_slack_days=slack,
                    notes=notes_val,
                )
            )
            if not is_milestone and code in el_by_code:
                cpm_by_code[code] = {
                    "es_dias": round(es_u, 2),
                    "ef_dias": round(ef_u, 2),
                    "holgura_total_dias": slack,
                    "critica": critical,
                    "inicio_estimado": start_dt.isoformat(),
                    "fin_estimado": finish_dt.isoformat(),
                }

        return tasks, cpm_by_code

    def _generate_deterministic_suggestions(
        self,
        prop: dict[str, Any],
        report: Any,
        unassigned: list[dict[str, Any]],
        d_max: float,
    ) -> list[dict[str, Any]]:
        plan = prop.get("plan") or {}
        cfg = prop.get("config") or {}
        specs = prop.get("elementos_spec") or []
        spec_by_code = {str(s.get("codigo_elemento") or ""): s for s in specs}
        elementos = plan.get("elementos") or []
        bac_total = float(plan.get("bac_total_con_ci") or 0.0)
        dias_curado = max(1, int(round(float(cfg.get("dias_curado_hormigon") or 7.0))))

        raw_candidates: list[dict[str, Any]] = []
        seq_id = 0

        def _next_sug_id(prefix: str) -> str:
            nonlocal seq_id
            seq_id += 1
            return f"{prefix}-{seq_id:02d}"

        # 1. Recuperar partidas sin asignar
        if unassigned:
            ordenes = [int(u["orden"]) for u in unassigned if u.get("orden") is not None]
            codigos = [
                str(u["codigo"])
                for u in unassigned
                if u.get("orden") is None and u.get("codigo")
            ]
            pend_cost = round(sum(float(u.get("coste_pendiente_con_ci") or 0.0) for u in unassigned), 2)
            unassigned_caps = {
                str(u.get("capitulo_origen") or "").strip()
                for u in unassigned
                if u.get("capitulo_origen")
            }
            dest_code: str | None = None
            if len(unassigned_caps) == 1:
                only_cap = next(iter(unassigned_caps))
                match_sp = next(
                    (
                        s
                        for s in specs
                        if str(s.get("capitulo_origen_wbs") or "").strip() == only_cap
                        or str(s.get("capitulo_padre_wbs") or "").strip() == only_cap
                    ),
                    None,
                )
                if match_sp is not None:
                    dest_code = str(match_sp["codigo_elemento"])

            if dest_code:
                op: dict[str, Any] = {
                    "accion": "mover_partidas",
                    "destino_codigo_elemento": dest_code,
                }
                if ordenes:
                    op["ordenes_partidas"] = ordenes
                else:
                    op["codigos_partidas"] = codigos
                raw_candidates.append(
                    {
                        "id": _next_sug_id("DET-COB"),
                        "origen": "motor_determinista",
                        "severidad": "alta",
                        "categoria": "cobertura",
                        "titulo": f"Reasignar {len(unassigned)} partida(s) pendiente(s) a {dest_code}",
                        "motivo": (
                            f"Quedan {len(unassigned)} partida(s) sin asignar ({pend_cost:,.2f} EUR c/CI). "
                            f"Todas pertenecen al mismo capítulo que {dest_code}."
                        ),
                        "impacto_estimado": "Restaura cobertura presupuestaria al 100%.",
                        "codigos_afectados": [dest_code],
                        "operaciones": [op],
                    }
                )
            elif ordenes or codigos:
                op_create: dict[str, Any] = {
                    "accion": "crear_elemento",
                    "nuevo_nombre": "Partidas pendientes recuperadas",
                    "extraer_de_existentes": False,
                }
                if ordenes:
                    op_create["ordenes_partidas"] = ordenes
                else:
                    op_create["codigos_partidas"] = codigos
                raw_candidates.append(
                    {
                        "id": _next_sug_id("DET-COB"),
                        "origen": "motor_determinista",
                        "severidad": "alta",
                        "categoria": "cobertura",
                        "titulo": f"Agrupar {len(unassigned)} partida(s) pendiente(s) en un nuevo EE",
                        "motivo": (
                            f"Hay {len(unassigned)} partida(s) sin asignar ({pend_cost:,.2f} EUR c/CI) "
                            "tras ediciones previas o eliminaciones."
                        ),
                        "impacto_estimado": "Restaura cobertura presupuestaria al 100%.",
                        "codigos_afectados": [],
                        "operaciones": [op_create],
                    }
                )

        # 2. Duración elevada (> d_max, excluye LOE y duración fija)
        split_suggested: set[str] = set()
        long_els = sorted(
            [
                e
                for e in elementos
                if float(e.get("duracion_dias") or 0.0) > d_max
                and not _is_loe_name(str(e.get("nombre_tarea") or ""))
            ],
            key=lambda x: float(x.get("duracion_dias") or 0.0),
            reverse=True,
        )
        for el in long_els[:4]:
            code = str(el.get("codigo_elemento") or "")
            sp = spec_by_code.get(code) or {}
            if sp.get("duracion_fija_dias") is not None:
                continue
            dets = el.get("partidas_detalle") or []
            gov_code = el.get("partida_conductora_codigo")
            gov_det = next((d for d in dets if d.get("codigo") == gov_code), None)
            if gov_det and str(gov_det.get("modo_duracion_componente") or "").startswith("loe_hamaca"):
                continue
            dur = float(el.get("duracion_dias") or 0.0)
            cur_eq = max(
                float(sp.get("num_equipos") or 0.0),
                float((gov_det or {}).get("num_equipos") or 1.0),
            )
            if cur_eq < 4.0:
                target_eq = min(
                    6,
                    max(int(math.ceil(cur_eq)) + 1, int(math.ceil((dur * cur_eq) / max(1.0, d_max)))),
                )
                est_dur = round((dur * cur_eq) / target_eq, 1)
                raw_candidates.append(
                    {
                        "id": _next_sug_id("DET-DUR"),
                        "origen": "motor_determinista",
                        "severidad": "media",
                        "categoria": "duracion",
                        "titulo": f"Reforzar cuadrillas en {code} ({cur_eq:g} → {target_eq})",
                        "motivo": (
                            f"{code} dura {dur:g} d (> {d_max:g} d umbral DCMA-08). "
                            f"Subir a {target_eq} cuadrilla(s) reduce el tajo sin fragmentar la EDT."
                        ),
                        "impacto_estimado": f"Duración estimada {dur:g} d → ~{est_dur:g} d.",
                        "codigos_afectados": [code],
                        "operaciones": [
                            {
                                "accion": "modificar_elemento",
                                "codigo_elemento": code,
                                "num_equipos": float(target_eq),
                            }
                        ],
                    }
                )
            else:
                split_suggested.add(code)
                raw_candidates.append(
                    {
                        "id": _next_sug_id("DET-DIV"),
                        "origen": "motor_determinista",
                        "severidad": "media",
                        "categoria": "duracion",
                        "titulo": f"Dividir {code} en 2 frentes solapados (CC)",
                        "motivo": (
                            f"{code} dura {dur:g} d (> {d_max:g} d) ya con {cur_eq:g} cuadrilla(s)."
                        ),
                        "impacto_estimado": "Mejora el control de avance y reduce el tamaño de tajo (~50%).",
                        "codigos_afectados": [code],
                        "operaciones": [
                            {
                                "accion": "dividir",
                                "codigo_elemento": code,
                                "factor_division": 0.5,
                                "vinculo_division": "CC",
                                "nuevo_nombre": f"{el.get('nombre_tarea') or code} (Frente 2)",
                            }
                        ],
                    }
                )

        # 3. Concentración excesiva de coste (>15% BAC y >=2 partidas)
        if len(elementos) >= 4 and bac_total > 0:
            conc_els = sorted(
                [
                    e
                    for e in elementos
                    if str(e.get("codigo_elemento") or "") not in split_suggested
                    and float(e.get("bac_coste_con_ci") or 0.0) > 0.15 * bac_total
                    and int(e.get("num_partidas_condensadas") or 0) >= 2
                ],
                key=lambda x: float(x.get("bac_coste_con_ci") or 0.0),
                reverse=True,
            )
            for el in conc_els[:2]:
                code = str(el.get("codigo_elemento") or "")
                bac = float(el.get("bac_coste_con_ci") or 0.0)
                pct = round(100.0 * bac / bac_total, 1)
                split_suggested.add(code)
                raw_candidates.append(
                    {
                        "id": _next_sug_id("DET-BAC"),
                        "origen": "motor_determinista",
                        "severidad": "media",
                        "categoria": "coste",
                        "titulo": f"Dividir {code} ({pct}% del BAC total)",
                        "motivo": (
                            f"{code} concentra {bac:,.2f} EUR ({pct}% del presupuesto) en "
                            f"{el.get('num_partidas_condensadas')} partidas."
                        ),
                        "impacto_estimado": "Reduce el peso por tarea a la mitad para certificaciones y EVM.",
                        "codigos_afectados": [code],
                        "operaciones": [
                            {
                                "accion": "dividir",
                                "codigo_elemento": code,
                                "factor_division": 0.5,
                                "vinculo_division": "CC",
                                "nuevo_nombre": f"{el.get('nombre_tarea') or code} (Parte 2)",
                            }
                        ],
                    }
                )

        # 4. Curado de hormigón sin lag
        el_by_code = {str(e.get("codigo_elemento") or ""): e for e in elementos}
        for el in elementos:
            s_code = str(el.get("codigo_elemento") or "")
            s_name_n = _norm_txt(el.get("nombre_tarea"))
            if not any(k in s_name_n for k in ("tablero", "descimbr", "carga", "pretens")):
                continue
            sp = spec_by_code.get(s_code)
            if not sp:
                continue
            cur_preds = list(sp.get("predecesoras_internas") or [])
            updated_preds: list[str] = []
            changed_pair: str | None = None
            for p_raw in cur_preds:
                p_code, p_suf = _parse_pred_token(p_raw)
                p_el = el_by_code.get(p_code)
                if p_el is not None:
                    p_name_n = _norm_txt(p_el.get("nombre_tarea"))
                    p_dur = float(p_el.get("duracion_dias") or 0.0)
                    _tc, ltype, lag = parse_wbs_predecessor_spec(
                        str(p_raw), known_codes=el_by_code, default_type_en="FS", default_lag_days=0.0
                    )
                    if "hormig" in p_name_n and p_dur < 7.0 and ltype == "FS" and lag <= 0.0:
                        updated_preds.append(f"{p_code}:FC+{dias_curado}d")
                        changed_pair = f"{p_code} → {s_code}"
                        continue
                updated_preds.append(p_raw)
            if changed_pair:
                raw_candidates.append(
                    {
                        "id": _next_sug_id("DET-CUR"),
                        "origen": "motor_determinista",
                        "severidad": "media",
                        "categoria": "ingenieria",
                        "titulo": f"Añadir curado FC+{dias_curado}d entre {changed_pair}",
                        "motivo": (
                            f"El hormigón precedente dura menos de 7 días y enlaza FC+0d con {s_code}."
                        ),
                        "impacto_estimado": f"Garantiza {dias_curado} días mínimos de curado antes de carga/descimbrado.",
                        "codigos_afectados": [s_code],
                        "operaciones": [
                            {
                                "accion": "modificar_elemento",
                                "codigo_elemento": s_code,
                                "predecesoras_internas": updated_preds,
                            }
                        ],
                    }
                )

        # 5. Micro-elementos agrupables dentro del mismo capítulo
        if len(elementos) >= 6 and bac_total > 0:
            micro_by_cap: dict[str, list[dict[str, Any]]] = {}
            for el in elementos:
                dur = float(el.get("duracion_dias") or 0.0)
                bac = float(el.get("bac_coste_con_ci") or 0.0)
                cap_k = str(el.get("capitulo_origen_wbs") or el.get("capitulo_padre_wbs") or "").strip()
                if (
                    cap_k
                    and dur <= 1.5
                    and bac <= 0.015 * bac_total
                    and not _is_loe_name(str(el.get("nombre_tarea") or ""))
                ):
                    micro_by_cap.setdefault(cap_k, []).append(el)
            for cap_k, group in sorted(micro_by_cap.items()):
                if len(group) < 2:
                    continue
                if len(raw_candidates) >= 12:
                    break
                batch = group[:4]
                codes_merge = [str(e["codigo_elemento"]) for e in batch]
                raw_candidates.append(
                    {
                        "id": _next_sug_id("DET-FUS"),
                        "origen": "motor_determinista",
                        "severidad": "baja",
                        "categoria": "simplificacion",
                        "titulo": f"Fusionar {len(batch)} micro-EEs del capítulo {cap_k}",
                        "motivo": (
                            f"Los elementos {', '.join(codes_merge)} duran <= 1.5 d y suman < 1.5% del BAC cada uno."
                        ),
                        "impacto_estimado": f"Reduce {len(batch) - 1} línea(s) de ruido en el Gantt.",
                        "codigos_afectados": codes_merge,
                        "operaciones": [
                            {
                                "accion": "fusionar",
                                "codigos_elementos": codes_merge,
                                "nuevo_nombre": f"[{cap_k}] Trabajos menores agrupados",
                            }
                        ],
                    }
                )

        # 6. Finales abiertos (DCMA-01a / DCMA-01b)
        open_ends = [
            ind
            for ind in report.indicadores_dcma
            if ind.id in ("DCMA-01a", "DCMA-01b") and not ind.cumple
        ]
        if open_ends:
            modo_red = str(cfg.get("modo_red") or "constructiva")
            if modo_red == "ninguna":
                modo_red = "constructiva"
            raw_candidates.append(
                {
                    "id": _next_sug_id("DET-RED"),
                    "origen": "motor_determinista",
                    "severidad": "alta",
                    "categoria": "logica_red",
                    "titulo": f"Regenerar red de precedencias ({modo_red})",
                    "motivo": (
                        "Se detectaron tareas hoja sin predecesora o sucesora "
                        f"({', '.join(i.id for i in open_ends)} incumplidos)."
                    ),
                    "impacto_estimado": "Cierra extremos abiertos y recalcula ruta crítica CPM.",
                    "codigos_afectados": [],
                    "operaciones": [
                        {
                            "accion": "ajustar_parametros",
                            "modo_red": modo_red,
                            "regenerar_red": True,
                        }
                    ],
                }
            )

        # Filtrar en seco para garantizar 100% ejecutabilidad en 1 clic
        validated: list[dict[str, Any]] = []
        for cand in raw_candidates:
            ok, _descs, reason = self._validate_ops_on_prop(prop, cand["operaciones"])
            if ok:
                validated.append(cand)
            else:
                logger.debug("Sugerencia determinista descartada (%s): %s", cand["id"], reason)
        return validated

    def auditar_propuesta(
        self,
        *,
        propuesta_id: str | None = None,
        duracion_maxima_dias: float | None = None,
        holgura_maxima_dias: float = 44.0,
        simular_monte_carlo: bool = False,
        iteraciones_mc: int = 2000,
        perfil_incertidumbre: str | None = None,
        fecha_inicio_referencia: str | None = None,
    ) -> dict[str, Any]:
        """Ejecuta auditoría DCMA-14 + reglas constructivas + sugerencias 1 clic pre-volcado."""
        with self._lock:
            prop = self._get_proposal(propuesta_id)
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
            eff_dmax = float(
                duracion_maxima_dias
                if duracion_maxima_dias is not None
                else (cfg.get("duracion_maxima_tajo_dias") or 44.0)
            )
            tasks, cpm_by_code = self._build_audit_tasks_from_proposal(prop)
            report = build_schedule_quality_audit_report(
                project_name=str(plan.get("origen_identificador") or prop["propuesta_id"]),
                tasks=tasks,
                duracion_maxima_dias=eff_dmax,
                holgura_maxima_dias=float(holgura_maxima_dias),
                incluir_reglas_constructivas=True,
            )

            obs, unassigned = self._compute_diagnostics(prop)
            cobertura_pct = float(plan.get("cobertura_presupuestaria_pct") or 0.0)
            score = float(report.indice_calidad_global)
            hallazgos = [f.model_dump(mode="json") for f in report.hallazgos_ingenieriles]
            recomendaciones = list(report.recomendaciones_prioritarias)

            if unassigned and cobertura_pct < 99.9:
                pend_cost = round(
                    sum(float(u.get("coste_pendiente_con_ci") or 0.0) for u in unassigned), 2
                )
                hallazgos.insert(
                    0,
                    {
                        "codigo": "COBERTURA_PRESUPUESTARIA_INCOMPLETA",
                        "severidad": "alta",
                        "descripcion": (
                            f"Cobertura al {cobertura_pct:.2f}%: faltan {len(unassigned)} "
                            f"partida(s) por asignar ({pend_cost:,.2f} EUR c/CI)."
                        ),
                        "ejemplos": [
                            f"#{u['orden']} {u['codigo']}" if u.get("orden") else str(u.get("codigo"))
                            for u in unassigned[:10]
                        ],
                    },
                )
                penalty = min(25.0, round((100.0 - cobertura_pct) * 0.5, 1))
                score = round(max(0.0, score - penalty), 1)
                recomendaciones.insert(
                    0,
                    f"COBERTURA_PRESUPUESTARIA_INCOMPLETA: {len(unassigned)} partida(s) pendientes ({pend_cost:,.2f} EUR c/CI).",
                )

            sugerencias = self._generate_deterministic_suggestions(prop, report, unassigned, eff_dmax)
            critical_codes = [c for c, info in cpm_by_code.items() if info.get("critica")]
            sup = plan.get("supuestos_ingenieriles") or {}
            ratio_pico = sup.get("ratio_pico_promedio")
            if ratio_pico is None:
                ratio_pico = ((report.resumen_metricas or {}).get("flujo_caja") or {}).get(
                    "pico_sobre_promedio"
                )

            audit_out: dict[str, Any] = {
                "status": "ok",
                "propuesta_id": prop["propuesta_id"],
                "version": prop.get("version", 1),
                "origen_identificador": plan.get("origen_identificador"),
                "indice_calidad_global": score,
                "calificacion": _grade(score),
                "duracion_estimada_red_dias": plan.get("duracion_estimada_red_dias"),
                "total_elementos_ejecucion": plan.get("total_elementos_ejecucion"),
                "bac_total_con_ci": plan.get("bac_total_con_ci"),
                "cobertura_presupuestaria_pct": cobertura_pct,
                "partidas_sin_asignar_count": len(unassigned),
                "elementos_criticos_count": len(critical_codes),
                "elementos_criticos": critical_codes[:20],
                "ratio_pico_promedio": ratio_pico,
                "cpm_resumen": cpm_by_code,
                "resumen_metricas": report.resumen_metricas,
                "indicadores_dcma": [i.model_dump(mode="json") for i in report.indicadores_dcma],
                "hallazgos_ingenieriles": hallazgos,
                "observaciones_cuestionables": obs[:40],
                "recomendaciones_prioritarias": recomendaciones[:10],
                "sugerencias_aplicables": sugerencias,
                "puede_deshacer": bool(self._undo_stacks.get(prop["propuesta_id"])),
            }
            if simular_monte_carlo:
                mc_ov: dict[str, Any] = {"iteraciones": int(iteraciones_mc)}
                if perfil_incertidumbre:
                    mc_ov["perfil_incertidumbre"] = str(perfil_incertidumbre).strip().lower()
                eff_fi = (
                    str(fecha_inicio_referencia).strip()[:10]
                    if fecha_inicio_referencia
                    else str(prop.get("fecha_inicio_referencia") or "2027-01-11")
                )
                audit_out["simulacion_monte_carlo"] = simulate_proposal_monte_carlo(
                    prop,
                    config_override=mc_ov,
                    fecha_inicio=eff_fi,
                )
            return audit_out

    def _load_bc3_cached_if_applicable(self, prop: dict[str, Any]) -> BC3Document | None:
        ruta_bc3 = (prop.get("config") or {}).get("ruta_bc3")
        if not ruta_bc3:
            return None
        try:
            return self._load_bc3_cached(str(ruta_bc3))
        except Exception as exc:
            logger.warning("No se pudo recargar .bc3 para APU (%s): %s", ruta_bc3, exc)
            return None

    def planificar_recursos(
        self,
        *,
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
        regla_prioridad: str = "auto_optima",
        esquema_sgs: str = "auto",
        ajustar_cuadrillas_a_capacidad: bool = True,
        excluir_recursos_loe: bool = True,
        excel_engine: ExcelCalculationEngine | None = None,
    ) -> dict[str, Any]:
        """Consulta, configura tarifas/capacidades y resuelve sobreasignaciones de recursos (incluye RCPSP)."""
        clean_action = str(accion or "consultar").strip().lower()
        if clean_action not in (
            "consultar",
            "configurar",
            "ajustar_capacidad_al_pico",
            "nivelar_sobreasignaciones",
            "simular_rcpsp",
            "nivelar_rcpsp",
        ):
            return {
                "status": "error",
                "error_code": "invalid_resource_action",
                "message": (
                    f"Acción inválida: {accion!r}. Usa 'consultar', 'configurar', "
                    "'ajustar_capacidad_al_pico', 'nivelar_sobreasignaciones', "
                    "'simular_rcpsp' o 'nivelar_rcpsp'."
                ),
            }

        with self._lock:
            prop = self._get_proposal(propuesta_id)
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
            pid = prop["propuesta_id"]
            bc3_doc = self._load_bc3_cached_if_applicable(prop)
            _, cpm_by_code = self._build_audit_tasks_from_proposal(prop)

            if clean_action == "consultar":
                plan_out = build_proposal_resource_plan(
                    prop, bc3_doc=bc3_doc, cpm_by_code=cpm_by_code
                )
                plan_out["puede_deshacer"] = bool(self._undo_stacks.get(pid))
                return plan_out

            def _patch_rcfg(base_rcfg: dict[str, Any]) -> tuple[dict[str, Any] | None, list[str], dict[str, Any] | None]:
                if factor_tarifa is not None and float(factor_tarifa) <= 0.0:
                    return None, [], {
                        "status": "error",
                        "error_code": "invalid_rate_factor",
                        "message": "factor_tarifa debe ser > 0.",
                    }
                if modo_recursos is not None and str(modo_recursos).strip().lower() not in (
                    "auto",
                    "banco_cuadrillas",
                    "apu_bc3",
                ):
                    return None, [], {
                        "status": "error",
                        "error_code": "invalid_resource_mode",
                        "message": "modo_recursos debe ser 'auto', 'banco_cuadrillas' o 'apu_bc3'.",
                    }
                if modo_coste_recursos is not None and str(modo_coste_recursos).strip().lower() not in (
                    "conciliar_bac",
                    "solo_horas",
                    "coste_recursos",
                ):
                    return None, [], {
                        "status": "error",
                        "error_code": "invalid_cost_mode",
                        "message": "modo_coste_recursos debe ser 'conciliar_bac', 'solo_horas' o 'coste_recursos'.",
                    }
                new_rcfg = copy.deepcopy(base_rcfg or default_recursos_config())
                changes_l: list[str] = []
                if modo_recursos is not None:
                    new_rcfg["modo_recursos"] = str(modo_recursos).strip().lower()
                    changes_l.append(f"modo={new_rcfg['modo_recursos']}")
                if modo_coste_recursos is not None:
                    new_rcfg["modo_coste_recursos"] = str(modo_coste_recursos).strip().lower()
                    changes_l.append(f"coste={new_rcfg['modo_coste_recursos']}")
                if incluir_mano_obra is not None:
                    new_rcfg["incluir_mano_obra"] = bool(incluir_mano_obra)
                    changes_l.append(f"MO={new_rcfg['incluir_mano_obra']}")
                if incluir_maquinaria is not None:
                    new_rcfg["incluir_maquinaria"] = bool(incluir_maquinaria)
                    changes_l.append(f"MAQ={new_rcfg['incluir_maquinaria']}")
                if incluir_materiales_apu is not None:
                    new_rcfg["incluir_materiales_apu"] = bool(incluir_materiales_apu)
                    changes_l.append(f"MAT={new_rcfg['incluir_materiales_apu']}")
                if factor_tarifa is not None:
                    new_rcfg["factor_tarifa"] = round(float(factor_tarifa), 4)
                    changes_l.append(f"factor_tarifa={new_rcfg['factor_tarifa']}")
                if overrides_recursos:
                    cur_ov = dict(new_rcfg.get("overrides_recursos") or {})
                    ov_count = 0
                    for rk, raw_vals in overrides_recursos.items():
                        if not isinstance(raw_vals, dict):
                            continue
                        entry = dict(cur_ov.get(rk) or {})
                        for field_k in ("tarifa_estandar", "tarifa_horas_extra", "coste_por_uso"):
                            if field_k in raw_vals and raw_vals[field_k] is not None:
                                val = float(raw_vals[field_k])
                                if val < 0.0:
                                    return None, [], {
                                        "status": "error",
                                        "error_code": "invalid_rate_or_cost",
                                        "message": f"{field_k} para {rk!r} no puede ser negativo.",
                                    }
                                entry[field_k] = round(val, 4)
                        if "unidades_maximas" in raw_vals and raw_vals["unidades_maximas"] is not None:
                            val_u = float(raw_vals["unidades_maximas"])
                            if val_u <= 0.0:
                                return None, [], {
                                    "status": "error",
                                    "error_code": "invalid_max_units",
                                    "message": f"unidades_maximas para {rk!r} debe ser > 0.",
                                }
                            entry["unidades_maximas"] = round(val_u, 2)
                        if "activo" in raw_vals and raw_vals["activo"] is not None:
                            entry["activo"] = bool(raw_vals["activo"])
                        cur_ov[str(rk)] = entry
                        ov_count += 1
                    new_rcfg["overrides_recursos"] = cur_ov
                    if ov_count:
                        changes_l.append(f"overrides={ov_count}")
                return new_rcfg, changes_l, None

            if clean_action == "configurar":
                new_rcfg_opt, changes, err_dict = _patch_rcfg(
                    prop.get("recursos_config") or default_recursos_config()
                )
                if err_dict is not None or new_rcfg_opt is None:
                    return err_dict or {"status": "error", "message": "Configuración inválida."}
                new_rcfg = new_rcfg_opt

                prev_snapshot = {
                    "config": copy.deepcopy(prop["config"]),
                    "elementos_spec": copy.deepcopy(prop["elementos_spec"]),
                    "recursos_config": copy.deepcopy(
                        prop.get("recursos_config") or default_recursos_config()
                    ),
                    "banco_empresa_snapshot": copy.deepcopy(prop.get("banco_empresa_snapshot")),
                    "riesgo_config": copy.deepcopy(
                        prop.get("riesgo_config") or default_riesgo_config()
                    ),
                }
                stack = self._undo_stacks.setdefault(pid, [])
                stack.append(prev_snapshot)
                if len(stack) > _MAX_UNDO_DEPTH:
                    del stack[0 : len(stack) - _MAX_UNDO_DEPTH]

                prop["recursos_config"] = new_rcfg
                prop["ultima_simulacion_riesgo"] = None
                prop["ultima_nivelacion_rcpsp"] = None
                prop["version"] = int(prop.get("version", 1)) + 1
                prop["actualizado_en"] = _utc_now_iso()
                hist = list(prop.get("historial_cambios") or [])
                hist.append(
                    {
                        "version": prop["version"],
                        "timestamp": prop["actualizado_en"],
                        "resumen": "Recursos actualizados: " + (", ".join(changes) or "sin cambios"),
                    }
                )
                prop["historial_cambios"] = hist[-_MAX_HISTORY_ENTRIES:]
                self._persist(prop)

                plan_out = build_proposal_resource_plan(
                    prop, bc3_doc=bc3_doc, cpm_by_code=cpm_by_code
                )
                plan_out["puede_deshacer"] = bool(self._undo_stacks.get(pid))
                plan_out["cambio_aplicado"] = ", ".join(changes) or "Configuración de recursos guardada."
                return plan_out

            if clean_action == "ajustar_capacidad_al_pico":
                cur_plan = build_proposal_resource_plan(
                    prop, bc3_doc=bc3_doc, cpm_by_code=cpm_by_code
                )
                overs = cur_plan.get("sobreasignaciones") or []
                if not overs:
                    cur_plan["puede_deshacer"] = bool(self._undo_stacks.get(pid))
                    cur_plan["aviso"] = "No existen recursos sobreasignados actualmente."
                    return cur_plan

                prev_snapshot = {
                    "config": copy.deepcopy(prop["config"]),
                    "elementos_spec": copy.deepcopy(prop["elementos_spec"]),
                    "recursos_config": copy.deepcopy(
                        prop.get("recursos_config") or default_recursos_config()
                    ),
                    "banco_empresa_snapshot": copy.deepcopy(prop.get("banco_empresa_snapshot")),
                    "riesgo_config": copy.deepcopy(
                        prop.get("riesgo_config") or default_riesgo_config()
                    ),
                }
                stack = self._undo_stacks.setdefault(pid, [])
                stack.append(prev_snapshot)
                if len(stack) > _MAX_UNDO_DEPTH:
                    del stack[0 : len(stack) - _MAX_UNDO_DEPTH]

                new_rcfg = copy.deepcopy(prop.get("recursos_config") or default_recursos_config())
                cur_ov = dict(new_rcfg.get("overrides_recursos") or {})
                adjusted: list[str] = []
                for ov_item in overs:
                    rk = str(ov_item["res_key"])
                    peak_u = round(float(ov_item["pico_unidades"]), 2)
                    entry = dict(cur_ov.get(rk) or {})
                    entry["unidades_maximas"] = peak_u
                    cur_ov[rk] = entry
                    adjusted.append(f"{ov_item['nombre_recurso']} → {peak_u:g} ud")
                new_rcfg["overrides_recursos"] = cur_ov
                prop["recursos_config"] = new_rcfg
                prop["ultima_simulacion_riesgo"] = None
                prop["ultima_nivelacion_rcpsp"] = None
                prop["version"] = int(prop.get("version", 1)) + 1
                prop["actualizado_en"] = _utc_now_iso()
                hist = list(prop.get("historial_cambios") or [])
                hist.append(
                    {
                        "version": prop["version"],
                        "timestamp": prop["actualizado_en"],
                        "resumen": f"Capacidad ajustada al pico ({len(adjusted)} recurso(s)).",
                    }
                )
                prop["historial_cambios"] = hist[-_MAX_HISTORY_ENTRIES:]
                self._persist(prop)

                plan_out = build_proposal_resource_plan(
                    prop, bc3_doc=bc3_doc, cpm_by_code=cpm_by_code
                )
                plan_out["puede_deshacer"] = bool(self._undo_stacks.get(pid))
                plan_out["cambio_aplicado"] = "Capacidad máxima ajustada al pico: " + "; ".join(adjusted)
                return plan_out

            if clean_action in ("simular_rcpsp", "nivelar_rcpsp"):
                is_sim = clean_action == "simular_rcpsp"
                work_prop = copy.deepcopy(prop)
                patched_rcfg, rcfg_changes, err_dict = _patch_rcfg(
                    work_prop.get("recursos_config") or default_recursos_config()
                )
                if err_dict is not None or patched_rcfg is None:
                    return err_dict or {"status": "error", "message": "Configuración de recursos inválida."}
                work_prop["recursos_config"] = patched_rcfg

                _, cpm_0 = self._build_audit_tasks_from_proposal(work_prop)
                plan_0 = build_proposal_resource_plan(
                    work_prop, bc3_doc=bc3_doc, cpm_by_code=cpm_0
                )
                plazo_0 = float((work_prop.get("plan") or {}).get("duracion_estimada_red_dias") or 0.0)
                eff_start = str(work_prop.get("fecha_inicio_referencia") or "2027-01-11").strip()[:10]
                overs_0 = list(plan_0.get("sobreasignaciones") or [])

                if not overs_0:
                    if not is_sim and rcfg_changes:
                        prev_snapshot = {
                            "config": copy.deepcopy(prop["config"]),
                            "elementos_spec": copy.deepcopy(prop["elementos_spec"]),
                            "recursos_config": copy.deepcopy(
                                prop.get("recursos_config") or default_recursos_config()
                            ),
                            "banco_empresa_snapshot": copy.deepcopy(prop.get("banco_empresa_snapshot")),
                            "riesgo_config": copy.deepcopy(
                                prop.get("riesgo_config") or default_riesgo_config()
                            ),
                        }
                        stack = self._undo_stacks.setdefault(pid, [])
                        stack.append(prev_snapshot)
                        if len(stack) > _MAX_UNDO_DEPTH:
                            del stack[0 : len(stack) - _MAX_UNDO_DEPTH]
                        prop["recursos_config"] = work_prop["recursos_config"]
                        prop["ultima_simulacion_riesgo"] = None
                        prop["ultima_nivelacion_rcpsp"] = None
                        prop["version"] = int(prop.get("version", 1)) + 1
                        prop["actualizado_en"] = _utc_now_iso()
                        self._persist(prop)
                        plan_0["version"] = prop["version"]
                    cal_0 = summarize_calendar_window(
                        work_prop.get("calendario_config"),
                        fecha_inicio=eff_start,
                        duracion_red_dias=plazo_0,
                    )
                    plan_0["puede_deshacer"] = bool(self._undo_stacks.get(pid))
                    plan_0["aviso"] = "No existen recursos sobreasignados que nivelar."
                    if is_sim:
                        plan_0["simulacion_sin_aplicar"] = True
                    plan_0["nivelacion_rcpsp"] = {
                        "modo_ejecucion": "simulacion" if is_sim else "aplicado",
                        "regla_seleccionada": str(regla_prioridad or "auto_optima").strip().lower(),
                        "regla_etiqueta": RCPSP_PRIORITY_RULES.get(
                            str(regla_prioridad or "auto_optima").strip().lower(),
                            RCPSP_PRIORITY_RULES["auto_optima"],
                        ),
                        "esquema_seleccionado": str(esquema_sgs or "auto").strip().lower(),
                        "plazo_antes_dias": round(plazo_0, 2),
                        "plazo_despues_dias": round(plazo_0, 2),
                        "impacto_plazo_dias": 0.0,
                        "impacto_plazo_pct": 0.0,
                        "fecha_inicio_laboral": cal_0["fecha_inicio_laboral"],
                        "fecha_fin_antes": cal_0["fecha_fin_estimada"],
                        "fecha_fin_despues": cal_0["fecha_fin_estimada"],
                        "delta_dias_naturales": 0,
                        "tareas_desplazadas_count": 0,
                        "retraso_maximo_tarea_dias": 0.0,
                        "vinculos_fc_anadidos": [],
                        "ajustes_cuadrillas_individuales": [],
                        "recursos_loe_ajustados": [],
                        "recursos_cuello_botella": [],
                        "comparativa_reglas": [],
                        "sobreasignados_antes_count": 0,
                        "sobreasignados_despues_count": 0,
                    }
                    return plan_0

                # Fase 1: elementos cuya demanda individual excede el tope duro
                cap_ops, cap_details = build_single_task_capacity_capping_ops(
                    work_prop,
                    plan_0,
                    excluir_recursos_loe=excluir_recursos_loe,
                )
                if cap_details and not ajustar_cuadrillas_a_capacidad:
                    bad_codes = ", ".join(d["codigo_elemento"] for d in cap_details[:6])
                    plan_0["puede_deshacer"] = bool(self._undo_stacks.get(pid))
                    if is_sim:
                        plan_0["simulacion_sin_aplicar"] = True
                    plan_0["aviso"] = (
                        f"{len(cap_details)} elemento(s) superan por sí solos la capacidad máxima "
                        f"({bad_codes}). Activa ajustar_cuadrillas_a_capacidad=True o eleva su límite."
                    )
                    plan_0["nivelacion_rcpsp"] = {
                        "modo_ejecucion": "simulacion" if is_sim else "aplicado",
                        "elementos_exceden_capacidad_individual": cap_details,
                        "sobreasignados_antes_count": len(overs_0),
                        "sobreasignados_despues_count": len(overs_0),
                    }
                    return plan_0

                work_specs = work_prop["elementos_spec"]
                work_cfg = work_prop["config"]
                spec_changed = False
                if cap_ops:
                    cap_detail_by_code = {d["codigo_elemento"]: d for d in cap_details}
                    try:
                        for op in cap_ops:
                            self._apply_single_op(op, work_specs, work_cfg, work_prop)
                            cd = cap_detail_by_code.get(str(op.get("codigo_elemento") or ""))
                            if cd and cd.get("tipo_ajuste") == "cuadrillas" and cd.get("equipos_despues") is not None:
                                max_eq_cap = float(cd["equipos_despues"])
                                sp_t = _find_spec(work_specs, cd["codigo_elemento"])
                                if sp_t is not None:
                                    for asig in sp_t.get("asignaciones_partidas") or []:
                                        if asig.get("num_equipos") is not None and float(asig["num_equipos"]) > max_eq_cap:
                                            asig["num_equipos"] = max_eq_cap
                        mid_plan = self._run_condensation(
                            cfg=work_cfg,
                            excel_engine=excel_engine,
                            elementos_spec=work_specs,
                            conservar_alcance_origen=True,
                            banco_empresa=work_prop.get("banco_empresa_snapshot"),
                        )
                    except Exception as exc:
                        return {"status": "error", "error_code": "cbs_condensation_error", "message": str(exc)}
                    if mid_plan.get("status") != "ok":
                        err_out = dict(mid_plan)
                        err_out.setdefault("error_code", "cbs_condensation_error")
                        err_out.setdefault("message", err_out.get("mensaje", "Error ajustando capacidad individual."))
                        return err_out
                    _inject_user_notes_into_wbs(mid_plan.get("nodos_wbs") or [], work_specs)
                    work_prop["plan"] = mid_plan
                    spec_changed = True
                    _, cpm_mid = self._build_audit_tasks_from_proposal(work_prop)
                    plan_mid = build_proposal_resource_plan(
                        work_prop, bc3_doc=bc3_doc, cpm_by_code=cpm_mid
                    )
                else:
                    cpm_mid = cpm_0
                    plan_mid = plan_0

                # Fase 2: RCPSP multi-heurístico (SSGS + PSGS)
                rcpsp_res = solve_rcpsp_leveling(
                    work_prop,
                    plan_mid,
                    cpm_mid,
                    regla_prioridad=regla_prioridad,
                    esquema_sgs=esquema_sgs,
                    excluir_recursos_loe=excluir_recursos_loe,
                )

                if rcpsp_res["operaciones_red"]:
                    try:
                        for op in rcpsp_res["operaciones_red"]:
                            self._apply_single_op(op, work_specs, work_cfg, work_prop)
                        final_plan = self._run_condensation(
                            cfg=work_cfg,
                            excel_engine=excel_engine,
                            elementos_spec=work_specs,
                            conservar_alcance_origen=True,
                            banco_empresa=work_prop.get("banco_empresa_snapshot"),
                        )
                    except Exception as exc:
                        return {"status": "error", "error_code": "cbs_condensation_error", "message": str(exc)}
                    if final_plan.get("status") != "ok":
                        err_out = dict(final_plan)
                        err_out.setdefault("error_code", "cbs_condensation_error")
                        err_out.setdefault("message", err_out.get("mensaje", "Error aplicando enlaces RCPSP."))
                        return err_out
                    _inject_user_notes_into_wbs(final_plan.get("nodos_wbs") or [], work_specs)
                    work_prop["plan"] = final_plan
                    spec_changed = True
                else:
                    final_plan = work_prop["plan"]

                if rcpsp_res.get("overrides_loe_sugeridos"):
                    cur_ov_loe = dict((work_prop["recursos_config"]).get("overrides_recursos") or {})
                    for rk_loe, ov_loe in rcpsp_res["overrides_loe_sugeridos"].items():
                        ent_l = dict(cur_ov_loe.get(rk_loe) or {})
                        ent_l.update(ov_loe)
                        cur_ov_loe[rk_loe] = ent_l
                    work_prop["recursos_config"]["overrides_recursos"] = cur_ov_loe

                _, cpm_final = self._build_audit_tasks_from_proposal(work_prop)
                rplan_final = build_proposal_resource_plan(
                    work_prop, bc3_doc=bc3_doc, cpm_by_code=cpm_final
                )
                plazo_final = float(final_plan.get("duracion_estimada_red_dias") or 0.0)
                cal_antes = summarize_calendar_window(
                    work_prop.get("calendario_config"),
                    fecha_inicio=eff_start,
                    duracion_red_dias=plazo_0,
                )
                cal_despues = summarize_calendar_window(
                    work_prop.get("calendario_config"),
                    fecha_inicio=eff_start,
                    duracion_red_dias=plazo_final,
                )
                impacto_d = round(plazo_final - plazo_0, 2)
                impacto_pct = round((impacto_d / plazo_0) * 100.0, 2) if plazo_0 > 1e-6 else 0.0

                rcpsp_report: dict[str, Any] = {
                    "modo_ejecucion": "simulacion" if is_sim else "aplicado",
                    "regla_seleccionada": rcpsp_res["regla_seleccionada"],
                    "regla_etiqueta": rcpsp_res["regla_etiqueta"],
                    "esquema_seleccionado": rcpsp_res["esquema_seleccionado"],
                    "plazo_antes_dias": round(plazo_0, 2),
                    "plazo_despues_dias": round(plazo_final, 2),
                    "impacto_plazo_dias": impacto_d,
                    "impacto_plazo_pct": impacto_pct,
                    "fecha_inicio_laboral": cal_antes["fecha_inicio_laboral"],
                    "fecha_fin_antes": cal_antes["fecha_fin_estimada"],
                    "fecha_fin_despues": cal_despues["fecha_fin_estimada"],
                    "delta_dias_naturales": int(cal_despues["dias_naturales"]) - int(cal_antes["dias_naturales"]),
                    "tareas_desplazadas_count": rcpsp_res["tareas_desplazadas_count"],
                    "retraso_maximo_tarea_dias": rcpsp_res["retraso_maximo_tarea_dias"],
                    "vinculos_fc_anadidos": rcpsp_res["vinculos_fc_anadidos"],
                    "ajustes_cuadrillas_individuales": cap_details,
                    "recursos_loe_ajustados": rcpsp_res["recursos_loe_ajustados"],
                    "recursos_cuello_botella": rcpsp_res["recursos_cuello_botella"],
                    "comparativa_reglas": rcpsp_res["comparativa_reglas"],
                    "sobreasignados_antes_count": len(overs_0),
                    "sobreasignados_despues_count": len(rplan_final.get("sobreasignaciones") or []),
                }

                if is_sim:
                    rplan_final["version"] = prop.get("version", 1)
                    rplan_final["simulacion_sin_aplicar"] = True
                    rplan_final["nivelacion_rcpsp"] = rcpsp_report
                    rplan_final["puede_deshacer"] = bool(self._undo_stacks.get(pid))
                    rplan_final["cambio_aplicado"] = (
                        f"Simulación RCPSP ({rcpsp_res['regla_seleccionada']}/{rcpsp_res['esquema_seleccionado']}): "
                        f"plazo {plazo_0:.2f} → {plazo_final:.2f} d ({impacto_d:+.2f} d), "
                        f"{rcpsp_report['sobreasignados_despues_count']} sobreasignaciones."
                    )
                    return rplan_final

                # Aplicar atómicamente con un único snapshot de deshacer
                prev_snapshot = {
                    "config": copy.deepcopy(prop["config"]),
                    "elementos_spec": copy.deepcopy(prop["elementos_spec"]),
                    "recursos_config": copy.deepcopy(
                        prop.get("recursos_config") or default_recursos_config()
                    ),
                    "banco_empresa_snapshot": copy.deepcopy(prop.get("banco_empresa_snapshot")),
                    "riesgo_config": copy.deepcopy(
                        prop.get("riesgo_config") or default_riesgo_config()
                    ),
                }
                stack = self._undo_stacks.setdefault(pid, [])
                stack.append(prev_snapshot)
                if len(stack) > _MAX_UNDO_DEPTH:
                    del stack[0 : len(stack) - _MAX_UNDO_DEPTH]

                if spec_changed:
                    prop["config"] = work_prop["config"]
                    prop["elementos_spec"] = work_prop["elementos_spec"]
                    prop["plan"] = work_prop["plan"]
                prop["recursos_config"] = work_prop["recursos_config"]
                prop["ultima_simulacion_riesgo"] = None
                prop["version"] = int(prop.get("version", 1)) + 1
                rcpsp_report["version"] = prop["version"]
                prop["ultima_nivelacion_rcpsp"] = rcpsp_report
                prop["actualizado_en"] = _utc_now_iso()
                cambio_msg = (
                    f"Nivelación RCPSP aplicada (regla={rcpsp_res['regla_seleccionada']}, "
                    f"esquema={rcpsp_res['esquema_seleccionado']}): "
                    f"plazo {plazo_0:.2f} → {plazo_final:.2f} d ({impacto_d:+.2f} d), "
                    f"{rcpsp_report['sobreasignados_despues_count']} sobreasignaciones"
                )
                hist = list(prop.get("historial_cambios") or [])
                hist.append(
                    {
                        "version": prop["version"],
                        "timestamp": prop["actualizado_en"],
                        "resumen": cambio_msg,
                    }
                )
                prop["historial_cambios"] = hist[-_MAX_HISTORY_ENTRIES:]
                self._persist(prop)

                rplan_final["version"] = prop["version"]
                rplan_final["nivelacion_rcpsp"] = rcpsp_report
                rplan_final["puede_deshacer"] = True
                rplan_final["cambio_aplicado"] = cambio_msg
                return rplan_final

            # clean_action == "nivelar_sobreasignaciones"
            cur_plan = build_proposal_resource_plan(
                prop, bc3_doc=bc3_doc, cpm_by_code=cpm_by_code
            )
            overs = cur_plan.get("sobreasignaciones") or []
            if not overs:
                cur_plan["puede_deshacer"] = bool(self._undo_stacks.get(pid))
                cur_plan["aviso"] = "No existen recursos sobreasignados que nivelar."
                return cur_plan

            ops = build_resource_leveling_operations(prop, cur_plan, cpm_by_code)
            if not ops:
                cur_plan["puede_deshacer"] = bool(self._undo_stacks.get(pid))
                cur_plan["aviso"] = (
                    "La sobreasignación no se puede resolver escalonando tareas concurrentes "
                    "(p. ej. un único EE ya supera la capacidad máxima). Usa "
                    "'ajustar_capacidad_al_pico' o reduce cuadrillas en ese EE."
                )
                return cur_plan

            edit_res = self.editar_propuesta(
                propuesta_id=pid,
                excel_engine=excel_engine,
                operaciones=ops,
            )
            if edit_res.get("status") != "ok":
                return edit_res

            # Recalcular plan de recursos sobre el estado actualizado tras nivelar
            prop_after = self._get_proposal(pid)
            assert prop_after is not None
            _, cpm_after = self._build_audit_tasks_from_proposal(prop_after)
            plan_out = build_proposal_resource_plan(
                prop_after, bc3_doc=bc3_doc, cpm_by_code=cpm_after
            )
            plan_out["puede_deshacer"] = bool(self._undo_stacks.get(pid))
            plan_out["cambio_aplicado"] = edit_res.get("cambio_aplicado")
            return plan_out

    def prepare_wbs_nodes_for_dump(
        self,
        *,
        propuesta_id: str | None = None,
        asignar_recursos: bool = True,
        modo_recursos: str | None = None,
        modo_coste_recursos: str | None = None,
    ) -> tuple[list[dict[str, Any]], dict[str, Any] | None]:
        """Devuelve una copia de ``nodos_wbs`` enriquecida con ``resource_assignments``."""
        with self._lock:
            prop = self._get_proposal(propuesta_id)
            if prop is None:
                return [], None
            nodes = copy.deepcopy((prop.get("plan") or {}).get("nodos_wbs") or [])
            if not asignar_recursos:
                return nodes, None

            cfg_ov: dict[str, Any] = {}
            if modo_recursos:
                cfg_ov["modo_recursos"] = modo_recursos
            if modo_coste_recursos:
                cfg_ov["modo_coste_recursos"] = modo_coste_recursos
            bc3_doc = self._load_bc3_cached_if_applicable(prop)
            _, cpm_by_code = self._build_audit_tasks_from_proposal(prop)
            r_plan = build_proposal_resource_plan(
                prop,
                bc3_doc=bc3_doc,
                cpm_by_code=cpm_by_code,
                config_override=cfg_ov or None,
            )
            by_code = r_plan.get("wbs_assignments_by_code") or {}
            for node in nodes:
                if str(node.get("task_type") or "normal").lower() == "normal":
                    code = str(node.get("code") or "")
                    specs = by_code.get(code)
                    if specs:
                        node["resource_assignments"] = copy.deepcopy(specs)
            summary_out = {
                **dict(r_plan.get("resumen") or {}),
                "modo_recursos": r_plan["recursos_config"]["modo_recursos"],
                "modo_coste_recursos": r_plan["recursos_config"]["modo_coste_recursos"],
                "sobreasignaciones": r_plan.get("sobreasignaciones") or [],
            }
            return nodes, summary_out


