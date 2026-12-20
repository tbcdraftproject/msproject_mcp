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
import re
import threading
import unicodedata
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Literal

from msproject_mcp import configure_stderr_logging
from msproject_mcp.bc3_parser import BC3Document, parse_bc3_file
from msproject_mcp.cbs_wbs_condenser import condensar_cbs_a_elementos_ejecucion
from msproject_mcp.excel_engine import ExcelCalculationEngine
from msproject_mcp.project_adapter import normalize_link_type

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
        self._loaded_from_disk: bool = False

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
    ) -> dict[str, Any]:
        code = str(el.get("codigo_elemento") or "")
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
            "coste_pem": el.get("coste_pem"),
            "bac_coste_con_ci": el.get("bac_coste_con_ci"),
            "predecesoras_internas": list(el.get("predecesoras_internas") or []),
            "alertas": obs_by_code.get(code, []),
        }
        if incluir_partidas:
            row["partidas_detalle"] = el.get("partidas_detalle") or []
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
        dm = max(1.0, float(cfg.get("dias_laborables_mes") or 22.0))
        dur_net = float(plan.get("duracion_estimada_red_dias") or 0.0)
        pid = prop["propuesta_id"]

        return {
            "status": "ok",
            "propuesta_id": pid,
            "version": prop.get("version", 1),
            "fuente": plan.get("fuente"),
            "origen_identificador": plan.get("origen_identificador"),
            "criterio_condensacion": cfg.get("criterio_condensacion"),
            "modo_red": cfg.get("modo_red"),
            "relacion_interna_defecto": plan.get("relacion_interna_defecto"),
            "aplicar_criterio_ingenieril": bool(cfg.get("aplicar_criterio_ingenieril", True)),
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
            "duracion_estimada_red_dias": dur_net,
            "duracion_estimada_meses": round(dur_net / dm, 2),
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
                self._compact_element_row(e, obs_by_code, incluir_partidas=incluir_partidas)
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
    ) -> dict[str, Any]:
        ruta_bc3 = cfg.get("ruta_bc3")
        bc3_doc: BC3Document | None = None
        eff_excel: ExcelCalculationEngine | None = excel_engine
        if ruta_bc3:
            bc3_doc = self._load_bc3_cached(str(ruta_bc3))
            eff_excel = None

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
        }
        return condensar_cbs_a_elementos_ejecucion(**kwargs)

    def crear_propuesta(
        self,
        *,
        excel_engine: ExcelCalculationEngine | None = None,
        ruta_bc3: str | None = None,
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
    ) -> dict[str, Any]:
        """Genera una nueva propuesta editable sin modificar Microsoft Project."""
        eng_link, spa_link = normalize_link_type(tipo_vinculo)
        resolved_bc3: str | None = None
        if ruta_bc3:
            clean_bc3 = str(ruta_bc3).strip().strip('"').strip("'")
            if clean_bc3:
                resolved_bc3 = str(Path(clean_bc3).expanduser().resolve())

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

        with self._lock:
            self._ensure_loaded_from_disk()
            try:
                plan = self._run_condensation(cfg=cfg, excel_engine=excel_engine)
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
                "creado_en": now_iso,
                "actualizado_en": now_iso,
                "config": cfg,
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
    ) -> dict[str, Any]:
        """Consulta el listado de propuestas, un filtro de EEs o el detalle justificado de un EE."""
        with self._lock:
            self._ensure_loaded_from_disk()
            if listar_propuestas:
                items = [
                    {
                        "propuesta_id": p["propuesta_id"],
                        "version": p.get("version", 1),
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
                }

            return self.build_proposal_summary(
                prop,
                limite_elementos=limite,
                offset=offset,
                capitulo=capitulo,
                texto=texto,
                solo_cuestionables=solo_cuestionables,
                incluir_partidas=incluir_partidas,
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
    ) -> dict[str, Any]:
        """Aplica una o varias ediciones atómicas y recalcula determinísticamente con formualizer."""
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
                try:
                    new_plan = self._run_condensation(
                        cfg=snap["config"],
                        excel_engine=excel_engine,
                        elementos_spec=snap["elementos_spec"],
                        conservar_alcance_origen=True,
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
