"""Auditoría directa de archivos Microsoft Project XML (MSPDI) sin necesidad de COM.

Parsea ``.xml`` con o sin namespace ``http://schemas.microsoft.com/project`` (stdlib puro),
reconstruye tareas, recursos, asignaciones, vínculos ``PredecessorLink``, pase CPM ligero
cuando faltan holguras/críticas, Curva S mensual y ejecuta ``audit_schedule_quality``
(DCMA-14 + hallazgos ingenieriles).
"""

from __future__ import annotations

import math
import re
import xml.etree.ElementTree as ET
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any

from msproject_mcp.engineering_rules import (
    AuditTask,
    build_schedule_quality_audit_report,
    parse_predecessor_links,
)

_MSPDI_LINK_TYPE_MAP: dict[str, str] = {
    "0": "FF",
    "1": "FS",
    "2": "SF",
    "3": "SS",
}

_ISO_DUR_RE = re.compile(
    r"^P(?:(?P<days>\d+(?:[.,]\d+)?)D)?(?:T(?:(?P<hours>\d+(?:[.,]\d+)?)H)?"
    r"(?:(?P<mins>\d+(?:[.,]\d+)?)M)?(?:(?P<secs>\d+(?:[.,]\d+)?)S)?)?$",
    re.IGNORECASE,
)


def _strip_ns(tag: str) -> str:
    if "}" in tag:
        return tag.split("}", 1)[1]
    return tag


def _child_text(el: ET.Element, name: str, default: str = "") -> str:
    for ch in el:
        if _strip_ns(ch.tag) == name:
            return (ch.text or "").strip()
    return default


def _child_elem(el: ET.Element, name: str) -> ET.Element | None:
    for ch in el:
        if _strip_ns(ch.tag) == name:
            return ch
    return None


def _children_named(el: ET.Element, name: str) -> list[ET.Element]:
    return [ch for ch in el if _strip_ns(ch.tag) == name]


def _parse_iso_duration_hours(raw: str | None) -> float:
    txt = str(raw or "").strip()
    if not txt:
        return 0.0
    m = _ISO_DUR_RE.match(txt)
    if not m:
        return 0.0
    days = float((m.group("days") or "0").replace(",", "."))
    hours = float((m.group("hours") or "0").replace(",", "."))
    mins = float((m.group("mins") or "0").replace(",", "."))
    secs = float((m.group("secs") or "0").replace(",", "."))
    return days * 24.0 + hours + mins / 60.0 + secs / 3600.0


def _parse_dt(raw: str | None) -> datetime | None:
    txt = str(raw or "").strip()
    if not txt:
        return None
    if txt.endswith("Z"):
        txt = txt[:-1]
    try:
        return datetime.fromisoformat(txt)
    except ValueError:
        try:
            return datetime.combine(date.fromisoformat(txt[:10]), datetime.min.time())
        except ValueError:
            return None


def _safe_float(raw: str | None, default: float = 0.0) -> float:
    txt = str(raw or "").strip().replace(",", ".")
    if not txt:
        return default
    try:
        return float(txt)
    except ValueError:
        return default


def _safe_int(raw: str | None, default: int = 0) -> int:
    txt = str(raw or "").strip()
    if not txt:
        return default
    try:
        return int(float(txt))
    except ValueError:
        return default


def _compute_light_cpm(
    leaves: list[dict[str, Any]],
) -> tuple[dict[int, float], dict[int, float], dict[int, float], dict[int, bool], float]:
    """Pase CPM ligero (forward/backward) en días laborables para hojas sin holguras MSPDI."""
    if not leaves:
        return {}, {}, {}, {}, 0.0

    dur: dict[int, float] = {int(t["id"]): max(0.0, float(t["duration_days"])) for t in leaves}
    ids = [int(t["id"]) for t in leaves]
    id_set = set(ids)
    preds: dict[int, list[tuple[int, str, float]]] = {i: [] for i in ids}
    succs: dict[int, list[tuple[int, str, float]]] = {i: [] for i in ids}

    for t in leaves:
        tid = int(t["id"])
        for pid, ltype, lag in parse_predecessor_links(str(t.get("predecessors") or "")):
            if pid in id_set and pid != tid:
                preds[tid].append((pid, ltype, lag))
                succs[pid].append((tid, ltype, lag))

    es: dict[int, float] = {}
    ef: dict[int, float] = {}
    remaining = list(ids)
    guard = len(remaining) * 2 + 12
    while remaining and guard > 0:
        guard -= 1
        progressed = False
        nxt: list[int] = []
        for u in remaining:
            edges = preds[u]
            if all(p in ef for p, _, _ in edges):
                if not edges:
                    u_es = 0.0
                else:
                    cands: list[float] = []
                    for p, ltype, lag in edges:
                        if ltype == "FS":
                            cands.append(ef[p] + lag)
                        elif ltype == "SS":
                            cands.append(es[p] + lag)
                        elif ltype == "FF":
                            cands.append(ef[p] + lag - dur[u])
                        else:
                            cands.append(es[p] + lag - dur[u])
                    u_es = max(0.0, max(cands))
                es[u] = u_es
                ef[u] = u_es + dur[u]
                progressed = True
            else:
                nxt.append(u)
        remaining = nxt
        if not progressed:
            break
    for u in remaining:
        es[u] = 0.0
        ef[u] = dur[u]

    proj_dur = max(ef.values(), default=0.0)
    lf: dict[int, float] = {}
    ls: dict[int, float] = {}
    rem_b = list(ids)
    guard = len(rem_b) * 2 + 12
    while rem_b and guard > 0:
        guard -= 1
        progressed = False
        nxt_b: list[int] = []
        for u in rem_b:
            edges = succs[u]
            if all(s in ls for s, _, _ in edges):
                if not edges:
                    u_lf = proj_dur
                else:
                    cands_b: list[float] = []
                    for s, ltype, lag in edges:
                        if ltype == "FS":
                            cands_b.append(ls[s] - lag)
                        elif ltype == "SS":
                            cands_b.append(ls[s] - lag + dur[u])
                        elif ltype == "FF":
                            cands_b.append(lf[s] - lag)
                        else:
                            cands_b.append(lf[s] - lag + dur[u])
                    u_lf = min(cands_b)
                lf[u] = u_lf
                ls[u] = u_lf - dur[u]
                progressed = True
            else:
                nxt_b.append(u)
        rem_b = nxt_b
        if not progressed:
            break
    for u in rem_b:
        lf[u] = proj_dur
        ls[u] = max(0.0, proj_dur - dur[u])

    slack = {u: round(ls[u] - es[u], 2) for u in ids}
    crit = {u: slack[u] <= 0.05 for u in ids}
    return es, ef, slack, crit, round(proj_dur, 2)


def _build_scurve(
    leaves: list[dict[str, Any]],
    *,
    es_map: dict[int, float],
    ef_map: dict[int, float],
    dias_laborables_mes: float,
) -> dict[str, Any]:
    total_cost = round(sum(max(0.0, float(t.get("cost") or 0.0)) for t in leaves), 2)
    dated_items = [
        (t, _parse_dt(t.get("start")), _parse_dt(t.get("finish")))
        for t in leaves
        if float(t.get("cost") or 0.0) > 0.0
    ]
    dated_valid = [(t, s, f) for t, s, f in dated_items if s is not None and f is not None]

    buckets: dict[str, float] = {}
    active_sets: dict[str, set[int]] = {}
    dm = max(1.0, float(dias_laborables_mes))

    if dated_valid and total_cost > 0.0:
        min_d = min(s.date() for _, s, _ in dated_valid)
        max_d = max(max(s.date(), f.date()) for _, s, f in dated_valid)
        cur_y, cur_m = min_d.year, min_d.month
        while (cur_y, cur_m) <= (max_d.year, max_d.month):
            lbl = f"{cur_y:04d}-{cur_m:02d}"
            buckets[lbl] = 0.0
            active_sets[lbl] = set()
            if cur_m == 12:
                cur_y += 1
                cur_m = 1
            else:
                cur_m += 1

        for t, s_dt, f_dt in dated_valid:
            tid = int(t["id"])
            cost = float(t["cost"])
            s_d = s_dt.date()
            f_d = max(s_d, f_dt.date())
            work_days: list[date] = []
            cursor = s_d
            while cursor <= f_d:
                if cursor.weekday() < 5:
                    work_days.append(cursor)
                cursor += timedelta(days=1)
            if not work_days:
                work_days = [s_d]
            per_day = cost / len(work_days)
            for wd in work_days:
                lbl = f"{wd.year:04d}-{wd.month:02d}"
                buckets[lbl] = buckets.get(lbl, 0.0) + per_day
                active_sets.setdefault(lbl, set()).add(tid)
    elif total_cost > 0.0:
        proj_d = max(ef_map.values(), default=dm)
        n_months = max(1, int(math.ceil(proj_d / dm)))
        for m in range(1, n_months + 1):
            lbl = f"M{m:02d}"
            buckets[lbl] = 0.0
            active_sets[lbl] = set()
        for t in leaves:
            cost = float(t.get("cost") or 0.0)
            if cost <= 0.0:
                continue
            tid = int(t["id"])
            t_es = es_map.get(tid, 0.0)
            t_ef = max(t_es, ef_map.get(tid, t_es))
            span = t_ef - t_es
            for m in range(1, n_months + 1):
                lbl = f"M{m:02d}"
                b0 = (m - 1) * dm
                b1 = m * dm
                if span <= 1e-9:
                    if b0 <= t_es < b1 or (m == n_months and t_es >= b0):
                        buckets[lbl] += cost
                        active_sets[lbl].add(tid)
                else:
                    ov = max(0.0, min(t_ef, b1) - max(t_es, b0))
                    if ov > 0.0:
                        buckets[lbl] += cost * (ov / span)
                        active_sets[lbl].add(tid)

    serie: list[dict[str, Any]] = []
    cum = 0.0
    for idx, lbl in enumerate(sorted(buckets.keys()), start=1):
        val = round(buckets[lbl], 2)
        cum = round(cum + val, 2)
        pct = round((val / total_cost) * 100.0, 2) if total_cost > 0 else 0.0
        apct = round(min(100.0, (cum / total_cost) * 100.0), 2) if total_cost > 0 else 0.0
        serie.append(
            {
                "mes_idx": idx,
                "etiqueta": lbl,
                "coste_mensual": val,
                "porcentaje_mensual": pct,
                "coste_acumulado": cum,
                "acumulado_pct": apct,
                "tareas_activas": len(active_sets.get(lbl, set())),
            }
        )

    if serie and total_cost > 0.0:
        serie[-1]["coste_acumulado"] = total_cost
        serie[-1]["acumulado_pct"] = 100.0

    n_meses = len(serie)
    avg = round(total_cost / n_meses, 2) if n_meses else 0.0
    peak_entry = max(serie, key=lambda x: x["coste_mensual"], default=None)
    peak_val = float(peak_entry["coste_mensual"]) if peak_entry else 0.0
    peak_lbl = str(peak_entry["etiqueta"]) if peak_entry else ""
    ratio = round(peak_val / avg, 2) if avg > 0 else 0.0

    return {
        "total_meses": n_meses,
        "coste_total": total_cost,
        "coste_promedio_mensual": avg,
        "mes_pico": peak_lbl,
        "coste_pico_mensual": peak_val,
        "ratio_pico_promedio": ratio,
        "serie_mensual": serie,
    }


def audit_mspdi_xml_bytes(
    raw_xml: bytes,
    *,
    source_name: str = "cronograma.xml",
    duracion_maxima_dias: float = 44.0,
    holgura_maxima_dias: float = 44.0,
    dias_laborables_mes: float = 22.0,
) -> dict[str, Any]:
    """Audita un archivo Microsoft Project XML (MSPDI) desde bytes sin requerir COM."""
    if not raw_xml or not raw_xml.strip():
        raise ValueError("El archivo XML está vacío.")

    try:
        root = ET.fromstring(raw_xml)
    except ET.ParseError as exc:
        raise ValueError(f"El archivo XML no está bien formado: {exc}") from exc

    if _strip_ns(root.tag) != "Project":
        raise ValueError(
            f"El elemento raíz debe ser <Project> (formato MSPDI de Microsoft Project), "
            f"pero se encontró <{_strip_ns(root.tag)}>."
        )

    tasks_container = _child_elem(root, "Tasks")
    if tasks_container is None:
        raise ValueError("El archivo XML MSPDI no contiene la sección <Tasks>.")

    project_name = (
        _child_text(root, "Title")
        or _child_text(root, "Name")
        or Path(source_name).stem
    )
    minutes_per_day = max(60.0, _safe_float(_child_text(root, "MinutesPerDay"), 480.0))
    hours_per_day = minutes_per_day / 60.0
    days_per_month = max(
        1.0,
        _safe_float(_child_text(root, "DaysPerMonth"), float(dias_laborables_mes)),
    )
    currency_symbol = _child_text(root, "CurrencySymbol") or "€"
    cal_name = ""
    cal_exceptions_count = 0
    calendars_el = _child_elem(root, "Calendars")
    if calendars_el is not None:
        cal_uid = _child_text(root, "CalendarUID")
        cal_nodes = _children_named(calendars_el, "Calendar")
        chosen_cal = None
        for cn in cal_nodes:
            if cal_uid and _child_text(cn, "UID") == cal_uid:
                chosen_cal = cn
                break
        if chosen_cal is None and cal_nodes:
            chosen_cal = cal_nodes[0]
        if chosen_cal is not None:
            cal_name = _child_text(chosen_cal, "Name")
            ex_el = _child_elem(chosen_cal, "Exceptions")
            if ex_el is not None:
                cal_exceptions_count = len(_children_named(ex_el, "Exception"))
    currency_code = _child_text(root, "CurrencyCode") or "EUR"

    # Catálogo de recursos
    resources_by_uid: dict[str, dict[str, Any]] = {}
    resources_container = _child_elem(root, "Resources")
    if resources_container is not None:
        for r_el in _children_named(resources_container, "Resource"):
            r_uid = _child_text(r_el, "UID")
            if not r_uid or r_uid == "0":
                continue
            if _child_text(r_el, "IsNull", "0") == "1":
                continue
            r_name = _child_text(r_el, "Name") or f"Recurso {r_uid}"
            r_type_code = _child_text(r_el, "Type", "1")
            r_type = "material" if r_type_code == "0" else ("coste" if r_type_code == "2" else "trabajo")
            resources_by_uid[r_uid] = {
                "uid": r_uid,
                "nombre_recurso": r_name,
                "tipo_recurso": r_type,
                "grupo": _child_text(r_el, "Group"),
                "tarifa_estandar": round(_safe_float(_child_text(r_el, "StandardRate"), 0.0), 2),
                "unidades_maximas": round(_safe_float(_child_text(r_el, "MaxUnits"), 1.0), 2),
                "horas_trabajo": 0.0,
                "coste_total": 0.0,
                "tareas_asignadas": 0,
            }

    # Asignaciones por TaskUID
    asg_by_task_uid: dict[str, list[str]] = {}
    total_assignments = 0
    asg_container = _child_elem(root, "Assignments")
    if asg_container is not None:
        for a_el in _children_named(asg_container, "Assignment"):
            t_uid = _child_text(a_el, "TaskUID")
            r_uid = _child_text(a_el, "ResourceUID")
            if not t_uid or not r_uid or r_uid not in resources_by_uid:
                continue
            total_assignments += 1
            res = resources_by_uid[r_uid]
            wh = _parse_iso_duration_hours(_child_text(a_el, "Work"))
            cost = _safe_float(_child_text(a_el, "Cost"), 0.0)
            res["horas_trabajo"] = round(res["horas_trabajo"] + wh, 2)
            res["coste_total"] = round(res["coste_total"] + cost, 2)
            res["tareas_asignadas"] += 1
            asg_by_task_uid.setdefault(t_uid, []).append(res["nombre_recurso"])

    # Tareas MSPDI (omitir UID=0, IsNull=1 y Active=0)
    raw_tasks: list[dict[str, Any]] = []
    uid_to_id: dict[str, int] = {}
    for t_el in _children_named(tasks_container, "Task"):
        uid = _child_text(t_el, "UID")
        if not uid or uid == "0":
            continue
        if _child_text(t_el, "IsNull", "0") == "1":
            continue
        if _child_text(t_el, "Active", "1") == "0":
            continue
        tid = _safe_int(_child_text(t_el, "ID"), len(raw_tasks) + 1)
        if tid <= 0:
            tid = len(raw_tasks) + 1
        uid_to_id[uid] = tid

        is_summary = _child_text(t_el, "Summary", "0") == "1"
        is_milestone = _child_text(t_el, "Milestone", "0") == "1"
        manual = _child_text(t_el, "Manual", "0") == "1"
        dur_hours = _parse_iso_duration_hours(_child_text(t_el, "Duration"))
        dur_days = 0.0 if is_milestone else round(dur_hours / hours_per_day, 2)
        slack_raw = _child_text(t_el, "TotalSlack")
        slack_days: float | None = None
        if slack_raw != "":
            slack_days = round(_safe_float(slack_raw, 0.0) / (minutes_per_day * 10.0), 2)
        crit_raw = _child_text(t_el, "Critical")
        crit_flag: bool | None = (crit_raw == "1") if crit_raw != "" else None

        baseline_start: str | None = None
        bl_el = _child_elem(t_el, "Baseline")
        if bl_el is not None:
            bl_s = _child_text(bl_el, "Start")
            baseline_start = bl_s or None

        pred_links_raw: list[tuple[str, str, float]] = []
        for pl in _children_named(t_el, "PredecessorLink"):
            p_uid = _child_text(pl, "PredecessorUID")
            p_type = _MSPDI_LINK_TYPE_MAP.get(_child_text(pl, "Type", "1"), "FS")
            lag_tenths = _safe_float(_child_text(pl, "LinkLag"), 0.0)
            lag_days = round(lag_tenths / (minutes_per_day * 10.0), 2)
            if p_uid:
                pred_links_raw.append((p_uid, p_type, lag_days))

        raw_tasks.append(
            {
                "uid": uid,
                "id": tid,
                "name": _child_text(t_el, "Name") or f"Tarea {tid}",
                "wbs": _child_text(t_el, "WBS") or _child_text(t_el, "OutlineNumber"),
                "outline_level": max(1, _safe_int(_child_text(t_el, "OutlineLevel"), 1)),
                "is_summary": is_summary,
                "is_milestone": is_milestone,
                "manual_scheduled": manual,
                "constraint_type": _safe_int(_child_text(t_el, "ConstraintType"), 0),
                "duration_days": dur_days,
                "percent_complete": _safe_float(_child_text(t_el, "PercentComplete"), 0.0),
                "cost": round(_safe_float(_child_text(t_el, "Cost"), 0.0), 2),
                "start": _child_text(t_el, "Start") or None,
                "finish": _child_text(t_el, "Finish") or None,
                "baseline_start": baseline_start,
                "critical_flag": crit_flag,
                "total_slack_days": slack_days,
                "pred_links_raw": pred_links_raw,
                "resource_names": asg_by_task_uid.get(uid, []),
                "notes": _child_text(t_el, "Notes"),
            }
        )

    if not raw_tasks:
        raise ValueError("El archivo XML MSPDI no contiene tareas activas para auditar.")

    # Resolver cadenas de predecesoras a task_id
    for t in raw_tasks:
        tokens: list[str] = []
        for p_uid, p_type, lag_d in t["pred_links_raw"]:
            p_id = uid_to_id.get(p_uid)
            if p_id is None or p_id == t["id"]:
                continue
            if abs(lag_d) <= 1e-6:
                tokens.append(f"{p_id}{p_type}")
            else:
                sign = "+" if lag_d > 0 else ""
                lag_txt = f"{lag_d:g}"
                tokens.append(f"{p_id}{p_type}{sign}{lag_txt}d")
        t["predecessors"] = ",".join(tokens)

    leaves = [t for t in raw_tasks if not t["is_summary"]]
    es_map, ef_map, calc_slack, calc_crit, calc_proj_dur = _compute_light_cpm(leaves)

    audit_tasks: list[AuditTask] = []
    for t in raw_tasks:
        tid = int(t["id"])
        slack_val = t["total_slack_days"]
        crit_val = t["critical_flag"]
        if not t["is_summary"]:
            if slack_val is None:
                slack_val = calc_slack.get(tid)
            if crit_val is None:
                crit_val = bool(calc_crit.get(tid, False))
        audit_tasks.append(
            AuditTask(
                task_id=tid,
                name=t["name"],
                unique_id=t["uid"],
                wbs=t["wbs"],
                outline_level=t["outline_level"],
                is_summary=t["is_summary"],
                is_milestone=t["is_milestone"],
                manual_scheduled=t["manual_scheduled"],
                constraint_type=t["constraint_type"],
                duration_days=t["duration_days"],
                percent_complete=t["percent_complete"],
                cost=t["cost"],
                start=t["start"],
                finish=t["finish"],
                predecessors=t["predecessors"],
                critical_flag=bool(crit_val) if crit_val is not None else False,
                total_slack_days=slack_val,
                baseline_start=t["baseline_start"],
                resource_names=list(t["resource_names"]),
                notes=t["notes"],
            )
        )

    report = build_schedule_quality_audit_report(
        project_name=project_name,
        tasks=audit_tasks,
        duracion_maxima_dias=float(duracion_maxima_dias),
        holgura_maxima_dias=float(holgura_maxima_dias),
    )

    curva_s = _build_scurve(
        leaves,
        es_map=es_map,
        ef_map=ef_map,
        dias_laborables_mes=days_per_month,
    )

    starts = [_parse_dt(t["start"]) for t in leaves if t["start"]]
    finishes = [_parse_dt(t["finish"]) for t in leaves if t["finish"]]
    valid_starts = [s for s in starts if s is not None]
    valid_finishes = [f for f in finishes if f is not None]
    proj_start = _child_text(root, "StartDate") or (min(valid_starts).isoformat() if valid_starts else "")
    proj_finish = _child_text(root, "FinishDate") or (max(valid_finishes).isoformat() if valid_finishes else "")

    crit_tasks = [
        {
            "task_id": at.task_id,
            "wbs": at.wbs,
            "nombre": at.name,
            "duracion_dias": at.duration_days,
            "coste": at.cost,
            "inicio": (at.start or "")[:10],
            "fin": (at.finish or "")[:10],
            "holgura_dias": at.total_slack_days,
            "predecesoras": at.predecessors,
            "recursos": at.resource_names[:5],
        }
        for at in audit_tasks
        if not at.is_summary and at.critical_flag
    ]

    top_resources = sorted(
        resources_by_uid.values(),
        key=lambda r: (-float(r["horas_trabajo"]), -float(r["coste_total"]), r["nombre_recurso"]),
    )[:15]

    total_cost = round(sum(float(t["cost"]) for t in leaves), 2)
    total_summaries = sum(1 for t in raw_tasks if t["is_summary"])
    total_milestones = sum(1 for t in leaves if t["is_milestone"])

    # Si el XML tiene tarea UID=0 con duración explícita, priorizarla; si no, pase CPM
    dur_total = calc_proj_dur
    for t_el in _children_named(tasks_container, "Task"):
        if _child_text(t_el, "UID") == "0":
            t0_dur = round(_parse_iso_duration_hours(_child_text(t_el, "Duration")) / hours_per_day, 2)
            if t0_dur > 0:
                dur_total = t0_dur
            break

    return {
        "status": "ok",
        "fuente": "mspdi_xml",
        "source_name": source_name,
        "project_name": project_name,
        "moneda": currency_code,
        "simbolo_moneda": currency_symbol,
        "calendario_nombre": cal_name,
        "calendario_excepciones_count": cal_exceptions_count,
        "fecha_inicio": proj_start[:10] if proj_start else "",
        "fecha_fin": proj_finish[:10] if proj_finish else "",
        "duracion_total_dias": dur_total,
        "duracion_total_meses": round(dur_total / days_per_month, 2),
        "coste_total": total_cost,
        "total_tareas_hoja": len(leaves),
        "total_resumenes": total_summaries,
        "total_hitos": total_milestones,
        "total_recursos": len(resources_by_uid),
        "total_asignaciones": total_assignments,
        "elementos_criticos_count": len(crit_tasks),
        "tareas_criticas": crit_tasks[:30],
        "top_recursos": top_resources,
        "curva_s": curva_s,
        "indice_calidad_global": report.indice_calidad_global,
        "calificacion": report.calificacion,
        "resumen_metricas": report.resumen_metricas,
        "indicadores_dcma": [ind.model_dump() for ind in report.indicadores_dcma],
        "hallazgos_ingenieriles": [f.model_dump() for f in report.hallazgos_ingenieriles],
        "recomendaciones_prioritarias": list(report.recomendaciones_prioritarias),
    }


def audit_mspdi_xml_file(
    path: Path,
    *,
    duracion_maxima_dias: float = 44.0,
    holgura_maxima_dias: float = 44.0,
    dias_laborables_mes: float = 22.0,
) -> dict[str, Any]:
    """Lee y audita un archivo ``.xml`` MSPDI en disco sin requerir MS Project."""
    p = Path(path)
    return audit_mspdi_xml_bytes(
        p.read_bytes(),
        source_name=p.name,
        duracion_maxima_dias=duracion_maxima_dias,
        holgura_maxima_dias=holgura_maxima_dias,
        dias_laborables_mes=dias_laborables_mes,
    )
