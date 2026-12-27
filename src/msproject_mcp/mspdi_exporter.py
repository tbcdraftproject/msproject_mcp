"""Exportador nativo de propuestas editables a Microsoft Project XML (MSPDI).

Genera archivos ``.xml`` compatibles con Microsoft Project Desktop (``SaveVersion=14``,
namespace ``http://schemas.microsoft.com/project``) sin dependencias externas,
incluyendo calendario laboral (L-V 08:00-13:00 y 14:00-17:00, 8 h/día), jerarquía EDT,
dependencias ``FC/CC/FF/CF`` con retardos, recursos, asignaciones, conciliación de
``FixedCost`` frente al BAC y trazabilidad ``[CBS_TRACE]``.
"""

from __future__ import annotations

import math
import xml.etree.ElementTree as ET
from datetime import date, datetime, time, timedelta
from pathlib import Path
from typing import TYPE_CHECKING, Any
from xml.dom import minidom

from msproject_mcp.project_adapter import parse_wbs_predecessor_spec
from msproject_mcp.work_calendar import (
    MINUTES_PER_DAY as _CAL_MINUTES_PER_DAY,
    advance_work_minutes,
    build_mspdi_exceptions,
    calendar_display_name,
    count_working_days_between,
    default_calendario_config,
    is_custom_calendar,
    next_workday_start,
    normalize_calendario_config,
    resolve_holidays_for_years,
    summarize_calendar_window,
)

if TYPE_CHECKING:
    from msproject_mcp.proposal_store import ProposalStore

_MSPDI_NS = "http://schemas.microsoft.com/project"
_MINUTES_PER_DAY = _CAL_MINUTES_PER_DAY
_MINUTES_PER_WEEK = 2400
_DAYS_PER_MONTH = 22
_LINK_TYPE_TO_MSPDI: dict[str, int] = {
    "FF": 0,
    "FS": 1,
    "SF": 2,
    "SS": 3,
}


def _next_workday_start(
    dt: datetime,
    cal_cfg: dict[str, Any] | None = None,
    holidays_map: dict[date, str] | None = None,
) -> datetime:
    """Devuelve el inicio laborable más cercano >= ``dt`` según el calendario activo."""
    return next_workday_start(dt, cal_cfg, holidays_map)


def _advance_work_minutes(
    base_start: datetime,
    minutes: int,
    *,
    as_finish: bool,
    cal_cfg: dict[str, Any] | None = None,
    holidays_map: dict[date, str] | None = None,
) -> datetime:
    """Avanza minutos laborables desde ``base_start`` respetando festivos y verano."""
    dt = advance_work_minutes(base_start, minutes, cal_cfg, holidays_map)
    if not as_finish and minutes > 0:
        dt = next_workday_start(dt, cal_cfg, holidays_map)
    return dt


def _add_working_days(
    start_dt: datetime,
    work_days: float,
    *,
    as_finish: bool = False,
    cal_cfg: dict[str, Any] | None = None,
    holidays_map: dict[date, str] | None = None,
) -> datetime:
    """Convierte días laborables fraccionarios (8 h/día) a marca temporal exacta."""
    mins = max(0, int(round(float(work_days) * _MINUTES_PER_DAY)))
    return _advance_work_minutes(
        start_dt,
        mins,
        as_finish=as_finish,
        cal_cfg=cal_cfg,
        holidays_map=holidays_map,
    )


def _minutes_to_iso_duration(total_minutes: int) -> str:
    """Formatea minutos a duración ISO-8601 MSPDI ``PT{h}H{m}M0S``."""
    mins = max(0, int(total_minutes))
    hours, rem = divmod(mins, 60)
    return f"PT{hours}H{rem}M0S"


def _days_to_iso_duration(days: float) -> str:
    """Convierte días laborables (8 h/día) a duración MSPDI ``PT{h}H{m}M0S``."""
    return _minutes_to_iso_duration(int(round(max(0.0, float(days)) * _MINUTES_PER_DAY)))


def _hours_to_iso_duration(hours: float) -> str:
    """Convierte horas de trabajo a duración MSPDI ``PT{h}H{m}M0S``."""
    return _minutes_to_iso_duration(int(round(max(0.0, float(hours)) * 60.0)))


def _fmt_dt(dt: datetime) -> str:
    return dt.strftime("%Y-%m-%dT%H:%M:%S")


def _parse_start_date(
    raw_fecha: str | None,
    cal_cfg: dict[str, Any] | None = None,
    holidays_map: dict[date, str] | None = None,
) -> datetime:
    if raw_fecha and str(raw_fecha).strip():
        txt = str(raw_fecha).strip()[:10]
        try:
            d = date.fromisoformat(txt)
            return _next_workday_start(datetime.combine(d, time(8, 0, 0)), cal_cfg, holidays_map)
        except ValueError:
            pass
    return _next_workday_start(datetime(2027, 1, 11, 8, 0, 0), cal_cfg, holidays_map)


def _sub(parent: ET.Element, tag: str, text: Any = None) -> ET.Element:
    el = ET.SubElement(parent, f"{{{_MSPDI_NS}}}{tag}")
    if text is not None:
        el.text = str(text)
    return el


def _append_standard_calendar(
    calendars_el: ET.Element,
    *,
    cal_name: str = "Estándar (Obra España 8h L-V)",
    exceptions: list[dict[str, Any]] | None = None,
) -> None:
    cal = _sub(calendars_el, "Calendar")
    _sub(cal, "UID", "1")
    _sub(cal, "Name", cal_name)
    _sub(cal, "IsBaseCalendar", "1")
    _sub(cal, "IsBaselineCalendar", "0")
    weekdays = _sub(cal, "WeekDays")
    for day_type in range(1, 8):
        wd = _sub(weekdays, "WeekDay")
        _sub(wd, "DayType", str(day_type))
        if day_type in (1, 7):
            _sub(wd, "DayWorking", "0")
        else:
            _sub(wd, "DayWorking", "1")
            wts = _sub(wd, "WorkingTimes")
            wt1 = _sub(wts, "WorkingTime")
            _sub(wt1, "FromTime", "08:00:00")
            _sub(wt1, "ToTime", "13:00:00")
            wt2 = _sub(wts, "WorkingTime")
            _sub(wt2, "FromTime", "14:00:00")
            _sub(wt2, "ToTime", "17:00:00")
    if exceptions:
        ex_container = _sub(cal, "Exceptions")
        for exc_item in exceptions:
            ex_el = _sub(ex_container, "Exception")
            _sub(ex_el, "EnteredByOccurrences", "0")
            tp = _sub(ex_el, "TimePeriod")
            _sub(tp, "FromDate", f"{exc_item['from_date']}T00:00:00")
            _sub(tp, "ToDate", f"{exc_item['to_date']}T23:59:00")
            _sub(ex_el, "Occurrences", "1")
            _sub(ex_el, "Name", str(exc_item.get("name") or "Excepción"))
            _sub(ex_el, "Type", "1")
            day_working = 1 if int(exc_item.get("day_working") or 0) else 0
            _sub(ex_el, "DayWorking", str(day_working))
            if day_working == 1 and exc_item.get("working_times"):
                wts = _sub(ex_el, "WorkingTimes")
                for ft, tt in exc_item["working_times"]:
                    wt = _sub(wts, "WorkingTime")
                    _sub(wt, "FromTime", ft)
                    _sub(wt, "ToTime", tt)


def _compute_outline_numbers(nodes: list[dict[str, Any]]) -> list[str]:
    counters: list[int] = []
    out: list[str] = []
    for node in nodes:
        lvl = max(1, int(node.get("relative_level") or 0) + 1)
        while len(counters) < lvl:
            counters.append(0)
        counters = counters[:lvl]
        counters[-1] += 1
        out.append(".".join(str(x) for x in counters))
    return out


def export_proposal_to_mspdi_xml(
    store: ProposalStore,
    propuesta_id: str | None = None,
    output_path: Path | None = None,
    *,
    fecha_inicio: str = "2027-01-11",
    asignar_recursos: bool = True,
    modo_recursos: str | None = None,
    modo_coste_recursos: str | None = None,
    calendario_config: dict[str, Any] | None = None,
) -> tuple[str, dict[str, Any]]:
    """Exporta una propuesta de ``ProposalStore`` a XML nativo de Microsoft Project (MSPDI)."""
    prop = store.get_proposal_snapshot(propuesta_id)
    if prop is None:
        raise ValueError(
            f"No existe la propuesta {propuesta_id!r}."
            if propuesta_id
            else "No hay ninguna propuesta activa para exportar."
        )

    pid = str(prop["propuesta_id"])
    version = int(prop.get("version") or 1)
    plan = prop.get("plan") or {}
    cfg = prop.get("config") or {}
    cal_cfg = normalize_calendario_config(
        calendario_config
        if calendario_config is not None
        else (prop.get("calendario_config") or default_calendario_config())
    )
    project_title = str(
        cfg.get("nombre_resumen_raiz")
        or plan.get("origen_identificador")
        or f"Propuesta {pid} v{version}"
    ).strip()

    nodes, res_summary = store.prepare_wbs_nodes_for_dump(
        propuesta_id=pid,
        asignar_recursos=asignar_recursos,
        modo_recursos=modo_recursos,
        modo_coste_recursos=modo_coste_recursos,
    )
    if not nodes:
        raise ValueError(f"La propuesta {pid} no contiene nodos WBS exportables.")

    eff_cost_mode = str(
        modo_coste_recursos
        or (res_summary or {}).get("modo_coste_recursos")
        or "conciliar_bac"
    ).strip().lower()

    # Reconstruir fechas CPM deterministas (mismas reglas de red que ProposalStore)
    _, cpm_by_code = store._build_audit_tasks_from_proposal(prop)
    try:
        raw_d0 = date.fromisoformat(str(fecha_inicio).strip()[:10])
    except ValueError:
        raw_d0 = date(2027, 1, 11)
    est_span_years = max(4, int(float(plan.get("duracion_estimada_red_dias") or 0.0) / 180.0) + 4)
    holidays_map = resolve_holidays_for_years(
        cal_cfg, range(raw_d0.year, raw_d0.year + est_span_years)
    )
    base_start = _parse_start_date(fecha_inicio, cal_cfg, holidays_map)

    default_type_en = str(cfg.get("tipo_vinculo_en") or "FS").upper()
    if default_type_en not in _LINK_TYPE_TO_MSPDI:
        default_type_en = "FS"
    default_lag = float(cfg.get("retardo_dias") or 0.0)
    seq_link = bool(cfg.get("vincular_elementos_secuencialmente", True)) and (
        str(cfg.get("modo_red") or "constructiva").lower() != "ninguna"
    )

    uid_by_code: dict[str, int] = {}
    leaf_uids: list[int] = []
    normal_uids: list[int] = []
    for uid, node in enumerate(nodes, start=1):
        code = str(node.get("code") or f"N-{uid}")
        uid_by_code[code] = uid
        ttype = str(node.get("task_type") or "normal").lower()
        if ttype != "resumen":
            leaf_uids.append(uid)
            if ttype == "normal":
                normal_uids.append(uid)

    leaf_uid_set = set(leaf_uids)
    has_explicit_normal_preds = any(
        bool(nodes[u - 1].get("predecessor_codes")) for u in normal_uids
    )

    pred_edges: dict[int, list[tuple[int, str, float]]] = {u: [] for u in leaf_uids}
    succ_edges: dict[int, list[tuple[int, str, float]]] = {u: [] for u in leaf_uids}

    for u in leaf_uids:
        node = nodes[u - 1]
        for raw_p in node.get("predecessor_codes") or []:
            t_code, ltype, lag = parse_wbs_predecessor_spec(
                str(raw_p),
                known_codes=uid_by_code,
                default_type_en=default_type_en,  # type: ignore[arg-type]
                default_lag_days=default_lag,
            )
            p_uid = uid_by_code.get(t_code)
            if p_uid is not None and p_uid != u and p_uid in leaf_uid_set:
                edge = (p_uid, ltype, float(lag))
                if edge not in pred_edges[u]:
                    pred_edges[u].append(edge)
                    succ_edges[p_uid].append((u, ltype, float(lag)))

    if not has_explicit_normal_preds and seq_link and len(normal_uids) > 1:
        for prev_u, curr_u in zip(normal_uids, normal_uids[1:]):
            edge = (prev_u, default_type_en, default_lag)
            if edge not in pred_edges[curr_u]:
                pred_edges[curr_u].append(edge)
                succ_edges[prev_u].append((curr_u, default_type_en, default_lag))

    for u in leaf_uids:
        node = nodes[u - 1]
        if str(node.get("task_type") or "").lower() == "hito" and not pred_edges[u] and seq_link:
            sinks = [x for x in normal_uids if not succ_edges[x]]
            if not sinks and normal_uids:
                sinks = [normal_uids[-1]]
            for sk in sinks:
                if sk != u:
                    pred_edges[u].append((sk, "FS", 0.0))
                    succ_edges[sk].append((u, "FS", 0.0))

    # Pase hacia delante en días laborables para todas las hojas (operativas + hitos)
    dur_by_uid: dict[int, float] = {
        u: (
            0.0
            if str(nodes[u - 1].get("task_type") or "").lower() == "hito"
            else max(0.0, float(nodes[u - 1].get("duration_days") or 0.0))
        )
        for u in leaf_uids
    }
    es_days: dict[int, float] = {}
    ef_days: dict[int, float] = {}
    remaining = list(leaf_uids)
    guard = len(remaining) * 2 + 10
    while remaining and guard > 0:
        guard -= 1
        progressed = False
        nxt_rem: list[int] = []
        for u in remaining:
            edges = pred_edges[u]
            if all(p in ef_days for p, _, _ in edges):
                if not edges:
                    es = 0.0
                else:
                    cands: list[float] = []
                    for p, ltype, lag in edges:
                        if ltype == "FS":
                            cands.append(ef_days[p] + lag)
                        elif ltype == "SS":
                            cands.append(es_days[p] + lag)
                        elif ltype == "FF":
                            cands.append(ef_days[p] + lag - dur_by_uid[u])
                        else:
                            cands.append(es_days[p] + lag - dur_by_uid[u])
                    es = max(0.0, max(cands))
                es_days[u] = es
                ef_days[u] = es + dur_by_uid[u]
                progressed = True
            else:
                nxt_rem.append(u)
        remaining = nxt_rem
        if not progressed:
            break
    for u in remaining:
        code = str(nodes[u - 1].get("code") or "")
        cpm_fb = cpm_by_code.get(code) or {}
        es_days[u] = max(0.0, float(cpm_fb.get("es_dias") or 0.0))
        ef_days[u] = es_days[u] + dur_by_uid[u]

    # Construir catálogo de recursos y asignaciones MSPDI
    res_uid_by_name: dict[str, int] = {}
    resources_list: list[dict[str, Any]] = []
    assignments_list: list[dict[str, Any]] = []
    asg_cost_by_task: dict[int, float] = {}
    task_work_hours: dict[int, float] = {}

    if asignar_recursos:
        for u, node in enumerate(nodes, start=1):
            ttype = str(node.get("task_type") or "normal").lower()
            if ttype != "normal":
                continue
            dur_u = max(0.0, float(dur_by_uid.get(u, 0.0)))
            es_u = es_days.get(u, 0.0)
            ef_u = ef_days.get(u, es_u + dur_u)
            t_start = _add_working_days(
                base_start, es_u, as_finish=False, cal_cfg=cal_cfg, holidays_map=holidays_map
            )
            dur_mins_u = max(0, int(round(dur_u * _MINUTES_PER_DAY)))
            t_finish = (
                advance_work_minutes(t_start, dur_mins_u, cal_cfg, holidays_map)
                if dur_mins_u > 0
                else t_start
            )

            task_asg_cost = 0.0
            task_wh = 0.0
            for spec in node.get("resource_assignments") or []:
                r_name = str(spec.get("nombre_recurso") or "").strip()
                if not r_name:
                    continue
                r_type = str(spec.get("tipo_recurso") or "trabajo").strip().lower()
                is_material = r_type == "material"
                if eff_cost_mode == "solo_horas":
                    rate = 0.0
                    ov_rate = 0.0
                    cpu = 0.0
                else:
                    rate = float(spec.get("tarifa_estandar") or 0.0)
                    ov_rate = float(spec.get("tarifa_horas_extra") or 0.0)
                    cpu = float(spec.get("coste_por_uso") or 0.0)
                units = max(0.01, float(spec.get("unidades") or 1.0))
                max_units = float(spec.get("unidades_maximas") or max(1.0, units))

                if r_name not in res_uid_by_name:
                    r_uid = len(resources_list) + 1
                    res_uid_by_name[r_name] = r_uid
                    resources_list.append(
                        {
                            "uid": r_uid,
                            "name": r_name,
                            "type": 0 if is_material else 1,
                            "group": str(spec.get("grupo") or ""),
                            "max_units": round(max(max_units, units), 2),
                            "std_rate": round(rate, 2),
                            "ov_rate": round(ov_rate, 2),
                            "cost_per_use": round(cpu, 2),
                            "material_label": str(spec.get("etiqueta_material") or ""),
                        }
                    )
                else:
                    r_uid = res_uid_by_name[r_name]
                    res_entry = resources_list[r_uid - 1]
                    if not is_material:
                        res_entry["max_units"] = round(max(float(res_entry["max_units"]), max_units), 2)

                if is_material:
                    work_hours = 0.0
                    asg_cost = round(units * rate + cpu, 2)
                else:
                    work_hours = round(dur_u * 8.0 * units, 2)
                    asg_cost = round(work_hours * rate + cpu, 2)
                    task_wh += work_hours

                task_asg_cost += asg_cost
                assignments_list.append(
                    {
                        "uid": len(assignments_list) + 1,
                        "task_uid": u,
                        "resource_uid": r_uid,
                        "units": round(units, 4),
                        "work_hours": work_hours,
                        "start": t_start,
                        "finish": t_finish,
                        "cost": asg_cost,
                    }
                )
            asg_cost_by_task[u] = round(task_asg_cost, 2)
            task_work_hours[u] = round(task_wh, 2)

    # Calcular fechas, duraciones y costes de nodos hoja y resumen (roll-up jerárquico)
    outline_levels = [max(1, int(n.get("relative_level") or 0) + 1) for n in nodes]
    outline_numbers = _compute_outline_numbers(nodes)
    task_start: dict[int, datetime] = {}
    task_finish: dict[int, datetime] = {}
    task_dur_days: dict[int, float] = {}
    task_fixed_cost: dict[int, float] = {}
    task_total_cost: dict[int, float] = {}

    for u, node in enumerate(nodes, start=1):
        ttype = str(node.get("task_type") or "normal").lower()
        if ttype == "resumen":
            continue
        dur_u = dur_by_uid[u]
        es_u = es_days[u]
        ef_u = ef_days[u]
        if ttype == "hito":
            if es_u > 0.0:
                s_dt = _add_working_days(
                    base_start, es_u, as_finish=True, cal_cfg=cal_cfg, holidays_map=holidays_map
                )
            else:
                s_dt = _add_working_days(
                    base_start, 0.0, as_finish=False, cal_cfg=cal_cfg, holidays_map=holidays_map
                )
            f_dt = s_dt
            task_work_hours.setdefault(u, 0.0)
        else:
            s_dt = _add_working_days(
                base_start, es_u, as_finish=False, cal_cfg=cal_cfg, holidays_map=holidays_map
            )
            dur_mins_u = max(0, int(round(dur_u * _MINUTES_PER_DAY)))
            f_dt = (
                advance_work_minutes(s_dt, dur_mins_u, cal_cfg, holidays_map)
                if dur_mins_u > 0
                else s_dt
            )
            task_work_hours.setdefault(u, 0.0)
        task_start[u] = s_dt
        task_finish[u] = f_dt
        task_dur_days[u] = dur_u

        bac_node = round(float(node.get("cost") or 0.0), 2)
        asg_c = asg_cost_by_task.get(u, 0.0)
        if ttype == "hito":
            task_fixed_cost[u] = 0.0
            task_total_cost[u] = 0.0
        elif not asignar_recursos:
            task_fixed_cost[u] = bac_node
            task_total_cost[u] = bac_node
        elif eff_cost_mode == "solo_horas":
            task_fixed_cost[u] = bac_node
            task_total_cost[u] = round(bac_node + asg_c, 2)
        elif eff_cost_mode == "coste_recursos":
            task_fixed_cost[u] = 0.0
            task_total_cost[u] = asg_c
        else:
            fijo = round(max(0.0, bac_node - asg_c), 2)
            task_fixed_cost[u] = fijo
            task_total_cost[u] = round(asg_c + fijo, 2)

    # Roll-up de tareas resumen de abajo arriba
    for idx_0 in range(len(nodes) - 1, -1, -1):
        u = idx_0 + 1
        if str(nodes[idx_0].get("task_type") or "normal").lower() != "resumen":
            continue
        my_lvl = outline_levels[idx_0]
        child_starts: list[datetime] = []
        child_finishes: list[datetime] = []
        sum_cost = 0.0
        sum_wh = 0.0
        for j in range(idx_0 + 1, len(nodes)):
            if outline_levels[j] <= my_lvl:
                break
            cu = j + 1
            c_type = str(nodes[j].get("task_type") or "normal").lower()
            if c_type == "resumen":
                continue
            if cu in task_start:
                child_starts.append(task_start[cu])
            if cu in task_finish:
                child_finishes.append(task_finish[cu])
            sum_cost += task_total_cost.get(cu, 0.0)
            sum_wh += task_work_hours.get(cu, 0.0)

        s_dt = min(child_starts) if child_starts else base_start
        f_dt = max(child_finishes) if child_finishes else s_dt
        task_start[u] = s_dt
        task_finish[u] = f_dt
        if f_dt <= s_dt:
            task_dur_days[u] = 0.0
        else:
            task_dur_days[u] = count_working_days_between(
                s_dt, f_dt, cal_cfg, holidays_map
            )
        task_fixed_cost[u] = 0.0
        task_total_cost[u] = round(sum_cost, 2)
        task_work_hours[u] = round(sum_wh, 2)

    proj_finish = max(task_finish.values(), default=base_start)
    proj_dur_days = max(ef_days.values(), default=0.0)
    proj_total_cost = round(
        sum(
            task_total_cost.get(u, 0.0)
            for u, n in enumerate(nodes, start=1)
            if str(n.get("task_type") or "normal").lower() != "resumen"
        ),
        2,
    )
    proj_total_work_hours = round(
        sum(
            task_work_hours.get(u, 0.0)
            for u, n in enumerate(nodes, start=1)
            if str(n.get("task_type") or "normal").lower() != "resumen"
        ),
        2,
    )

    ET.register_namespace("", _MSPDI_NS)
    root = ET.Element(f"{{{_MSPDI_NS}}}Project")
    _sub(root, "SaveVersion", "14")
    _sub(root, "Name", project_title)
    _sub(root, "Title", project_title)
    _sub(root, "CreationDate", _fmt_dt(base_start))
    _sub(root, "LastSaved", _fmt_dt(base_start))
    _sub(root, "ScheduleFromStart", "1")
    _sub(root, "StartDate", _fmt_dt(base_start))
    _sub(root, "FinishDate", _fmt_dt(proj_finish))
    _sub(root, "FYStartDate", "1")
    _sub(root, "CriticalSlackLimit", "0")
    _sub(root, "CurrencyDigits", "2")
    _sub(root, "CurrencySymbol", "€")
    _sub(root, "CurrencyCode", "EUR")
    _sub(root, "CalendarUID", "1")
    _sub(root, "DefaultStartTime", "08:00:00")
    _sub(root, "DefaultFinishTime", "17:00:00")
    _sub(root, "MinutesPerDay", str(_MINUTES_PER_DAY))
    _sub(root, "MinutesPerWeek", str(_MINUTES_PER_WEEK))
    _sub(root, "DaysPerMonth", str(_DAYS_PER_MONTH))
    _sub(root, "DefaultTaskType", "1")
    _sub(root, "DefaultFixedCostAccrual", "2")
    _sub(root, "DurationFormat", "7")
    _sub(root, "WorkFormat", "2")
    _sub(root, "EditableActualCosts", "0")
    _sub(root, "AutoAddNewResourcesAndTasks", "1")

    cal_name = (
        calendar_display_name(cal_cfg)
        if is_custom_calendar(cal_cfg)
        else "Estándar (Obra España 8h L-V)"
    )
    mspdi_exceptions = build_mspdi_exceptions(base_start.date(), proj_finish.date(), cal_cfg)
    calendars_el = _sub(root, "Calendars")
    _append_standard_calendar(
        calendars_el,
        cal_name=cal_name,
        exceptions=mspdi_exceptions,
    )

    tasks_el = _sub(root, "Tasks")
    # Tarea resumen raíz UID=0
    t0 = _sub(tasks_el, "Task")
    _sub(t0, "UID", "0")
    _sub(t0, "ID", "0")
    _sub(t0, "Name", project_title)
    _sub(t0, "Active", "1")
    _sub(t0, "Manual", "0")
    _sub(t0, "Type", "1")
    _sub(t0, "IsNull", "0")
    _sub(t0, "WBS", "0")
    _sub(t0, "OutlineNumber", "0")
    _sub(t0, "OutlineLevel", "0")
    _sub(t0, "Priority", "500")
    _sub(t0, "Start", _fmt_dt(base_start))
    _sub(t0, "Finish", _fmt_dt(proj_finish))
    _sub(t0, "Duration", _days_to_iso_duration(proj_dur_days))
    _sub(t0, "DurationFormat", "7")
    _sub(t0, "Work", _hours_to_iso_duration(proj_total_work_hours))
    _sub(t0, "Summary", "1")
    _sub(t0, "Milestone", "0")
    _sub(t0, "Critical", "1")
    _sub(t0, "EffortDriven", "0")
    _sub(t0, "FixedCost", "0")
    _sub(t0, "FixedCostAccrual", "2")
    _sub(t0, "Cost", f"{proj_total_cost:.2f}")

    for idx_0, node in enumerate(nodes):
        u = idx_0 + 1
        code = str(node.get("code") or f"N-{u}")
        ttype = str(node.get("task_type") or "normal").lower()
        is_summary = ttype == "resumen"
        is_milestone = ttype == "hito"
        lvl = outline_levels[idx_0]
        dur_d = task_dur_days.get(u, 0.0)
        cpm_info = cpm_by_code.get(code) or {}
        is_crit = bool(cpm_info.get("critica", False))

        t_el = _sub(tasks_el, "Task")
        _sub(t_el, "UID", str(u))
        _sub(t_el, "ID", str(u))
        _sub(t_el, "Name", str(node.get("name") or code))
        _sub(t_el, "Active", "1")
        _sub(t_el, "Manual", "0")
        _sub(t_el, "Type", "1")
        _sub(t_el, "IsNull", "0")
        _sub(t_el, "WBS", code)
        _sub(t_el, "OutlineNumber", outline_numbers[idx_0])
        _sub(t_el, "OutlineLevel", str(lvl))
        _sub(t_el, "Priority", "500")
        _sub(t_el, "Start", _fmt_dt(task_start[u]))
        _sub(t_el, "Finish", _fmt_dt(task_finish[u]))
        _sub(t_el, "Duration", _days_to_iso_duration(0.0 if is_milestone else dur_d))
        _sub(t_el, "DurationFormat", "7")
        _sub(t_el, "Work", _hours_to_iso_duration(0.0 if is_milestone else task_work_hours.get(u, 0.0)))
        _sub(t_el, "Summary", "1" if is_summary else "0")
        _sub(t_el, "Milestone", "1" if is_milestone else "0")
        _sub(t_el, "Critical", "1" if is_crit else "0")
        _sub(t_el, "EffortDriven", "0")
        _sub(t_el, "FixedCost", f"{task_fixed_cost.get(u, 0.0):.2f}")
        _sub(t_el, "FixedCostAccrual", "2")
        _sub(t_el, "Cost", f"{task_total_cost.get(u, 0.0):.2f}")
        notes_val = str(node.get("notes") or "")
        if notes_val:
            _sub(t_el, "Notes", notes_val)
        for p_uid, ltype, lag in pred_edges.get(u, []):
            pl = _sub(t_el, "PredecessorLink")
            _sub(pl, "PredecessorUID", str(p_uid))
            _sub(pl, "Type", str(_LINK_TYPE_TO_MSPDI.get(ltype, 1)))
            _sub(pl, "CrossProject", "0")
            _sub(pl, "LinkLag", str(int(round(lag * 4800.0))))
            _sub(pl, "LagFormat", "7")

    resources_el = _sub(root, "Resources")
    r0 = _sub(resources_el, "Resource")
    _sub(r0, "UID", "0")
    _sub(r0, "ID", "0")
    _sub(r0, "Type", "1")
    _sub(r0, "IsNull", "0")
    for res in resources_list:
        r_el = _sub(resources_el, "Resource")
        _sub(r_el, "UID", str(res["uid"]))
        _sub(r_el, "ID", str(res["uid"]))
        _sub(r_el, "Name", res["name"])
        _sub(r_el, "Type", str(res["type"]))
        _sub(r_el, "IsNull", "0")
        if res["group"]:
            _sub(r_el, "Group", res["group"])
        if res["type"] == 0 and res["material_label"]:
            _sub(r_el, "MaterialLabel", res["material_label"])
        if res["type"] == 1:
            _sub(r_el, "MaxUnits", f"{res['max_units']:.2f}")
        _sub(r_el, "StandardRate", f"{res['std_rate']:.2f}")
        _sub(r_el, "StandardRateFormat", "2")
        if res["type"] == 1:
            _sub(r_el, "OvertimeRate", f"{res['ov_rate']:.2f}")
            _sub(r_el, "OvertimeRateFormat", "2")
        _sub(r_el, "CostPerUse", f"{res['cost_per_use']:.2f}")
        _sub(r_el, "AccrueAt", "3")
        _sub(r_el, "CalendarUID", "1")

    assignments_el = _sub(root, "Assignments")
    for asg in assignments_list:
        a_el = _sub(assignments_el, "Assignment")
        _sub(a_el, "UID", str(asg["uid"]))
        _sub(a_el, "TaskUID", str(asg["task_uid"]))
        _sub(a_el, "ResourceUID", str(asg["resource_uid"]))
        _sub(a_el, "Units", f"{asg['units']:.4f}")
        work_iso = _hours_to_iso_duration(asg["work_hours"])
        _sub(a_el, "Work", work_iso)
        _sub(a_el, "RegularWork", work_iso)
        _sub(a_el, "RemainingWork", work_iso)
        _sub(a_el, "Start", _fmt_dt(asg["start"]))
        _sub(a_el, "Finish", _fmt_dt(asg["finish"]))
        _sub(a_el, "Cost", f"{asg['cost']:.2f}")

    raw_xml = ET.tostring(root, encoding="utf-8")
    pretty = minidom.parseString(raw_xml).toprettyxml(indent="  ", encoding="UTF-8")
    xml_str = pretty.decode("utf-8")
    # Normalizar cabecera a standalone="yes" compatible con MS Project Desktop
    if xml_str.startswith('<?xml version="1.0" encoding="UTF-8"?>'):
        xml_str = xml_str.replace(
            '<?xml version="1.0" encoding="UTF-8"?>',
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            1,
        )

    if output_path is not None:
        out_p = Path(output_path)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(xml_str, encoding="utf-8")

    summary = {
        "propuesta_id": pid,
        "version": version,
        "nombre_proyecto": project_title,
        "total_tareas": len(nodes),
        "total_resumenes": sum(1 for n in nodes if str(n.get("task_type") or "").lower() == "resumen"),
        "total_operativas": len(normal_uids),
        "total_hitos": len(leaf_uids) - len(normal_uids),
        "total_recursos": len(resources_list),
        "total_asignaciones": len(assignments_list),
        "bac_total_con_ci": proj_total_cost,
        "modo_coste_recursos": eff_cost_mode,
        "fecha_inicio": base_start.date().isoformat(),
        "fecha_fin_estimada": proj_finish.date().isoformat(),
        "duracion_dias": round(proj_dur_days, 2),
        "duracion_meses": round(proj_dur_days / _DAYS_PER_MONTH, 2),
        "calendario": summarize_calendar_window(
            cal_cfg,
            fecha_inicio=base_start.date().isoformat(),
            duracion_red_dias=proj_dur_days,
        ),
        "calendario_excepciones_mspdi": len(mspdi_exceptions),
    }
    return xml_str, summary
