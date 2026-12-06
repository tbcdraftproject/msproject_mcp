"""Analítica temporal de producción mensual, carga de recursos y exportación.

Proporciona modelos Pydantic tipados, utilidades de calendario laboral,
prorrateo y agregación de Curva S (producción planificada, línea base,
valor ganado y coste real), cálculo de capacidad/ocupación de recursos y
exportación nativa a ``.xlsx`` (vía ``formualizer``), ``.csv`` y ``.md``.
"""

from __future__ import annotations

import calendar
import csv
import re
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Literal

import formualizer as fz
from pydantic import BaseModel, Field

_YYYY_MM_RE = re.compile(r"^(\d{4})-(\d{2})$")


def parse_project_datetime(value: Any) -> datetime | None:
    """Normaliza fechas de MS Project (incluidas ``pywintypes.datetime`` aware) a ``datetime`` naive."""
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.replace(tzinfo=None)
    if isinstance(value, date):
        return datetime(value.year, value.month, value.day)
    text = str(value).strip()
    if not text or text.upper() in ("NA", "N/A", "NONE"):
        return None

    ym_match = _YYYY_MM_RE.match(text)
    if ym_match:
        return datetime(int(ym_match.group(1)), int(ym_match.group(2)), 1)

    iso_candidate = text[:-1] + "+00:00" if text.endswith("Z") else text
    try:
        parsed = datetime.fromisoformat(iso_candidate)
        return parsed.replace(tzinfo=None)
    except ValueError:
        pass

    for fmt in (
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d %H:%M",
        "%Y-%m-%d",
        "%d/%m/%Y %H:%M:%S",
        "%d/%m/%Y %H:%M",
        "%d/%m/%Y",
    ):
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            continue
    return None


def parse_project_date(value: Any, end_of_month: bool = False) -> date | None:
    """Convierte un valor de fecha (o ``'YYYY-MM'``) en ``datetime.date``."""
    if isinstance(value, str):
        text = value.strip()
        ym_match = _YYYY_MM_RE.match(text)
        if ym_match:
            year, month = int(ym_match.group(1)), int(ym_match.group(2))
            day = calendar.monthrange(year, month)[1] if end_of_month else 1
            return date(year, month, day)
    dt = parse_project_datetime(value)
    return dt.date() if dt is not None else None


def count_business_days(start_date: date, end_date: date) -> int:
    """Cuenta días laborables estándar (lunes a viernes) entre dos fechas inclusivas."""
    if end_date < start_date:
        return 0
    total_days = (end_date - start_date).days + 1
    full_weeks, remainder = divmod(total_days, 7)
    biz_days = full_weeks * 5
    start_wd = start_date.weekday()
    for offset in range(remainder):
        if (start_wd + offset) % 7 < 5:
            biz_days += 1
    return biz_days


def iter_month_buckets(
    start_date: date, end_date: date
) -> list[tuple[str, date, date]]:
    """Genera cubos mensuales ``('YYYY-MM', inicio_mes, fin_mes)`` cubriendo el rango."""
    if end_date < start_date:
        return []
    buckets: list[tuple[str, date, date]] = []
    year, month = start_date.year, start_date.month
    while (year, month) <= (end_date.year, end_date.month):
        last_day = calendar.monthrange(year, month)[1]
        buckets.append(
            (
                f"{year:04d}-{month:02d}",
                date(year, month, 1),
                date(year, month, last_day),
            )
        )
        if month == 12:
            year += 1
            month = 1
        else:
            month += 1
    return buckets


def iter_week_buckets(
    start_date: date, end_date: date
) -> list[tuple[str, date, date]]:
    """Genera cubos semanales ISO ``('YYYY-Www', lunes, domingo)`` cubriendo el rango."""
    if end_date < start_date:
        return []
    buckets: list[tuple[str, date, date]] = []
    monday = start_date - timedelta(days=start_date.weekday())
    while monday <= end_date:
        sunday = monday + timedelta(days=6)
        iso_year, iso_week, _ = monday.isocalendar()
        buckets.append((f"{iso_year:04d}-W{iso_week:02d}", monday, sunday))
        monday += timedelta(days=7)
    return buckets


def iter_day_buckets(
    start_date: date, end_date: date
) -> list[tuple[str, date, date]]:
    """Genera cubos diarios ``('YYYY-MM-DD', dia, dia)`` cubriendo el rango."""
    if end_date < start_date:
        return []
    buckets: list[tuple[str, date, date]] = []
    current = start_date
    while current <= end_date:
        buckets.append((current.isoformat(), current, current))
        current += timedelta(days=1)
    return buckets


# ---------------------------------------------------------------------------
# Modelos de Evolución de Producción Mensual (Curva S)
# ---------------------------------------------------------------------------


class TaskMonthlyContribution(BaseModel):
    """Contribución individual de una tarea a la producción de un mes."""

    task_id: int
    name: str
    planned_cost: float = 0.0
    earned_value: float = 0.0
    actual_cost: float = 0.0
    planned_work_hours: float = 0.0


class MonthlyProductionPoint(BaseModel):
    """Métricas de producción mensual y acumulada (Curva S) para un mes."""

    period: str
    period_start: str
    period_end: str
    planned_cost: float
    cumulative_planned_cost: float
    planned_pct_month: float
    cumulative_planned_pct: float
    baseline_cost: float = 0.0
    cumulative_baseline_cost: float = 0.0
    earned_value: float = 0.0
    cumulative_earned_value: float = 0.0
    cumulative_earned_pct: float = 0.0
    actual_cost: float = 0.0
    cumulative_actual_cost: float = 0.0
    monthly_variance: float = 0.0
    cumulative_variance: float = 0.0
    spi_cumulative: float | None = None
    cpi_cumulative: float | None = None
    planned_work_hours: float = 0.0
    actual_work_hours: float = 0.0
    active_tasks_count: int = 0
    active_tasks: list[TaskMonthlyContribution] = Field(default_factory=list)


class MonthlyProductionReport(BaseModel):
    """Informe completo de evolución de producción mensual y Curva S."""

    status: Literal["ok"] = "ok"
    project_name: str
    data_source: Literal["timescale_com", "calendar_prorated"]
    scope_chapter_id: int | None = None
    scope_chapter_name: str | None = None
    horizon_start: str | None = None
    horizon_end: str | None = None
    total_months: int = 0
    total_planned_cost: float = 0.0
    total_baseline_cost: float = 0.0
    total_earned_value: float = 0.0
    total_actual_cost: float = 0.0
    overall_economic_progress_pct: float = 0.0
    total_planned_work_hours: float = 0.0
    total_actual_work_hours: float = 0.0
    peak_production_month: str | None = None
    peak_production_amount: float = 0.0
    months: list[MonthlyProductionPoint] = Field(default_factory=list)
    exported_file_path: str | None = None


# ---------------------------------------------------------------------------
# Modelos de Carga de Trabajo de Recursos
# ---------------------------------------------------------------------------


class ResourceAssignmentDetail(BaseModel):
    """Detalle de asignación de un recurso sobre una tarea."""

    assignment_uid: int | str | None = None
    task_id: int
    task_name: str
    resource_id: int
    resource_name: str
    units: float = 1.0
    units_pct: float = 100.0
    work_hours: float = 0.0
    actual_work_hours: float = 0.0
    remaining_work_hours: float = 0.0
    percent_work_complete: float = 0.0
    cost: float = 0.0
    actual_cost: float = 0.0
    start: str | None = None
    finish: str | None = None
    critical_task: bool = False


class ResourceTimephasedPoint(BaseModel):
    """Carga de trabajo y capacidad disponible de un recurso en un periodo."""

    period: str
    period_start: str
    period_end: str
    work_hours: float = 0.0
    actual_work_hours: float = 0.0
    remaining_work_hours: float = 0.0
    available_capacity_hours: float = 0.0
    utilization_pct: float = 0.0
    cost: float = 0.0
    overallocated_in_period: bool = False
    concurrent_tasks: list[str] = Field(default_factory=list)


class ResourceWorkloadItem(BaseModel):
    """Resumen de carga de trabajo, capacidad y coste de un recurso."""

    id: int
    unique_id: int | str | None = None
    name: str
    resource_type: Literal["trabajo", "material", "coste"]
    group: str = ""
    max_units: float = 1.0
    max_units_pct: float = 100.0
    peak_units: float = 0.0
    peak_units_pct: float = 0.0
    overallocated: bool = False
    work_hours: float = 0.0
    work_days_equivalent: float = 0.0
    actual_work_hours: float = 0.0
    remaining_work_hours: float = 0.0
    overtime_work_hours: float = 0.0
    available_capacity_hours: float = 0.0
    utilization_pct: float = 0.0
    cost: float = 0.0
    actual_cost: float = 0.0
    remaining_cost: float = 0.0
    assigned_tasks_count: int = 0
    start: str | None = None
    finish: str | None = None
    overallocated_periods_count: int = 0
    timephased_workload: list[ResourceTimephasedPoint] = Field(default_factory=list)


class ResourceWorkloadReport(BaseModel):
    """Informe agregado de carga de trabajo de recursos del proyecto."""

    status: Literal["ok"] = "ok"
    project_name: str
    hours_per_day: float = 8.0
    time_scale: Literal["mensual", "semanal", "ninguna"] = "mensual"
    total_resources_evaluated: int = 0
    overallocated_resources_count: int = 0
    unassigned_resources_count: int = 0
    total_work_hours: float = 0.0
    total_actual_work_hours: float = 0.0
    total_remaining_work_hours: float = 0.0
    total_overtime_work_hours: float = 0.0
    average_utilization_pct: float = 0.0
    total_cost: float = 0.0
    resources: list[ResourceWorkloadItem] = Field(default_factory=list)


class ResourceAssignmentReport(BaseModel):
    """Detalle completo de asignaciones y cuellos de botella de un recurso."""

    status: Literal["ok"] = "ok"
    project_name: str
    hours_per_day: float = 8.0
    time_scale: Literal["mensual", "semanal", "diaria"] = "mensual"
    resource: ResourceWorkloadItem
    assignments: list[ResourceAssignmentDetail] = Field(default_factory=list)
    overallocated_periods: list[ResourceTimephasedPoint] = Field(default_factory=list)


# ---------------------------------------------------------------------------
# Estructuras intermedias y constructores analíticos
# ---------------------------------------------------------------------------


@dataclass
class TaskProductionInput:
    """Datos normalizados de una tarea hoja para prorrateo mensual."""

    task_id: int
    name: str
    start_date: date | None
    finish_date: date | None
    planned_cost: float = 0.0
    baseline_cost: float = 0.0
    earned_value: float = 0.0
    actual_cost: float = 0.0
    planned_work_hours: float = 0.0
    actual_work_hours: float = 0.0
    percent_complete: float = 0.0


@dataclass
class MonthlyBucketAccum:
    """Acumulador mutable para un cubo mensual durante la agregación."""

    period: str
    period_start: date
    period_end: date
    planned_cost: float = 0.0
    baseline_cost: float = 0.0
    earned_value: float = 0.0
    actual_cost: float = 0.0
    planned_work_hours: float = 0.0
    actual_work_hours: float = 0.0
    active_task_ids: set[int] = field(default_factory=set)
    active_tasks: dict[int, TaskMonthlyContribution] = field(default_factory=dict)

    def add_task_contribution(
        self,
        task_id: int,
        name: str,
        planned_cost: float,
        earned_value: float,
        actual_cost: float,
        planned_work_hours: float,
        include_details: bool,
    ) -> None:
        self.active_task_ids.add(task_id)
        if not include_details:
            return
        existing = self.active_tasks.get(task_id)
        if existing is None:
            self.active_tasks[task_id] = TaskMonthlyContribution(
                task_id=task_id,
                name=name,
                planned_cost=round(planned_cost, 2),
                earned_value=round(earned_value, 2),
                actual_cost=round(actual_cost, 2),
                planned_work_hours=round(planned_work_hours, 2),
            )
        else:
            existing.planned_cost = round(existing.planned_cost + planned_cost, 2)
            existing.earned_value = round(existing.earned_value + earned_value, 2)
            existing.actual_cost = round(existing.actual_cost + actual_cost, 2)
            existing.planned_work_hours = round(
                existing.planned_work_hours + planned_work_hours, 2
            )


def prorate_tasks_to_months(
    tasks: list[TaskProductionInput],
    horizon_start: date,
    horizon_end: date,
    include_task_breakdown: bool = False,
) -> list[MonthlyBucketAccum]:
    """Prorratea costes y horas de tareas hoja por días laborables en cada mes."""
    buckets = [
        MonthlyBucketAccum(period=p, period_start=s, period_end=e)
        for p, s, e in iter_month_buckets(horizon_start, horizon_end)
    ]
    if not buckets:
        return []

    for task in tasks:
        if task.start_date is None and task.finish_date is None:
            continue
        t_start = task.start_date or task.finish_date
        t_finish = task.finish_date or task.start_date
        assert t_start is not None and t_finish is not None
        if t_finish < t_start:
            t_finish = t_start

        if t_finish < horizon_start or t_start > horizon_end:
            continue

        total_bd = count_business_days(t_start, t_finish)
        effective_ev = (
            task.earned_value
            if task.earned_value > 0
            else round(task.planned_cost * (task.percent_complete / 100.0), 4)
        )

        if total_bd <= 0:
            # Hito o tarea de fin de semana: asignar íntegramente al mes de t_start
            target_period = f"{t_start.year:04d}-{t_start.month:02d}"
            for bucket in buckets:
                if bucket.period == target_period:
                    bucket.planned_cost += task.planned_cost
                    bucket.baseline_cost += task.baseline_cost
                    bucket.earned_value += effective_ev
                    bucket.actual_cost += task.actual_cost
                    bucket.planned_work_hours += task.planned_work_hours
                    bucket.actual_work_hours += task.actual_work_hours
                    bucket.add_task_contribution(
                        task_id=task.task_id,
                        name=task.name,
                        planned_cost=task.planned_cost,
                        earned_value=effective_ev,
                        actual_cost=task.actual_cost,
                        planned_work_hours=task.planned_work_hours,
                        include_details=include_task_breakdown,
                    )
                    break
            continue

        for bucket in buckets:
            ov_start = max(t_start, bucket.period_start)
            ov_end = min(t_finish, bucket.period_end)
            if ov_end < ov_start:
                continue
            ov_bd = count_business_days(ov_start, ov_end)
            if ov_bd <= 0:
                continue
            ratio = ov_bd / total_bd
            p_cost = task.planned_cost * ratio
            b_cost = task.baseline_cost * ratio
            e_val = effective_ev * ratio
            a_cost = task.actual_cost * ratio
            p_hrs = task.planned_work_hours * ratio
            a_hrs = task.actual_work_hours * ratio

            bucket.planned_cost += p_cost
            bucket.baseline_cost += b_cost
            bucket.earned_value += e_val
            bucket.actual_cost += a_cost
            bucket.planned_work_hours += p_hrs
            bucket.actual_work_hours += a_hrs
            bucket.add_task_contribution(
                task_id=task.task_id,
                name=task.name,
                planned_cost=p_cost,
                earned_value=e_val,
                actual_cost=a_cost,
                planned_work_hours=p_hrs,
                include_details=include_task_breakdown,
            )

    return buckets


def build_monthly_production_report(
    project_name: str,
    data_source: Literal["timescale_com", "calendar_prorated"],
    buckets: list[MonthlyBucketAccum],
    scope_chapter_id: int | None = None,
    scope_chapter_name: str | None = None,
    horizon_start: date | None = None,
    horizon_end: date | None = None,
) -> MonthlyProductionReport:
    """Construye la Curva S y los KPIs agregados a partir de cubos mensuales."""
    total_planned = round(sum(b.planned_cost for b in buckets), 2)
    total_baseline = round(sum(b.baseline_cost for b in buckets), 2)
    total_earned = round(sum(b.earned_value for b in buckets), 2)
    total_actual = round(sum(b.actual_cost for b in buckets), 2)
    total_planned_hours = round(sum(b.planned_work_hours for b in buckets), 2)
    total_actual_hours = round(sum(b.actual_work_hours for b in buckets), 2)

    cum_planned = 0.0
    cum_baseline = 0.0
    cum_earned = 0.0
    cum_actual = 0.0
    points: list[MonthlyProductionPoint] = []

    for bucket in buckets:
        p_cost = round(bucket.planned_cost, 2)
        b_cost = round(bucket.baseline_cost, 2)
        e_val = round(bucket.earned_value, 2)
        a_cost = round(bucket.actual_cost, 2)
        p_hrs = round(bucket.planned_work_hours, 2)
        a_hrs = round(bucket.actual_work_hours, 2)

        cum_planned = round(cum_planned + p_cost, 2)
        cum_baseline = round(cum_baseline + b_cost, 2)
        cum_earned = round(cum_earned + e_val, 2)
        cum_actual = round(cum_actual + a_cost, 2)

        planned_pct_month = (
            round((p_cost / total_planned) * 100.0, 2) if total_planned > 0 else 0.0
        )
        cum_planned_pct = (
            round((cum_planned / total_planned) * 100.0, 2) if total_planned > 0 else 0.0
        )
        cum_earned_pct = (
            round((cum_earned / total_planned) * 100.0, 2) if total_planned > 0 else 0.0
        )
        spi_cum = round(cum_earned / cum_planned, 4) if cum_planned > 0 else None
        cpi_cum = round(cum_earned / cum_actual, 4) if cum_actual > 0 else None

        points.append(
            MonthlyProductionPoint(
                period=bucket.period,
                period_start=bucket.period_start.isoformat(),
                period_end=bucket.period_end.isoformat(),
                planned_cost=p_cost,
                cumulative_planned_cost=cum_planned,
                planned_pct_month=planned_pct_month,
                cumulative_planned_pct=cum_planned_pct,
                baseline_cost=b_cost,
                cumulative_baseline_cost=cum_baseline,
                earned_value=e_val,
                cumulative_earned_value=cum_earned,
                cumulative_earned_pct=cum_earned_pct,
                actual_cost=a_cost,
                cumulative_actual_cost=cum_actual,
                monthly_variance=round(e_val - p_cost, 2),
                cumulative_variance=round(cum_earned - cum_planned, 2),
                spi_cumulative=spi_cum,
                cpi_cumulative=cpi_cum,
                planned_work_hours=p_hrs,
                actual_work_hours=a_hrs,
                active_tasks_count=len(bucket.active_task_ids),
                active_tasks=sorted(
                    bucket.active_tasks.values(), key=lambda t: t.task_id
                ),
            )
        )

    peak_month: str | None = None
    peak_amount = 0.0
    if points:
        best = max(points, key=lambda p: p.planned_cost)
        if best.planned_cost > 0:
            peak_month = best.period
            peak_amount = best.planned_cost

    overall_progress = (
        round((total_earned / total_planned) * 100.0, 2) if total_planned > 0 else 0.0
    )

    h_start = (
        horizon_start.isoformat()
        if horizon_start is not None
        else (points[0].period_start if points else None)
    )
    h_end = (
        horizon_end.isoformat()
        if horizon_end is not None
        else (points[-1].period_end if points else None)
    )

    return MonthlyProductionReport(
        project_name=project_name,
        data_source=data_source,
        scope_chapter_id=scope_chapter_id,
        scope_chapter_name=scope_chapter_name,
        horizon_start=h_start,
        horizon_end=h_end,
        total_months=len(points),
        total_planned_cost=total_planned,
        total_baseline_cost=total_baseline,
        total_earned_value=total_earned,
        total_actual_cost=total_actual,
        overall_economic_progress_pct=overall_progress,
        total_planned_work_hours=total_planned_hours,
        total_actual_work_hours=total_actual_hours,
        peak_production_month=peak_month,
        peak_production_amount=peak_amount,
        months=points,
    )


def build_resource_timephased_points(
    escala_temporal: Literal["mensual", "semanal", "diaria"],
    horizon_start: date,
    horizon_end: date,
    assignments: list[ResourceAssignmentDetail],
    max_units: float,
    hours_per_day: float,
    timescale_buckets: dict[str, dict[str, float]] | None = None,
) -> list[ResourceTimephasedPoint]:
    """Construye la curva de carga temporal de un recurso (mensual, semanal o diaria)."""
    if escala_temporal == "mensual":
        raw_buckets = iter_month_buckets(horizon_start, horizon_end)
    elif escala_temporal == "semanal":
        raw_buckets = iter_week_buckets(horizon_start, horizon_end)
    else:
        raw_buckets = iter_day_buckets(horizon_start, horizon_end)

    if not raw_buckets:
        return []

    parsed_assignments: list[tuple[ResourceAssignmentDetail, date | None, date | None, int]] = []
    for asg in assignments:
        a_start = parse_project_date(asg.start)
        a_finish = parse_project_date(asg.finish)
        if a_start is not None and a_finish is None:
            a_finish = a_start
        if a_finish is not None and a_start is None:
            a_start = a_finish
        if a_start is not None and a_finish is not None and a_finish < a_start:
            a_finish = a_start
        total_bd = (
            count_business_days(a_start, a_finish)
            if a_start is not None and a_finish is not None
            else 0
        )
        parsed_assignments.append((asg, a_start, a_finish, total_bd))

    points: list[ResourceTimephasedPoint] = []
    for period, b_start, b_end in raw_buckets:
        concurrent_tasks: list[str] = []
        prorated_work = 0.0
        prorated_actual = 0.0
        prorated_cost = 0.0

        for asg, a_start, a_finish, total_bd in parsed_assignments:
            if a_start is None or a_finish is None:
                continue
            if a_finish < b_start or a_start > b_end:
                continue
            if asg.task_name and asg.task_name not in concurrent_tasks:
                concurrent_tasks.append(asg.task_name)

            if timescale_buckets is None:
                ov_start = max(a_start, b_start)
                ov_end = min(a_finish, b_end)
                if total_bd <= 0:
                    ratio = 1.0 if (a_start >= b_start and a_start <= b_end) else 0.0
                else:
                    ov_bd = count_business_days(ov_start, ov_end)
                    ratio = ov_bd / total_bd
                prorated_work += asg.work_hours * ratio
                prorated_actual += asg.actual_work_hours * ratio
                prorated_cost += asg.cost * ratio

        if timescale_buckets is not None:
            tb = timescale_buckets.get(period, {})
            work_hrs = round(float(tb.get("work_hours", 0.0)), 2)
            actual_hrs = round(float(tb.get("actual_work_hours", 0.0)), 2)
            cost_val = round(float(tb.get("cost", 0.0)), 2)
            avail_from_com = float(tb.get("available_capacity_hours", 0.0))
            if avail_from_com > 0:
                avail_hrs = round(avail_from_com, 2)
            else:
                avail_hrs = round(
                    count_business_days(b_start, b_end) * hours_per_day * max(max_units, 0.0),
                    2,
                )
        else:
            work_hrs = round(prorated_work, 2)
            actual_hrs = round(prorated_actual, 2)
            cost_val = round(prorated_cost, 2)
            avail_hrs = round(
                count_business_days(b_start, b_end) * hours_per_day * max(max_units, 0.0),
                2,
            )

        remaining_hrs = round(max(0.0, work_hrs - actual_hrs), 2)
        if avail_hrs > 0:
            util_pct = round((work_hrs / avail_hrs) * 100.0, 2)
            overallocated = work_hrs > (avail_hrs + 1e-4)
        else:
            util_pct = 100.0 if work_hrs > 0 else 0.0
            overallocated = work_hrs > 0

        points.append(
            ResourceTimephasedPoint(
                period=period,
                period_start=b_start.isoformat(),
                period_end=b_end.isoformat(),
                work_hours=work_hrs,
                actual_work_hours=actual_hrs,
                remaining_work_hours=remaining_hrs,
                available_capacity_hours=avail_hrs,
                utilization_pct=util_pct,
                cost=cost_val,
                overallocated_in_period=overallocated,
                concurrent_tasks=concurrent_tasks,
            )
        )

    return points


def _sanitize_filename(name: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9._-]+", "_", name.strip()).strip("_")
    return cleaned or "proyecto"


def export_monthly_production_report(
    report: MonthlyProductionReport,
    formato: Literal["xlsx", "csv", "markdown"],
    output_path: str | Path | None = None,
) -> Path:
    """Exporta el informe de producción mensual a ``.xlsx``, ``.csv`` o ``.md``."""
    ext_map = {"xlsx": "xlsx", "csv": "csv", "markdown": "md"}
    ext = ext_map[formato]
    if output_path is not None and str(output_path).strip():
        target = Path(output_path).expanduser().resolve()
    else:
        slug = _sanitize_filename(report.project_name)
        target = (Path.cwd() / "informes" / f"produccion_mensual_{slug}.{ext}").resolve()

    target.parent.mkdir(parents=True, exist_ok=True)

    if formato == "xlsx":
        _export_production_xlsx(report, target)
    elif formato == "csv":
        _export_production_csv(report, target)
    else:
        _export_production_markdown(report, target)

    return target


def _export_production_xlsx(report: MonthlyProductionReport, target: Path) -> None:
    wb = fz.Workbook()
    sheet = "Produccion_Mensual"
    wb.add_sheet(sheet)

    wb.set_value(sheet, 1, 1, "Informe de Evolución de Producción Mensual")
    wb.set_value(sheet, 2, 1, "Proyecto")
    wb.set_value(sheet, 2, 2, report.project_name)
    wb.set_value(sheet, 3, 1, "Horizonte")
    wb.set_value(
        sheet,
        3,
        2,
        f"{report.horizon_start or '-'} a {report.horizon_end or '-'}",
    )

    headers = [
        "Periodo",
        "Inicio",
        "Fin",
        "Produccion_Planificada",
        "Produccion_Plan_Acumulada",
        "%_Plan_Mes",
        "%_Plan_Acumulado",
        "Linea_Base",
        "Linea_Base_Acumulada",
        "Produccion_Ejecutada_EV",
        "EV_Acumulado",
        "Coste_Real_AC",
        "AC_Acumulado",
        "Desviacion_Acumulada",
        "SPI_Acumulado",
    ]
    for col_idx, header in enumerate(headers, start=1):
        wb.set_value(sheet, 5, col_idx, header)

    start_row = 6
    n_months = len(report.months)
    total_row = start_row + n_months

    for offset, pt in enumerate(report.months):
        r = start_row + offset
        wb.set_value(sheet, r, 1, pt.period)
        wb.set_value(sheet, r, 2, pt.period_start)
        wb.set_value(sheet, r, 3, pt.period_end)
        wb.set_value(sheet, r, 4, float(pt.planned_cost))
        if offset == 0:
            wb.set_formula(sheet, r, 5, f"=D{r}")
            wb.set_formula(sheet, r, 9, f"=H{r}")
            wb.set_formula(sheet, r, 11, f"=J{r}")
            wb.set_formula(sheet, r, 13, f"=L{r}")
        else:
            prev = r - 1
            wb.set_formula(sheet, r, 5, f"=E{prev}+D{r}")
            wb.set_formula(sheet, r, 9, f"=I{prev}+H{r}")
            wb.set_formula(sheet, r, 11, f"=K{prev}+J{r}")
            wb.set_formula(sheet, r, 13, f"=M{prev}+L{r}")

        wb.set_formula(
            sheet,
            r,
            6,
            f"=IF($D${total_row}>0, ROUND(D{r}/$D${total_row}*100, 2), 0)",
        )
        wb.set_formula(
            sheet,
            r,
            7,
            f"=IF($D${total_row}>0, ROUND(E{r}/$D${total_row}*100, 2), 0)",
        )
        wb.set_value(sheet, r, 8, float(pt.baseline_cost))
        wb.set_value(sheet, r, 10, float(pt.earned_value))
        wb.set_value(sheet, r, 12, float(pt.actual_cost))
        wb.set_formula(sheet, r, 14, f"=ROUND(K{r}-E{r}, 2)")
        wb.set_formula(sheet, r, 15, f"=IF(E{r}>0, ROUND(K{r}/E{r}, 4), 0)")

    wb.set_value(sheet, total_row, 1, "TOTAL")
    if n_months > 0:
        last_row = total_row - 1
        wb.set_formula(sheet, total_row, 4, f"=SUM(D{start_row}:D{last_row})")
        wb.set_formula(sheet, total_row, 5, f"=E{last_row}")
        wb.set_formula(sheet, total_row, 6, f"=SUM(F{start_row}:F{last_row})")
        wb.set_formula(sheet, total_row, 7, f"=G{last_row}")
        wb.set_formula(sheet, total_row, 8, f"=SUM(H{start_row}:H{last_row})")
        wb.set_formula(sheet, total_row, 9, f"=I{last_row}")
        wb.set_formula(sheet, total_row, 10, f"=SUM(J{start_row}:J{last_row})")
        wb.set_formula(sheet, total_row, 11, f"=K{last_row}")
        wb.set_formula(sheet, total_row, 12, f"=SUM(L{start_row}:L{last_row})")
        wb.set_formula(sheet, total_row, 13, f"=M{last_row}")
        wb.set_formula(sheet, total_row, 14, f"=N{last_row}")
        wb.set_formula(sheet, total_row, 15, f"=O{last_row}")
    else:
        for col_idx in range(4, 16):
            wb.set_value(sheet, total_row, col_idx, 0.0)

    wb.recalc()
    target.write_bytes(wb.to_xlsx_bytes())


def _export_production_csv(report: MonthlyProductionReport, target: Path) -> None:
    headers = [
        "Periodo",
        "Inicio",
        "Fin",
        "Produccion_Planificada",
        "Produccion_Plan_Acumulada",
        "%_Plan_Mes",
        "%_Plan_Acumulado",
        "Linea_Base",
        "Linea_Base_Acumulada",
        "Produccion_Ejecutada_EV",
        "EV_Acumulado",
        "Coste_Real_AC",
        "AC_Acumulado",
        "Desviacion_Mensual",
        "Desviacion_Acumulada",
        "SPI_Acumulado",
        "CPI_Acumulado",
        "Horas_Planificadas",
        "Horas_Reales",
        "Tareas_Activas",
    ]
    with target.open("w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.writer(fh, delimiter=";")
        writer.writerow(headers)
        for pt in report.months:
            writer.writerow(
                [
                    pt.period,
                    pt.period_start,
                    pt.period_end,
                    pt.planned_cost,
                    pt.cumulative_planned_cost,
                    pt.planned_pct_month,
                    pt.cumulative_planned_pct,
                    pt.baseline_cost,
                    pt.cumulative_baseline_cost,
                    pt.earned_value,
                    pt.cumulative_earned_value,
                    pt.actual_cost,
                    pt.cumulative_actual_cost,
                    pt.monthly_variance,
                    pt.cumulative_variance,
                    pt.spi_cumulative if pt.spi_cumulative is not None else "",
                    pt.cpi_cumulative if pt.cpi_cumulative is not None else "",
                    pt.planned_work_hours,
                    pt.actual_work_hours,
                    pt.active_tasks_count,
                ]
            )


def _export_production_markdown(report: MonthlyProductionReport, target: Path) -> None:
    lines = [
        f"# Evolución de Producción Mensual — {report.project_name}",
        "",
        f"- **Fuente de datos**: `{report.data_source}`",
        f"- **Horizonte**: `{report.horizon_start or '-'}` a `{report.horizon_end or '-'}` ({report.total_months} meses)",
        f"- **Producción total planificada**: {report.total_planned_cost:,.2f} €",
        f"- **Línea base total**: {report.total_baseline_cost:,.2f} €",
        f"- **Producción ejecutada (Valor Ganado / EV)**: {report.total_earned_value:,.2f} € ({report.overall_economic_progress_pct:.2f}%)",
        f"- **Coste real acumulado (AC)**: {report.total_actual_cost:,.2f} €",
        f"- **Mes pico de producción**: {report.peak_production_month or '-'} ({report.peak_production_amount:,.2f} €)",
        "",
        "| Mes | Plan Mes (€) | Plan Acum. (€) | % Acum. | Ejecutado EV (€) | EV Acum. (€) | Coste Real AC (€) | Desv. Acum. (€) | SPI |",
        "| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |",
    ]
    for pt in report.months:
        spi_str = f"{pt.spi_cumulative:.2f}" if pt.spi_cumulative is not None else "-"
        lines.append(
            f"| {pt.period} | {pt.planned_cost:,.2f} | {pt.cumulative_planned_cost:,.2f} | "
            f"{pt.cumulative_planned_pct:.2f}% | {pt.earned_value:,.2f} | {pt.cumulative_earned_value:,.2f} | "
            f"{pt.actual_cost:,.2f} | {pt.cumulative_variance:,.2f} | {spi_str} |"
        )
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
