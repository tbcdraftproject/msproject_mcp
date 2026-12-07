"""Analítica temporal de producción mensual, carga de recursos y exportación.

Proporciona modelos Pydantic tipados, utilidades de calendario laboral,
prorrateo y agregación de Curva S (producción planificada, línea base,
valor ganado y coste real), cálculo de capacidad/ocupación de recursos y
exportación nativa a ``.xlsx`` (vía ``formualizer``), ``.csv`` y ``.md``.
"""

from __future__ import annotations

import calendar
import csv
import heapq
import json
import re
import unicodedata
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Literal

import formualizer as fz
from pydantic import BaseModel, Field

_YYYY_MM_RE = re.compile(r"^(\d{4})-(\d{2})$")


def normalize_search_text(text: str) -> str:
    """Normaliza texto removiendo tildes y convirtiendo a minúsculas."""
    nfkd = unicodedata.normalize("NFKD", text.strip().casefold())
    return "".join(ch for ch in nfkd if not unicodedata.combining(ch))


def parse_project_datetime(value: Any) -> datetime | None:
    """Normaliza fechas de MS Project (incluidas ``pywintypes.datetime`` aware) a ``datetime`` naive."""
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.replace(tzinfo=None)
    if isinstance(value, date):
        return datetime(value.year, value.month, value.day)
    text = str(value).strip()
    if not text or text.upper() in ("NA", "N/A", "N/D", "NODISP", "NONE"):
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


def signed_business_days_diff(reference_date: date, target_date: date) -> float:
    """Calcula días laborables con signo de ``target_date`` respecto a ``reference_date``.

    Un valor positivo indica retraso respecto a ``reference_date``; un valor
    negativo indica adelanto.
    """
    if target_date == reference_date:
        return 0.0
    if target_date > reference_date:
        return float(count_business_days(reference_date + timedelta(days=1), target_date))
    return -float(count_business_days(target_date + timedelta(days=1), reference_date))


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
    resource_type: Literal["trabajo", "material", "coste"] = "trabajo"
    resource_group: str = ""
    material_label: str = ""
    units: float = 1.0
    units_pct: float = 100.0
    work_hours: float = 0.0
    actual_work_hours: float = 0.0
    remaining_work_hours: float = 0.0
    percent_work_complete: float = 0.0
    standard_rate: float | None = None
    standard_rate_label: str | None = None
    overtime_rate: float | None = None
    cost_per_use: float | None = None
    cost_rate_table: str = "A"
    cost: float = 0.0
    actual_cost: float = 0.0
    remaining_cost: float = 0.0
    baseline_cost: float | None = None
    cost_variance: float | None = None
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
    material_label: str = ""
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
    standard_rate: float | None = None
    standard_rate_label: str | None = None
    overtime_rate: float | None = None
    cost_per_use: float | None = None
    cost: float = 0.0
    actual_cost: float = 0.0
    remaining_cost: float = 0.0
    baseline_cost: float | None = None
    cost_variance: float | None = None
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
# Modelos de Equipos Asociados y Desglose de Costes
# ---------------------------------------------------------------------------


class TaskEquipmentAssignmentCost(BaseModel):
    """Detalle económico y operativo de un equipo/recurso asignado a una tarea."""

    resource_id: int
    resource_name: str
    resource_type: Literal["trabajo", "material", "coste"] = "trabajo"
    group: str = ""
    material_label: str = ""
    units: float = 1.0
    units_pct: float = 100.0
    work_hours: float = 0.0
    actual_work_hours: float = 0.0
    remaining_work_hours: float = 0.0
    standard_rate: float | None = None
    standard_rate_label: str | None = None
    overtime_rate: float | None = None
    cost_per_use: float | None = None
    cost_rate_table: str = "A"
    planned_cost: float = 0.0
    actual_cost: float = 0.0
    remaining_cost: float = 0.0
    baseline_cost: float | None = None
    cost_variance: float | None = None


class AggregatedEquipmentCostItem(BaseModel):
    """Resumen agregado de coste y participación de un equipo/recurso en el alcance."""

    resource_id: int
    unique_id: int | str | None = None
    name: str
    resource_type: Literal["trabajo", "material", "coste"] = "trabajo"
    group: str = ""
    material_label: str = ""
    standard_rate: float | None = None
    standard_rate_label: str | None = None
    overtime_rate: float | None = None
    cost_per_use: float | None = None
    max_units: float = 0.0
    peak_units_in_scope: float = 0.0
    tasks_count: int = 0
    critical_tasks_count: int = 0
    task_ids: list[int] = Field(default_factory=list)
    work_hours: float = 0.0
    actual_work_hours: float = 0.0
    remaining_work_hours: float = 0.0
    planned_cost: float = 0.0
    actual_cost: float = 0.0
    remaining_cost: float = 0.0
    baseline_cost: float | None = None
    cost_variance: float | None = None
    share_of_equipment_cost_pct: float = 0.0


class TaskEquipmentCostBreakdown(BaseModel):
    """Desglose económico de una tarea entre costes de equipos y coste fijo."""

    task_id: int
    unique_id: int | str | None = None
    name: str
    duration_days: float = 0.0
    percent_complete: float = 0.0
    is_critical: bool = False
    start: str | None = None
    finish: str | None = None
    total_task_cost: float = 0.0
    actual_task_cost: float = 0.0
    baseline_task_cost: float | None = None
    equipment_cost: float = 0.0
    fixed_cost: float = 0.0
    equipment_count: int = 0
    equipment: list[TaskEquipmentAssignmentCost] = Field(default_factory=list)


class EquipmentCostsReport(BaseModel):
    """Informe completo de equipos asociados y desglose de costes del proyecto."""

    status: Literal["ok"] = "ok"
    project_name: str
    hours_per_day: float = 8.0
    scope_task_id: int | None = None
    scope_task_name: str | None = None
    scope_chapter_id: int | None = None
    scope_chapter_name: str | None = None
    only_critical_filter: bool = False
    resource_type_filter: Literal["trabajo", "material", "coste", "todos"] = "todos"
    group_filter: str | None = None
    total_tasks_evaluated: int = 0
    tasks_with_equipment_count: int = 0
    tasks_without_equipment_count: int = 0
    distinct_equipment_count: int = 0
    total_tasks_cost: float = 0.0
    total_equipment_cost: float = 0.0
    total_actual_equipment_cost: float = 0.0
    total_remaining_equipment_cost: float = 0.0
    total_baseline_equipment_cost: float | None = None
    total_fixed_cost: float = 0.0
    cost_by_resource_type: dict[str, float] = Field(default_factory=dict)
    cost_by_group: dict[str, float] = Field(default_factory=dict)
    equipment_summary: list[AggregatedEquipmentCostItem] = Field(default_factory=list)
    tasks_breakdown: list[TaskEquipmentCostBreakdown] = Field(default_factory=list)


# ---------------------------------------------------------------------------
# Modelos de Ruta Crítica, Holguras (CPM), Cadena Conductora y Línea Base
# ---------------------------------------------------------------------------


class PredecessorLink(BaseModel):
    """Vínculo de precedencia normalizado entre tareas."""

    predecessor_id: int
    link_type: Literal["FS", "SS", "FF", "SF"] = "FS"
    lag_days: float = 0.0
    raw_token: str = ""


class CriticalPathTaskItem(BaseModel):
    """Detalle analítico de una tarea evaluada en el análisis CPM de ruta crítica."""

    id: int
    unique_id: int | str | None = None
    name: str
    duration_days: float
    percent_complete: float
    cost: float = 0.0
    start: str | None = None
    finish: str | None = None
    predecessors: str = ""
    parsed_predecessors: list[PredecessorLink] = Field(default_factory=list)
    successor_ids: list[int] = Field(default_factory=list)
    driving_predecessor_id: int | None = None
    is_critical: bool = False
    is_near_critical: bool = False
    slack_source: Literal["msproject", "cpm_calculated"] = "cpm_calculated"
    total_slack_days: float = 0.0
    free_slack_days: float = 0.0
    negative_slack: bool = False
    cpm_early_start_days: float = 0.0
    cpm_early_finish_days: float = 0.0
    cpm_late_start_days: float = 0.0
    cpm_late_finish_days: float = 0.0
    cpm_total_float_days: float = 0.0
    cpm_free_float_days: float = 0.0
    baseline_start: str | None = None
    baseline_finish: str | None = None
    baseline_duration_days: float | None = None
    baseline_cost: float | None = None
    finish_variance_working_days: float | None = None
    finish_variance_calendar_days: int | None = None
    duration_variance_days: float | None = None
    cost_variance: float | None = None
    was_critical_in_baseline: bool | None = None
    resource_names: list[str] = Field(default_factory=list)
    equipment_cost: float = 0.0
    fixed_cost: float = 0.0
    associated_equipment: list[TaskEquipmentAssignmentCost] = Field(default_factory=list)


class CriticalChainStep(BaseModel):
    """Paso secuencial dentro de la cadena crítica conductora."""

    step: int
    task_id: int
    name: str
    duration_days: float
    percent_complete: float
    start: str | None = None
    finish: str | None = None
    link_from_previous: str | None = None
    total_slack_days: float = 0.0
    finish_variance_working_days: float | None = None


class BaselineCriticalComparison(BaseModel):
    """Comparativa de la ruta crítica actual frente a la línea base guardada."""

    has_baseline: bool = False
    tasks_with_baseline_count: int = 0
    baseline_project_finish: str | None = None
    current_project_finish: str | None = None
    project_finish_variance_working_days: float | None = None
    project_finish_variance_calendar_days: int | None = None
    baseline_critical_task_ids: list[int] = Field(default_factory=list)
    newly_critical_task_ids: list[int] = Field(default_factory=list)
    no_longer_critical_task_ids: list[int] = Field(default_factory=list)
    remained_critical_task_ids: list[int] = Field(default_factory=list)
    critical_path_shifted: bool = False
    delayed_critical_tasks_count: int = 0
    max_critical_delay_working_days: float = 0.0
    top_delayed_critical_tasks: list[CriticalPathTaskItem] = Field(default_factory=list)


class CriticalPathReport(BaseModel):
    """Informe completo de análisis de ruta crítica, holguras, cadena y línea base."""

    status: Literal["ok"] = "ok"
    project_name: str
    hours_per_day: float = 8.0
    scope_chapter_id: int | None = None
    scope_chapter_name: str | None = None
    near_critical_threshold_days: float = 5.0
    only_pending_filter: bool = False
    total_leaf_tasks_evaluated: int = 0
    has_dependency_cycle: bool = False
    unlinked_tasks_count: int = 0
    project_start: str | None = None
    project_finish: str | None = None
    cpm_network_duration_days: float = 0.0
    critical_tasks_count: int = 0
    critical_pending_count: int = 0
    critical_completed_count: int = 0
    negative_slack_tasks_count: int = 0
    near_critical_tasks_count: int = 0
    critical_path_cost: float = 0.0
    critical_path_equipment_cost: float = 0.0
    critical_path_fixed_cost: float = 0.0
    critical_chain_task_ids: list[int] = Field(default_factory=list)
    critical_chain_duration_days: float = 0.0
    critical_chain: list[CriticalChainStep] = Field(default_factory=list)
    critical_path_equipment: list[AggregatedEquipmentCostItem] = Field(default_factory=list)
    critical_tasks: list[CriticalPathTaskItem] = Field(default_factory=list)
    near_critical_tasks: list[CriticalPathTaskItem] = Field(default_factory=list)
    baseline_comparison: BaselineCriticalComparison = Field(
        default_factory=BaselineCriticalComparison
    )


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


# ---------------------------------------------------------------------------
# Motor CPM, parser de predecesoras, cadena crítica y comparativa línea base
# ---------------------------------------------------------------------------

_PREDECESSOR_TOKEN_RE = re.compile(
    r"(?:^|[\s,;]+)"
    r"(?P<token>"
    r"(?P<id>\d+)"
    r"\s*(?P<type>FS|FC|SS|CC|FF|SF|CF)?"
    r"(?:\s*(?P<sign>[+-])\s*"
    r"(?P<num>\d+(?:\.\d+|,\d+(?=\s*(?:%|(?:em|eh|ed|ew|mes(?:es)?|mons?|semanas?|sems?|wks?|w|s|d[ií]as?|days?|d|horas?|hrs?|h|mins?|m)\b)))?)"
    r"\s*(?P<unit>%(?!\w)|(?:em|eh|ed|ew|mes(?:es)?|mons?|semanas?|sems?|wks?|w|s|d[ií]as?|days?|d|horas?|hrs?|h|mins?|m)\b)?"
    r")?"
    r")(?=$|[\s,;])",
    re.IGNORECASE,
)

_LINK_TYPE_MAP: dict[str, Literal["FS", "SS", "FF", "SF"]] = {
    "FS": "FS",
    "FC": "FS",
    "SS": "SS",
    "CC": "SS",
    "FF": "FF",
    "SF": "SF",
    "CF": "SF",
}


def _clean_float(val: float) -> float:
    rounded = round(float(val), 2)
    return 0.0 if abs(rounded) < 1e-9 else rounded


def parse_predecessor_links(
    raw: str,
    hours_per_day: float = 8.0,
    durations_by_id: dict[int, float] | None = None,
) -> list[PredecessorLink]:
    """Parsea la cadena de predecesoras de MS Project (ES/EN) a vínculos normalizados."""
    if not raw or not str(raw).strip():
        return []
    text = str(raw).strip()
    hours = float(hours_per_day) if hours_per_day and hours_per_day > 0 else 8.0
    links: list[PredecessorLink] = []

    for match in _PREDECESSOR_TOKEN_RE.finditer(text):
        pred_id = int(match.group("id"))
        raw_type = (match.group("type") or "FS").upper()
        norm_type = _LINK_TYPE_MAP.get(raw_type, "FS")

        lag_days = 0.0
        sign_str = match.group("sign")
        num_str = match.group("num")
        unit_str = (match.group("unit") or "").strip().lower()

        if sign_str and num_str:
            mag = float(num_str.replace(",", "."))
            if unit_str == "%":
                pred_dur = (
                    float(durations_by_id.get(pred_id, 0.0))
                    if durations_by_id is not None
                    else 0.0
                )
                lag_days = (mag / 100.0) * pred_dur
            elif unit_str in ("m", "min", "mins", "em"):
                lag_days = mag / (hours * 60.0)
            elif unit_str in ("h", "hr", "hrs", "hora", "horas", "eh"):
                lag_days = mag / hours
            elif unit_str in ("s", "sem", "sems", "semana", "semanas", "w", "wk", "wks", "ew"):
                lag_days = mag * 5.0
            elif unit_str in ("mes", "meses", "mon", "mons"):
                lag_days = mag * 20.0
            else:
                # "", "d", "dia", "día", "dias", "días", "day", "days", "ed"
                lag_days = mag
            if sign_str == "-":
                lag_days = -lag_days

        links.append(
            PredecessorLink(
                predecessor_id=pred_id,
                link_type=norm_type,
                lag_days=_clean_float(lag_days),
                raw_token=match.group("token").strip(),
            )
        )
    return links


@dataclass
class TaskCriticalInput:
    """Datos normalizados de una tarea hoja para el análisis de ruta crítica."""

    task_id: int
    unique_id: int | str | None = None
    name: str = ""
    duration_days: float = 0.0
    percent_complete: float = 0.0
    cost: float = 0.0
    start: str | None = None
    finish: str | None = None
    predecessors: str = ""
    critical_flag: bool = False
    msproject_total_slack_days: float | None = None
    msproject_free_slack_days: float | None = None
    baseline_start: str | None = None
    baseline_finish: str | None = None
    baseline_duration_days: float | None = None
    baseline_cost: float | None = None
    resource_names: list[str] = field(default_factory=list)
    fixed_cost: float | None = None
    equipment_assignments: list[TaskEquipmentAssignmentCost] = field(default_factory=list)


def _link_constraint_es(
    link_type: Literal["FS", "SS", "FF", "SF"],
    lag_days: float,
    pred_es: float,
    pred_ef: float,
    succ_dur: float,
) -> float:
    if link_type == "FS":
        return pred_ef + lag_days
    if link_type == "SS":
        return pred_es + lag_days
    if link_type == "FF":
        return pred_ef + lag_days - succ_dur
    # SF
    return pred_es + lag_days - succ_dur


def _run_cpm_network(
    task_ids: list[int],
    durations_by_id: dict[int, float],
    incoming_links: dict[int, list[PredecessorLink]],
    outgoing_links: dict[int, list[tuple[int, PredecessorLink]]],
) -> dict[str, Any]:
    """Ejecuta ordenación topológica (tolerante a ciclos) y pasadas CPM ida/vuelta."""
    in_degree: dict[int, int] = {
        tid: len(incoming_links.get(tid, ())) for tid in task_ids
    }
    heap: list[int] = [tid for tid in task_ids if in_degree[tid] == 0]
    heapq.heapify(heap)

    topo_order: list[int] = []
    visited: set[int] = set()
    has_cycle = False

    while len(topo_order) < len(task_ids):
        if not heap:
            has_cycle = True
            remaining = [tid for tid in task_ids if tid not in visited]
            remaining.sort(key=lambda tid: (in_degree[tid], tid))
            heapq.heappush(heap, remaining[0])

        u = heapq.heappop(heap)
        if u in visited:
            continue
        visited.add(u)
        topo_order.append(u)
        for v, _link in outgoing_links.get(u, ()):
            if v in visited:
                continue
            in_degree[v] = max(0, in_degree[v] - 1)
            if in_degree[v] == 0:
                heapq.heappush(heap, v)

    rank: dict[int, int] = {tid: idx for idx, tid in enumerate(topo_order)}
    dur: dict[int, float] = {
        tid: max(0.0, float(durations_by_id.get(tid, 0.0))) for tid in task_ids
    }

    # Pasada hacia adelante (Forward Pass)
    es: dict[int, float] = {}
    ef: dict[int, float] = {}
    for v in topo_order:
        v_es = 0.0
        v_dur = dur[v]
        for link in incoming_links.get(v, ()):
            u = link.predecessor_id
            if rank[u] >= rank[v]:
                continue
            cand = _link_constraint_es(link.link_type, link.lag_days, es[u], ef[u], v_dur)
            if cand > v_es:
                v_es = cand
        es[v] = v_es
        ef[v] = v_es + v_dur

    project_ef = max(ef.values(), default=0.0)

    # Pasada hacia atrás (Backward Pass)
    ls: dict[int, float] = {}
    lf: dict[int, float] = {}
    for u in reversed(topo_order):
        u_dur = dur[u]
        u_lf = project_ef
        u_ls = project_ef - u_dur
        for v, link in outgoing_links.get(u, ()):
            if rank[u] >= rank[v]:
                continue
            if link.link_type == "FS":
                lf_cand = ls[v] - link.lag_days
                ls_cand = lf_cand - u_dur
            elif link.link_type == "SS":
                ls_cand = ls[v] - link.lag_days
                lf_cand = ls_cand + u_dur
            elif link.link_type == "FF":
                lf_cand = lf[v] - link.lag_days
                ls_cand = lf_cand - u_dur
            else:  # SF
                ls_cand = lf[v] - link.lag_days
                lf_cand = ls_cand + u_dur
            if ls_cand < u_ls:
                u_ls = ls_cand
                u_lf = lf_cand
        ls[u] = u_ls
        lf[u] = u_lf

    total_float: dict[int, float] = {
        tid: _clean_float(ls[tid] - es[tid]) for tid in task_ids
    }

    free_float: dict[int, float] = {}
    for u in task_ids:
        valid_out = [
            (v, link) for v, link in outgoing_links.get(u, ()) if rank[u] < rank[v]
        ]
        if not valid_out:
            free_float[u] = _clean_float(project_ef - ef[u])
            continue
        diffs: list[float] = []
        for v, link in valid_out:
            if link.link_type == "FS":
                diffs.append(es[v] - (ef[u] + link.lag_days))
            elif link.link_type == "SS":
                diffs.append(es[v] - (es[u] + link.lag_days))
            elif link.link_type == "FF":
                diffs.append(ef[v] - (ef[u] + link.lag_days))
            else:  # SF
                diffs.append(ef[v] - (es[u] + link.lag_days))
        min_diff = min(diffs)
        if total_float[u] >= 0.0 and min_diff < 0.0 and abs(min_diff) < 1e-6:
            min_diff = 0.0
        free_float[u] = _clean_float(min_diff)

    return {
        "topo_order": topo_order,
        "rank": rank,
        "has_cycle": has_cycle,
        "es": es,
        "ef": ef,
        "ls": ls,
        "lf": lf,
        "project_ef": project_ef,
        "total_float": total_float,
        "free_float": free_float,
    }


def _format_link_step(pred_id: int, link: PredecessorLink) -> str:
    lag_txt = ""
    if abs(link.lag_days) >= 1e-6:
        lag_txt = f"{link.lag_days:+g}d"
    return f"{pred_id}{link.link_type}{lag_txt}"


def build_critical_path_report(
    *,
    project_name: str,
    hours_per_day: float,
    tasks: list[TaskCriticalInput],
    umbral_holgura_dias: float = 5.0,
    scope_chapter_id: int | None = None,
    scope_chapter_name: str | None = None,
    incluir_casi_criticas: bool = True,
    solo_pendientes: bool = False,
    resource_catalog: dict[int, dict[str, Any]] | None = None,
) -> CriticalPathReport:
    """Construye el informe integral CPM de ruta crítica, holguras y línea base."""
    hours = float(hours_per_day) if hours_per_day and hours_per_day > 0 else 8.0
    threshold = max(0.0, float(umbral_holgura_dias))

    if not tasks:
        return CriticalPathReport(
            project_name=project_name,
            hours_per_day=hours,
            scope_chapter_id=scope_chapter_id,
            scope_chapter_name=scope_chapter_name,
            near_critical_threshold_days=threshold,
            only_pending_filter=solo_pendientes,
        )

    task_by_id: dict[int, TaskCriticalInput] = {t.task_id: t for t in tasks}
    task_ids = [t.task_id for t in tasks]
    durations_by_id: dict[int, float] = {
        t.task_id: max(0.0, float(t.duration_days)) for t in tasks
    }

    parsed_by_id: dict[int, list[PredecessorLink]] = {}
    incoming_links: dict[int, list[PredecessorLink]] = {tid: [] for tid in task_ids}
    outgoing_links: dict[int, list[tuple[int, PredecessorLink]]] = {
        tid: [] for tid in task_ids
    }
    successor_ids_map: dict[int, set[int]] = {tid: set() for tid in task_ids}

    for t in tasks:
        parsed = parse_predecessor_links(
            t.predecessors,
            hours_per_day=hours,
            durations_by_id=durations_by_id,
        )
        parsed_by_id[t.task_id] = parsed
        for link in parsed:
            if link.predecessor_id in task_by_id and link.predecessor_id != t.task_id:
                incoming_links[t.task_id].append(link)
                outgoing_links[link.predecessor_id].append((t.task_id, link))
                successor_ids_map[link.predecessor_id].add(t.task_id)

    cpm = _run_cpm_network(task_ids, durations_by_id, incoming_links, outgoing_links)
    rank: dict[int, int] = cpm["rank"]
    es: dict[int, float] = cpm["es"]
    ef: dict[int, float] = cpm["ef"]
    ls: dict[int, float] = cpm["ls"]
    lf: dict[int, float] = cpm["lf"]
    cpm_tf: dict[int, float] = cpm["total_float"]
    cpm_ff: dict[int, float] = cpm["free_float"]

    any_msp_critical = any(bool(t.critical_flag) for t in tasks)

    slack_source_map: dict[int, Literal["msproject", "cpm_calculated"]] = {}
    total_slack_map: dict[int, float] = {}
    free_slack_map: dict[int, float] = {}
    is_critical_map: dict[int, bool] = {}

    for t in tasks:
        tid = t.task_id
        if t.msproject_total_slack_days is not None:
            slack_source_map[tid] = "msproject"
            ts = _clean_float(t.msproject_total_slack_days)
            total_slack_map[tid] = ts
            if t.msproject_free_slack_days is not None:
                free_slack_map[tid] = _clean_float(t.msproject_free_slack_days)
            else:
                free_slack_map[tid] = _clean_float(min(ts, cpm_ff[tid]))
        else:
            slack_source_map[tid] = "cpm_calculated"
            total_slack_map[tid] = cpm_tf[tid]
            free_slack_map[tid] = cpm_ff[tid]

        is_critical_map[tid] = (
            bool(t.critical_flag) if any_msp_critical else (total_slack_map[tid] <= 0.0)
        )

    # Identifica predecesora conductora (driving predecessor) por tarea
    driving_pred_map: dict[int, tuple[int, PredecessorLink] | None] = {}
    for t in tasks:
        tid = t.task_id
        candidates: list[tuple[tuple[float, int, float, int], int, PredecessorLink]] = []
        for link in incoming_links[tid]:
            u = link.predecessor_id
            if rank[u] >= rank[tid]:
                continue
            cand = _link_constraint_es(
                link.link_type, link.lag_days, es[u], ef[u], durations_by_id[tid]
            )
            if cand >= es[tid] - 1e-6:
                score = (
                    round(cand, 6),
                    1 if is_critical_map[u] else 0,
                    -total_slack_map[u],
                    -u,
                )
                candidates.append((score, u, link))
        if candidates:
            candidates.sort(key=lambda item: item[0], reverse=True)
            _, best_u, best_link = candidates[0]
            driving_pred_map[tid] = (best_u, best_link)
        else:
            driving_pred_map[tid] = None

    # Línea base: varianzas por tarea y comparación de ruta crítica
    tasks_with_baseline = [
        t for t in tasks if t.baseline_start is not None or t.baseline_finish is not None
    ]
    has_baseline = len(tasks_with_baseline) > 0
    was_critical_map: dict[int, bool | None] = {tid: None for tid in task_ids}
    baseline_project_finish_str: str | None = None
    max_baseline_finish_date: date | None = None

    if has_baseline:
        baseline_durations = {
            t.task_id: (
                max(0.0, float(t.baseline_duration_days))
                if t.baseline_duration_days is not None
                else durations_by_id[t.task_id]
            )
            for t in tasks
        }
        base_cpm = _run_cpm_network(
            task_ids, baseline_durations, incoming_links, outgoing_links
        )
        for t in tasks:
            has_task_base = (
                t.baseline_start is not None or t.baseline_finish is not None
            )
            was_critical_map[t.task_id] = (
                bool(base_cpm["total_float"][t.task_id] <= 0.0)
                if has_task_base
                else False
            )
            bf_date = parse_project_date(t.baseline_finish)
            if bf_date is not None and (
                max_baseline_finish_date is None or bf_date > max_baseline_finish_date
            ):
                max_baseline_finish_date = bf_date
                baseline_project_finish_str = t.baseline_finish

    # Fechas extremas del proyecto actual y construcción de items
    min_start_date: date | None = None
    project_start_str: str | None = None
    max_finish_date: date | None = None
    project_finish_str: str | None = None

    items_by_id: dict[int, CriticalPathTaskItem] = {}
    for t in tasks:
        tid = t.task_id
        s_date = parse_project_date(t.start)
        f_date = parse_project_date(t.finish)
        if s_date is not None and (min_start_date is None or s_date < min_start_date):
            min_start_date = s_date
            project_start_str = t.start
        if f_date is not None and (max_finish_date is None or f_date > max_finish_date):
            max_finish_date = f_date
            project_finish_str = t.finish

        bf_date = parse_project_date(t.baseline_finish)
        fin_var_work: float | None = None
        fin_var_cal: int | None = None
        if bf_date is not None and f_date is not None:
            fin_var_work = _clean_float(signed_business_days_diff(bf_date, f_date))
            fin_var_cal = (f_date - bf_date).days

        dur_var: float | None = None
        if t.baseline_duration_days is not None:
            dur_var = _clean_float(float(t.duration_days) - float(t.baseline_duration_days))

        cost_var: float | None = None
        if t.baseline_cost is not None:
            cost_var = _clean_float(float(t.cost) - float(t.baseline_cost))

        is_crit = is_critical_map[tid]
        ts = total_slack_map[tid]
        is_near = (not is_crit) and (t.percent_complete < 100.0) and (ts <= threshold)
        dp_info = driving_pred_map[tid]

        eq_asgs = sorted(
            t.equipment_assignments,
            key=lambda a: (-a.planned_cost, a.resource_id),
        )
        eq_cost = _clean_float(sum(a.planned_cost for a in eq_asgs))
        if t.fixed_cost is not None:
            f_cost = _clean_float(t.fixed_cost)
        else:
            f_cost = _clean_float(max(0.0, float(t.cost) - eq_cost))
        res_names = (
            list(t.resource_names)
            if t.resource_names
            else [a.resource_name for a in eq_asgs if a.resource_name]
        )

        items_by_id[tid] = CriticalPathTaskItem(
            id=tid,
            unique_id=t.unique_id,
            name=t.name,
            duration_days=_clean_float(t.duration_days),
            percent_complete=_clean_float(t.percent_complete),
            cost=_clean_float(t.cost),
            start=t.start,
            finish=t.finish,
            predecessors=t.predecessors,
            parsed_predecessors=parsed_by_id[tid],
            successor_ids=sorted(successor_ids_map[tid]),
            driving_predecessor_id=dp_info[0] if dp_info is not None else None,
            is_critical=is_crit,
            is_near_critical=is_near,
            slack_source=slack_source_map[tid],
            total_slack_days=ts,
            free_slack_days=free_slack_map[tid],
            negative_slack=(ts < 0.0),
            cpm_early_start_days=_clean_float(es[tid]),
            cpm_early_finish_days=_clean_float(ef[tid]),
            cpm_late_start_days=_clean_float(ls[tid]),
            cpm_late_finish_days=_clean_float(lf[tid]),
            cpm_total_float_days=cpm_tf[tid],
            cpm_free_float_days=cpm_ff[tid],
            baseline_start=t.baseline_start,
            baseline_finish=t.baseline_finish,
            baseline_duration_days=(
                _clean_float(t.baseline_duration_days)
                if t.baseline_duration_days is not None
                else None
            ),
            baseline_cost=(
                _clean_float(t.baseline_cost) if t.baseline_cost is not None else None
            ),
            finish_variance_working_days=fin_var_work,
            finish_variance_calendar_days=fin_var_cal,
            duration_variance_days=dur_var,
            cost_variance=cost_var,
            was_critical_in_baseline=was_critical_map[tid],
            resource_names=res_names,
            equipment_cost=eq_cost,
            fixed_cost=f_cost,
            associated_equipment=eq_asgs,
        )

    # Reconstrucción de la cadena crítica conductora desde la tarea terminal más tardía
    all_crit_items = [item for item in items_by_id.values() if item.is_critical]
    anchor_pool = all_crit_items if all_crit_items else list(items_by_id.values())
    anchor_task = max(
        anchor_pool,
        key=lambda item: (
            round(ef[item.id], 6),
            parse_project_date(item.finish) or date.min,
            -total_slack_map[item.id],
            item.id,
        ),
    )

    reversed_chain: list[tuple[int, str | None]] = []
    curr_id: int | None = anchor_task.id
    seen_chain: set[int] = set()
    require_critical_preds = bool(all_crit_items)

    while curr_id is not None and curr_id not in seen_chain:
        seen_chain.add(curr_id)
        pred_candidates: list[
            tuple[tuple[int, int, float, float, int], int, PredecessorLink]
        ] = []
        for link in incoming_links[curr_id]:
            u = link.predecessor_id
            if u in seen_chain or rank[u] >= rank[curr_id]:
                continue
            cand = _link_constraint_es(
                link.link_type,
                link.lag_days,
                es[u],
                ef[u],
                durations_by_id[curr_id],
            )
            is_tight = 1 if cand >= es[curr_id] - 1e-6 else 0
            u_crit = 1 if is_critical_map[u] else 0
            if require_critical_preds and any_msp_critical and not is_critical_map[u]:
                continue
            if not is_tight and not (require_critical_preds and is_critical_map[u]):
                continue
            score = (
                u_crit,
                is_tight,
                round(cand, 6),
                -total_slack_map[u],
                -u,
            )
            pred_candidates.append((score, u, link))

        if pred_candidates:
            pred_candidates.sort(key=lambda entry: entry[0], reverse=True)
            _, best_u, best_link = pred_candidates[0]
            reversed_chain.append((curr_id, _format_link_step(best_u, best_link)))
            curr_id = best_u
        else:
            reversed_chain.append((curr_id, None))
            curr_id = None

    reversed_chain.reverse()
    critical_chain: list[CriticalChainStep] = []
    for idx, (tid, link_label) in enumerate(reversed_chain, start=1):
        it = items_by_id[tid]
        critical_chain.append(
            CriticalChainStep(
                step=idx,
                task_id=tid,
                name=it.name,
                duration_days=it.duration_days,
                percent_complete=it.percent_complete,
                start=it.start,
                finish=it.finish,
                link_from_previous=link_label,
                total_slack_days=it.total_slack_days,
                finish_variance_working_days=it.finish_variance_working_days,
            )
        )

    critical_chain_task_ids = [s.task_id for s in critical_chain]
    critical_chain_duration_days = _clean_float(
        sum(s.duration_days for s in critical_chain)
    )

    unlinked_count = 0
    if len(tasks) > 1:
        unlinked_count = sum(
            1
            for tid in task_ids
            if not incoming_links[tid] and not successor_ids_map[tid]
        )

    all_crit_sorted = sorted(
        all_crit_items,
        key=lambda item: (es[item.id], item.start or "", item.id),
    )
    all_near_items = [
        item for item in items_by_id.values() if item.is_near_critical
    ]
    all_near_sorted = sorted(
        all_near_items,
        key=lambda item: (item.total_slack_days, es[item.id], item.id),
    )

    crit_pending_count = sum(1 for item in all_crit_sorted if item.percent_complete < 100.0)
    crit_completed_count = len(all_crit_sorted) - crit_pending_count
    neg_slack_count = sum(1 for item in items_by_id.values() if item.negative_slack)
    crit_cost = _clean_float(sum(item.cost for item in all_crit_sorted))
    crit_eq_cost = _clean_float(sum(item.equipment_cost for item in all_crit_sorted))
    crit_fixed_cost = _clean_float(sum(item.fixed_cost for item in all_crit_sorted))
    crit_path_equipment = aggregate_equipment_items(
        [(item.id, True, item.associated_equipment) for item in all_crit_sorted],
        resource_catalog=resource_catalog,
    )

    filtered_critical = (
        [item for item in all_crit_sorted if item.percent_complete < 100.0]
        if solo_pendientes
        else all_crit_sorted
    )
    filtered_near = (
        (
            [item for item in all_near_sorted if item.percent_complete < 100.0]
            if solo_pendientes
            else all_near_sorted
        )
        if incluir_casi_criticas
        else []
    )

    # Comparativa frente a línea base
    baseline_comparison = BaselineCriticalComparison(
        has_baseline=has_baseline,
        tasks_with_baseline_count=len(tasks_with_baseline),
        baseline_project_finish=baseline_project_finish_str,
        current_project_finish=project_finish_str,
    )
    if has_baseline:
        if max_baseline_finish_date is not None and max_finish_date is not None:
            baseline_comparison.project_finish_variance_working_days = _clean_float(
                signed_business_days_diff(max_baseline_finish_date, max_finish_date)
            )
            baseline_comparison.project_finish_variance_calendar_days = (
                max_finish_date - max_baseline_finish_date
            ).days

        baseline_crit_ids = sorted(
            tid for tid in task_ids if was_critical_map[tid] is True
        )
        newly_crit_ids = sorted(
            tid
            for tid in task_ids
            if is_critical_map[tid] and was_critical_map[tid] is False
        )
        no_longer_crit_ids = sorted(
            tid
            for tid in task_ids
            if was_critical_map[tid] is True and not is_critical_map[tid]
        )
        remained_crit_ids = sorted(
            tid
            for tid in task_ids
            if is_critical_map[tid] and was_critical_map[tid] is True
        )
        delayed_crit = [
            item
            for item in all_crit_sorted
            if item.finish_variance_working_days is not None
            and item.finish_variance_working_days > 0.0
        ]
        delayed_crit_sorted = sorted(
            delayed_crit,
            key=lambda item: (-(item.finish_variance_working_days or 0.0), item.id),
        )

        baseline_comparison.baseline_critical_task_ids = baseline_crit_ids
        baseline_comparison.newly_critical_task_ids = newly_crit_ids
        baseline_comparison.no_longer_critical_task_ids = no_longer_crit_ids
        baseline_comparison.remained_critical_task_ids = remained_crit_ids
        baseline_comparison.critical_path_shifted = bool(
            newly_crit_ids or no_longer_crit_ids
        )
        baseline_comparison.delayed_critical_tasks_count = len(delayed_crit_sorted)
        baseline_comparison.max_critical_delay_working_days = max(
            (d.finish_variance_working_days or 0.0 for d in delayed_crit_sorted),
            default=0.0,
        )
        baseline_comparison.top_delayed_critical_tasks = delayed_crit_sorted[:10]

    return CriticalPathReport(
        project_name=project_name,
        hours_per_day=hours,
        scope_chapter_id=scope_chapter_id,
        scope_chapter_name=scope_chapter_name,
        near_critical_threshold_days=threshold,
        only_pending_filter=solo_pendientes,
        total_leaf_tasks_evaluated=len(tasks),
        has_dependency_cycle=bool(cpm["has_cycle"]),
        unlinked_tasks_count=unlinked_count,
        project_start=project_start_str,
        project_finish=project_finish_str,
        cpm_network_duration_days=_clean_float(cpm["project_ef"]),
        critical_tasks_count=len(all_crit_sorted),
        critical_pending_count=crit_pending_count,
        critical_completed_count=crit_completed_count,
        negative_slack_tasks_count=neg_slack_count,
        near_critical_tasks_count=len(all_near_sorted),
        critical_path_cost=crit_cost,
        critical_path_equipment_cost=crit_eq_cost,
        critical_path_fixed_cost=crit_fixed_cost,
        critical_chain_task_ids=critical_chain_task_ids,
        critical_chain_duration_days=critical_chain_duration_days,
        critical_chain=critical_chain,
        critical_path_equipment=crit_path_equipment,
        critical_tasks=filtered_critical,
        near_critical_tasks=filtered_near,
        baseline_comparison=baseline_comparison,
    )


# ---------------------------------------------------------------------------
# Agregador de Equipos Asociados y Desglose de Costes
# ---------------------------------------------------------------------------


@dataclass
class TaskEquipmentInput:
    """Datos normalizados de una tarea y sus asignaciones para análisis económico."""

    task_id: int
    unique_id: int | str | None = None
    name: str = ""
    duration_days: float = 0.0
    percent_complete: float = 0.0
    is_critical: bool = False
    start: str | None = None
    finish: str | None = None
    total_cost: float = 0.0
    actual_cost: float = 0.0
    baseline_cost: float | None = None
    explicit_fixed_cost: float | None = None
    all_assignments: list[TaskEquipmentAssignmentCost] = field(default_factory=list)


def aggregate_equipment_items(
    task_entries: list[tuple[int, bool, list[TaskEquipmentAssignmentCost]]],
    resource_catalog: dict[int, dict[str, Any]] | None = None,
) -> list[AggregatedEquipmentCostItem]:
    """Agrega costes, horas y participación por equipo/recurso sobre un conjunto de tareas."""
    catalog = resource_catalog or {}
    buckets: dict[tuple[int, str], dict[str, Any]] = {}

    for task_id, is_crit, asgs in task_entries:
        units_per_res_in_task: dict[tuple[int, str], float] = {}
        for asg in asgs:
            key = (
                (asg.resource_id, "")
                if asg.resource_id > 0
                else (0, normalize_search_text(asg.resource_name))
            )
            units_per_res_in_task[key] = units_per_res_in_task.get(key, 0.0) + asg.units
            entry = buckets.get(key)
            if entry is None:
                cat = catalog.get(asg.resource_id, {})
                entry = {
                    "resource_id": asg.resource_id,
                    "unique_id": cat.get("unique_id"),
                    "name": cat.get("name") or asg.resource_name,
                    "resource_type": cat.get("resource_type") or asg.resource_type,
                    "group": cat.get("group") or asg.group,
                    "material_label": cat.get("material_label") or asg.material_label,
                    "standard_rate": (
                        cat.get("standard_rate")
                        if cat.get("standard_rate") is not None
                        else asg.standard_rate
                    ),
                    "standard_rate_label": (
                        cat.get("standard_rate_label")
                        if cat.get("standard_rate_label") is not None
                        else asg.standard_rate_label
                    ),
                    "overtime_rate": (
                        cat.get("overtime_rate")
                        if cat.get("overtime_rate") is not None
                        else asg.overtime_rate
                    ),
                    "cost_per_use": (
                        cat.get("cost_per_use")
                        if cat.get("cost_per_use") is not None
                        else asg.cost_per_use
                    ),
                    "max_units": float(cat.get("max_units") or 0.0),
                    "peak_units": 0.0,
                    "task_ids": set(),
                    "critical_task_ids": set(),
                    "work_hours": 0.0,
                    "actual_work_hours": 0.0,
                    "remaining_work_hours": 0.0,
                    "planned_cost": 0.0,
                    "actual_cost": 0.0,
                    "remaining_cost": 0.0,
                    "baseline_vals": [],
                }
                buckets[key] = entry

            entry["task_ids"].add(task_id)
            if is_crit:
                entry["critical_task_ids"].add(task_id)
            entry["work_hours"] += float(asg.work_hours)
            entry["actual_work_hours"] += float(asg.actual_work_hours)
            entry["remaining_work_hours"] += float(asg.remaining_work_hours)
            entry["planned_cost"] += float(asg.planned_cost)
            entry["actual_cost"] += float(asg.actual_cost)
            entry["remaining_cost"] += float(asg.remaining_cost)
            if asg.baseline_cost is not None:
                entry["baseline_vals"].append(float(asg.baseline_cost))

        for key, task_units in units_per_res_in_task.items():
            if task_units > buckets[key]["peak_units"]:
                buckets[key]["peak_units"] = task_units

    total_eq_cost = sum(entry["planned_cost"] for entry in buckets.values())
    items: list[AggregatedEquipmentCostItem] = []

    for entry in buckets.values():
        planned = _clean_float(entry["planned_cost"])
        actual = _clean_float(entry["actual_cost"])
        rem = _clean_float(entry["remaining_cost"])
        base_vals: list[float] = entry["baseline_vals"]
        base_cost = _clean_float(sum(base_vals)) if base_vals else None
        cost_var = _clean_float(planned - base_cost) if base_cost is not None else None
        share = round((planned / total_eq_cost) * 100.0, 2) if total_eq_cost > 0 else 0.0

        items.append(
            AggregatedEquipmentCostItem(
                resource_id=entry["resource_id"],
                unique_id=entry["unique_id"],
                name=entry["name"],
                resource_type=entry["resource_type"],
                group=entry["group"],
                material_label=entry["material_label"],
                standard_rate=entry["standard_rate"],
                standard_rate_label=entry["standard_rate_label"],
                overtime_rate=entry["overtime_rate"],
                cost_per_use=entry["cost_per_use"],
                max_units=round(float(entry["max_units"]), 4),
                peak_units_in_scope=round(float(entry["peak_units"]), 4),
                tasks_count=len(entry["task_ids"]),
                critical_tasks_count=len(entry["critical_task_ids"]),
                task_ids=sorted(entry["task_ids"]),
                work_hours=_clean_float(entry["work_hours"]),
                actual_work_hours=_clean_float(entry["actual_work_hours"]),
                remaining_work_hours=_clean_float(entry["remaining_work_hours"]),
                planned_cost=planned,
                actual_cost=actual,
                remaining_cost=rem,
                baseline_cost=base_cost,
                cost_variance=cost_var,
                share_of_equipment_cost_pct=share,
            )
        )

    items.sort(key=lambda it: (-it.planned_cost, -it.work_hours, it.resource_id))
    return items


def build_equipment_costs_report(
    *,
    project_name: str,
    hours_per_day: float,
    tasks: list[TaskEquipmentInput],
    resource_catalog: dict[int, dict[str, Any]] | None = None,
    scope_task_id: int | None = None,
    scope_task_name: str | None = None,
    scope_chapter_id: int | None = None,
    scope_chapter_name: str | None = None,
    solo_ruta_critica: bool = False,
    tipo_recurso: Literal["trabajo", "material", "coste", "todos"] = "todos",
    grupo: str | None = None,
    incluir_detalle_por_tarea: bool = True,
) -> EquipmentCostsReport:
    """Construye el informe agregado y por tarea de equipos asociados y sus costes."""
    hours = float(hours_per_day) if hours_per_day and hours_per_day > 0 else 8.0
    group_clean = grupo.strip() if isinstance(grupo, str) and grupo.strip() else None
    group_norm = normalize_search_text(group_clean) if group_clean else ""

    scoped_tasks = [t for t in tasks if t.is_critical] if solo_ruta_critica else list(tasks)

    def _matches_assignment(asg: TaskEquipmentAssignmentCost) -> bool:
        if tipo_recurso != "todos" and asg.resource_type != tipo_recurso:
            return False
        if group_norm:
            return group_norm in normalize_search_text(asg.group)
        return True

    task_entries_for_agg: list[tuple[int, bool, list[TaskEquipmentAssignmentCost]]] = []
    breakdown_rows: list[TaskEquipmentCostBreakdown] = []

    total_tasks_cost = 0.0
    total_fixed_cost = 0.0
    tasks_with_eq = 0
    tasks_without_eq = 0

    for t in scoped_tasks:
        # Calcula coste fijo ANTES de filtrar asignaciones por tipo o grupo
        all_asg_cost = sum(a.planned_cost for a in t.all_assignments)
        if t.explicit_fixed_cost is not None and t.explicit_fixed_cost > 0.0:
            fixed_cost = _clean_float(t.explicit_fixed_cost)
        else:
            fixed_cost = _clean_float(max(0.0, float(t.total_cost) - all_asg_cost))

        filtered_asgs = sorted(
            [a for a in t.all_assignments if _matches_assignment(a)],
            key=lambda a: (-a.planned_cost, a.resource_id),
        )
        eq_cost = _clean_float(sum(a.planned_cost for a in filtered_asgs))

        total_tasks_cost += float(t.total_cost)
        total_fixed_cost += fixed_cost
        if filtered_asgs:
            tasks_with_eq += 1
        else:
            tasks_without_eq += 1

        task_entries_for_agg.append((t.task_id, t.is_critical, filtered_asgs))

        if incluir_detalle_por_tarea:
            breakdown_rows.append(
                TaskEquipmentCostBreakdown(
                    task_id=t.task_id,
                    unique_id=t.unique_id,
                    name=t.name,
                    duration_days=_clean_float(t.duration_days),
                    percent_complete=_clean_float(t.percent_complete),
                    is_critical=t.is_critical,
                    start=t.start,
                    finish=t.finish,
                    total_task_cost=_clean_float(t.total_cost),
                    actual_task_cost=_clean_float(t.actual_cost),
                    baseline_task_cost=(
                        _clean_float(t.baseline_cost)
                        if t.baseline_cost is not None
                        else None
                    ),
                    equipment_cost=eq_cost,
                    fixed_cost=fixed_cost,
                    equipment_count=len(filtered_asgs),
                    equipment=filtered_asgs,
                )
            )

    equipment_summary = aggregate_equipment_items(
        task_entries_for_agg,
        resource_catalog=resource_catalog,
    )

    total_eq_cost = _clean_float(sum(it.planned_cost for it in equipment_summary))
    total_actual_eq = _clean_float(sum(it.actual_cost for it in equipment_summary))
    total_rem_eq = _clean_float(sum(it.remaining_cost for it in equipment_summary))
    base_items = [it.baseline_cost for it in equipment_summary if it.baseline_cost is not None]
    total_base_eq = _clean_float(sum(base_items)) if base_items else None

    cost_by_type_raw: dict[str, float] = {}
    cost_by_group_raw: dict[str, float] = {}
    for it in equipment_summary:
        cost_by_type_raw[it.resource_type] = (
            cost_by_type_raw.get(it.resource_type, 0.0) + it.planned_cost
        )
        grp_key = it.group.strip() or "Sin grupo"
        cost_by_group_raw[grp_key] = cost_by_group_raw.get(grp_key, 0.0) + it.planned_cost

    cost_by_type = {k: _clean_float(v) for k, v in cost_by_type_raw.items()}
    cost_by_group = {
        k: _clean_float(v)
        for k, v in sorted(cost_by_group_raw.items(), key=lambda kv: (-kv[1], kv[0]))
    }

    return EquipmentCostsReport(
        project_name=project_name,
        hours_per_day=hours,
        scope_task_id=scope_task_id,
        scope_task_name=scope_task_name,
        scope_chapter_id=scope_chapter_id,
        scope_chapter_name=scope_chapter_name,
        only_critical_filter=solo_ruta_critica,
        resource_type_filter=tipo_recurso,
        group_filter=group_clean,
        total_tasks_evaluated=len(scoped_tasks),
        tasks_with_equipment_count=tasks_with_eq,
        tasks_without_equipment_count=tasks_without_eq,
        distinct_equipment_count=len(equipment_summary),
        total_tasks_cost=_clean_float(total_tasks_cost),
        total_equipment_cost=total_eq_cost,
        total_actual_equipment_cost=total_actual_eq,
        total_remaining_equipment_cost=total_rem_eq,
        total_baseline_equipment_cost=total_base_eq,
        total_fixed_cost=_clean_float(total_fixed_cost),
        cost_by_resource_type=cost_by_type,
        cost_by_group=cost_by_group,
        equipment_summary=equipment_summary,
        tasks_breakdown=breakdown_rows,
    )


# ---------------------------------------------------------------------------
# Utilidades compartidas de Trazabilidad CBS-WBS en Notas de Tareas
# ---------------------------------------------------------------------------

CBS_TRACE_MARKER = "[CBS_TRACE:"
_LEGACY_BC3_CODE_RE = re.compile(r"\bBC3\s+([A-Za-z0-9_.\-#]+)")


def build_cbs_trace_tag(
    *,
    ee_code: str,
    cbs_account: str | None,
    criterion: str,
    relation: str,
    bac: float,
    pem: float,
    partida_codes: list[str],
    partidas_total_count: int | None = None,
    zone: str | None = None,
    governing_code: str | None = None,
) -> str:
    """Construye la etiqueta estructurada ``[CBS_TRACE:{...}]`` para ``Task.Notes``."""
    unique_codes: list[str] = []
    seen: set[str] = set()
    for raw_code in partida_codes:
        c = str(raw_code or "").strip()
        if c and c not in seen:
            seen.add(c)
            unique_codes.append(c)

    payload: dict[str, Any] = {
        "ee_code": str(ee_code),
        "cbs_account": cbs_account,
        "criterion": str(criterion),
        "relation": str(relation),
        "bac": round(float(bac), 2),
        "pem": round(float(pem), 2),
        "partidas_count": int(
            partidas_total_count if partidas_total_count is not None else len(unique_codes)
        ),
        "codes": unique_codes[:40],
    }
    if zone:
        payload["zone"] = str(zone)
    if governing_code:
        payload["governing_code"] = str(governing_code)

    serialized = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
    return f"{CBS_TRACE_MARKER}{serialized}]"


def append_cbs_trace_to_notes(human_notes: str, **trace_kwargs: Any) -> str:
    """Combina texto legible humano con la etiqueta ``[CBS_TRACE:{...}]``."""
    tag = build_cbs_trace_tag(**trace_kwargs)
    clean_notes = str(human_notes or "").strip()
    if not clean_notes:
        return tag
    return f"{clean_notes}\n{tag}"


def parse_cbs_trace_from_notes(notes: str | None) -> dict[str, Any] | None:
    """Extrae la metadata CBS-WBS desde ``Task.Notes`` (con fallback a formato BC3 heredado)."""
    text = str(notes or "")
    if not text.strip():
        return None

    idx = text.find(CBS_TRACE_MARKER)
    if idx != -1:
        json_start = idx + len(CBS_TRACE_MARKER)
        end_idx = text.find("}]", json_start)
        if end_idx != -1:
            candidate = text[json_start : end_idx + 1]
            try:
                parsed = json.loads(candidate)
                if isinstance(parsed, dict):
                    raw_codes = parsed.get("codes")
                    codes = (
                        [str(c) for c in raw_codes if str(c).strip()]
                        if isinstance(raw_codes, list)
                        else []
                    )
                    parsed["codes"] = codes
                    parsed["partidas_count"] = int(
                        parsed.get("partidas_count") or len(codes)
                    )
                    return parsed
            except (ValueError, TypeError):
                pass

    legacy_match = _LEGACY_BC3_CODE_RE.search(text)
    if legacy_match:
        code = legacy_match.group(1).strip()
        return {
            "ee_code": code,
            "cbs_account": code,
            "criterion": "legacy_bc3",
            "relation": "individual",
            "partidas_count": 1,
            "codes": [code],
        }
    return None



