"""Capa de abstracción para Microsoft Project (Desktop COM y Project Online CSOM).

Define:
- ``ProjectAdapterProtocol``: contrato común independiente del transporte.
- ``DesktopCOMAdapter``: implementación Fase 1 vía ``pywin32`` sobre
  ``MSProject.Application`` (``GetActiveObject`` con fallback a ``Dispatch``),
  incluyendo extracción temporal (``TimeScaleData``) para evolución de producción
  mensual y consulta de carga de trabajo de recursos.
- ``ProjectOnlineCSOMAdapter``: implementación Fase 2 sobre la API REST CSOM
  de Project Online / Project Server (``/_api/ProjectServer``) con ciclo
  transaccional ``Check-out -> Draft -> TaskLinks -> Publish -> Check-in``.
"""

from __future__ import annotations

import json
import os
import re
import sys
import unicodedata
import urllib.error
import urllib.request
import uuid
from collections.abc import Callable, Iterable
from datetime import date, datetime
from typing import Any, Literal, Protocol, runtime_checkable

from pydantic import BaseModel, Field

from msproject_mcp import configure_stderr_logging
from msproject_mcp.analytics import (
    AggregatedEquipmentCostItem,
    CriticalPathReport,
    EquipmentCostsReport,
    MonthlyBucketAccum,
    MonthlyProductionReport,
    ResourceAssignmentDetail,
    ResourceAssignmentReport,
    ResourceWorkloadItem,
    ResourceWorkloadReport,
    TaskCriticalInput,
    TaskEquipmentAssignmentCost,
    TaskEquipmentInput,
    TaskProductionInput,
    build_critical_path_report,
    build_equipment_costs_report,
    build_monthly_production_report,
    build_resource_timephased_points,
    count_business_days,
    export_monthly_production_report,
    iter_day_buckets,
    iter_month_buckets,
    iter_week_buckets,
    normalize_search_text,
    parse_project_date,
    parse_project_datetime,
    prorate_tasks_to_months,
)

logger = configure_stderr_logging(logger_name="msproject_mcp.project_adapter")

# Constantes oficiales de enumeraciones COM de Microsoft Project
# https://learn.microsoft.com/en-us/office/vba/api/project.pjtimescaleunit
PJ_TIMESCALE_MONTHS = 2
PJ_TIMESCALE_WEEKS = 3
PJ_TIMESCALE_DAYS = 4

# PjTaskTimescaledData
PJ_TASK_TS_WORK = 0
PJ_TASK_TS_BASELINE_WORK = 1
PJ_TASK_TS_ACTUAL_WORK = 2
PJ_TASK_TS_COST = 5
PJ_TASK_TS_BASELINE_COST = 6
PJ_TASK_TS_ACTUAL_COST = 7
PJ_TASK_TS_BCWP = 11
PJ_TASK_TS_BCWS = 12

# PjResourceTypes
PJ_RESOURCE_TYPE_WORK = 0
PJ_RESOURCE_TYPE_MATERIAL = 1
PJ_RESOURCE_TYPE_COST = 2

# PjResourceTimescaledData
PJ_RESOURCE_TS_COST = 12
PJ_RESOURCE_TS_WORK = 13
PJ_RESOURCE_TS_ACTUAL_WORK = 14
PJ_RESOURCE_TS_WORK_AVAILABILITY = 45


class TaskSummary(BaseModel):
    """Representación compacta de una tarea de Microsoft Project."""

    id: int
    unique_id: int | str | None = None
    name: str
    duration_days: float
    percent_complete: float
    cost: float = 0.0
    critical: bool = False
    summary: bool = False
    milestone: bool = False
    outline_level: int = 1
    start: str | None = None
    finish: str | None = None
    predecessors: str = ""


class SubtaskInput(BaseModel):
    """Definición normalizada de una subtarea o hito hijo al crear una tarea resumen."""

    nombre: str
    tipo_tarea: Literal["normal", "hito"] = "normal"
    duracion_dias: float | None = None
    predecesora_id: int | None = None
    vincular_con_anterior: bool = False
    coste: float | None = None
    fecha_inicio: str | None = None
    notas: str | None = None


class CreatedSubtaskInfo(BaseModel):
    """Resultado de una subtarea o hito hijo creado dentro de una tarea resumen."""

    task_id: int | str
    unique_id: int | str | None = None
    name: str
    task_type: Literal["normal", "hito"] = "normal"
    milestone: bool = False
    outline_level: int = 2
    duration_days: float = 0.0
    predecessors: list[int | str] = Field(default_factory=list)
    cost: float | None = None


class CreatedTaskResult(BaseModel):
    """Resultado estructurado de la creación de una tarea, resumen o hito."""

    status: Literal["ok"] = "ok"
    task_id: int | str
    unique_id: int | str | None = None
    name: str
    task_type: Literal["normal", "resumen", "hito"] = "normal"
    is_summary: bool = False
    is_milestone: bool = False
    outline_level: int = 1
    parent_summary_id: int | None = None
    duration_days: float
    duration_minutes: float
    start: str | None = None
    finish: str | None = None
    predecessors: list[int | str] = Field(default_factory=list)
    cost: float | None = None
    created_subtasks: list[CreatedSubtaskInfo] = Field(default_factory=list)
    grouped_existing_task_ids: list[int] = Field(default_factory=list)
    project_name: str


class ValidatedCreateTaskRequest(BaseModel):
    """Solicitud normalizada y validada en Python puro antes de modificar MS Project."""

    nombre: str
    effective_type: Literal["normal", "resumen", "hito"]
    effective_duration_days: float
    has_explicit_duration: bool
    predecesora_id: int | None = None
    coste: float | None = None
    tarea_resumen_padre_id: int | None = None
    subtasks: list[SubtaskInput] = Field(default_factory=list)
    existing_ids: list[int] = Field(default_factory=list)
    fecha_inicio: str | None = None
    notas: str | None = None



class ProjectStatusReport(BaseModel):
    """Informe ejecutivo agregado del estado del proyecto activo."""

    status: Literal["ok"] = "ok"
    project_name: str
    hours_per_day: float = 8.0
    total_tasks: int
    summary_tasks_excluded: int = 0
    completed_tasks: int
    in_progress_tasks: int
    not_started_tasks: int
    overall_percent_complete: float
    total_cost: float
    critical_path_count: int
    critical_path_tasks: list[TaskSummary] = Field(default_factory=list)


class ProjectOnlineConfig(BaseModel):
    """Configuración para conectarse a Project Online / Project Server CSOM REST."""

    site_url: str
    project_id: str
    bearer_token: str | None = None
    request_digest: str | None = None
    timeout_seconds: float = 30.0


class MSProjectAdapterError(Exception):
    """Excepción base estructurada para errores del adaptador de MS Project."""

    def __init__(
        self,
        message: str,
        error_code: str = "msproject_error",
        details: dict[str, Any] | None = None,
    ) -> None:
        super().__init__(message)
        self.message = message
        self.error_code = error_code
        self.details = details or {}

    def to_error_dict(self) -> dict[str, Any]:
        """Serializa el error en un diccionario JSON seguro para MCP."""
        return {
            "status": "error",
            "error_code": self.error_code,
            "message": self.message,
            "details": self.details,
        }


class MSProjectNotRunningError(MSProjectAdapterError):
    """Microsoft Project no está disponible o no pudo inicializarse vía COM."""

    def __init__(self, message: str, details: dict[str, Any] | None = None) -> None:
        super().__init__(
            message=message,
            error_code="msproject_not_running",
            details=details,
        )


class NoActiveProjectError(MSProjectAdapterError):
    """Microsoft Project está abierto pero no tiene ningún plan activo (.mpp)."""

    def __init__(
        self,
        message: str = "Microsoft Project está abierto, pero no hay ningún proyecto activo.",
        details: dict[str, Any] | None = None,
    ) -> None:
        super().__init__(
            message=message,
            error_code="no_active_project",
            details=details,
        )


class TaskNotFoundError(MSProjectAdapterError):
    """La tarea solicitada (por ejemplo, una predecesora) no existe en el plan."""

    def __init__(self, task_id: int | str, details: dict[str, Any] | None = None) -> None:
        super().__init__(
            message=f"No se encontró la tarea con ID {task_id!r} en el proyecto activo.",
            error_code="task_not_found",
            details={"task_id": task_id, **(details or {})},
        )


class ResourceNotFoundError(MSProjectAdapterError):
    """El recurso solicitado no existe en el catálogo de recursos del proyecto."""

    def __init__(
        self,
        selector: int | str,
        details: dict[str, Any] | None = None,
    ) -> None:
        super().__init__(
            message=f"No se encontró el recurso {selector!r} en el proyecto activo.",
            error_code="resource_not_found",
            details={"selector": selector, **(details or {})},
        )


class MSProjectCOMError(MSProjectAdapterError):
    """Error capturado desde la capa COM (``pywintypes.com_error``)."""

    def __init__(
        self,
        message: str,
        hresult: int | None = None,
        details: dict[str, Any] | None = None,
    ) -> None:
        extra = dict(details or {})
        if hresult is not None:
            extra["hresult"] = hresult
            extra["hresult_hex"] = f"0x{hresult & 0xFFFFFFFF:08X}"
        super().__init__(
            message=message,
            error_code="com_error",
            details=extra,
        )


class ProjectOnlineCSOMError(MSProjectAdapterError):
    """Error HTTP o transaccional contra la API REST CSOM de Project Online."""

    def __init__(
        self,
        message: str,
        status_code: int | None = None,
        details: dict[str, Any] | None = None,
    ) -> None:
        extra = dict(details or {})
        if status_code is not None:
            extra["http_status"] = status_code
        super().__init__(
            message=message,
            error_code="project_online_csom_error",
            details=extra,
        )


@runtime_checkable
class ProjectAdapterProtocol(Protocol):
    """Contrato común para adaptadores de Microsoft Project (Desktop COM y Cloud CSOM)."""

    def get_project_status_summary(self) -> ProjectStatusReport:
        """Calcula y devuelve el resumen ejecutivo del proyecto activo."""

    def create_task(
        self,
        nombre: str,
        duracion_dias: float | None = None,
        predecesora_id: int | None = None,
        coste: float | None = None,
        tipo_tarea: Literal["normal", "resumen", "hito"] = "normal",
        tarea_resumen_padre_id: int | None = None,
        subtareas: list[dict[str, Any] | SubtaskInput] | None = None,
        subtareas_existentes_ids: list[int] | None = None,
        fecha_inicio: str | None = None,
        notas: str | None = None,
    ) -> CreatedTaskResult:
        """Crea una tarea normal, resumen (con subtareas) o hito y opcionalmente vincula su predecesora."""

    def list_tasks(self, include_summary: bool = False) -> list[TaskSummary]:
        """Devuelve la colección de tareas del proyecto."""

    def get_monthly_production_report(
        self,
        fecha_inicio: str | None = None,
        fecha_fin: str | None = None,
        capitulo_id: int | None = None,
        incluir_desglose_tareas: bool = False,
        formato_exportacion: Literal["ninguno", "xlsx", "csv", "markdown"] = "ninguno",
        ruta_archivo_salida: str | None = None,
    ) -> MonthlyProductionReport:
        """Genera el informe de evolución de producción mensual y Curva S."""

    def get_resource_workload(
        self,
        tipo_recurso: Literal["trabajo", "material", "coste", "todos"] = "trabajo",
        solo_sobreasignados: bool = False,
        grupo: str | None = None,
        escala_temporal: Literal["mensual", "semanal", "ninguna"] = "mensual",
        fecha_inicio: str | None = None,
        fecha_fin: str | None = None,
    ) -> ResourceWorkloadReport:
        """Consulta la carga de trabajo y sobreasignación de los recursos del proyecto."""

    def get_resource_assignments_detail(
        self,
        recurso_id: int | None = None,
        nombre_recurso: str | None = None,
        escala_temporal: Literal["mensual", "semanal", "diaria"] = "mensual",
        fecha_inicio: str | None = None,
        fecha_fin: str | None = None,
        solo_tareas_pendientes: bool = False,
    ) -> ResourceAssignmentReport:
        """Obtiene el detalle de asignaciones y periodos críticos de un recurso."""

    def get_critical_path_analysis(
        self,
        umbral_holgura_dias: float = 5.0,
        capitulo_id: int | None = None,
        incluir_casi_criticas: bool = True,
        solo_pendientes: bool = False,
    ) -> CriticalPathReport:
        """Analiza la ruta crítica, holguras, cadena conductora y desviación vs línea base."""

    def get_equipment_and_costs(
        self,
        tarea_id: int | None = None,
        nombre_tarea: str | None = None,
        capitulo_id: int | None = None,
        solo_ruta_critica: bool = False,
        tipo_recurso: Literal["trabajo", "material", "coste", "todos"] = "todos",
        grupo: str | None = None,
        incluir_detalle_por_tarea: bool = True,
    ) -> EquipmentCostsReport:
        """Obtiene los equipos/recursos asociados a tareas y el desglose de sus costes."""


def _format_project_date(value: Any) -> str | None:
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.replace(tzinfo=None).isoformat()
    if isinstance(value, date):
        return value.isoformat()
    text = str(value).strip()
    if not text or text.upper() in ("NA", "N/A", "N/D", "NODISP", "NONE"):
        return None
    return text


def _is_com_exception(exc: Exception, com_error_cls: type[BaseException] | None) -> bool:
    if com_error_cls is not None and isinstance(exc, com_error_cls):
        return True
    cls_name = type(exc).__name__.lower()
    return cls_name == "com_error" or hasattr(exc, "hresult")


def _extract_hresult(exc: Exception) -> int | None:
    hresult = getattr(exc, "hresult", None)
    if isinstance(hresult, int):
        return hresult
    args = getattr(exc, "args", ())
    if args and isinstance(args[0], int):
        return args[0]
    return None


def _safe_getattr(obj: Any, attr: str, default: Any = None) -> Any:
    if obj is None:
        return default
    try:
        return getattr(obj, attr, default)
    except Exception:
        return default


def _safe_float(value: Any, default: float = 0.0) -> float:
    if value is None:
        return default
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip()
    if not text:
        return default
    try:
        return float(text.replace(",", "."))
    except ValueError:
        return default


def _safe_units(value: Any, default: float = 1.0) -> float:
    if value is None:
        return default
    if isinstance(value, str):
        cleaned = value.strip()
        if cleaned.endswith("%"):
            num = _safe_float(cleaned[:-1], default * 100.0)
            return num / 100.0
    return _safe_float(value, default)


_RATE_NUM_RE = re.compile(r"[-+]?\d[\d.,]*")


def _parse_rate_value(raw: Any) -> tuple[float | None, str | None]:
    """Extrae tarifa numérica y etiqueta legible desde valores COM/CSOM localizados."""
    if raw is None:
        return None, None
    if isinstance(raw, (int, float)) and not isinstance(raw, bool):
        return round(float(raw), 4), None
    text = str(raw).strip()
    if not text or text.upper() in ("NA", "N/A", "N/D", "NODISP", "NONE"):
        return None, None
    match = _RATE_NUM_RE.search(text)
    if not match:
        return None, text
    token = match.group(0)
    if "," in token and "." in token:
        if token.rfind(",") > token.rfind("."):
            normalized = token.replace(".", "").replace(",", ".")
        else:
            normalized = token.replace(",", "")
    elif "," in token:
        if token.count(",") > 1:
            normalized = token.replace(",", "")
        else:
            normalized = token.replace(",", ".")
    else:
        normalized = token
    try:
        return round(float(normalized), 4), text
    except ValueError:
        return None, text


def _format_cost_rate_table(raw: Any) -> str:
    """Normaliza ``CostRateTable`` (0..4 o 'A'..'E') a letra mayúscula."""
    if raw is None:
        return "A"
    if isinstance(raw, int) and not isinstance(raw, bool):
        return {0: "A", 1: "B", 2: "C", 3: "D", 4: "E"}.get(raw, "A")
    text = str(raw).strip().upper()
    if text in ("A", "B", "C", "D", "E"):
        return text
    return {"0": "A", "1": "B", "2": "C", "3": "D", "4": "E"}.get(text, "A")


def _normalize_search_text(text: str) -> str:
    return normalize_search_text(text)


def _map_resource_type(raw_type: Any) -> Literal["trabajo", "material", "coste"]:
    if isinstance(raw_type, str):
        low = raw_type.strip().lower()
        if low in ("material", "1"):
            return "material"
        if low in ("cost", "coste", "2"):
            return "coste"
        if low in ("work", "trabajo", "0"):
            return "trabajo"
    try:
        code = int(raw_type)
    except (TypeError, ValueError):
        return "trabajo"
    if code == PJ_RESOURCE_TYPE_MATERIAL:
        return "material"
    if code == PJ_RESOURCE_TYPE_COST:
        return "coste"
    return "trabajo"


def validate_create_task_request(
    *,
    nombre: str,
    duracion_dias: float | None = None,
    predecesora_id: int | None = None,
    coste: float | None = None,
    tipo_tarea: Literal["normal", "resumen", "hito"] = "normal",
    tarea_resumen_padre_id: int | None = None,
    subtareas: list[dict[str, Any] | SubtaskInput] | None = None,
    subtareas_existentes_ids: list[int] | None = None,
    fecha_inicio: str | None = None,
    notas: str | None = None,
) -> ValidatedCreateTaskRequest:
    """Valida y normaliza en Python puro parámetros de creación (normal, resumen o hito)."""
    clean_name = nombre.strip() if isinstance(nombre, str) else ""
    if not clean_name:
        raise MSProjectAdapterError(
            "El nombre de la tarea no puede estar vacío.",
            error_code="invalid_task_name",
        )

    raw_type = tipo_tarea.strip().lower() if isinstance(tipo_tarea, str) else ""
    if raw_type not in ("normal", "resumen", "hito"):
        raise MSProjectAdapterError(
            f"Tipo de tarea inválido: {tipo_tarea!r}. Usa 'normal', 'resumen' o 'hito'.",
            error_code="invalid_task_type",
        )

    normalized_subtasks: list[SubtaskInput] = []
    for raw_sub in subtareas or []:
        if isinstance(raw_sub, SubtaskInput):
            sub_item = raw_sub
        elif isinstance(raw_sub, dict):
            s_name_raw = raw_sub.get("nombre")
            if s_name_raw is None:
                s_name_raw = raw_sub.get("name")
            s_name = str(s_name_raw).strip() if isinstance(s_name_raw, str) else ""
            if not s_name:
                raise MSProjectAdapterError(
                    "Cada subtarea debe incluir un nombre no vacío.",
                    error_code="invalid_task_name",
                )

            raw_s_type = raw_sub.get("tipo_tarea")
            if raw_s_type is None:
                raw_s_type = raw_sub.get("type")
            if raw_s_type is not None:
                s_type_str = str(raw_s_type).strip().lower()
                if s_type_str in ("hito", "milestone"):
                    s_type: Literal["normal", "hito"] = "hito"
                elif s_type_str in ("normal", "task", "tarea"):
                    s_type = "normal"
                else:
                    raise MSProjectAdapterError(
                        f"Tipo de subtarea inválido en {s_name!r}: {raw_s_type!r}. Usa 'normal' o 'hito'.",
                        error_code="invalid_task_type",
                    )
            elif bool(raw_sub.get("es_hito") or raw_sub.get("milestone")):
                s_type = "hito"
            else:
                s_type = "normal"

            s_dur_raw = raw_sub.get("duracion_dias")
            if s_dur_raw is None:
                s_dur_raw = raw_sub.get("duration_days")
            s_dur = float(s_dur_raw) if s_dur_raw is not None else None

            s_pred_raw = raw_sub.get("predecesora_id")
            s_pred = int(s_pred_raw) if s_pred_raw is not None else None

            s_vinc = bool(raw_sub.get("vincular_con_anterior", False))

            s_cost_raw = raw_sub.get("coste")
            if s_cost_raw is None:
                s_cost_raw = raw_sub.get("cost")
            s_cost = float(s_cost_raw) if s_cost_raw is not None else None

            s_start_raw = raw_sub.get("fecha_inicio")
            if s_start_raw is None:
                s_start_raw = raw_sub.get("fecha")
            if s_start_raw is None:
                s_start_raw = raw_sub.get("start")

            s_notes_raw = raw_sub.get("notas")
            if s_notes_raw is None:
                s_notes_raw = raw_sub.get("notes")

            sub_item = SubtaskInput(
                nombre=s_name,
                tipo_tarea=s_type,
                duracion_dias=s_dur,
                predecesora_id=s_pred,
                vincular_con_anterior=s_vinc,
                coste=s_cost,
                fecha_inicio=str(s_start_raw).strip() if s_start_raw is not None else None,
                notas=str(s_notes_raw).strip() if s_notes_raw is not None else None,
            )
        else:
            raise MSProjectAdapterError(
                "Cada subtarea debe ser un objeto con al menos el campo 'nombre'.",
                error_code="invalid_subtask_definition",
            )

        sub_clean_name = sub_item.nombre.strip()
        if not sub_clean_name:
            raise MSProjectAdapterError(
                "Cada subtarea debe incluir un nombre no vacío.",
                error_code="invalid_task_name",
            )
        sub_dur = (
            float(sub_item.duracion_dias)
            if sub_item.duracion_dias is not None
            else (0.0 if sub_item.tipo_tarea == "hito" else 1.0)
        )
        if sub_dur < 0:
            raise MSProjectAdapterError(
                f"La duración de la subtarea {sub_clean_name!r} debe ser >= 0 (recibido: {sub_dur}).",
                error_code="invalid_duration",
            )
        sub_start_iso: str | None = None
        if sub_item.fecha_inicio is not None and sub_item.fecha_inicio.strip():
            parsed_sub_dt = parse_project_datetime(sub_item.fecha_inicio)
            if parsed_sub_dt is None:
                raise MSProjectAdapterError(
                    f"Fecha inválida en subtarea {sub_clean_name!r}: {sub_item.fecha_inicio!r}. Usa YYYY-MM-DD.",
                    error_code="invalid_date_format",
                )
            sub_start_iso = parsed_sub_dt.isoformat()

        normalized_subtasks.append(
            SubtaskInput(
                nombre=sub_clean_name,
                tipo_tarea=sub_item.tipo_tarea,
                duracion_dias=round(sub_dur, 2),
                predecesora_id=int(sub_item.predecesora_id)
                if sub_item.predecesora_id is not None
                else None,
                vincular_con_anterior=bool(sub_item.vincular_con_anterior),
                coste=round(float(sub_item.coste), 2) if sub_item.coste is not None else None,
                fecha_inicio=sub_start_iso,
                notas=sub_item.notas.strip()
                if isinstance(sub_item.notas, str) and sub_item.notas.strip()
                else None,
            )
        )

    existing_ids: list[int] = []
    seen_existing: set[int] = set()
    for raw_eid in subtareas_existentes_ids or []:
        eid = int(raw_eid)
        if eid <= 0:
            raise MSProjectAdapterError(
                f"Los IDs de subtareas existentes deben ser enteros positivos (recibido: {eid}).",
                error_code="invalid_hierarchy",
            )
        if eid not in seen_existing:
            seen_existing.add(eid)
            existing_ids.append(eid)

    if (normalized_subtasks or existing_ids) and raw_type == "hito":
        raise MSProjectAdapterError(
            "Un hito no puede contener subtareas.",
            error_code="invalid_milestone_parameters",
        )

    effective_type: Literal["normal", "resumen", "hito"] = raw_type  # type: ignore[assignment]
    if (normalized_subtasks or existing_ids) and effective_type == "normal":
        effective_type = "resumen"

    parent_id = int(tarea_resumen_padre_id) if tarea_resumen_padre_id is not None else None
    if parent_id is not None and parent_id in seen_existing:
        raise MSProjectAdapterError(
            "La tarea resumen padre no puede agruparse dentro de sí misma.",
            error_code="invalid_hierarchy",
        )

    has_explicit_duration = duracion_dias is not None
    if duracion_dias is not None:
        if float(duracion_dias) < 0:
            raise MSProjectAdapterError(
                f"La duración en días debe ser >= 0 (recibido: {duracion_dias}).",
                error_code="invalid_duration",
            )
        effective_duration = round(float(duracion_dias), 2)
    elif effective_type in ("hito", "resumen"):
        effective_duration = 0.0
    else:
        effective_duration = 1.0

    start_iso: str | None = None
    if fecha_inicio is not None and str(fecha_inicio).strip():
        parsed_dt = parse_project_datetime(fecha_inicio)
        if parsed_dt is None:
            raise MSProjectAdapterError(
                f"Fecha de inicio inválida: {fecha_inicio!r}. Usa formato ISO YYYY-MM-DD.",
                error_code="invalid_date_format",
            )
        start_iso = parsed_dt.isoformat()

    clean_notes = (
        notas.strip() if isinstance(notas, str) and notas.strip() else None
    )

    return ValidatedCreateTaskRequest(
        nombre=clean_name,
        effective_type=effective_type,
        effective_duration_days=effective_duration,
        has_explicit_duration=has_explicit_duration,
        predecesora_id=int(predecesora_id) if predecesora_id is not None else None,
        coste=round(float(coste), 2) if coste is not None else None,
        tarea_resumen_padre_id=parent_id,
        subtasks=normalized_subtasks,
        existing_ids=existing_ids,
        fecha_inicio=start_iso,
        notas=clean_notes,
    )


class DesktopCOMAdapter:
    """Adaptador Fase 1 para Microsoft Project Desktop mediante ``pywin32`` (COM)."""

    PROG_ID = "MSProject.Application"

    def __init__(
        self,
        com_loader: Callable[[], Any] | None = None,
        allow_dispatch_fallback: bool | None = None,
    ) -> None:
        self._com_loader = com_loader
        self._allow_dispatch_fallback = allow_dispatch_fallback

    def _should_allow_dispatch_fallback(self) -> bool:
        if self._allow_dispatch_fallback is not None:
            return self._allow_dispatch_fallback
        env_val = os.environ.get("MSPROJECT_ALLOW_DISPATCH_FALLBACK", "1").strip().lower()
        return env_val not in ("0", "false", "no")

    @staticmethod
    def _import_pywin32() -> tuple[Any, Any, type[BaseException] | None]:
        try:
            import pythoncom  # type: ignore[import-not-found]
            import pywintypes  # type: ignore[import-not-found]
            import win32com.client  # type: ignore[import-not-found]
        except ImportError as exc:
            raise MSProjectNotRunningError(
                "pywin32 no está disponible en este entorno. La automatización COM "
                "local requiere Windows y Microsoft Project instalado.",
                details={"platform": sys.platform, "import_error": str(exc)},
            ) from exc
        return pythoncom, win32com.client, getattr(pywintypes, "com_error", None)

    def _get_application(self) -> tuple[Any, type[BaseException] | None]:
        if self._com_loader is not None:
            try:
                app = self._com_loader()
            except MSProjectAdapterError:
                raise
            except Exception as exc:
                if _is_com_exception(exc, None):
                    raise MSProjectCOMError(
                        f"Fallo COM al conectar con Microsoft Project: {exc}",
                        hresult=_extract_hresult(exc),
                    ) from exc
                raise MSProjectNotRunningError(
                    f"No se pudo conectar con Microsoft Project: {exc}"
                ) from exc
            if app is None:
                raise MSProjectNotRunningError(
                    "El proveedor COM devolvió una instancia nula de MSProject.Application."
                )
            return app, None

        if os.environ.get("MSPROJECT_DISABLE_COM", "").strip().lower() in (
            "1",
            "true",
            "yes",
        ):
            raise MSProjectNotRunningError(
                "Conexión COM deshabilitada mediante MSPROJECT_DISABLE_COM.",
                details={"platform": sys.platform, "disabled_by_env": True},
            )

        pythoncom, win32_client, com_error_cls = self._import_pywin32()
        try:
            pythoncom.CoInitialize()
        except Exception:
            # CoInitialize puede indicar cambio de modo en el hilo actual; continuar.
            pass

        try:
            app = win32_client.GetActiveObject(self.PROG_ID)
            return app, com_error_cls
        except Exception as active_exc:
            if not self._should_allow_dispatch_fallback():
                raise MSProjectNotRunningError(
                    "No hay ninguna instancia abierta de Microsoft Project.",
                    details={"error": str(active_exc)},
                ) from active_exc
            logger.info(
                "GetActiveObject('%s') no encontró instancia activa; intentando Dispatch.",
                self.PROG_ID,
            )
            try:
                app = win32_client.Dispatch(self.PROG_ID)
                return app, com_error_cls
            except Exception as dispatch_exc:
                if _is_com_exception(dispatch_exc, com_error_cls):
                    raise MSProjectCOMError(
                        f"No se pudo iniciar '{self.PROG_ID}' mediante Dispatch: {dispatch_exc}",
                        hresult=_extract_hresult(dispatch_exc),
                    ) from dispatch_exc
                raise MSProjectNotRunningError(
                    f"No se pudo conectar con Microsoft Project ({self.PROG_ID}): {dispatch_exc}"
                ) from dispatch_exc

    def _get_active_project(self) -> tuple[Any, type[BaseException] | None]:
        app, com_error_cls = self._get_application()
        try:
            project = getattr(app, "ActiveProject", None)
        except Exception as exc:
            if _is_com_exception(exc, com_error_cls):
                raise MSProjectCOMError(
                    f"Error COM al consultar ActiveProject: {exc}",
                    hresult=_extract_hresult(exc),
                ) from exc
            raise
        if project is None:
            raise NoActiveProjectError()
        return project, com_error_cls

    @staticmethod
    def _get_hours_per_day(project: Any) -> float:
        raw = _safe_getattr(project, "HoursPerDay", 8.0)
        hours = _safe_float(raw, 8.0)
        return hours if hours > 0 else 8.0

    @staticmethod
    def _iter_collection(collection: Any) -> Iterable[Any]:
        if collection is None:
            return []
        return iter(collection)

    def _find_task_by_id(self, project: Any, task_id: int) -> Any:
        for task in self._iter_collection(_safe_getattr(project, "Tasks", [])):
            if task is None:
                continue
            current_id = _safe_getattr(task, "ID", None)
            if current_id is not None and int(current_id) == int(task_id):
                return task
        raise TaskNotFoundError(task_id)

    def _task_to_summary(self, task: Any, hours_per_day: float) -> TaskSummary:
        raw_duration = _safe_float(_safe_getattr(task, "Duration", 0.0), 0.0)
        minutes_per_day = hours_per_day * 60.0
        duration_days = (
            round(raw_duration / minutes_per_day, 2) if minutes_per_day > 0 else 0.0
        )
        raw_pct = _safe_float(_safe_getattr(task, "PercentComplete", 0.0), 0.0)
        raw_cost = _safe_float(_safe_getattr(task, "Cost", 0.0), 0.0)
        raw_preds = _safe_getattr(task, "Predecessors", "")
        return TaskSummary(
            id=int(_safe_getattr(task, "ID", 0)),
            unique_id=_safe_getattr(task, "UniqueID", None),
            name=str(_safe_getattr(task, "Name", "") or ""),
            duration_days=duration_days,
            percent_complete=round(raw_pct, 2),
            cost=round(raw_cost, 2),
            critical=bool(_safe_getattr(task, "Critical", False)),
            summary=bool(_safe_getattr(task, "Summary", False)),
            milestone=bool(_safe_getattr(task, "Milestone", False)),
            outline_level=max(
                1, int(_safe_float(_safe_getattr(task, "OutlineLevel", 1), 1.0))
            ),
            start=_format_project_date(_safe_getattr(task, "Start", None)),
            finish=_format_project_date(_safe_getattr(task, "Finish", None)),
            predecessors=str(raw_preds) if raw_preds is not None else "",
        )

    def list_tasks(self, include_summary: bool = False) -> list[TaskSummary]:
        """Lista las tareas del proyecto activo filtrando filas nulas de MS Project."""
        project, com_error_cls = self._get_active_project()
        hours_per_day = self._get_hours_per_day(project)
        result: list[TaskSummary] = []
        try:
            for task in self._iter_collection(_safe_getattr(project, "Tasks", [])):
                if task is None:
                    continue
                is_summary = bool(_safe_getattr(task, "Summary", False))
                if is_summary and not include_summary:
                    continue
                result.append(self._task_to_summary(task, hours_per_day))
        except MSProjectAdapterError:
            raise
        except Exception as exc:
            if _is_com_exception(exc, com_error_cls):
                raise MSProjectCOMError(
                    f"Error COM al listar tareas: {exc}",
                    hresult=_extract_hresult(exc),
                ) from exc
            raise
        return result

    @staticmethod
    def _add_com_task(
        tasks_collection: Any,
        name: str,
        before_pos: int | None,
    ) -> Any:
        if before_pos is None:
            return tasks_collection.Add(name)
        return tasks_collection.Add(name, int(before_pos))

    def _find_subtree_end_collection_pos(
        self,
        project: Any,
        parent_task: Any,
    ) -> tuple[int, int | None]:
        """Devuelve ``(parent_outline_level, 1based_pos_despues_del_subarbol)``."""
        parent_lvl = 1
        found_parent = False
        parent_id_val = _safe_getattr(parent_task, "ID", None)
        for pos, task in enumerate(
            self._iter_collection(_safe_getattr(project, "Tasks", [])), start=1
        ):
            if task is None:
                continue
            if not found_parent:
                if task is parent_task or (
                    parent_id_val is not None
                    and _safe_getattr(task, "ID", None) == parent_id_val
                ):
                    found_parent = True
                    parent_lvl = max(
                        1, int(_safe_float(_safe_getattr(task, "OutlineLevel", 1), 1.0))
                    )
                continue
            lvl = max(1, int(_safe_float(_safe_getattr(task, "OutlineLevel", 1), 1.0)))
            if lvl <= parent_lvl:
                return parent_lvl, pos
        return parent_lvl, None

    def create_task(
        self,
        nombre: str,
        duracion_dias: float | None = None,
        predecesora_id: int | None = None,
        coste: float | None = None,
        tipo_tarea: Literal["normal", "resumen", "hito"] = "normal",
        tarea_resumen_padre_id: int | None = None,
        subtareas: list[dict[str, Any] | SubtaskInput] | None = None,
        subtareas_existentes_ids: list[int] | None = None,
        fecha_inicio: str | None = None,
        notas: str | None = None,
    ) -> CreatedTaskResult:
        """Registra una tarea normal, tarea resumen o hito en ``ActiveProject``."""
        req = validate_create_task_request(
            nombre=nombre,
            duracion_dias=duracion_dias,
            predecesora_id=predecesora_id,
            coste=coste,
            tipo_tarea=tipo_tarea,
            tarea_resumen_padre_id=tarea_resumen_padre_id,
            subtareas=subtareas,
            subtareas_existentes_ids=subtareas_existentes_ids,
            fecha_inicio=fecha_inicio,
            notas=notas,
        )

        project, com_error_cls = self._get_active_project()
        hours_per_day = self._get_hours_per_day(project)
        minutes_per_day = hours_per_day * 60.0
        project_name = str(_safe_getattr(project, "Name", "ActiveProject") or "ActiveProject")

        try:
            tasks_collection = _safe_getattr(project, "Tasks", None)
            if tasks_collection is None:
                raise MSProjectCOMError("La colección ActiveProject.Tasks no está disponible.")

            # Búsquedas previas antes de mutar ActiveProject.Tasks (evita huérfanas en error)
            pred_task = (
                self._find_task_by_id(project, req.predecesora_id)
                if req.predecesora_id is not None
                else None
            )
            parent_task = (
                self._find_task_by_id(project, req.tarea_resumen_padre_id)
                if req.tarea_resumen_padre_id is not None
                else None
            )
            sub_pred_tasks = [
                self._find_task_by_id(project, sub.predecesora_id)
                if sub.predecesora_id is not None
                else None
                for sub in req.subtasks
            ]

            selected_existing_rows: list[tuple[int, Any, int, int]] = []
            if req.existing_ids:
                all_rows: list[tuple[int, Any, int, int]] = []
                row_idx_by_id: dict[int, int] = {}
                for pos, task in enumerate(
                    self._iter_collection(tasks_collection), start=1
                ):
                    if task is None:
                        continue
                    tid = int(_safe_getattr(task, "ID", 0))
                    lvl = max(
                        1, int(_safe_float(_safe_getattr(task, "OutlineLevel", 1), 1.0))
                    )
                    row_idx_by_id[tid] = len(all_rows)
                    all_rows.append((pos, task, tid, lvl))

                seen_obj_ids: set[int] = set()
                for eid in req.existing_ids:
                    if eid not in row_idx_by_id:
                        raise TaskNotFoundError(eid)
                    start_idx = row_idx_by_id[eid]
                    root_row = all_rows[start_idx]
                    root_lvl = root_row[3]
                    if id(root_row[1]) not in seen_obj_ids:
                        seen_obj_ids.add(id(root_row[1]))
                        selected_existing_rows.append(root_row)
                    for sub_row in all_rows[start_idx + 1 :]:
                        if sub_row[3] <= root_lvl:
                            break
                        if id(sub_row[1]) not in seen_obj_ids:
                            seen_obj_ids.add(id(sub_row[1]))
                            selected_existing_rows.append(sub_row)
                selected_existing_rows.sort(key=lambda r: r[0])

            # Inserción y ajuste de niveles jerárquicos (nunca escribir Task.Summary: es solo lectura)
            next_insert_pos: int | None = None
            if selected_existing_rows:
                first_pos = selected_existing_rows[0][0]
                first_level = selected_existing_rows[0][3]
                if parent_task is not None:
                    parent_lvl, _ = self._find_subtree_end_collection_pos(
                        project, parent_task
                    )
                    target_level = parent_lvl + 1
                else:
                    target_level = first_level
                new_task = self._add_com_task(tasks_collection, req.nombre, first_pos)
                new_task.OutlineLevel = target_level
                for _orig_pos, gt_obj, _gt_id, gt_old_lvl in selected_existing_rows:
                    gt_obj.OutlineLevel = max(
                        1, gt_old_lvl - first_level + target_level + 1
                    )
                if req.subtasks:
                    _, next_insert_pos = self._find_subtree_end_collection_pos(
                        project, new_task
                    )
            elif parent_task is not None:
                parent_lvl, insert_pos = self._find_subtree_end_collection_pos(
                    project, parent_task
                )
                target_level = parent_lvl + 1
                new_task = self._add_com_task(tasks_collection, req.nombre, insert_pos)
                new_task.OutlineLevel = target_level
                next_insert_pos = (insert_pos + 1) if insert_pos is not None else None
            else:
                new_task = self._add_com_task(tasks_collection, req.nombre, None)
                current_lvl = max(
                    1, int(_safe_float(_safe_getattr(new_task, "OutlineLevel", 1), 1.0))
                )
                if req.effective_type == "resumen":
                    target_level = 1
                    if current_lvl != 1:
                        new_task.OutlineLevel = 1
                else:
                    target_level = current_lvl

            duration_minutes = round(req.effective_duration_days * minutes_per_day, 2)
            created_child_records: list[tuple[Any, SubtaskInput, Any | None, bool]] = []

            if req.effective_type in ("normal", "hito"):
                new_task.Duration = duration_minutes
                if req.effective_type == "hito":
                    new_task.Milestone = True
                if req.fecha_inicio is not None:
                    new_task.Start = req.fecha_inicio
                if req.coste is not None:
                    new_task.Cost = float(req.coste)
            else:
                if (
                    not req.subtasks
                    and not selected_existing_rows
                    and req.has_explicit_duration
                ):
                    new_task.Duration = duration_minutes
                if req.fecha_inicio is not None and not req.subtasks and not selected_existing_rows:
                    new_task.Start = req.fecha_inicio

                prev_child: Any = None
                for idx, sub in enumerate(req.subtasks):
                    child = self._add_com_task(
                        tasks_collection, sub.nombre, next_insert_pos
                    )
                    if next_insert_pos is not None:
                        next_insert_pos += 1
                    child.OutlineLevel = target_level + 1
                    sub_dur_days = float(sub.duracion_dias or 0.0)
                    child.Duration = round(sub_dur_days * minutes_per_day, 2)
                    if sub.tipo_tarea == "hito":
                        child.Milestone = True
                    if sub.fecha_inicio is not None:
                        child.Start = sub.fecha_inicio
                    if sub.coste is not None:
                        child.Cost = float(sub.coste)
                    if sub.notas:
                        child.Notes = sub.notas

                    explicit_pred = sub_pred_tasks[idx]
                    linked_prev = False
                    if explicit_pred is not None:
                        child.LinkPredecessors(explicit_pred)
                    if sub.vincular_con_anterior and prev_child is not None:
                        if explicit_pred is not prev_child:
                            child.LinkPredecessors(prev_child)
                        linked_prev = True

                    created_child_records.append((child, sub, explicit_pred, linked_prev))
                    prev_child = child

            if req.notas:
                new_task.Notes = req.notas
            if pred_task is not None:
                new_task.LinkPredecessors(pred_task)

            created_id = int(_safe_getattr(new_task, "ID", 0))
            created_uid = _safe_getattr(new_task, "UniqueID", None)
            is_summary_now = bool(
                _safe_getattr(new_task, "Summary", req.effective_type == "resumen")
            )
            is_milestone_now = bool(
                _safe_getattr(new_task, "Milestone", req.effective_type == "hito")
            )
            final_level = max(
                1,
                int(
                    _safe_float(
                        _safe_getattr(new_task, "OutlineLevel", target_level),
                        float(target_level),
                    )
                ),
            )

            raw_final_dur = _safe_float(_safe_getattr(new_task, "Duration", 0.0), 0.0)
            if is_summary_now and raw_final_dur > 0 and minutes_per_day > 0:
                result_dur_minutes = round(raw_final_dur, 2)
                result_dur_days = round(raw_final_dur / minutes_per_day, 2)
            else:
                result_dur_minutes = duration_minutes
                result_dur_days = req.effective_duration_days

            raw_final_cost = _safe_float(_safe_getattr(new_task, "Cost", 0.0), 0.0)
            if req.effective_type == "resumen" and (
                created_child_records or selected_existing_rows
            ):
                result_cost: float | None = (
                    round(raw_final_cost, 2)
                    if raw_final_cost > 0
                    else req.coste
                )
            else:
                result_cost = req.coste

            created_subtasks_info: list[CreatedSubtaskInfo] = []
            for idx, (child_obj, sub_spec, explicit_pred, linked_prev) in enumerate(
                created_child_records
            ):
                sub_preds: list[int | str] = []
                if explicit_pred is not None:
                    sub_preds.append(int(_safe_getattr(explicit_pred, "ID", 0)))
                if linked_prev and idx > 0:
                    prev_id = int(
                        _safe_getattr(created_child_records[idx - 1][0], "ID", 0)
                    )
                    if prev_id > 0 and prev_id not in sub_preds:
                        sub_preds.append(prev_id)
                created_subtasks_info.append(
                    CreatedSubtaskInfo(
                        task_id=int(_safe_getattr(child_obj, "ID", 0)),
                        unique_id=_safe_getattr(child_obj, "UniqueID", None),
                        name=str(_safe_getattr(child_obj, "Name", sub_spec.nombre)),
                        task_type=sub_spec.tipo_tarea,
                        milestone=bool(
                            _safe_getattr(child_obj, "Milestone", sub_spec.tipo_tarea == "hito")
                        ),
                        outline_level=max(
                            1,
                            int(
                                _safe_float(
                                    _safe_getattr(child_obj, "OutlineLevel", final_level + 1),
                                    float(final_level + 1),
                                )
                            ),
                        ),
                        duration_days=float(sub_spec.duracion_dias or 0.0),
                        predecessors=sub_preds,
                        cost=sub_spec.coste,
                    )
                )

            final_preds: list[int | str] = []
            if pred_task is not None:
                final_preds.append(int(_safe_getattr(pred_task, "ID", req.predecesora_id or 0)))

            return CreatedTaskResult(
                task_id=created_id,
                unique_id=created_uid,
                name=str(_safe_getattr(new_task, "Name", req.nombre)),
                task_type=req.effective_type,
                is_summary=is_summary_now,
                is_milestone=is_milestone_now,
                outline_level=final_level,
                parent_summary_id=req.tarea_resumen_padre_id,
                duration_days=result_dur_days,
                duration_minutes=result_dur_minutes,
                start=_format_project_date(_safe_getattr(new_task, "Start", None)),
                finish=_format_project_date(_safe_getattr(new_task, "Finish", None)),
                predecessors=final_preds,
                cost=result_cost,
                created_subtasks=created_subtasks_info,
                grouped_existing_task_ids=list(req.existing_ids),
                project_name=project_name,
            )
        except MSProjectAdapterError:
            raise
        except Exception as exc:
            if _is_com_exception(exc, com_error_cls):
                raise MSProjectCOMError(
                    f"Error COM al crear tarea {req.nombre!r}: {exc}",
                    hresult=_extract_hresult(exc),
                ) from exc
            raise

    def get_project_status_summary(self) -> ProjectStatusReport:
        """Inspecciona tareas del proyecto activo y calcula métricas agregadas localmente."""
        project, com_error_cls = self._get_active_project()
        hours_per_day = self._get_hours_per_day(project)
        project_name = str(_safe_getattr(project, "Name", "ActiveProject") or "ActiveProject")

        leaf_tasks: list[TaskSummary] = []
        summary_excluded = 0
        try:
            for task in self._iter_collection(_safe_getattr(project, "Tasks", [])):
                if task is None:
                    continue
                if bool(_safe_getattr(task, "Summary", False)):
                    summary_excluded += 1
                    continue
                leaf_tasks.append(self._task_to_summary(task, hours_per_day))
        except MSProjectAdapterError:
            raise
        except Exception as exc:
            if _is_com_exception(exc, com_error_cls):
                raise MSProjectCOMError(
                    f"Error COM al inspeccionar tareas del proyecto: {exc}",
                    hresult=_extract_hresult(exc),
                ) from exc
            raise

        return _aggregate_project_report(
            project_name=project_name,
            hours_per_day=hours_per_day,
            leaf_tasks=leaf_tasks,
            summary_excluded=summary_excluded,
        )

    @staticmethod
    def _read_timescale_series(
        com_obj: Any,
        start_dt: datetime,
        end_dt: datetime,
        data_type: int,
        timescale_unit: int,
        period_keys: list[str],
    ) -> dict[str, float]:
        ts_fn = _safe_getattr(com_obj, "TimeScaleData", None)
        if not callable(ts_fn):
            raise NotImplementedError("TimeScaleData no disponible")
        ts_collection = ts_fn(start_dt, end_dt, data_type, timescale_unit)
        result: dict[str, float] = {k: 0.0 for k in period_keys}
        if ts_collection is None:
            return result
        for idx, item in enumerate(ts_collection):
            val = _safe_float(_safe_getattr(item, "Value", None), 0.0)
            sd = parse_project_date(_safe_getattr(item, "StartDate", None))
            matched_key: str | None = None
            if sd is not None:
                if timescale_unit == PJ_TIMESCALE_MONTHS:
                    matched_key = f"{sd.year:04d}-{sd.month:02d}"
                elif timescale_unit == PJ_TIMESCALE_WEEKS:
                    iso_y, iso_w, _ = sd.isocalendar()
                    matched_key = f"{iso_y:04d}-W{iso_w:02d}"
                else:
                    matched_key = sd.isoformat()
            elif idx < len(period_keys):
                matched_key = period_keys[idx]

            if matched_key in result:
                result[matched_key] += val
        return result

    def _select_scope_tasks(
        self,
        all_tasks: list[Any],
        capitulo_id: int | None,
    ) -> tuple[list[Any], str | None]:
        if capitulo_id is None:
            leaf = [t for t in all_tasks if not bool(_safe_getattr(t, "Summary", False))]
            return leaf, None

        anchor_idx: int | None = None
        anchor_task: Any = None
        for idx, task in enumerate(all_tasks):
            if int(_safe_getattr(task, "ID", -1)) == int(capitulo_id):
                anchor_idx = idx
                anchor_task = task
                break

        if anchor_idx is None or anchor_task is None:
            raise TaskNotFoundError(capitulo_id)

        scope_name = str(_safe_getattr(anchor_task, "Name", "") or "")
        if not bool(_safe_getattr(anchor_task, "Summary", False)):
            return [anchor_task], scope_name

        anchor_level = int(_safe_float(_safe_getattr(anchor_task, "OutlineLevel", 1), 1.0))
        descendants: list[Any] = []
        for task in all_tasks[anchor_idx + 1 :]:
            lvl = int(_safe_float(_safe_getattr(task, "OutlineLevel", anchor_level + 1), anchor_level + 1))
            if lvl <= anchor_level:
                break
            if not bool(_safe_getattr(task, "Summary", False)):
                descendants.append(task)
        return descendants, scope_name

    @staticmethod
    def _task_to_production_input(task: Any) -> TaskProductionInput:
        cost = _safe_float(_safe_getattr(task, "Cost", 0.0), 0.0)
        pct = _safe_float(_safe_getattr(task, "PercentComplete", 0.0), 0.0)
        bcwp = _safe_float(_safe_getattr(task, "BCWP", 0.0), 0.0)
        return TaskProductionInput(
            task_id=int(_safe_getattr(task, "ID", 0)),
            name=str(_safe_getattr(task, "Name", "") or ""),
            start_date=parse_project_date(_safe_getattr(task, "Start", None)),
            finish_date=parse_project_date(_safe_getattr(task, "Finish", None)),
            planned_cost=cost,
            baseline_cost=_safe_float(_safe_getattr(task, "BaselineCost", 0.0), 0.0),
            earned_value=bcwp if bcwp > 0 else round(cost * (pct / 100.0), 4),
            actual_cost=_safe_float(_safe_getattr(task, "ActualCost", 0.0), 0.0),
            planned_work_hours=_safe_float(_safe_getattr(task, "Work", 0.0), 0.0) / 60.0,
            actual_work_hours=_safe_float(_safe_getattr(task, "ActualWork", 0.0), 0.0) / 60.0,
            percent_complete=pct,
        )

    def get_monthly_production_report(
        self,
        fecha_inicio: str | None = None,
        fecha_fin: str | None = None,
        capitulo_id: int | None = None,
        incluir_desglose_tareas: bool = False,
        formato_exportacion: Literal["ninguno", "xlsx", "csv", "markdown"] = "ninguno",
        ruta_archivo_salida: str | None = None,
    ) -> MonthlyProductionReport:
        """Extrae evolución de producción mensual desde ``TimeScaleData`` o prorrateo laboral."""
        project, com_error_cls = self._get_active_project()
        project_name = str(_safe_getattr(project, "Name", "ActiveProject") or "ActiveProject")

        req_start = parse_project_date(fecha_inicio) if fecha_inicio else None
        req_end = parse_project_date(fecha_fin, end_of_month=True) if fecha_fin else None
        if fecha_inicio and req_start is None:
            raise MSProjectAdapterError(
                f"Formato de fecha_inicio inválido: {fecha_inicio!r}. Usa 'YYYY-MM' o 'YYYY-MM-DD'.",
                error_code="invalid_date",
            )
        if fecha_fin and req_end is None:
            raise MSProjectAdapterError(
                f"Formato de fecha_fin inválido: {fecha_fin!r}. Usa 'YYYY-MM' o 'YYYY-MM-DD'.",
                error_code="invalid_date",
            )

        try:
            all_tasks = [
                t
                for t in self._iter_collection(_safe_getattr(project, "Tasks", []))
                if t is not None
            ]
            scope_tasks, scope_name = self._select_scope_tasks(all_tasks, capitulo_id)
            task_inputs = [self._task_to_production_input(t) for t in scope_tasks]

            task_starts = [t.start_date for t in task_inputs if t.start_date is not None]
            task_finishes = [t.finish_date for t in task_inputs if t.finish_date is not None]
            proj_start = parse_project_date(_safe_getattr(project, "Start", None))
            proj_finish = parse_project_date(_safe_getattr(project, "Finish", None))

            horizon_start = req_start or (min(task_starts) if task_starts else proj_start)
            horizon_end = req_end or (max(task_finishes) if task_finishes else proj_finish)

            if (
                horizon_start is None
                or horizon_end is None
                or horizon_end < horizon_start
            ):
                report = build_monthly_production_report(
                    project_name=project_name,
                    data_source="calendar_prorated",
                    buckets=[],
                    scope_chapter_id=capitulo_id,
                    scope_chapter_name=scope_name,
                    horizon_start=horizon_start,
                    horizon_end=horizon_end,
                )
            else:
                month_defs = iter_month_buckets(horizon_start, horizon_end)
                period_keys = [m[0] for m in month_defs]
                ts_start_dt = datetime(horizon_start.year, horizon_start.month, 1, 0, 0)
                ts_end_dt = datetime(
                    horizon_end.year,
                    horizon_end.month,
                    month_defs[-1][2].day,
                    23,
                    59,
                )

                prorated_buckets = prorate_tasks_to_months(
                    tasks=task_inputs,
                    horizon_start=horizon_start,
                    horizon_end=horizon_end,
                    include_task_breakdown=incluir_desglose_tareas,
                )
                buckets = self._try_extract_com_monthly_buckets(
                    project=project,
                    scope_tasks=scope_tasks,
                    task_inputs=task_inputs,
                    month_defs=month_defs,
                    period_keys=period_keys,
                    ts_start_dt=ts_start_dt,
                    ts_end_dt=ts_end_dt,
                    capitulo_id=capitulo_id,
                    incluir_desglose_tareas=incluir_desglose_tareas,
                    prorated_buckets=prorated_buckets,
                )
                data_source: Literal["timescale_com", "calendar_prorated"] = (
                    "timescale_com" if buckets is not None else "calendar_prorated"
                )
                effective_buckets = buckets if buckets is not None else prorated_buckets
                report = build_monthly_production_report(
                    project_name=project_name,
                    data_source=data_source,
                    buckets=effective_buckets,
                    scope_chapter_id=capitulo_id,
                    scope_chapter_name=scope_name,
                    horizon_start=horizon_start,
                    horizon_end=horizon_end,
                )

            if formato_exportacion != "ninguno":
                out_path = export_monthly_production_report(
                    report=report,
                    formato=formato_exportacion,
                    output_path=ruta_archivo_salida,
                )
                report.exported_file_path = str(out_path)

            return report
        except MSProjectAdapterError:
            raise
        except Exception as exc:
            if _is_com_exception(exc, com_error_cls):
                raise MSProjectCOMError(
                    f"Error COM al generar informe de producción mensual: {exc}",
                    hresult=_extract_hresult(exc),
                ) from exc
            raise

    def _try_extract_com_monthly_buckets(
        self,
        project: Any,
        scope_tasks: list[Any],
        task_inputs: list[TaskProductionInput],
        month_defs: list[tuple[str, date, date]],
        period_keys: list[str],
        ts_start_dt: datetime,
        ts_end_dt: datetime,
        capitulo_id: int | None,
        incluir_desglose_tareas: bool,
        prorated_buckets: list[MonthlyBucketAccum],
    ) -> list[MonthlyBucketAccum] | None:
        buckets = [
            MonthlyBucketAccum(period=p, period_start=s, period_end=e)
            for p, s, e in month_defs
        ]
        bucket_by_period = {b.period: b for b in buckets}

        # Copiar active_task_ids base desde el prorrateo por fechas
        for src, dst in zip(prorated_buckets, buckets):
            dst.active_task_ids = set(src.active_task_ids)

        summary_task = _safe_getattr(project, "ProjectSummaryTask", None)
        use_summary_ts = (
            capitulo_id is None
            and not incluir_desglose_tareas
            and callable(_safe_getattr(summary_task, "TimeScaleData", None))
        )
        if use_summary_ts:
            try:
                c_map = self._read_timescale_series(
                    summary_task, ts_start_dt, ts_end_dt, PJ_TASK_TS_COST, PJ_TIMESCALE_MONTHS, period_keys
                )
                b_map = self._read_timescale_series(
                    summary_task, ts_start_dt, ts_end_dt, PJ_TASK_TS_BASELINE_COST, PJ_TIMESCALE_MONTHS, period_keys
                )
                a_map = self._read_timescale_series(
                    summary_task, ts_start_dt, ts_end_dt, PJ_TASK_TS_ACTUAL_COST, PJ_TIMESCALE_MONTHS, period_keys
                )
                ev_map = self._read_timescale_series(
                    summary_task, ts_start_dt, ts_end_dt, PJ_TASK_TS_BCWP, PJ_TIMESCALE_MONTHS, period_keys
                )
                w_map = self._read_timescale_series(
                    summary_task, ts_start_dt, ts_end_dt, PJ_TASK_TS_WORK, PJ_TIMESCALE_MONTHS, period_keys
                )
                aw_map = self._read_timescale_series(
                    summary_task, ts_start_dt, ts_end_dt, PJ_TASK_TS_ACTUAL_WORK, PJ_TIMESCALE_MONTHS, period_keys
                )
                ev_total = sum(ev_map.values())
                for src_b, dst_b in zip(prorated_buckets, buckets):
                    p = dst_b.period
                    dst_b.planned_cost = c_map.get(p, 0.0)
                    dst_b.baseline_cost = b_map.get(p, 0.0)
                    dst_b.actual_cost = a_map.get(p, 0.0)
                    dst_b.earned_value = ev_map.get(p, 0.0) if ev_total > 0 else src_b.earned_value
                    dst_b.planned_work_hours = w_map.get(p, 0.0) / 60.0
                    dst_b.actual_work_hours = aw_map.get(p, 0.0) / 60.0
                return buckets
            except NotImplementedError:
                pass

        if not scope_tasks:
            return None

        tasks_with_ts = [
            t for t in scope_tasks if callable(_safe_getattr(t, "TimeScaleData", None))
        ]
        if len(tasks_with_ts) != len(scope_tasks):
            return None

        prorated_by_period = {b.period: b for b in prorated_buckets}
        try:
            for task, t_input in zip(scope_tasks, task_inputs):
                c_map = self._read_timescale_series(
                    task, ts_start_dt, ts_end_dt, PJ_TASK_TS_COST, PJ_TIMESCALE_MONTHS, period_keys
                )
                b_map = self._read_timescale_series(
                    task, ts_start_dt, ts_end_dt, PJ_TASK_TS_BASELINE_COST, PJ_TIMESCALE_MONTHS, period_keys
                )
                a_map = self._read_timescale_series(
                    task, ts_start_dt, ts_end_dt, PJ_TASK_TS_ACTUAL_COST, PJ_TIMESCALE_MONTHS, period_keys
                )
                ev_map = self._read_timescale_series(
                    task, ts_start_dt, ts_end_dt, PJ_TASK_TS_BCWP, PJ_TIMESCALE_MONTHS, period_keys
                )
                w_map = self._read_timescale_series(
                    task, ts_start_dt, ts_end_dt, PJ_TASK_TS_WORK, PJ_TIMESCALE_MONTHS, period_keys
                )
                aw_map = self._read_timescale_series(
                    task, ts_start_dt, ts_end_dt, PJ_TASK_TS_ACTUAL_WORK, PJ_TIMESCALE_MONTHS, period_keys
                )
                task_ev_sum = sum(ev_map.values())
                task_planned_sum = sum(c_map.values())

                for p in period_keys:
                    b = bucket_by_period[p]
                    p_cost = c_map.get(p, 0.0)
                    b_cost = b_map.get(p, 0.0)
                    a_cost = a_map.get(p, 0.0)
                    p_hrs = w_map.get(p, 0.0) / 60.0
                    a_hrs = aw_map.get(p, 0.0) / 60.0
                    if task_ev_sum > 0:
                        e_val = ev_map.get(p, 0.0)
                    elif t_input.percent_complete > 0 and task_planned_sum > 0:
                        e_val = p_cost * (t_input.percent_complete / 100.0)
                    else:
                        e_val = 0.0

                    b.planned_cost += p_cost
                    b.baseline_cost += b_cost
                    b.actual_cost += a_cost
                    b.earned_value += e_val
                    b.planned_work_hours += p_hrs
                    b.actual_work_hours += a_hrs
                    if p_cost > 0 or p_hrs > 0 or e_val > 0 or a_cost > 0:
                        b.add_task_contribution(
                            task_id=t_input.task_id,
                            name=t_input.name,
                            planned_cost=p_cost,
                            earned_value=e_val,
                            actual_cost=a_cost,
                            planned_work_hours=p_hrs,
                            include_details=incluir_desglose_tareas,
                        )
                    elif t_input.task_id in prorated_by_period[p].active_task_ids:
                        b.add_task_contribution(
                            task_id=t_input.task_id,
                            name=t_input.name,
                            planned_cost=0.0,
                            earned_value=0.0,
                            actual_cost=0.0,
                            planned_work_hours=0.0,
                            include_details=incluir_desglose_tareas,
                        )
            return buckets
        except NotImplementedError:
            return None

    def _collect_resource_catalog(self, project: Any) -> dict[int, dict[str, Any]]:
        """Construye catálogo seguro de recursos con tarifas y etiquetas por tipo."""
        catalog: dict[int, dict[str, Any]] = {}
        for res in self._iter_collection(_safe_getattr(project, "Resources", [])):
            if res is None:
                continue
            rid = int(_safe_getattr(res, "ID", 0))
            if rid <= 0:
                continue
            res_type = _map_resource_type(_safe_getattr(res, "Type", PJ_RESOURCE_TYPE_WORK))
            group = str(_safe_getattr(res, "Group", "") or "")
            material_label = (
                str(_safe_getattr(res, "MaterialLabel", "") or "")
                if res_type == "material"
                else ""
            )
            max_units = (
                round(_safe_units(_safe_getattr(res, "MaxUnits", 1.0), 1.0), 4)
                if res_type == "trabajo"
                else 0.0
            )
            std_rate, std_label = (
                _parse_rate_value(_safe_getattr(res, "StandardRate", None))
                if res_type in ("trabajo", "material")
                else (None, None)
            )
            ovt_rate, _ = (
                _parse_rate_value(_safe_getattr(res, "OvertimeRate", None))
                if res_type == "trabajo"
                else (None, None)
            )
            cpu_rate, _ = (
                _parse_rate_value(_safe_getattr(res, "CostPerUse", None))
                if res_type in ("trabajo", "material")
                else (None, None)
            )
            raw_base_cost = _safe_getattr(res, "BaselineCost", None)
            base_cost = (
                round(_safe_float(raw_base_cost, 0.0), 2)
                if raw_base_cost is not None
                and not (isinstance(raw_base_cost, str) and not raw_base_cost.strip())
                else None
            )
            catalog[rid] = {
                "resource_id": rid,
                "unique_id": _safe_getattr(res, "UniqueID", None),
                "name": str(_safe_getattr(res, "Name", "") or f"Recurso {rid}"),
                "resource_type": res_type,
                "group": group,
                "material_label": material_label,
                "max_units": max_units,
                "standard_rate": std_rate,
                "standard_rate_label": std_label,
                "overtime_rate": ovt_rate,
                "cost_per_use": cpu_rate,
                "baseline_cost": base_cost,
            }
        return catalog

    @staticmethod
    def _assignments_by_task(
        assignments_by_res: dict[int, list[ResourceAssignmentDetail]],
    ) -> dict[int, list[TaskEquipmentAssignmentCost]]:
        """Agrupa asignaciones enriquecidas por ``task_id`` para análisis económico."""
        by_task: dict[int, list[TaskEquipmentAssignmentCost]] = {}
        for res_list in assignments_by_res.values():
            for asg in res_list:
                by_task.setdefault(asg.task_id, []).append(
                    TaskEquipmentAssignmentCost(
                        resource_id=asg.resource_id,
                        resource_name=asg.resource_name,
                        resource_type=asg.resource_type,
                        group=asg.resource_group,
                        material_label=asg.material_label,
                        units=asg.units,
                        units_pct=asg.units_pct,
                        work_hours=asg.work_hours,
                        actual_work_hours=asg.actual_work_hours,
                        remaining_work_hours=asg.remaining_work_hours,
                        standard_rate=asg.standard_rate,
                        standard_rate_label=asg.standard_rate_label,
                        overtime_rate=asg.overtime_rate,
                        cost_per_use=asg.cost_per_use,
                        cost_rate_table=asg.cost_rate_table,
                        planned_cost=asg.cost,
                        actual_cost=asg.actual_cost,
                        remaining_cost=asg.remaining_cost,
                        baseline_cost=asg.baseline_cost,
                        cost_variance=asg.cost_variance,
                    )
                )
        for tid in by_task:
            by_task[tid].sort(key=lambda it: (-it.planned_cost, it.resource_id))
        return by_task

    def _collect_project_assignments(
        self,
        project: Any,
        resource_catalog: dict[int, dict[str, Any]] | None = None,
    ) -> tuple[dict[int, list[ResourceAssignmentDetail]], dict[int, bool]]:
        """Recopila asignaciones por ``resource_id`` cruzando ``Resources`` y ``Tasks``."""
        catalog = (
            resource_catalog
            if resource_catalog is not None
            else self._collect_resource_catalog(project)
        )
        task_critical: dict[int, bool] = {}
        task_dates: dict[int, tuple[str | None, str | None, str]] = {}
        assignments_by_res: dict[int, list[ResourceAssignmentDetail]] = {}
        seen_keys: set[tuple[int, int, str]] = set()

        def _register_assignment(
            asg: Any,
            fallback_res_id: int | None = None,
            fallback_res_name: str | None = None,
            fallback_task_id: int | None = None,
            fallback_task_name: str | None = None,
        ) -> None:
            asg_task_obj = _safe_getattr(asg, "Task", None)
            asg_res_obj = _safe_getattr(asg, "Resource", None)

            res_id_raw = _safe_getattr(asg, "ResourceID", None)
            if res_id_raw is None and asg_res_obj is not None:
                res_id_raw = _safe_getattr(asg_res_obj, "ID", None)
            res_id = int(res_id_raw) if res_id_raw is not None else int(fallback_res_id or 0)
            if res_id <= 0:
                return

            task_id_raw = _safe_getattr(asg, "TaskID", None)
            if task_id_raw is None and asg_task_obj is not None:
                task_id_raw = _safe_getattr(asg_task_obj, "ID", None)
            task_id = int(task_id_raw) if task_id_raw is not None else int(fallback_task_id or 0)

            cat = catalog.get(res_id, {})
            res_name = str(
                _safe_getattr(asg, "ResourceName", None)
                or cat.get("name")
                or _safe_getattr(asg_res_obj, "Name", None)
                or fallback_res_name
                or f"Recurso {res_id}"
            )
            res_type: Literal["trabajo", "material", "coste"] = (
                cat.get("resource_type")
                or _map_resource_type(_safe_getattr(asg_res_obj, "Type", PJ_RESOURCE_TYPE_WORK))
            )
            res_group = str(cat.get("group") or _safe_getattr(asg_res_obj, "Group", "") or "")
            mat_label = str(
                cat.get("material_label")
                or (
                    _safe_getattr(asg_res_obj, "MaterialLabel", "")
                    if res_type == "material"
                    else ""
                )
                or ""
            )

            t_info = task_dates.get(task_id, (None, None, ""))
            task_name = str(
                _safe_getattr(asg, "TaskName", None)
                or _safe_getattr(asg_task_obj, "Name", None)
                or fallback_task_name
                or t_info[2]
                or f"Tarea {task_id}"
            )

            uid = _safe_getattr(asg, "UniqueID", None)
            dedup_key = (res_id, task_id, str(uid) if uid is not None else task_name)
            if dedup_key in seen_keys:
                return
            seen_keys.add(dedup_key)

            work_hrs = round(_safe_float(_safe_getattr(asg, "Work", 0.0), 0.0) / 60.0, 2)
            actual_hrs = round(_safe_float(_safe_getattr(asg, "ActualWork", 0.0), 0.0) / 60.0, 2)
            rem_raw = _safe_getattr(asg, "RemainingWork", None)
            rem_hrs = (
                round(_safe_float(rem_raw, 0.0) / 60.0, 2)
                if rem_raw is not None
                else round(max(0.0, work_hrs - actual_hrs), 2)
            )
            pct_raw = _safe_getattr(asg, "PercentWorkComplete", None)
            if pct_raw is not None:
                pct_work = round(_safe_float(pct_raw, 0.0), 2)
            elif work_hrs > 0:
                pct_work = round((actual_hrs / work_hrs) * 100.0, 2)
            else:
                pct_work = 0.0

            cost_val = round(_safe_float(_safe_getattr(asg, "Cost", 0.0), 0.0), 2)
            actual_cost_val = round(_safe_float(_safe_getattr(asg, "ActualCost", 0.0), 0.0), 2)
            rem_cost_raw = _safe_getattr(asg, "RemainingCost", None)
            rem_cost_val = (
                round(_safe_float(rem_cost_raw, 0.0), 2)
                if rem_cost_raw is not None
                else round(max(0.0, cost_val - actual_cost_val), 2)
            )
            base_cost_raw = _safe_getattr(asg, "BaselineCost", None)
            base_cost_val = (
                round(_safe_float(base_cost_raw, 0.0), 2)
                if base_cost_raw is not None
                and not (isinstance(base_cost_raw, str) and not base_cost_raw.strip())
                else None
            )
            cost_var_val = (
                round(cost_val - base_cost_val, 2) if base_cost_val is not None else None
            )
            units_val = _safe_units(_safe_getattr(asg, "Units", 1.0), 1.0)
            start_str = _format_project_date(_safe_getattr(asg, "Start", None)) or t_info[0]
            finish_str = _format_project_date(_safe_getattr(asg, "Finish", None)) or t_info[1]

            assignments_by_res.setdefault(res_id, []).append(
                ResourceAssignmentDetail(
                    assignment_uid=uid,
                    task_id=task_id,
                    task_name=task_name,
                    resource_id=res_id,
                    resource_name=res_name,
                    resource_type=res_type,
                    resource_group=res_group,
                    material_label=mat_label,
                    units=round(units_val, 4),
                    units_pct=round(units_val * 100.0, 2),
                    work_hours=work_hrs,
                    actual_work_hours=actual_hrs,
                    remaining_work_hours=rem_hrs,
                    percent_work_complete=pct_work,
                    standard_rate=cat.get("standard_rate"),
                    standard_rate_label=cat.get("standard_rate_label"),
                    overtime_rate=cat.get("overtime_rate"),
                    cost_per_use=cat.get("cost_per_use"),
                    cost_rate_table=_format_cost_rate_table(
                        _safe_getattr(asg, "CostRateTable", None)
                    ),
                    cost=cost_val,
                    actual_cost=actual_cost_val,
                    remaining_cost=rem_cost_val,
                    baseline_cost=base_cost_val,
                    cost_variance=cost_var_val,
                    start=start_str,
                    finish=finish_str,
                    critical_task=bool(task_critical.get(task_id, False)),
                )
            )

        for task in self._iter_collection(_safe_getattr(project, "Tasks", [])):
            if task is None:
                continue
            tid = int(_safe_getattr(task, "ID", 0))
            t_name = str(_safe_getattr(task, "Name", "") or "")
            t_start = _format_project_date(_safe_getattr(task, "Start", None))
            t_finish = _format_project_date(_safe_getattr(task, "Finish", None))
            task_critical[tid] = bool(_safe_getattr(task, "Critical", False))
            task_dates[tid] = (t_start, t_finish, t_name)
            for asg in self._iter_collection(_safe_getattr(task, "Assignments", [])):
                if asg is not None:
                    _register_assignment(
                        asg,
                        fallback_task_id=tid,
                        fallback_task_name=t_name,
                    )

        for res in self._iter_collection(_safe_getattr(project, "Resources", [])):
            if res is None:
                continue
            rid = int(_safe_getattr(res, "ID", 0))
            r_name = str(_safe_getattr(res, "Name", "") or "")
            for asg in self._iter_collection(_safe_getattr(res, "Assignments", [])):
                if asg is not None:
                    _register_assignment(
                        asg,
                        fallback_res_id=rid,
                        fallback_res_name=r_name,
                    )

        return assignments_by_res, task_critical

    def _build_resource_workload_item(
        self,
        project: Any,
        res: Any,
        assignments: list[ResourceAssignmentDetail],
        hours_per_day: float,
        escala_temporal: Literal["mensual", "semanal", "diaria", "ninguna"],
        req_start: date | None,
        req_end: date | None,
    ) -> ResourceWorkloadItem:
        rid = int(_safe_getattr(res, "ID", 0))
        uid = _safe_getattr(res, "UniqueID", None)
        name = str(_safe_getattr(res, "Name", "") or "")
        res_type = _map_resource_type(_safe_getattr(res, "Type", PJ_RESOURCE_TYPE_WORK))
        group = str(_safe_getattr(res, "Group", "") or "")
        material_label = (
            str(_safe_getattr(res, "MaterialLabel", "") or "")
            if res_type == "material"
            else ""
        )

        if res_type == "trabajo":
            max_units = round(_safe_units(_safe_getattr(res, "MaxUnits", 1.0), 1.0), 4)
            peak_units = round(_safe_units(_safe_getattr(res, "PeakUnits", 0.0), 0.0), 4)
            overallocated_flag = bool(_safe_getattr(res, "Overallocated", False))
        else:
            max_units = 0.0
            peak_units = 0.0
            overallocated_flag = False

        std_rate, std_label = (
            _parse_rate_value(_safe_getattr(res, "StandardRate", None))
            if res_type in ("trabajo", "material")
            else (None, None)
        )
        ovt_rate, _ = (
            _parse_rate_value(_safe_getattr(res, "OvertimeRate", None))
            if res_type == "trabajo"
            else (None, None)
        )
        cpu_rate, _ = (
            _parse_rate_value(_safe_getattr(res, "CostPerUse", None))
            if res_type in ("trabajo", "material")
            else (None, None)
        )

        work_hrs = round(_safe_float(_safe_getattr(res, "Work", 0.0), 0.0) / 60.0, 2)
        if work_hrs == 0.0 and assignments:
            work_hrs = round(sum(a.work_hours for a in assignments), 2)

        actual_hrs = round(_safe_float(_safe_getattr(res, "ActualWork", 0.0), 0.0) / 60.0, 2)
        if actual_hrs == 0.0 and assignments:
            actual_hrs = round(sum(a.actual_work_hours for a in assignments), 2)

        rem_raw = _safe_getattr(res, "RemainingWork", None)
        if rem_raw is not None:
            rem_hrs = round(_safe_float(rem_raw, 0.0) / 60.0, 2)
        else:
            rem_hrs = round(max(0.0, work_hrs - actual_hrs), 2)

        overtime_hrs = round(_safe_float(_safe_getattr(res, "OvertimeWork", 0.0), 0.0) / 60.0, 2)

        cost = round(_safe_float(_safe_getattr(res, "Cost", 0.0), 0.0), 2)
        if cost == 0.0 and assignments:
            cost = round(sum(a.cost for a in assignments), 2)
        actual_cost = round(_safe_float(_safe_getattr(res, "ActualCost", 0.0), 0.0), 2)
        rem_cost_raw = _safe_getattr(res, "RemainingCost", None)
        rem_cost = (
            round(_safe_float(rem_cost_raw, 0.0), 2)
            if rem_cost_raw is not None
            else round(max(0.0, cost - actual_cost), 2)
        )
        res_base_raw = _safe_getattr(res, "BaselineCost", None)
        if res_base_raw is not None and not (
            isinstance(res_base_raw, str) and not res_base_raw.strip()
        ):
            res_base_cost: float | None = round(_safe_float(res_base_raw, 0.0), 2)
        else:
            asg_base_vals = [a.baseline_cost for a in assignments if a.baseline_cost is not None]
            res_base_cost = round(sum(asg_base_vals), 2) if asg_base_vals else None
        res_cost_var = (
            round(cost - res_base_cost, 2) if res_base_cost is not None else None
        )

        asg_starts = [d for d in (parse_project_date(a.start) for a in assignments) if d is not None]
        asg_finishes = [d for d in (parse_project_date(a.finish) for a in assignments) if d is not None]

        res_start_dt = parse_project_date(_safe_getattr(res, "Start", None)) or (
            min(asg_starts) if asg_starts else None
        )
        res_finish_dt = parse_project_date(_safe_getattr(res, "Finish", None)) or (
            max(asg_finishes) if asg_finishes else None
        )

        proj_start = parse_project_date(_safe_getattr(project, "Start", None))
        proj_finish = parse_project_date(_safe_getattr(project, "Finish", None))

        h_start = req_start or res_start_dt or proj_start
        h_end = req_end or res_finish_dt or proj_finish

        timephased_points = []
        if (
            escala_temporal != "ninguna"
            and h_start is not None
            and h_end is not None
            and h_end >= h_start
        ):
            ts_buckets: dict[str, dict[str, float]] | None = None
            if callable(_safe_getattr(res, "TimeScaleData", None)):
                unit_map = {
                    "mensual": PJ_TIMESCALE_MONTHS,
                    "semanal": PJ_TIMESCALE_WEEKS,
                    "diaria": PJ_TIMESCALE_DAYS,
                }
                ts_unit = unit_map[escala_temporal]
                if escala_temporal == "mensual":
                    b_defs = iter_month_buckets(h_start, h_end)
                elif escala_temporal == "semanal":
                    b_defs = iter_week_buckets(h_start, h_end)
                else:
                    b_defs = iter_day_buckets(h_start, h_end)
                p_keys = [b[0] for b in b_defs]
                if b_defs:
                    ts_s = datetime(b_defs[0][1].year, b_defs[0][1].month, b_defs[0][1].day, 0, 0)
                    ts_e = datetime(b_defs[-1][2].year, b_defs[-1][2].month, b_defs[-1][2].day, 23, 59)
                    try:
                        w_map = self._read_timescale_series(
                            res, ts_s, ts_e, PJ_RESOURCE_TS_WORK, ts_unit, p_keys
                        )
                        aw_map = self._read_timescale_series(
                            res, ts_s, ts_e, PJ_RESOURCE_TS_ACTUAL_WORK, ts_unit, p_keys
                        )
                        c_map = self._read_timescale_series(
                            res, ts_s, ts_e, PJ_RESOURCE_TS_COST, ts_unit, p_keys
                        )
                        av_map = self._read_timescale_series(
                            res, ts_s, ts_e, PJ_RESOURCE_TS_WORK_AVAILABILITY, ts_unit, p_keys
                        )
                        ts_buckets = {
                            k: {
                                "work_hours": w_map.get(k, 0.0) / 60.0,
                                "actual_work_hours": aw_map.get(k, 0.0) / 60.0,
                                "cost": c_map.get(k, 0.0),
                                "available_capacity_hours": av_map.get(k, 0.0) / 60.0,
                            }
                            for k in p_keys
                        }
                    except NotImplementedError:
                        ts_buckets = None

            timephased_points = build_resource_timephased_points(
                escala_temporal=escala_temporal,
                horizon_start=h_start,
                horizon_end=h_end,
                assignments=assignments,
                max_units=max_units,
                hours_per_day=hours_per_day,
                timescale_buckets=ts_buckets,
            )

        overallocated_periods = sum(1 for p in timephased_points if p.overallocated_in_period)
        if timephased_points:
            avail_capacity_hrs = round(
                sum(p.available_capacity_hours for p in timephased_points), 2
            )
        elif (
            res_type == "trabajo"
            and h_start is not None
            and h_end is not None
            and h_end >= h_start
        ):
            avail_capacity_hrs = round(
                count_business_days(h_start, h_end) * hours_per_day * max(max_units, 0.0),
                2,
            )
        else:
            avail_capacity_hrs = 0.0

        if avail_capacity_hrs > 0:
            utilization_pct = round((work_hrs / avail_capacity_hrs) * 100.0, 2)
        else:
            utilization_pct = 0.0

        is_overallocated = (
            overallocated_flag
            or overallocated_periods > 0
            or (res_type == "trabajo" and max_units > 0 and peak_units > max_units + 1e-4)
        )

        return ResourceWorkloadItem(
            id=rid,
            unique_id=uid,
            name=name,
            resource_type=res_type,
            group=group,
            material_label=material_label,
            max_units=max_units,
            max_units_pct=round(max_units * 100.0, 2),
            peak_units=peak_units,
            peak_units_pct=round(peak_units * 100.0, 2),
            overallocated=is_overallocated,
            work_hours=work_hrs,
            work_days_equivalent=round(work_hrs / hours_per_day, 2) if hours_per_day > 0 else 0.0,
            actual_work_hours=actual_hrs,
            remaining_work_hours=rem_hrs,
            overtime_work_hours=overtime_hrs,
            available_capacity_hours=avail_capacity_hrs,
            utilization_pct=utilization_pct,
            standard_rate=std_rate,
            standard_rate_label=std_label,
            overtime_rate=ovt_rate,
            cost_per_use=cpu_rate,
            cost=cost,
            actual_cost=actual_cost,
            remaining_cost=rem_cost,
            baseline_cost=res_base_cost,
            cost_variance=res_cost_var,
            assigned_tasks_count=len(assignments),
            start=res_start_dt.isoformat() if res_start_dt else None,
            finish=res_finish_dt.isoformat() if res_finish_dt else None,
            overallocated_periods_count=overallocated_periods,
            timephased_workload=timephased_points,
        )

    def get_resource_workload(
        self,
        tipo_recurso: Literal["trabajo", "material", "coste", "todos"] = "trabajo",
        solo_sobreasignados: bool = False,
        grupo: str | None = None,
        escala_temporal: Literal["mensual", "semanal", "ninguna"] = "mensual",
        fecha_inicio: str | None = None,
        fecha_fin: str | None = None,
    ) -> ResourceWorkloadReport:
        """Consulta la carga de trabajo, capacidad y sobreasignación de los recursos."""
        project, com_error_cls = self._get_active_project()
        hours_per_day = self._get_hours_per_day(project)
        project_name = str(_safe_getattr(project, "Name", "ActiveProject") or "ActiveProject")

        req_start = parse_project_date(fecha_inicio) if fecha_inicio else None
        req_end = parse_project_date(fecha_fin, end_of_month=True) if fecha_fin else None

        try:
            assignments_by_res, _ = self._collect_project_assignments(project)
            items: list[ResourceWorkloadItem] = []

            for res in self._iter_collection(_safe_getattr(project, "Resources", [])):
                if res is None:
                    continue
                res_type = _map_resource_type(_safe_getattr(res, "Type", PJ_RESOURCE_TYPE_WORK))
                if tipo_recurso != "todos" and res_type != tipo_recurso:
                    continue

                res_group = str(_safe_getattr(res, "Group", "") or "")
                if grupo is not None and grupo.strip():
                    if _normalize_search_text(grupo) not in _normalize_search_text(res_group):
                        continue

                rid = int(_safe_getattr(res, "ID", 0))
                item = self._build_resource_workload_item(
                    project=project,
                    res=res,
                    assignments=assignments_by_res.get(rid, []),
                    hours_per_day=hours_per_day,
                    escala_temporal=escala_temporal,
                    req_start=req_start,
                    req_end=req_end,
                )
                if solo_sobreasignados and not item.overallocated:
                    continue
                items.append(item)

            return _aggregate_resource_workload_report(
                project_name=project_name,
                hours_per_day=hours_per_day,
                time_scale=escala_temporal,
                items=items,
            )
        except MSProjectAdapterError:
            raise
        except Exception as exc:
            if _is_com_exception(exc, com_error_cls):
                raise MSProjectCOMError(
                    f"Error COM al consultar carga de trabajo de recursos: {exc}",
                    hresult=_extract_hresult(exc),
                ) from exc
            raise

    def get_resource_assignments_detail(
        self,
        recurso_id: int | None = None,
        nombre_recurso: str | None = None,
        escala_temporal: Literal["mensual", "semanal", "diaria"] = "mensual",
        fecha_inicio: str | None = None,
        fecha_fin: str | None = None,
        solo_tareas_pendientes: bool = False,
    ) -> ResourceAssignmentReport:
        """Devuelve el detalle de asignaciones y cuellos de botella de un recurso concreto."""
        if recurso_id is None and (nombre_recurso is None or not nombre_recurso.strip()):
            raise MSProjectAdapterError(
                "Debes indicar 'recurso_id' o 'nombre_recurso' para consultar el detalle.",
                error_code="invalid_resource_selector",
            )

        project, com_error_cls = self._get_active_project()
        hours_per_day = self._get_hours_per_day(project)
        project_name = str(_safe_getattr(project, "Name", "ActiveProject") or "ActiveProject")

        req_start = parse_project_date(fecha_inicio) if fecha_inicio else None
        req_end = parse_project_date(fecha_fin, end_of_month=True) if fecha_fin else None

        try:
            resources = [
                r
                for r in self._iter_collection(_safe_getattr(project, "Resources", []))
                if r is not None
            ]
            target_res: Any = None

            if recurso_id is not None:
                for res in resources:
                    if int(_safe_getattr(res, "ID", -1)) == int(recurso_id):
                        target_res = res
                        break
                if target_res is None:
                    raise ResourceNotFoundError(recurso_id)
            else:
                assert nombre_recurso is not None
                query_norm = _normalize_search_text(nombre_recurso)
                exact_matches = [
                    r
                    for r in resources
                    if _normalize_search_text(str(_safe_getattr(r, "Name", "") or ""))
                    == query_norm
                ]
                if len(exact_matches) == 1:
                    target_res = exact_matches[0]
                elif len(exact_matches) > 1:
                    target_res = exact_matches[0]
                else:
                    partial_matches = [
                        r
                        for r in resources
                        if query_norm
                        in _normalize_search_text(str(_safe_getattr(r, "Name", "") or ""))
                    ]
                    if not partial_matches:
                        raise ResourceNotFoundError(nombre_recurso)
                    if len(partial_matches) > 1:
                        raise MSProjectAdapterError(
                            f"El nombre {nombre_recurso!r} coincide con múltiples recursos: "
                            + ", ".join(
                                str(_safe_getattr(r, "Name", "")) for r in partial_matches
                            ),
                            error_code="ambiguous_resource_name",
                            details={
                                "matches": [
                                    {
                                        "id": int(_safe_getattr(r, "ID", 0)),
                                        "name": str(_safe_getattr(r, "Name", "")),
                                    }
                                    for r in partial_matches
                                ]
                            },
                        )
                    target_res = partial_matches[0]

            assignments_by_res, _ = self._collect_project_assignments(project)
            rid = int(_safe_getattr(target_res, "ID", 0))
            all_res_assignments = assignments_by_res.get(rid, [])
            if solo_tareas_pendientes:
                filtered_assignments = [
                    a
                    for a in all_res_assignments
                    if a.remaining_work_hours > 0 or a.percent_work_complete < 100.0
                ]
            else:
                filtered_assignments = all_res_assignments

            resource_item = self._build_resource_workload_item(
                project=project,
                res=target_res,
                assignments=all_res_assignments,
                hours_per_day=hours_per_day,
                escala_temporal=escala_temporal,
                req_start=req_start,
                req_end=req_end,
            )
            overallocated_periods = [
                p for p in resource_item.timephased_workload if p.overallocated_in_period
            ]
            return ResourceAssignmentReport(
                project_name=project_name,
                hours_per_day=hours_per_day,
                time_scale=escala_temporal,
                resource=resource_item,
                assignments=filtered_assignments,
                overallocated_periods=overallocated_periods,
            )
        except MSProjectAdapterError:
            raise
        except Exception as exc:
            if _is_com_exception(exc, com_error_cls):
                raise MSProjectCOMError(
                    f"Error COM al consultar detalle de asignaciones: {exc}",
                    hresult=_extract_hresult(exc),
                ) from exc
            raise

    @staticmethod
    def _read_optional_minutes_as_days(
        obj: Any, attr: str, minutes_per_day: float
    ) -> float | None:
        raw = _safe_getattr(obj, attr, None)
        if raw is None:
            return None
        if isinstance(raw, str):
            text = raw.strip()
            if not text or text.upper() in ("NA", "N/A", "N/D", "NODISP", "NONE"):
                return None
        try:
            if isinstance(raw, (int, float)):
                val = float(raw)
            else:
                val = float(str(raw).strip().replace(",", "."))
        except (TypeError, ValueError):
            return None
        if minutes_per_day <= 0:
            return None
        return round(val / minutes_per_day, 2)

    def get_critical_path_analysis(
        self,
        umbral_holgura_dias: float = 5.0,
        capitulo_id: int | None = None,
        incluir_casi_criticas: bool = True,
        solo_pendientes: bool = False,
    ) -> CriticalPathReport:
        """Analiza la ruta crítica, holguras, cadena conductora y línea base vía COM."""
        if umbral_holgura_dias < 0:
            raise MSProjectAdapterError(
                "El umbral de holgura en días debe ser >= 0.",
                error_code="invalid_slack_threshold",
            )

        project, com_error_cls = self._get_active_project()
        hours_per_day = self._get_hours_per_day(project)
        minutes_per_day = hours_per_day * 60.0
        project_name = str(_safe_getattr(project, "Name", "ActiveProject") or "ActiveProject")

        try:
            all_tasks = [
                t for t in self._iter_collection(_safe_getattr(project, "Tasks", [])) if t is not None
            ]
            scope_tasks, scope_name = self._select_scope_tasks(all_tasks, capitulo_id)
            resource_catalog = self._collect_resource_catalog(project)
            assignments_by_res, _ = self._collect_project_assignments(
                project, resource_catalog=resource_catalog
            )
            asgs_by_task = self._assignments_by_task(assignments_by_res)

            inputs: list[TaskCriticalInput] = []
            for task in scope_tasks:
                tid = int(_safe_getattr(task, "ID", 0))
                raw_duration = _safe_float(_safe_getattr(task, "Duration", 0.0), 0.0)
                duration_days = (
                    round(raw_duration / minutes_per_day, 2) if minutes_per_day > 0 else 0.0
                )
                pct = round(_safe_float(_safe_getattr(task, "PercentComplete", 0.0), 0.0), 2)
                cost = round(_safe_float(_safe_getattr(task, "Cost", 0.0), 0.0), 2)
                raw_preds = _safe_getattr(task, "Predecessors", "")
                preds_str = str(raw_preds) if raw_preds is not None else ""

                b_start = _format_project_date(_safe_getattr(task, "BaselineStart", None))
                b_finish = _format_project_date(_safe_getattr(task, "BaselineFinish", None))
                has_b = (b_start is not None) or (b_finish is not None)

                b_dur: float | None = None
                b_cost: float | None = None
                if has_b:
                    b_dur = self._read_optional_minutes_as_days(
                        task, "BaselineDuration", minutes_per_day
                    )
                    bs_d = parse_project_date(b_start)
                    bf_d = parse_project_date(b_finish)
                    if bs_d is not None and bf_d is not None:
                        if b_dur is None:
                            if bf_d > bs_d:
                                b_dur = float(count_business_days(bs_d, bf_d))
                            else:
                                b_dur = 1.0 if raw_duration > 0 else 0.0
                        elif b_dur <= 0.0 and bf_d > bs_d:
                            b_dur = float(count_business_days(bs_d, bf_d))
                    elif b_dur is None:
                        b_dur = 0.0
                    b_cost = round(_safe_float(_safe_getattr(task, "BaselineCost", 0.0), 0.0), 2)

                task_eq_asgs = asgs_by_task.get(tid, [])
                res_names: list[str] = [a.resource_name for a in task_eq_asgs if a.resource_name]
                if not res_names:
                    raw_rnames = _safe_getattr(task, "ResourceNames", "")
                    if raw_rnames:
                        for part in str(raw_rnames).replace(";", ",").split(","):
                            cleaned = part.strip()
                            if cleaned and cleaned not in res_names:
                                res_names.append(cleaned)

                raw_fixed = _safe_getattr(task, "FixedCost", None)
                explicit_fixed = (
                    round(_safe_float(raw_fixed, 0.0), 2) if raw_fixed is not None else None
                )

                inputs.append(
                    TaskCriticalInput(
                        task_id=tid,
                        unique_id=_safe_getattr(task, "UniqueID", None),
                        name=str(_safe_getattr(task, "Name", "") or ""),
                        duration_days=duration_days,
                        percent_complete=pct,
                        cost=cost,
                        start=_format_project_date(_safe_getattr(task, "Start", None)),
                        finish=_format_project_date(_safe_getattr(task, "Finish", None)),
                        predecessors=preds_str,
                        critical_flag=bool(_safe_getattr(task, "Critical", False)),
                        msproject_total_slack_days=self._read_optional_minutes_as_days(
                            task, "TotalSlack", minutes_per_day
                        ),
                        msproject_free_slack_days=self._read_optional_minutes_as_days(
                            task, "FreeSlack", minutes_per_day
                        ),
                        baseline_start=b_start,
                        baseline_finish=b_finish,
                        baseline_duration_days=b_dur,
                        baseline_cost=b_cost,
                        resource_names=res_names,
                        fixed_cost=explicit_fixed,
                        equipment_assignments=task_eq_asgs,
                    )
                )

            return build_critical_path_report(
                project_name=project_name,
                hours_per_day=hours_per_day,
                tasks=inputs,
                umbral_holgura_dias=umbral_holgura_dias,
                scope_chapter_id=capitulo_id,
                scope_chapter_name=scope_name,
                incluir_casi_criticas=incluir_casi_criticas,
                solo_pendientes=solo_pendientes,
                resource_catalog=resource_catalog,
            )
        except MSProjectAdapterError:
            raise
        except Exception as exc:
            if _is_com_exception(exc, com_error_cls):
                raise MSProjectCOMError(
                    f"Error COM al analizar ruta crítica: {exc}",
                    hresult=_extract_hresult(exc),
                ) from exc
            raise

    def get_equipment_and_costs(
        self,
        tarea_id: int | None = None,
        nombre_tarea: str | None = None,
        capitulo_id: int | None = None,
        solo_ruta_critica: bool = False,
        tipo_recurso: Literal["trabajo", "material", "coste", "todos"] = "todos",
        grupo: str | None = None,
        incluir_detalle_por_tarea: bool = True,
    ) -> EquipmentCostsReport:
        """Consulta equipos/recursos asociados a tareas y desglose de costes vía COM."""
        project, com_error_cls = self._get_active_project()
        hours_per_day = self._get_hours_per_day(project)
        minutes_per_day = hours_per_day * 60.0
        project_name = str(_safe_getattr(project, "Name", "ActiveProject") or "ActiveProject")

        try:
            all_tasks = [
                t for t in self._iter_collection(_safe_getattr(project, "Tasks", [])) if t is not None
            ]

            scope_task_id: int | None = None
            scope_task_name: str | None = None
            scope_chapter_id: int | None = None
            scope_chapter_name: str | None = None

            clean_name = nombre_tarea.strip() if isinstance(nombre_tarea, str) else ""
            if tarea_id is not None:
                scope_tasks, scope_task_name = self._select_scope_tasks(all_tasks, tarea_id)
                scope_task_id = int(tarea_id)
            elif clean_name:
                q_norm = _normalize_search_text(clean_name)
                exact_matches = [
                    t
                    for t in all_tasks
                    if _normalize_search_text(str(_safe_getattr(t, "Name", "") or "")) == q_norm
                ]
                if len(exact_matches) == 1:
                    matched = exact_matches[0]
                elif len(exact_matches) > 1:
                    raise MSProjectAdapterError(
                        f"Existen múltiples tareas con el nombre exacto {clean_name!r}. Indica 'tarea_id'.",
                        error_code="ambiguous_task_name",
                        details={
                            "matches": [
                                {
                                    "id": int(_safe_getattr(t, "ID", 0)),
                                    "name": str(_safe_getattr(t, "Name", "") or ""),
                                    "summary": bool(_safe_getattr(t, "Summary", False)),
                                }
                                for t in exact_matches
                            ]
                        },
                    )
                else:
                    partial_matches = [
                        t
                        for t in all_tasks
                        if q_norm in _normalize_search_text(str(_safe_getattr(t, "Name", "") or ""))
                    ]
                    if not partial_matches:
                        raise TaskNotFoundError(clean_name)
                    if len(partial_matches) > 1:
                        raise MSProjectAdapterError(
                            f"El nombre {clean_name!r} coincide con múltiples tareas: "
                            + ", ".join(str(_safe_getattr(t, "Name", "")) for t in partial_matches),
                            error_code="ambiguous_task_name",
                            details={
                                "matches": [
                                    {
                                        "id": int(_safe_getattr(t, "ID", 0)),
                                        "name": str(_safe_getattr(t, "Name", "") or ""),
                                        "summary": bool(_safe_getattr(t, "Summary", False)),
                                    }
                                    for t in partial_matches
                                ]
                            },
                        )
                    matched = partial_matches[0]
                matched_id = int(_safe_getattr(matched, "ID", 0))
                scope_tasks, scope_task_name = self._select_scope_tasks(all_tasks, matched_id)
                scope_task_id = matched_id
            elif capitulo_id is not None:
                scope_tasks, scope_chapter_name = self._select_scope_tasks(all_tasks, capitulo_id)
                scope_chapter_id = int(capitulo_id)
            else:
                scope_tasks, _ = self._select_scope_tasks(all_tasks, None)

            resource_catalog = self._collect_resource_catalog(project)
            assignments_by_res, _ = self._collect_project_assignments(
                project, resource_catalog=resource_catalog
            )
            asgs_by_task = self._assignments_by_task(assignments_by_res)

            eq_inputs: list[TaskEquipmentInput] = []
            for task in scope_tasks:
                tid = int(_safe_getattr(task, "ID", 0))
                raw_dur = _safe_float(_safe_getattr(task, "Duration", 0.0), 0.0)
                dur_days = round(raw_dur / minutes_per_day, 2) if minutes_per_day > 0 else 0.0
                b_start = _format_project_date(_safe_getattr(task, "BaselineStart", None))
                b_finish = _format_project_date(_safe_getattr(task, "BaselineFinish", None))
                has_b = (b_start is not None) or (b_finish is not None)
                raw_b_cost = _safe_float(_safe_getattr(task, "BaselineCost", 0.0), 0.0)
                base_cost = round(raw_b_cost, 2) if (has_b or raw_b_cost > 0.0) else None
                raw_fixed = _safe_getattr(task, "FixedCost", None)
                explicit_fixed = (
                    round(_safe_float(raw_fixed, 0.0), 2) if raw_fixed is not None else None
                )

                eq_inputs.append(
                    TaskEquipmentInput(
                        task_id=tid,
                        unique_id=_safe_getattr(task, "UniqueID", None),
                        name=str(_safe_getattr(task, "Name", "") or ""),
                        duration_days=dur_days,
                        percent_complete=round(
                            _safe_float(_safe_getattr(task, "PercentComplete", 0.0), 0.0), 2
                        ),
                        is_critical=bool(_safe_getattr(task, "Critical", False)),
                        start=_format_project_date(_safe_getattr(task, "Start", None)),
                        finish=_format_project_date(_safe_getattr(task, "Finish", None)),
                        total_cost=round(_safe_float(_safe_getattr(task, "Cost", 0.0), 0.0), 2),
                        actual_cost=round(
                            _safe_float(_safe_getattr(task, "ActualCost", 0.0), 0.0), 2
                        ),
                        baseline_cost=base_cost,
                        explicit_fixed_cost=explicit_fixed,
                        all_assignments=asgs_by_task.get(tid, []),
                    )
                )

            return build_equipment_costs_report(
                project_name=project_name,
                hours_per_day=hours_per_day,
                tasks=eq_inputs,
                resource_catalog=resource_catalog,
                scope_task_id=scope_task_id,
                scope_task_name=scope_task_name,
                scope_chapter_id=scope_chapter_id,
                scope_chapter_name=scope_chapter_name,
                solo_ruta_critica=solo_ruta_critica,
                tipo_recurso=tipo_recurso,
                grupo=grupo,
                incluir_detalle_por_tarea=incluir_detalle_por_tarea,
            )
        except MSProjectAdapterError:
            raise
        except Exception as exc:
            if _is_com_exception(exc, com_error_cls):
                raise MSProjectCOMError(
                    f"Error COM al consultar equipos y costes: {exc}",
                    hresult=_extract_hresult(exc),
                ) from exc
            raise




def _aggregate_project_report(
    project_name: str,
    hours_per_day: float,
    leaf_tasks: list[TaskSummary],
    summary_excluded: int,
) -> ProjectStatusReport:
    total_tasks = len(leaf_tasks)
    completed = sum(1 for t in leaf_tasks if t.percent_complete >= 100.0)
    in_progress = sum(1 for t in leaf_tasks if 0.0 < t.percent_complete < 100.0)
    not_started = sum(1 for t in leaf_tasks if t.percent_complete <= 0.0)
    total_cost = round(sum(t.cost for t in leaf_tasks), 2)

    total_duration = sum(t.duration_days for t in leaf_tasks)
    if total_tasks == 0:
        overall_pct = 0.0
    elif total_duration > 0:
        weighted_sum = sum(t.duration_days * t.percent_complete for t in leaf_tasks)
        overall_pct = round(weighted_sum / total_duration, 2)
    else:
        overall_pct = round(
            sum(t.percent_complete for t in leaf_tasks) / total_tasks, 2
        )

    critical_tasks = [t for t in leaf_tasks if t.critical]
    return ProjectStatusReport(
        project_name=project_name,
        hours_per_day=hours_per_day,
        total_tasks=total_tasks,
        summary_tasks_excluded=summary_excluded,
        completed_tasks=completed,
        in_progress_tasks=in_progress,
        not_started_tasks=not_started,
        overall_percent_complete=overall_pct,
        total_cost=total_cost,
        critical_path_count=len(critical_tasks),
        critical_path_tasks=critical_tasks,
    )


def _aggregate_resource_workload_report(
    project_name: str,
    hours_per_day: float,
    time_scale: Literal["mensual", "semanal", "ninguna"],
    items: list[ResourceWorkloadItem],
) -> ResourceWorkloadReport:
    overallocated_count = sum(1 for r in items if r.overallocated)
    unassigned_count = sum(1 for r in items if r.assigned_tasks_count == 0 and r.work_hours == 0)
    total_work = round(sum(r.work_hours for r in items), 2)
    total_actual = round(sum(r.actual_work_hours for r in items), 2)
    total_remaining = round(sum(r.remaining_work_hours for r in items), 2)
    total_overtime = round(sum(r.overtime_work_hours for r in items), 2)
    total_cost = round(sum(r.cost for r in items), 2)

    work_resources = [r for r in items if r.resource_type == "trabajo" and r.available_capacity_hours > 0]
    if work_resources:
        total_cap = sum(r.available_capacity_hours for r in work_resources)
        total_work_cap = sum(r.work_hours for r in work_resources)
        avg_util = round((total_work_cap / total_cap) * 100.0, 2) if total_cap > 0 else 0.0
    else:
        avg_util = 0.0

    return ResourceWorkloadReport(
        project_name=project_name,
        hours_per_day=hours_per_day,
        time_scale=time_scale,
        total_resources_evaluated=len(items),
        overallocated_resources_count=overallocated_count,
        unassigned_resources_count=unassigned_count,
        total_work_hours=total_work,
        total_actual_work_hours=total_actual,
        total_remaining_work_hours=total_remaining,
        total_overtime_work_hours=total_overtime,
        average_utilization_pct=avg_util,
        total_cost=total_cost,
        resources=items,
    )


HttpTransportCallable = Callable[
    [str, str, dict[str, str], dict[str, Any] | None],
    tuple[int, dict[str, Any]],
]


class ProjectOnlineCSOMAdapter:
    """Adaptador Fase 2 para Project Online / Project Server vía REST CSOM.

    Implementa el ciclo transaccional ``Check-out -> Draft -> Publish -> Check-in``
    sobre ``/_api/ProjectServer/Projects('{project_id}')`` y consulta vínculos de
    dependencias en ``/TaskLinks``, recursos y asignaciones.
    """

    def __init__(
        self,
        config: ProjectOnlineConfig,
        http_transport: HttpTransportCallable | None = None,
    ) -> None:
        self.config = config
        self._base_url = config.site_url.rstrip("/")
        self._project_endpoint = (
            f"{self._base_url}/_api/ProjectServer/Projects('{config.project_id}')"
        )
        self._http_transport = http_transport or self._default_urllib_transport

    def _build_headers(self, method: str) -> dict[str, str]:
        headers: dict[str, str] = {
            "Accept": "application/json;odata=verbose",
            "Content-Type": "application/json;odata=verbose",
        }
        if self.config.bearer_token:
            headers["Authorization"] = f"Bearer {self.config.bearer_token}"
        if method.upper() != "GET" and self.config.request_digest:
            headers["X-RequestDigest"] = self.config.request_digest
        return headers

    def _default_urllib_transport(
        self,
        method: str,
        url: str,
        headers: dict[str, str],
        payload: dict[str, Any] | None,
    ) -> tuple[int, dict[str, Any]]:
        data = json.dumps(payload).encode("utf-8") if payload is not None else None
        req = urllib.request.Request(
            url=url,
            data=data,
            headers=headers,
            method=method.upper(),
        )
        try:
            with urllib.request.urlopen(req, timeout=self.config.timeout_seconds) as resp:
                raw_body = resp.read().decode("utf-8").strip()
                parsed = json.loads(raw_body) if raw_body else {}
                return int(resp.status), parsed
        except urllib.error.HTTPError as exc:
            err_body = exc.read().decode("utf-8", errors="replace")
            raise ProjectOnlineCSOMError(
                f"Error HTTP {exc.code} en CSOM REST ({url}): {err_body}",
                status_code=int(exc.code),
                details={"url": url, "method": method},
            ) from exc
        except urllib.error.URLError as exc:
            raise ProjectOnlineCSOMError(
                f"Error de red conectando a Project Online ({url}): {exc.reason}",
                details={"url": url, "method": method},
            ) from exc

    def _request(
        self,
        method: str,
        suffix: str,
        payload: dict[str, Any] | None = None,
    ) -> dict[str, Any]:
        url = f"{self._project_endpoint}{suffix}"
        headers = self._build_headers(method)
        status_code, body = self._http_transport(method.upper(), url, headers, payload)
        if status_code >= 400:
            raise ProjectOnlineCSOMError(
                f"CSOM REST devolvió HTTP {status_code} para {suffix}",
                status_code=status_code,
                details={"url": url, "response": body},
            )
        return body

    @staticmethod
    def _extract_odata_results(body: dict[str, Any]) -> list[dict[str, Any]]:
        d_obj = body.get("d", body)
        if isinstance(d_obj, dict) and "results" in d_obj:
            return list(d_obj["results"])
        if "value" in body and isinstance(body["value"], list):
            return list(body["value"])
        if isinstance(d_obj, list):
            return d_obj
        return []

    @staticmethod
    def _extract_odata_entity(body: dict[str, Any]) -> dict[str, Any]:
        d_obj = body.get("d", body)
        if isinstance(d_obj, dict):
            return d_obj
        return {}

    @staticmethod
    def _parse_csom_duration_days(raw_duration: Any, hours_per_day: float = 8.0) -> float:
        if isinstance(raw_duration, (int, float)):
            return round(float(raw_duration) / (hours_per_day * 60.0), 2)
        if isinstance(raw_duration, str):
            text = raw_duration.strip().lower()
            if text.endswith("d"):
                try:
                    return round(float(text[:-1]), 2)
                except ValueError:
                    pass
            if text.endswith("h"):
                try:
                    return round(float(text[:-1]) / hours_per_day, 2)
                except ValueError:
                    pass
            try:
                return round(float(text), 2)
            except ValueError:
                return 0.0
        return 0.0

    @staticmethod
    def _parse_csom_work_hours(raw_work: Any, hours_per_day: float = 8.0) -> float:
        if raw_work is None:
            return 0.0
        if isinstance(raw_work, (int, float)):
            return round(float(raw_work) / 60.0, 2)
        text = str(raw_work).strip().lower()
        if not text:
            return 0.0
        if text.endswith("h"):
            return round(_safe_float(text[:-1], 0.0), 2)
        if text.endswith("d"):
            return round(_safe_float(text[:-1], 0.0) * hours_per_day, 2)
        return round(_safe_float(text, 0.0) / 60.0, 2)

    def list_tasks(self, include_summary: bool = False) -> list[TaskSummary]:
        """Consulta tareas y vínculos de dependencia (``/TaskLinks``) en Project Online."""
        tasks_body = self._request("GET", "/Tasks")
        links_body = self._request("GET", "/TaskLinks")

        raw_tasks = self._extract_odata_results(tasks_body)
        raw_links = self._extract_odata_results(links_body)

        id_by_guid: dict[str, int] = {}
        for idx, item in enumerate(raw_tasks, start=1):
            guid = str(item.get("Id") or "")
            task_num = int(item.get("TaskIndex") or item.get("InternalId") or idx)
            if guid:
                id_by_guid[guid] = task_num

        preds_by_end_guid: dict[str, list[str]] = {}
        for link in raw_links:
            start_guid = str(link.get("StartId") or "")
            end_guid = str(link.get("EndId") or "")
            if end_guid and start_guid:
                pred_label = str(id_by_guid.get(start_guid, start_guid))
                preds_by_end_guid.setdefault(end_guid, []).append(pred_label)

        summaries: list[TaskSummary] = []
        for idx, item in enumerate(raw_tasks, start=1):
            is_summary = bool(item.get("IsSummary", False))
            if is_summary and not include_summary:
                continue
            guid = str(item.get("Id") or "")
            task_num = int(item.get("TaskIndex") or item.get("InternalId") or idx)
            raw_dur = item.get("Duration", "0d")
            summaries.append(
                TaskSummary(
                    id=task_num,
                    unique_id=guid or task_num,
                    name=str(item.get("Name") or ""),
                    duration_days=self._parse_csom_duration_days(raw_dur),
                    percent_complete=round(float(item.get("PercentComplete") or 0.0), 2),
                    cost=round(float(item.get("Cost") or 0.0), 2),
                    critical=bool(item.get("IsCritical", False)),
                    summary=is_summary,
                    milestone=bool(item.get("IsMilestone", False)),
                    outline_level=max(1, int(item.get("OutlineLevel") or 1)),
                    start=_format_project_date(item.get("Start")),
                    finish=_format_project_date(item.get("Finish")),
                    predecessors=",".join(preds_by_end_guid.get(guid, [])),
                )
            )
        return summaries

    def get_project_status_summary(self) -> ProjectStatusReport:
        """Agrega las tareas consultadas desde CSOM REST en un resumen ejecutivo."""
        project_meta = self._extract_odata_entity(self._request("GET", ""))
        project_name = str(project_meta.get("Name") or self.config.project_id)
        all_tasks = self.list_tasks(include_summary=True)
        summary_excluded = sum(1 for t in all_tasks if t.summary)
        leaf_tasks = [t for t in all_tasks if not t.summary]
        return _aggregate_project_report(
            project_name=project_name,
            hours_per_day=8.0,
            leaf_tasks=leaf_tasks,
            summary_excluded=summary_excluded,
        )

    def create_task(
        self,
        nombre: str,
        duracion_dias: float | None = None,
        predecesora_id: int | None = None,
        coste: float | None = None,
        tipo_tarea: Literal["normal", "resumen", "hito"] = "normal",
        tarea_resumen_padre_id: int | None = None,
        subtareas: list[dict[str, Any] | SubtaskInput] | None = None,
        subtareas_existentes_ids: list[int] | None = None,
        fecha_inicio: str | None = None,
        notas: str | None = None,
    ) -> CreatedTaskResult:
        """Ejecuta el flujo ``Check-out -> Draft -> TaskLinks -> Publish -> Check-in``."""
        req = validate_create_task_request(
            nombre=nombre,
            duracion_dias=duracion_dias,
            predecesora_id=predecesora_id,
            coste=coste,
            tipo_tarea=tipo_tarea,
            tarea_resumen_padre_id=tarea_resumen_padre_id,
            subtareas=subtareas,
            subtareas_existentes_ids=subtareas_existentes_ids,
            fecha_inicio=fecha_inicio,
            notas=notas,
        )

        checked_out = False
        try:
            self._request("POST", "/checkOut()")
            checked_out = True

            needs_draft_lookup = (
                req.predecesora_id is not None
                or req.tarea_resumen_padre_id is not None
                or bool(req.existing_ids)
                or any(sub.predecesora_id is not None for sub in req.subtasks)
            )
            guid_by_task_num: dict[int, str] = {}
            level_by_task_num: dict[int, int] = {}
            if needs_draft_lookup:
                draft_tasks = self._extract_odata_results(
                    self._request("GET", "/Draft/Tasks")
                )
                for idx, item in enumerate(draft_tasks, start=1):
                    task_num = int(item.get("TaskIndex") or item.get("InternalId") or idx)
                    guid = str(item.get("Id") or "")
                    if guid:
                        guid_by_task_num[task_num] = guid
                    level_by_task_num[task_num] = max(
                        1, int(item.get("OutlineLevel") or 1)
                    )

            pred_guid: str | None = None
            if req.predecesora_id is not None:
                pred_guid = guid_by_task_num.get(req.predecesora_id)
                if not pred_guid:
                    raise TaskNotFoundError(req.predecesora_id)

            parent_guid: str | None = None
            parent_level = 0
            if req.tarea_resumen_padre_id is not None:
                parent_guid = guid_by_task_num.get(req.tarea_resumen_padre_id)
                if not parent_guid:
                    raise TaskNotFoundError(req.tarea_resumen_padre_id)
                parent_level = level_by_task_num.get(req.tarea_resumen_padre_id, 1)

            sub_pred_guids: list[str | None] = []
            for sub in req.subtasks:
                if sub.predecesora_id is not None:
                    sp_guid = guid_by_task_num.get(sub.predecesora_id)
                    if not sp_guid:
                        raise TaskNotFoundError(sub.predecesora_id)
                    sub_pred_guids.append(sp_guid)
                else:
                    sub_pred_guids.append(None)

            existing_guids: list[str] = []
            for eid in req.existing_ids:
                eg = guid_by_task_num.get(eid)
                if not eg:
                    raise TaskNotFoundError(eid)
                existing_guids.append(eg)

            new_task_guid = str(uuid.uuid4())
            task_payload: dict[str, Any] = {
                "Id": new_task_guid,
                "Name": req.nombre,
            }
            if req.effective_type == "hito":
                task_payload["Duration"] = f"{req.effective_duration_days:g}d"
                task_payload["IsMilestone"] = True
            elif req.effective_type == "normal" or (
                not req.subtasks and not existing_guids and req.has_explicit_duration
            ):
                task_payload["Duration"] = f"{req.effective_duration_days:g}d"

            if parent_guid is not None:
                task_payload["ParentId"] = parent_guid
            if req.fecha_inicio is not None:
                task_payload["Start"] = req.fecha_inicio
            if req.coste is not None and req.effective_type != "resumen":
                task_payload["Cost"] = float(req.coste)
            if req.notas:
                task_payload["Notes"] = req.notas

            created_resp = self._extract_odata_entity(
                self._request("POST", "/Draft/Tasks/add", payload=task_payload)
            )
            effective_guid = str(created_resp.get("Id") or new_task_guid)
            effective_id = (
                created_resp.get("TaskIndex")
                or created_resp.get("InternalId")
                or effective_guid
            )
            outline_lvl = parent_level + 1 if parent_guid is not None else 1

            if pred_guid is not None:
                self._request(
                    "POST",
                    "/Draft/TaskLinks/add",
                    payload={
                        "Id": str(uuid.uuid4()),
                        "StartId": pred_guid,
                        "EndId": effective_guid,
                        "DependencyType": 1,
                    },
                )

            for eg in existing_guids:
                self._request(
                    "PATCH",
                    f"/Draft/Tasks('{eg}')",
                    payload={"ParentId": effective_guid},
                )

            created_subtasks_info: list[CreatedSubtaskInfo] = []
            prev_sub_guid: str | None = None
            prev_sub_id: int | str | None = None
            sub_cost_sum = 0.0
            any_sub_cost = False
            sub_dur_sum = 0.0

            for idx, sub in enumerate(req.subtasks):
                sub_guid = str(uuid.uuid4())
                sub_dur = float(sub.duracion_dias or 0.0)
                sub_payload: dict[str, Any] = {
                    "Id": sub_guid,
                    "Name": sub.nombre,
                    "ParentId": effective_guid,
                    "Duration": f"{sub_dur:g}d",
                }
                if sub.tipo_tarea == "hito":
                    sub_payload["IsMilestone"] = True
                if sub.fecha_inicio is not None:
                    sub_payload["Start"] = sub.fecha_inicio
                if sub.coste is not None:
                    sub_payload["Cost"] = float(sub.coste)
                    sub_cost_sum += float(sub.coste)
                    any_sub_cost = True
                if sub.notas:
                    sub_payload["Notes"] = sub.notas

                sub_resp = self._extract_odata_entity(
                    self._request("POST", "/Draft/Tasks/add", payload=sub_payload)
                )
                eff_sub_guid = str(sub_resp.get("Id") or sub_guid)
                eff_sub_id = (
                    sub_resp.get("TaskIndex")
                    or sub_resp.get("InternalId")
                    or eff_sub_guid
                )
                sub_preds: list[int | str] = []
                exp_pred_guid = sub_pred_guids[idx]
                if exp_pred_guid is not None and sub.predecesora_id is not None:
                    self._request(
                        "POST",
                        "/Draft/TaskLinks/add",
                        payload={
                            "Id": str(uuid.uuid4()),
                            "StartId": exp_pred_guid,
                            "EndId": eff_sub_guid,
                            "DependencyType": 1,
                        },
                    )
                    sub_preds.append(int(sub.predecesora_id))
                if sub.vincular_con_anterior and prev_sub_guid is not None:
                    if exp_pred_guid != prev_sub_guid:
                        self._request(
                            "POST",
                            "/Draft/TaskLinks/add",
                            payload={
                                "Id": str(uuid.uuid4()),
                                "StartId": prev_sub_guid,
                                "EndId": eff_sub_guid,
                                "DependencyType": 1,
                            },
                        )
                    if prev_sub_id is not None and prev_sub_id not in sub_preds:
                        sub_preds.append(prev_sub_id)

                sub_dur_sum += sub_dur
                created_subtasks_info.append(
                    CreatedSubtaskInfo(
                        task_id=eff_sub_id,
                        unique_id=eff_sub_guid,
                        name=str(sub_resp.get("Name") or sub.nombre),
                        task_type=sub.tipo_tarea,
                        milestone=(sub.tipo_tarea == "hito"),
                        outline_level=outline_lvl + 1,
                        duration_days=sub_dur,
                        predecessors=sub_preds,
                        cost=sub.coste,
                    )
                )
                prev_sub_guid = eff_sub_guid
                prev_sub_id = eff_sub_id

            self._request("POST", "/Draft/publish(true)")

            is_summary_now = req.effective_type == "resumen" and (
                bool(created_subtasks_info) or bool(existing_guids)
            )
            eff_dur_days = (
                round(sub_dur_sum, 2)
                if req.effective_type == "resumen" and created_subtasks_info
                else req.effective_duration_days
            )
            eff_cost = (
                round(sub_cost_sum, 2)
                if req.effective_type == "resumen" and any_sub_cost
                else req.coste
            )

            return CreatedTaskResult(
                task_id=effective_id,
                unique_id=effective_guid,
                name=str(created_resp.get("Name") or req.nombre),
                task_type=req.effective_type,
                is_summary=is_summary_now or (req.effective_type == "resumen"),
                is_milestone=(req.effective_type == "hito"),
                outline_level=outline_lvl,
                parent_summary_id=req.tarea_resumen_padre_id,
                duration_days=eff_dur_days,
                duration_minutes=round(eff_dur_days * 8.0 * 60.0, 2),
                start=_format_project_date(created_resp.get("Start")) or req.fecha_inicio,
                finish=_format_project_date(created_resp.get("Finish")),
                predecessors=[int(req.predecesora_id)]
                if req.predecesora_id is not None
                else [],
                cost=eff_cost,
                created_subtasks=created_subtasks_info,
                grouped_existing_task_ids=list(req.existing_ids),
                project_name=self.config.project_id,
            )
        finally:
            if checked_out:
                try:
                    self._request("POST", "/Draft/checkIn(true)")
                except Exception as checkin_exc:
                    logger.error(
                        "Error ejecutando checkIn(true) en Project Online: %s",
                        checkin_exc,
                    )

    def get_monthly_production_report(
        self,
        fecha_inicio: str | None = None,
        fecha_fin: str | None = None,
        capitulo_id: int | None = None,
        incluir_desglose_tareas: bool = False,
        formato_exportacion: Literal["ninguno", "xlsx", "csv", "markdown"] = "ninguno",
        ruta_archivo_salida: str | None = None,
    ) -> MonthlyProductionReport:
        """Calcula evolución de producción mensual desde tareas CSOM REST."""
        project_meta = self._extract_odata_entity(self._request("GET", ""))
        project_name = str(project_meta.get("Name") or self.config.project_id)
        raw_tasks = self._extract_odata_results(self._request("GET", "/Tasks"))

        req_start = parse_project_date(fecha_inicio) if fecha_inicio else None
        req_end = parse_project_date(fecha_fin, end_of_month=True) if fecha_fin else None

        scope_raw_tasks: list[dict[str, Any]] = []
        scope_name: str | None = None
        if capitulo_id is not None:
            anchor_idx: int | None = None
            for idx, item in enumerate(raw_tasks, start=1):
                t_num = int(item.get("TaskIndex") or item.get("InternalId") or idx)
                if t_num == int(capitulo_id):
                    anchor_idx = idx - 1
                    break
            if anchor_idx is None:
                raise TaskNotFoundError(capitulo_id)
            anchor = raw_tasks[anchor_idx]
            scope_name = str(anchor.get("Name") or "")
            if not bool(anchor.get("IsSummary", False)):
                scope_raw_tasks = [anchor]
            else:
                anchor_lvl = int(anchor.get("OutlineLevel") or 1)
                for item in raw_tasks[anchor_idx + 1 :]:
                    lvl = int(item.get("OutlineLevel") or (anchor_lvl + 1))
                    if lvl <= anchor_lvl:
                        break
                    if not bool(item.get("IsSummary", False)):
                        scope_raw_tasks.append(item)
        else:
            scope_raw_tasks = [t for t in raw_tasks if not bool(t.get("IsSummary", False))]

        task_inputs: list[TaskProductionInput] = []
        for idx, item in enumerate(scope_raw_tasks, start=1):
            t_num = int(item.get("TaskIndex") or item.get("InternalId") or idx)
            cost = _safe_float(item.get("Cost"), 0.0)
            pct = _safe_float(item.get("PercentComplete"), 0.0)
            bcwp = _safe_float(item.get("BCWP"), 0.0)
            task_inputs.append(
                TaskProductionInput(
                    task_id=t_num,
                    name=str(item.get("Name") or ""),
                    start_date=parse_project_date(item.get("Start")),
                    finish_date=parse_project_date(item.get("Finish")),
                    planned_cost=cost,
                    baseline_cost=_safe_float(item.get("BaselineCost"), 0.0),
                    earned_value=bcwp if bcwp > 0 else round(cost * (pct / 100.0), 4),
                    actual_cost=_safe_float(item.get("ActualCost"), 0.0),
                    planned_work_hours=self._parse_csom_work_hours(item.get("Work")),
                    actual_work_hours=self._parse_csom_work_hours(item.get("ActualWork")),
                    percent_complete=pct,
                )
            )

        starts = [t.start_date for t in task_inputs if t.start_date is not None]
        finishes = [t.finish_date for t in task_inputs if t.finish_date is not None]
        horizon_start = req_start or (min(starts) if starts else None)
        horizon_end = req_end or (max(finishes) if finishes else None)

        if horizon_start is None or horizon_end is None or horizon_end < horizon_start:
            report = build_monthly_production_report(
                project_name=project_name,
                data_source="calendar_prorated",
                buckets=[],
                scope_chapter_id=capitulo_id,
                scope_chapter_name=scope_name,
                horizon_start=horizon_start,
                horizon_end=horizon_end,
            )
        else:
            buckets = prorate_tasks_to_months(
                tasks=task_inputs,
                horizon_start=horizon_start,
                horizon_end=horizon_end,
                include_task_breakdown=incluir_desglose_tareas,
            )
            report = build_monthly_production_report(
                project_name=project_name,
                data_source="calendar_prorated",
                buckets=buckets,
                scope_chapter_id=capitulo_id,
                scope_chapter_name=scope_name,
                horizon_start=horizon_start,
                horizon_end=horizon_end,
            )

        if formato_exportacion != "ninguno":
            out_path = export_monthly_production_report(
                report=report,
                formato=formato_exportacion,
                output_path=ruta_archivo_salida,
            )
            report.exported_file_path = str(out_path)
        return report

    def _build_csom_resource_catalog(
        self, raw_resources: list[dict[str, Any]]
    ) -> tuple[dict[str, int], dict[int, dict[str, Any]]]:
        """Construye mapa ``guid -> id`` y catálogo enriquecido de recursos CSOM."""
        id_by_guid: dict[str, int] = {}
        catalog: dict[int, dict[str, Any]] = {}
        for idx, r in enumerate(raw_resources, start=1):
            guid = str(r.get("Id") or "")
            rid = int(r.get("ResourceIndex") or r.get("InternalId") or idx)
            if guid:
                id_by_guid[guid] = rid
            res_type = _map_resource_type(r.get("ResourceType"))
            group = str(r.get("Group") or "")
            material_label = (
                str(r.get("MaterialLabel") or "") if res_type == "material" else ""
            )
            max_units = (
                round(_safe_units(r.get("MaximumCapacity"), 1.0), 4)
                if res_type == "trabajo"
                else 0.0
            )
            std_rate, std_label = (
                _parse_rate_value(r.get("StandardRate"))
                if res_type in ("trabajo", "material")
                else (None, None)
            )
            ovt_rate, _ = (
                _parse_rate_value(r.get("OvertimeRate"))
                if res_type == "trabajo"
                else (None, None)
            )
            cpu_rate, _ = (
                _parse_rate_value(r.get("CostPerUse"))
                if res_type in ("trabajo", "material")
                else (None, None)
            )
            raw_base_cost = r.get("BaselineCost")
            base_cost = (
                round(_safe_float(raw_base_cost, 0.0), 2)
                if raw_base_cost is not None
                else None
            )
            catalog[rid] = {
                "resource_id": rid,
                "unique_id": guid or rid,
                "name": str(r.get("Name") or f"Recurso {rid}"),
                "resource_type": res_type,
                "group": group,
                "material_label": material_label,
                "max_units": max_units,
                "standard_rate": std_rate,
                "standard_rate_label": std_label,
                "overtime_rate": ovt_rate,
                "cost_per_use": cpu_rate,
                "baseline_cost": base_cost,
            }
        return id_by_guid, catalog

    def _collect_csom_resources_and_assignments(
        self,
    ) -> tuple[str, list[dict[str, Any]], dict[str, list[ResourceAssignmentDetail]]]:
        project_meta = self._extract_odata_entity(self._request("GET", ""))
        project_name = str(project_meta.get("Name") or self.config.project_id)
        raw_resources = self._extract_odata_results(self._request("GET", "/Resources"))
        raw_tasks = self._extract_odata_results(self._request("GET", "/Tasks"))
        raw_assignments = self._extract_odata_results(self._request("GET", "/Assignments"))

        task_by_guid: dict[str, tuple[int, str, bool, str | None, str | None]] = {}
        for idx, t in enumerate(raw_tasks, start=1):
            guid = str(t.get("Id") or "")
            t_num = int(t.get("TaskIndex") or t.get("InternalId") or idx)
            task_by_guid[guid] = (
                t_num,
                str(t.get("Name") or ""),
                bool(t.get("IsCritical", False)),
                _format_project_date(t.get("Start")),
                _format_project_date(t.get("Finish")),
            )

        res_id_by_guid, catalog = self._build_csom_resource_catalog(raw_resources)

        asgs_by_res_guid: dict[str, list[ResourceAssignmentDetail]] = {}
        for item in raw_assignments:
            res_guid = str(item.get("ResourceId") or "")
            task_guid = str(item.get("TaskId") or "")
            r_num = res_id_by_guid.get(res_guid, 0)
            cat = catalog.get(r_num, {})
            r_name = str(cat.get("name") or "")
            res_type: Literal["trabajo", "material", "coste"] = (
                cat.get("resource_type") or "trabajo"
            )
            res_group = str(cat.get("group") or "")
            mat_label = str(cat.get("material_label") or "")

            t_num, t_name, is_crit, t_start, t_finish = task_by_guid.get(
                task_guid, (0, "", False, None, None)
            )
            work_hrs = self._parse_csom_work_hours(item.get("Work"))
            actual_hrs = self._parse_csom_work_hours(item.get("ActualWork"))
            rem_hrs = (
                self._parse_csom_work_hours(item.get("RemainingWork"))
                if item.get("RemainingWork") is not None
                else round(max(0.0, work_hrs - actual_hrs), 2)
            )
            units = _safe_units(item.get("ResourceCapacity") or item.get("Units"), 1.0)
            pct_work = (
                round(_safe_float(item.get("PercentWorkComplete"), 0.0), 2)
                if item.get("PercentWorkComplete") is not None
                else (round((actual_hrs / work_hrs) * 100.0, 2) if work_hrs > 0 else 0.0)
            )
            cost_val = round(_safe_float(item.get("Cost"), 0.0), 2)
            actual_cost_val = round(_safe_float(item.get("ActualCost"), 0.0), 2)
            rem_cost_raw = item.get("RemainingCost")
            rem_cost_val = (
                round(_safe_float(rem_cost_raw, 0.0), 2)
                if rem_cost_raw is not None
                else round(max(0.0, cost_val - actual_cost_val), 2)
            )
            base_cost_raw = item.get("BaselineCost")
            base_cost_val = (
                round(_safe_float(base_cost_raw, 0.0), 2)
                if base_cost_raw is not None
                else None
            )
            cost_var_val = (
                round(cost_val - base_cost_val, 2) if base_cost_val is not None else None
            )
            asgs_by_res_guid.setdefault(res_guid, []).append(
                ResourceAssignmentDetail(
                    assignment_uid=item.get("Id"),
                    task_id=t_num,
                    task_name=str(item.get("TaskName") or t_name),
                    resource_id=r_num,
                    resource_name=str(item.get("ResourceName") or r_name),
                    resource_type=res_type,
                    resource_group=res_group,
                    material_label=mat_label,
                    units=round(units, 4),
                    units_pct=round(units * 100.0, 2),
                    work_hours=work_hrs,
                    actual_work_hours=actual_hrs,
                    remaining_work_hours=rem_hrs,
                    percent_work_complete=pct_work,
                    standard_rate=cat.get("standard_rate"),
                    standard_rate_label=cat.get("standard_rate_label"),
                    overtime_rate=cat.get("overtime_rate"),
                    cost_per_use=cat.get("cost_per_use"),
                    cost_rate_table=_format_cost_rate_table(item.get("CostRateTable")),
                    cost=cost_val,
                    actual_cost=actual_cost_val,
                    remaining_cost=rem_cost_val,
                    baseline_cost=base_cost_val,
                    cost_variance=cost_var_val,
                    start=_format_project_date(item.get("Start")) or t_start,
                    finish=_format_project_date(item.get("Finish")) or t_finish,
                    critical_task=is_crit,
                )
            )

        return project_name, raw_resources, asgs_by_res_guid

    def _build_csom_resource_item(
        self,
        idx: int,
        res: dict[str, Any],
        assignments: list[ResourceAssignmentDetail],
        escala_temporal: Literal["mensual", "semanal", "diaria", "ninguna"],
        req_start: date | None,
        req_end: date | None,
    ) -> ResourceWorkloadItem:
        rid = int(res.get("ResourceIndex") or res.get("InternalId") or idx)
        guid = res.get("Id")
        name = str(res.get("Name") or "")
        res_type = _map_resource_type(res.get("ResourceType"))
        group = str(res.get("Group") or "")
        material_label = (
            str(res.get("MaterialLabel") or "") if res_type == "material" else ""
        )
        max_units = (
            round(_safe_units(res.get("MaximumCapacity"), 1.0), 4)
            if res_type == "trabajo"
            else 0.0
        )
        std_rate, std_label = (
            _parse_rate_value(res.get("StandardRate"))
            if res_type in ("trabajo", "material")
            else (None, None)
        )
        ovt_rate, _ = (
            _parse_rate_value(res.get("OvertimeRate"))
            if res_type == "trabajo"
            else (None, None)
        )
        cpu_rate, _ = (
            _parse_rate_value(res.get("CostPerUse"))
            if res_type in ("trabajo", "material")
            else (None, None)
        )
        work_hrs = self._parse_csom_work_hours(res.get("Work")) or round(
            sum(a.work_hours for a in assignments), 2
        )
        actual_hrs = self._parse_csom_work_hours(res.get("ActualWork")) or round(
            sum(a.actual_work_hours for a in assignments), 2
        )
        rem_hrs = round(max(0.0, work_hrs - actual_hrs), 2)
        cost = round(_safe_float(res.get("Cost"), 0.0), 2) or round(
            sum(a.cost for a in assignments), 2
        )
        actual_cost = round(_safe_float(res.get("ActualCost"), 0.0), 2) or round(
            sum(a.actual_cost for a in assignments), 2
        )
        rem_cost_raw = res.get("RemainingCost")
        rem_cost = (
            round(_safe_float(rem_cost_raw, 0.0), 2)
            if rem_cost_raw is not None
            else round(max(0.0, cost - actual_cost), 2)
        )
        res_base_raw = res.get("BaselineCost")
        if res_base_raw is not None:
            res_base_cost: float | None = round(_safe_float(res_base_raw, 0.0), 2)
        else:
            asg_base_vals = [a.baseline_cost for a in assignments if a.baseline_cost is not None]
            res_base_cost = round(sum(asg_base_vals), 2) if asg_base_vals else None
        res_cost_var = (
            round(cost - res_base_cost, 2) if res_base_cost is not None else None
        )

        starts = [d for d in (parse_project_date(a.start) for a in assignments) if d is not None]
        finishes = [d for d in (parse_project_date(a.finish) for a in assignments) if d is not None]
        h_start = req_start or (min(starts) if starts else None)
        h_end = req_end or (max(finishes) if finishes else None)

        tp = (
            build_resource_timephased_points(
                escala_temporal=escala_temporal,
                horizon_start=h_start,
                horizon_end=h_end,
                assignments=assignments,
                max_units=max_units,
                hours_per_day=8.0,
                timescale_buckets=None,
            )
            if escala_temporal != "ninguna" and h_start and h_end and h_end >= h_start
            else []
        )
        over_periods = sum(1 for p in tp if p.overallocated_in_period)
        avail_cap = round(sum(p.available_capacity_hours for p in tp), 2) if tp else (
            round(count_business_days(h_start, h_end) * 8.0 * max_units, 2)
            if res_type == "trabajo" and h_start and h_end and h_end >= h_start
            else 0.0
        )
        util_pct = round((work_hrs / avail_cap) * 100.0, 2) if avail_cap > 0 else 0.0

        return ResourceWorkloadItem(
            id=rid,
            unique_id=guid,
            name=name,
            resource_type=res_type,
            group=group,
            material_label=material_label,
            max_units=max_units,
            max_units_pct=round(max_units * 100.0, 2),
            overallocated=bool(res.get("IsOverallocated", False)) or over_periods > 0,
            work_hours=work_hrs,
            work_days_equivalent=round(work_hrs / 8.0, 2),
            actual_work_hours=actual_hrs,
            remaining_work_hours=rem_hrs,
            available_capacity_hours=avail_cap,
            utilization_pct=util_pct,
            standard_rate=std_rate,
            standard_rate_label=std_label,
            overtime_rate=ovt_rate,
            cost_per_use=cpu_rate,
            cost=cost,
            actual_cost=actual_cost,
            remaining_cost=rem_cost,
            baseline_cost=res_base_cost,
            cost_variance=res_cost_var,
            assigned_tasks_count=len(assignments),
            start=min(starts).isoformat() if starts else None,
            finish=max(finishes).isoformat() if finishes else None,
            overallocated_periods_count=over_periods,
            timephased_workload=tp,
        )

    def get_resource_workload(
        self,
        tipo_recurso: Literal["trabajo", "material", "coste", "todos"] = "trabajo",
        solo_sobreasignados: bool = False,
        grupo: str | None = None,
        escala_temporal: Literal["mensual", "semanal", "ninguna"] = "mensual",
        fecha_inicio: str | None = None,
        fecha_fin: str | None = None,
    ) -> ResourceWorkloadReport:
        """Consulta carga de trabajo de recursos vía CSOM REST."""
        project_name, raw_resources, asgs_by_res_guid = (
            self._collect_csom_resources_and_assignments()
        )
        req_start = parse_project_date(fecha_inicio) if fecha_inicio else None
        req_end = parse_project_date(fecha_fin, end_of_month=True) if fecha_fin else None

        items: list[ResourceWorkloadItem] = []
        for idx, res in enumerate(raw_resources, start=1):
            res_type = _map_resource_type(res.get("ResourceType"))
            if tipo_recurso != "todos" and res_type != tipo_recurso:
                continue
            if grupo is not None and grupo.strip():
                if _normalize_search_text(grupo) not in _normalize_search_text(str(res.get("Group") or "")):
                    continue
            guid = str(res.get("Id") or "")
            item = self._build_csom_resource_item(
                idx=idx,
                res=res,
                assignments=asgs_by_res_guid.get(guid, []),
                escala_temporal=escala_temporal,
                req_start=req_start,
                req_end=req_end,
            )
            if solo_sobreasignados and not item.overallocated:
                continue
            items.append(item)

        return _aggregate_resource_workload_report(
            project_name=project_name,
            hours_per_day=8.0,
            time_scale=escala_temporal,
            items=items,
        )

    def get_resource_assignments_detail(
        self,
        recurso_id: int | None = None,
        nombre_recurso: str | None = None,
        escala_temporal: Literal["mensual", "semanal", "diaria"] = "mensual",
        fecha_inicio: str | None = None,
        fecha_fin: str | None = None,
        solo_tareas_pendientes: bool = False,
    ) -> ResourceAssignmentReport:
        """Consulta el detalle de asignaciones de un recurso vía CSOM REST."""
        if recurso_id is None and (nombre_recurso is None or not nombre_recurso.strip()):
            raise MSProjectAdapterError(
                "Debes indicar 'recurso_id' o 'nombre_recurso'.",
                error_code="invalid_resource_selector",
            )
        project_name, raw_resources, asgs_by_res_guid = (
            self._collect_csom_resources_and_assignments()
        )
        req_start = parse_project_date(fecha_inicio) if fecha_inicio else None
        req_end = parse_project_date(fecha_fin, end_of_month=True) if fecha_fin else None

        target_idx: int | None = None
        target_res: dict[str, Any] | None = None
        for idx, res in enumerate(raw_resources, start=1):
            rid = int(res.get("ResourceIndex") or res.get("InternalId") or idx)
            r_name = str(res.get("Name") or "")
            if recurso_id is not None and rid == int(recurso_id):
                target_idx, target_res = idx, res
                break
            if nombre_recurso is not None and _normalize_search_text(r_name) == _normalize_search_text(nombre_recurso):
                target_idx, target_res = idx, res
                break

        if target_res is None or target_idx is None:
            raise ResourceNotFoundError(recurso_id if recurso_id is not None else str(nombre_recurso))

        guid = str(target_res.get("Id") or "")
        all_asgs = asgs_by_res_guid.get(guid, [])
        filtered = (
            [a for a in all_asgs if a.remaining_work_hours > 0 or a.percent_work_complete < 100.0]
            if solo_tareas_pendientes
            else all_asgs
        )
        res_item = self._build_csom_resource_item(
            idx=target_idx,
            res=target_res,
            assignments=all_asgs,
            escala_temporal=escala_temporal,
            req_start=req_start,
            req_end=req_end,
        )
        return ResourceAssignmentReport(
            project_name=project_name,
            hours_per_day=8.0,
            time_scale=escala_temporal,
            resource=res_item,
            assignments=filtered,
            overallocated_periods=[
                p for p in res_item.timephased_workload if p.overallocated_in_period
            ],
        )

    @staticmethod
    def _map_csom_dependency_type(raw_dep: Any) -> str:
        if raw_dep is None:
            return "FS"
        if isinstance(raw_dep, int):
            return {0: "FF", 1: "FS", 2: "SF", 3: "SS"}.get(raw_dep, "FS")
        norm = str(raw_dep).strip().lower().replace("_", "").replace("-", "").replace(" ", "")
        mapping = {
            "0": "FF",
            "ff": "FF",
            "finishfinish": "FF",
            "finishtofinish": "FF",
            "finishend": "FF",
            "1": "FS",
            "fs": "FS",
            "fc": "FS",
            "finishstart": "FS",
            "finishtostart": "FS",
            "2": "SF",
            "sf": "SF",
            "cf": "SF",
            "startfinish": "SF",
            "starttofinish": "SF",
            "startend": "SF",
            "3": "SS",
            "ss": "SS",
            "cc": "SS",
            "startstart": "SS",
            "starttostart": "SS",
        }
        return mapping.get(norm, "FS")

    def _parse_csom_optional_days(self, raw: Any, hours_per_day: float = 8.0) -> float | None:
        if raw is None:
            return None
        if isinstance(raw, str) and raw.strip().upper() in (
            "",
            "NA",
            "N/A",
            "N/D",
            "NODISP",
            "NONE",
        ):
            return None
        return self._parse_csom_duration_days(raw, hours_per_day=hours_per_day)

    def _collect_csom_task_equipment(
        self,
        indexed_tasks: list[tuple[int, dict[str, Any]]],
        *,
        ignore_missing_endpoints: bool = False,
    ) -> tuple[dict[int, dict[str, Any]], dict[int, list[TaskEquipmentAssignmentCost]]]:
        """Obtiene catálogo de recursos y asignaciones agrupadas por ``task_id`` en CSOM."""
        task_id_by_guid: dict[str, int] = {}
        for t_num, item in indexed_tasks:
            guid = str(item.get("Id") or "")
            if guid:
                task_id_by_guid[guid] = t_num

        raw_resources: list[dict[str, Any]] = []
        raw_assignments: list[dict[str, Any]] = []
        try:
            raw_resources = self._extract_odata_results(self._request("GET", "/Resources"))
            raw_assignments = self._extract_odata_results(self._request("GET", "/Assignments"))
        except ProjectOnlineCSOMError as exc:
            if not (ignore_missing_endpoints and exc.details.get("http_status") == 404):
                raise
            return {}, {}

        res_id_by_guid, catalog = self._build_csom_resource_catalog(raw_resources)
        by_task: dict[int, list[TaskEquipmentAssignmentCost]] = {}

        for item in raw_assignments:
            task_guid = str(item.get("TaskId") or "")
            task_id = task_id_by_guid.get(task_guid, 0)
            if task_id <= 0:
                continue
            res_guid = str(item.get("ResourceId") or "")
            r_num = res_id_by_guid.get(res_guid, 0)
            cat = catalog.get(r_num, {})
            res_name = str(item.get("ResourceName") or cat.get("name") or f"Recurso {r_num}")
            res_type: Literal["trabajo", "material", "coste"] = (
                cat.get("resource_type") or "trabajo"
            )

            work_hrs = self._parse_csom_work_hours(item.get("Work"))
            actual_hrs = self._parse_csom_work_hours(item.get("ActualWork"))
            rem_hrs = (
                self._parse_csom_work_hours(item.get("RemainingWork"))
                if item.get("RemainingWork") is not None
                else round(max(0.0, work_hrs - actual_hrs), 2)
            )
            units = _safe_units(item.get("ResourceCapacity") or item.get("Units"), 1.0)
            cost_val = round(_safe_float(item.get("Cost"), 0.0), 2)
            actual_cost_val = round(_safe_float(item.get("ActualCost"), 0.0), 2)
            rem_cost_raw = item.get("RemainingCost")
            rem_cost_val = (
                round(_safe_float(rem_cost_raw, 0.0), 2)
                if rem_cost_raw is not None
                else round(max(0.0, cost_val - actual_cost_val), 2)
            )
            base_raw = item.get("BaselineCost")
            base_val = round(_safe_float(base_raw, 0.0), 2) if base_raw is not None else None
            cost_var = round(cost_val - base_val, 2) if base_val is not None else None

            by_task.setdefault(task_id, []).append(
                TaskEquipmentAssignmentCost(
                    resource_id=r_num,
                    resource_name=res_name,
                    resource_type=res_type,
                    group=str(cat.get("group") or ""),
                    material_label=str(cat.get("material_label") or ""),
                    units=round(units, 4),
                    units_pct=round(units * 100.0, 2),
                    work_hours=work_hrs,
                    actual_work_hours=actual_hrs,
                    remaining_work_hours=rem_hrs,
                    standard_rate=cat.get("standard_rate"),
                    standard_rate_label=cat.get("standard_rate_label"),
                    overtime_rate=cat.get("overtime_rate"),
                    cost_per_use=cat.get("cost_per_use"),
                    cost_rate_table=_format_cost_rate_table(item.get("CostRateTable")),
                    planned_cost=cost_val,
                    actual_cost=actual_cost_val,
                    remaining_cost=rem_cost_val,
                    baseline_cost=base_val,
                    cost_variance=cost_var,
                )
            )

        for tid in by_task:
            by_task[tid].sort(key=lambda a: (-a.planned_cost, a.resource_id))
        return catalog, by_task

    @staticmethod
    def _select_csom_scope(
        indexed_tasks: list[tuple[int, dict[str, Any]]],
        capitulo_id: int | None,
    ) -> tuple[list[tuple[int, dict[str, Any]]], str | None]:
        if capitulo_id is None:
            return [
                (t_num, item)
                for t_num, item in indexed_tasks
                if not bool(item.get("IsSummary", False))
            ], None
        anchor_idx: int | None = None
        for pos, (t_num, _item) in enumerate(indexed_tasks):
            if t_num == int(capitulo_id):
                anchor_idx = pos
                break
        if anchor_idx is None:
            raise TaskNotFoundError(capitulo_id)
        anchor_num, anchor_item = indexed_tasks[anchor_idx]
        scope_name = str(anchor_item.get("Name") or "")
        if not bool(anchor_item.get("IsSummary", False)):
            return [(anchor_num, anchor_item)], scope_name
        anchor_lvl = int(anchor_item.get("OutlineLevel") or 1)
        descendants: list[tuple[int, dict[str, Any]]] = []
        for t_num, item in indexed_tasks[anchor_idx + 1 :]:
            lvl = int(item.get("OutlineLevel") or (anchor_lvl + 1))
            if lvl <= anchor_lvl:
                break
            if not bool(item.get("IsSummary", False)):
                descendants.append((t_num, item))
        return descendants, scope_name

    def get_critical_path_analysis(
        self,
        umbral_holgura_dias: float = 5.0,
        capitulo_id: int | None = None,
        incluir_casi_criticas: bool = True,
        solo_pendientes: bool = False,
    ) -> CriticalPathReport:
        """Analiza ruta crítica, holguras y línea base sobre Project Online CSOM REST."""
        if umbral_holgura_dias < 0:
            raise MSProjectAdapterError(
                "El umbral de holgura en días debe ser >= 0.",
                error_code="invalid_slack_threshold",
            )

        project_meta = self._extract_odata_entity(self._request("GET", ""))
        project_name = str(project_meta.get("Name") or self.config.project_id)
        raw_tasks = self._extract_odata_results(self._request("GET", "/Tasks"))
        raw_links = self._extract_odata_results(self._request("GET", "/TaskLinks"))

        id_by_guid: dict[str, int] = {}
        indexed_tasks: list[tuple[int, dict[str, Any]]] = []
        for idx, item in enumerate(raw_tasks, start=1):
            guid = str(item.get("Id") or "")
            task_num = int(item.get("TaskIndex") or item.get("InternalId") or idx)
            if guid:
                id_by_guid[guid] = task_num
            indexed_tasks.append((task_num, item))

        preds_by_end_guid: dict[str, list[str]] = {}
        for link in raw_links:
            start_guid = str(link.get("StartId") or "")
            end_guid = str(link.get("EndId") or "")
            if not (end_guid and start_guid):
                continue
            pred_num = id_by_guid.get(start_guid)
            if pred_num is None:
                continue
            dep_type = self._map_csom_dependency_type(link.get("DependencyType"))
            raw_lag = link.get("LinkLag")
            lag_days = 0.0
            if raw_lag is not None:
                if isinstance(raw_lag, (int, float)):
                    # CSOM LinkLag numérico viene expresado en décimas de minuto
                    lag_days = round(float(raw_lag) / (600.0 * 8.0), 2)
                else:
                    lag_days = self._parse_csom_duration_days(raw_lag, hours_per_day=8.0)
            token = f"{pred_num}{dep_type}" + (
                f"{lag_days:+g}d" if abs(lag_days) >= 1e-6 else ""
            )
            preds_by_end_guid.setdefault(end_guid, []).append(token)

        scope_items, scope_name = self._select_csom_scope(indexed_tasks, capitulo_id)
        resource_catalog, asgs_by_task = self._collect_csom_task_equipment(
            indexed_tasks, ignore_missing_endpoints=True
        )

        inputs: list[TaskCriticalInput] = []
        for task_num, item in scope_items:
            guid = str(item.get("Id") or "")
            dur_days = self._parse_csom_duration_days(item.get("Duration", "0d"), 8.0)
            tokens = preds_by_end_guid.get(guid, [])
            preds_str = (
                ",".join(tokens)
                if tokens
                else str(item.get("Predecessors") or "")
            )

            b_start = _format_project_date(item.get("BaselineStart"))
            b_finish = _format_project_date(item.get("BaselineFinish"))
            has_b = (b_start is not None) or (b_finish is not None)
            b_dur: float | None = None
            b_cost: float | None = None
            if has_b:
                b_dur = self._parse_csom_optional_days(item.get("BaselineDuration"), 8.0)
                bs_d = parse_project_date(b_start)
                bf_d = parse_project_date(b_finish)
                if bs_d is not None and bf_d is not None:
                    if b_dur is None:
                        b_dur = (
                            float(count_business_days(bs_d, bf_d))
                            if bf_d > bs_d
                            else (1.0 if dur_days > 0 else 0.0)
                        )
                    elif b_dur <= 0.0 and bf_d > bs_d:
                        b_dur = float(count_business_days(bs_d, bf_d))
                elif b_dur is None:
                    b_dur = 0.0
                b_cost = round(_safe_float(item.get("BaselineCost"), 0.0), 2)

            task_eq_asgs = asgs_by_task.get(task_num, [])
            res_names: list[str] = [a.resource_name for a in task_eq_asgs if a.resource_name]
            if not res_names:
                raw_rnames = item.get("ResourceNames")
                if raw_rnames:
                    for part in str(raw_rnames).replace(";", ",").split(","):
                        cleaned = part.strip()
                        if cleaned and cleaned not in res_names:
                            res_names.append(cleaned)

            raw_fixed = item.get("FixedCost")
            explicit_fixed = (
                round(_safe_float(raw_fixed, 0.0), 2) if raw_fixed is not None else None
            )

            inputs.append(
                TaskCriticalInput(
                    task_id=task_num,
                    unique_id=guid or task_num,
                    name=str(item.get("Name") or ""),
                    duration_days=dur_days,
                    percent_complete=round(_safe_float(item.get("PercentComplete"), 0.0), 2),
                    cost=round(_safe_float(item.get("Cost"), 0.0), 2),
                    start=_format_project_date(item.get("Start")),
                    finish=_format_project_date(item.get("Finish")),
                    predecessors=preds_str,
                    critical_flag=bool(item.get("IsCritical", False)),
                    msproject_total_slack_days=self._parse_csom_optional_days(
                        item.get("TotalSlack"), 8.0
                    ),
                    msproject_free_slack_days=self._parse_csom_optional_days(
                        item.get("FreeSlack"), 8.0
                    ),
                    baseline_start=b_start,
                    baseline_finish=b_finish,
                    baseline_duration_days=b_dur,
                    baseline_cost=b_cost,
                    resource_names=res_names,
                    fixed_cost=explicit_fixed,
                    equipment_assignments=task_eq_asgs,
                )
            )

        return build_critical_path_report(
            project_name=project_name,
            hours_per_day=8.0,
            tasks=inputs,
            umbral_holgura_dias=umbral_holgura_dias,
            scope_chapter_id=capitulo_id,
            scope_chapter_name=scope_name,
            incluir_casi_criticas=incluir_casi_criticas,
            solo_pendientes=solo_pendientes,
            resource_catalog=resource_catalog,
        )

    def get_equipment_and_costs(
        self,
        tarea_id: int | None = None,
        nombre_tarea: str | None = None,
        capitulo_id: int | None = None,
        solo_ruta_critica: bool = False,
        tipo_recurso: Literal["trabajo", "material", "coste", "todos"] = "todos",
        grupo: str | None = None,
        incluir_detalle_por_tarea: bool = True,
    ) -> EquipmentCostsReport:
        """Consulta equipos asociados y desglose de costes vía Project Online CSOM REST."""
        project_meta = self._extract_odata_entity(self._request("GET", ""))
        project_name = str(project_meta.get("Name") or self.config.project_id)
        raw_tasks = self._extract_odata_results(self._request("GET", "/Tasks"))

        indexed_tasks: list[tuple[int, dict[str, Any]]] = []
        for idx, item in enumerate(raw_tasks, start=1):
            task_num = int(item.get("TaskIndex") or item.get("InternalId") or idx)
            indexed_tasks.append((task_num, item))

        scope_task_id: int | None = None
        scope_task_name: str | None = None
        scope_chapter_id: int | None = None
        scope_chapter_name: str | None = None

        clean_name = nombre_tarea.strip() if isinstance(nombre_tarea, str) else ""
        if tarea_id is not None:
            scope_items, scope_task_name = self._select_csom_scope(indexed_tasks, tarea_id)
            scope_task_id = int(tarea_id)
        elif clean_name:
            q_norm = _normalize_search_text(clean_name)
            exact_matches = [
                (t_num, item)
                for t_num, item in indexed_tasks
                if _normalize_search_text(str(item.get("Name") or "")) == q_norm
            ]
            if len(exact_matches) == 1:
                matched_id = exact_matches[0][0]
            elif len(exact_matches) > 1:
                raise MSProjectAdapterError(
                    f"Existen múltiples tareas con el nombre exacto {clean_name!r}. Indica 'tarea_id'.",
                    error_code="ambiguous_task_name",
                    details={
                        "matches": [
                            {
                                "id": t_num,
                                "name": str(item.get("Name") or ""),
                                "summary": bool(item.get("IsSummary", False)),
                            }
                            for t_num, item in exact_matches
                        ]
                    },
                )
            else:
                partial_matches = [
                    (t_num, item)
                    for t_num, item in indexed_tasks
                    if q_norm in _normalize_search_text(str(item.get("Name") or ""))
                ]
                if not partial_matches:
                    raise TaskNotFoundError(clean_name)
                if len(partial_matches) > 1:
                    raise MSProjectAdapterError(
                        f"El nombre {clean_name!r} coincide con múltiples tareas: "
                        + ", ".join(str(item.get("Name") or "") for _, item in partial_matches),
                        error_code="ambiguous_task_name",
                        details={
                            "matches": [
                                {
                                    "id": t_num,
                                    "name": str(item.get("Name") or ""),
                                    "summary": bool(item.get("IsSummary", False)),
                                }
                                for t_num, item in partial_matches
                            ]
                        },
                    )
                matched_id = partial_matches[0][0]
            scope_items, scope_task_name = self._select_csom_scope(indexed_tasks, matched_id)
            scope_task_id = matched_id
        elif capitulo_id is not None:
            scope_items, scope_chapter_name = self._select_csom_scope(indexed_tasks, capitulo_id)
            scope_chapter_id = int(capitulo_id)
        else:
            scope_items, _ = self._select_csom_scope(indexed_tasks, None)

        resource_catalog, asgs_by_task = self._collect_csom_task_equipment(
            indexed_tasks, ignore_missing_endpoints=False
        )

        eq_inputs: list[TaskEquipmentInput] = []
        for task_num, item in scope_items:
            guid = str(item.get("Id") or "")
            dur_days = self._parse_csom_duration_days(item.get("Duration", "0d"), 8.0)
            b_start = _format_project_date(item.get("BaselineStart"))
            b_finish = _format_project_date(item.get("BaselineFinish"))
            has_b = (b_start is not None) or (b_finish is not None)
            raw_b_cost = _safe_float(item.get("BaselineCost"), 0.0)
            base_cost = round(raw_b_cost, 2) if (has_b or raw_b_cost > 0.0) else None
            raw_fixed = item.get("FixedCost")
            explicit_fixed = (
                round(_safe_float(raw_fixed, 0.0), 2) if raw_fixed is not None else None
            )

            eq_inputs.append(
                TaskEquipmentInput(
                    task_id=task_num,
                    unique_id=guid or task_num,
                    name=str(item.get("Name") or ""),
                    duration_days=dur_days,
                    percent_complete=round(_safe_float(item.get("PercentComplete"), 0.0), 2),
                    is_critical=bool(item.get("IsCritical", False)),
                    start=_format_project_date(item.get("Start")),
                    finish=_format_project_date(item.get("Finish")),
                    total_cost=round(_safe_float(item.get("Cost"), 0.0), 2),
                    actual_cost=round(_safe_float(item.get("ActualCost"), 0.0), 2),
                    baseline_cost=base_cost,
                    explicit_fixed_cost=explicit_fixed,
                    all_assignments=asgs_by_task.get(task_num, []),
                )
            )

        return build_equipment_costs_report(
            project_name=project_name,
            hours_per_day=8.0,
            tasks=eq_inputs,
            resource_catalog=resource_catalog,
            scope_task_id=scope_task_id,
            scope_task_name=scope_task_name,
            scope_chapter_id=scope_chapter_id,
            scope_chapter_name=scope_chapter_name,
            solo_ruta_critica=solo_ruta_critica,
            tipo_recurso=tipo_recurso,
            grupo=grupo,
            incluir_detalle_por_tarea=incluir_detalle_por_tarea,
        )


