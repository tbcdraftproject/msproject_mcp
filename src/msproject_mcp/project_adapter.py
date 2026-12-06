"""Capa de abstracción para Microsoft Project (Desktop COM y Project Online CSOM).

Define:
- ``ProjectAdapterProtocol``: contrato común independiente del transporte.
- ``DesktopCOMAdapter``: implementación Fase 1 vía ``pywin32`` sobre
  ``MSProject.Application`` (``GetActiveObject`` con fallback a ``Dispatch``).
- ``ProjectOnlineCSOMAdapter``: implementación Fase 2 sobre la API REST CSOM
  de Project Online / Project Server (``/_api/ProjectServer``) con ciclo
  transaccional ``Check-out -> Draft -> TaskLinks -> Publish -> Check-in``.
"""

from __future__ import annotations

import json
import sys
import urllib.error
import urllib.request
import uuid
from collections.abc import Callable, Iterable
from datetime import date, datetime
from typing import Any, Literal, Protocol, runtime_checkable

from pydantic import BaseModel, Field

from msproject_mcp import configure_stderr_logging

logger = configure_stderr_logging(logger_name="msproject_mcp.project_adapter")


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
    start: str | None = None
    finish: str | None = None
    predecessors: str = ""


class CreatedTaskResult(BaseModel):
    """Resultado estructurado de la creación de una tarea en Microsoft Project."""

    status: Literal["ok"] = "ok"
    task_id: int | str
    unique_id: int | str | None = None
    name: str
    duration_days: float
    duration_minutes: float
    predecessors: list[int | str] = Field(default_factory=list)
    cost: float | None = None
    project_name: str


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
        duracion_dias: float,
        predecesora_id: int | None = None,
        coste: float | None = None,
    ) -> CreatedTaskResult:
        """Crea una tarea y opcionalmente vincula su predecesora."""

    def list_tasks(self, include_summary: bool = False) -> list[TaskSummary]:
        """Devuelve la colección de tareas del proyecto."""


def _format_project_date(value: Any) -> str | None:
    if value is None:
        return None
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    text = str(value).strip()
    return text or None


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


class DesktopCOMAdapter:
    """Adaptador Fase 1 para Microsoft Project Desktop mediante ``pywin32`` (COM)."""

    PROG_ID = "MSProject.Application"

    def __init__(
        self,
        com_loader: Callable[[], Any] | None = None,
        allow_dispatch_fallback: bool = True,
    ) -> None:
        self._com_loader = com_loader
        self._allow_dispatch_fallback = allow_dispatch_fallback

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
            if not self._allow_dispatch_fallback:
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
        raw = getattr(project, "HoursPerDay", 8.0)
        try:
            hours = float(raw)
        except (TypeError, ValueError):
            return 8.0
        return hours if hours > 0 else 8.0

    @staticmethod
    def _iter_tasks(tasks_collection: Any) -> Iterable[Any]:
        if tasks_collection is None:
            return []
        return iter(tasks_collection)

    def _find_task_by_id(self, project: Any, task_id: int) -> Any:
        for task in self._iter_tasks(getattr(project, "Tasks", [])):
            if task is None:
                continue
            current_id = getattr(task, "ID", None)
            if current_id is not None and int(current_id) == int(task_id):
                return task
        raise TaskNotFoundError(task_id)

    def _task_to_summary(self, task: Any, hours_per_day: float) -> TaskSummary:
        raw_duration = getattr(task, "Duration", 0.0) or 0.0
        minutes_per_day = hours_per_day * 60.0
        duration_days = (
            round(float(raw_duration) / minutes_per_day, 2)
            if minutes_per_day > 0
            else 0.0
        )
        raw_pct = getattr(task, "PercentComplete", 0.0) or 0.0
        raw_cost = getattr(task, "Cost", 0.0) or 0.0
        raw_preds = getattr(task, "Predecessors", "")
        return TaskSummary(
            id=int(getattr(task, "ID", 0)),
            unique_id=getattr(task, "UniqueID", None),
            name=str(getattr(task, "Name", "") or ""),
            duration_days=duration_days,
            percent_complete=round(float(raw_pct), 2),
            cost=round(float(raw_cost), 2),
            critical=bool(getattr(task, "Critical", False)),
            summary=bool(getattr(task, "Summary", False)),
            start=_format_project_date(getattr(task, "Start", None)),
            finish=_format_project_date(getattr(task, "Finish", None)),
            predecessors=str(raw_preds) if raw_preds is not None else "",
        )

    def list_tasks(self, include_summary: bool = False) -> list[TaskSummary]:
        """Lista las tareas del proyecto activo filtrando filas nulas de MS Project."""
        project, com_error_cls = self._get_active_project()
        hours_per_day = self._get_hours_per_day(project)
        result: list[TaskSummary] = []
        try:
            for task in self._iter_tasks(getattr(project, "Tasks", [])):
                if task is None:
                    continue
                is_summary = bool(getattr(task, "Summary", False))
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

    def create_task(
        self,
        nombre: str,
        duracion_dias: float,
        predecesora_id: int | None = None,
        coste: float | None = None,
    ) -> CreatedTaskResult:
        """Registra una nueva tarea en ``ActiveProject`` y vincula su predecesora."""
        if not nombre or not nombre.strip():
            raise MSProjectAdapterError(
                "El nombre de la tarea no puede estar vacío.",
                error_code="invalid_task_name",
            )
        if duracion_dias < 0:
            raise MSProjectAdapterError(
                f"La duración en días debe ser >= 0 (recibido: {duracion_dias}).",
                error_code="invalid_duration",
            )

        project, com_error_cls = self._get_active_project()
        hours_per_day = self._get_hours_per_day(project)
        project_name = str(getattr(project, "Name", "ActiveProject") or "ActiveProject")

        try:
            pred_task = (
                self._find_task_by_id(project, predecesora_id)
                if predecesora_id is not None
                else None
            )

            tasks_collection = getattr(project, "Tasks", None)
            if tasks_collection is None:
                raise MSProjectCOMError("La colección ActiveProject.Tasks no está disponible.")

            new_task = tasks_collection.Add(nombre.strip())
            duration_minutes = round(float(duracion_dias) * hours_per_day * 60.0, 2)
            new_task.Duration = duration_minutes

            if coste is not None:
                new_task.Cost = float(coste)

            if pred_task is not None:
                new_task.LinkPredecessors(pred_task)

            created_id = int(getattr(new_task, "ID", 0))
            created_uid = getattr(new_task, "UniqueID", None)
            return CreatedTaskResult(
                task_id=created_id,
                unique_id=created_uid,
                name=str(getattr(new_task, "Name", nombre.strip())),
                duration_days=round(float(duracion_dias), 2),
                duration_minutes=duration_minutes,
                predecessors=[int(predecesora_id)] if predecesora_id is not None else [],
                cost=round(float(coste), 2) if coste is not None else None,
                project_name=project_name,
            )
        except MSProjectAdapterError:
            raise
        except Exception as exc:
            if _is_com_exception(exc, com_error_cls):
                raise MSProjectCOMError(
                    f"Error COM al crear tarea {nombre!r}: {exc}",
                    hresult=_extract_hresult(exc),
                ) from exc
            raise

    def get_project_status_summary(self) -> ProjectStatusReport:
        """Inspecciona tareas del proyecto activo y calcula métricas agregadas localmente."""
        project, com_error_cls = self._get_active_project()
        hours_per_day = self._get_hours_per_day(project)
        project_name = str(getattr(project, "Name", "ActiveProject") or "ActiveProject")

        leaf_tasks: list[TaskSummary] = []
        summary_excluded = 0
        try:
            for task in self._iter_tasks(getattr(project, "Tasks", [])):
                if task is None:
                    continue
                if bool(getattr(task, "Summary", False)):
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


HttpTransportCallable = Callable[
    [str, str, dict[str, str], dict[str, Any] | None],
    tuple[int, dict[str, Any]],
]


class ProjectOnlineCSOMAdapter:
    """Adaptador Fase 2 para Project Online / Project Server vía REST CSOM.

    Implementa el ciclo transaccional ``Check-out -> Draft -> Publish -> Check-in``
    sobre ``/_api/ProjectServer/Projects('{project_id}')`` y consulta vínculos de
    dependencias en ``/TaskLinks``.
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
        duracion_dias: float,
        predecesora_id: int | None = None,
        coste: float | None = None,
    ) -> CreatedTaskResult:
        """Ejecuta el flujo ``Check-out -> Draft -> TaskLinks -> Publish -> Check-in``."""
        if not nombre or not nombre.strip():
            raise MSProjectAdapterError(
                "El nombre de la tarea no puede estar vacío.",
                error_code="invalid_task_name",
            )
        if duracion_dias < 0:
            raise MSProjectAdapterError(
                f"La duración en días debe ser >= 0 (recibido: {duracion_dias}).",
                error_code="invalid_duration",
            )

        checked_out = False
        try:
            self._request("POST", "/checkOut()")
            checked_out = True

            pred_guid: str | None = None
            if predecesora_id is not None:
                draft_tasks = self._extract_odata_results(
                    self._request("GET", "/Draft/Tasks")
                )
                for idx, item in enumerate(draft_tasks, start=1):
                    task_num = int(item.get("TaskIndex") or item.get("InternalId") or idx)
                    if task_num == int(predecesora_id):
                        pred_guid = str(item.get("Id") or "")
                        break
                if not pred_guid:
                    raise TaskNotFoundError(predecesora_id)

            new_task_guid = str(uuid.uuid4())
            task_payload: dict[str, Any] = {
                "Id": new_task_guid,
                "Name": nombre.strip(),
                "Duration": f"{float(duracion_dias):g}d",
            }
            if coste is not None:
                task_payload["Cost"] = float(coste)

            created_resp = self._extract_odata_entity(
                self._request("POST", "/Draft/Tasks/add", payload=task_payload)
            )
            effective_guid = str(created_resp.get("Id") or new_task_guid)
            effective_id = created_resp.get("TaskIndex") or created_resp.get("InternalId") or effective_guid

            if pred_guid is not None:
                link_payload = {
                    "Id": str(uuid.uuid4()),
                    "StartId": pred_guid,
                    "EndId": effective_guid,
                    "DependencyType": 1,  # FinishToStart
                }
                self._request("POST", "/Draft/TaskLinks/add", payload=link_payload)

            self._request("POST", "/Draft/publish(true)")
            return CreatedTaskResult(
                task_id=effective_id,
                unique_id=effective_guid,
                name=str(created_resp.get("Name") or nombre.strip()),
                duration_days=round(float(duracion_dias), 2),
                duration_minutes=round(float(duracion_dias) * 8.0 * 60.0, 2),
                predecessors=[int(predecesora_id)] if predecesora_id is not None else [],
                cost=round(float(coste), 2) if coste is not None else None,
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
