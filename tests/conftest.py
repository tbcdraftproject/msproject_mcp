"""Fixtures compartidos para la suite de pruebas de ``msproject_mcp``."""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any

import pytest

from msproject_mcp.excel_engine import DEFAULT_EXCEL_TEMPLATE_PATH, ExcelCalculationEngine


class FakeCOMError(Exception):
    """Simula ``pywintypes.com_error`` en entornos CI Linux sin pywin32."""

    def __init__(self, hresult: int, message: str = "COM error") -> None:
        super().__init__(hresult, message)
        self.hresult = hresult


# Alias para simular exactamente el nombre de clase de pywintypes.com_error
FakeCOMError.__name__ = "com_error"


@dataclass
class FakeTimeScaleValue:
    """Simula un objeto ``TimeScaleValue`` de MS Project COM."""

    StartDate: datetime | str
    EndDate: datetime | str
    Value: Any


@dataclass
class FakeCOMAssignment:
    """Simula un objeto ``MSProject.Assignment``."""

    UniqueID: int
    TaskID: int
    TaskName: str
    ResourceID: int
    ResourceName: str
    Units: float = 1.0
    Work: float = 480.0
    ActualWork: float = 0.0
    RemainingWork: float | None = None
    PercentWorkComplete: float | None = None
    Cost: float = 0.0
    ActualCost: float = 0.0
    RemainingCost: float | None = None
    BaselineCost: float | None = None
    CostRateTable: int | str = 0
    Start: str = "2026-06-01T08:00:00"
    Finish: str = "2026-06-05T17:00:00"
    _owner_task: Any = field(default=None, init=False, repr=False, compare=False)
    _owner_resource: Any = field(default=None, init=False, repr=False, compare=False)
    _dynamic_calc: bool = field(default=False, init=False, repr=False, compare=False)
    _initialized: bool = field(default=False, init=False, repr=False, compare=False)

    def __post_init__(self) -> None:
        object.__setattr__(self, "_initialized", True)

    @staticmethod
    def _parse_numeric_rate(raw: Any) -> float | None:
        if raw is None:
            return None
        if isinstance(raw, (int, float)):
            return float(raw)
        txt = str(raw).strip().replace(",", ".")
        num_chars: list[str] = []
        seen_dot = False
        for ch in txt:
            if ch.isdigit():
                num_chars.append(ch)
            elif ch == "." and not seen_dot and num_chars:
                num_chars.append(ch)
                seen_dot = True
            elif num_chars:
                break
        if not num_chars:
            return None
        try:
            return float("".join(num_chars))
        except ValueError:
            return None

    def _recalc_dynamic(self, trigger_field: str) -> None:
        task = self.__dict__.get("_owner_task")
        res = self.__dict__.get("_owner_resource")
        if task is None:
            return
        res_type = int(res.__dict__.get("Type", 0)) if res is not None else 0
        units_val = float(self.__dict__.get("Units", 1.0) or 0.0)
        if trigger_field == "Units" and res is not None:
            std_rate = self._parse_numeric_rate(res.__dict__.get("StandardRate")) or 0.0
            cpu_rate = self._parse_numeric_rate(res.__dict__.get("CostPerUse")) or 0.0
            if res_type == 0:
                work_mins = float(task.__dict__.get("Duration", 0.0) or 0.0) * units_val
                object.__setattr__(self, "Work", work_mins)
                object.__setattr__(self, "RemainingWork", work_mins)
                cost_val = round((work_mins / 60.0) * std_rate + cpu_rate, 2)
                object.__setattr__(self, "Cost", cost_val)
            elif res_type == 1:
                object.__setattr__(self, "Work", 0.0)
                object.__setattr__(self, "RemainingWork", 0.0)
                cost_val = round(units_val * std_rate + cpu_rate, 2)
                object.__setattr__(self, "Cost", cost_val)
            else:
                object.__setattr__(self, "Work", 0.0)
                object.__setattr__(self, "RemainingWork", 0.0)

        # Actualizar ResourceNames y Cost total en la tarea afectada
        asgs = task.__dict__.get("Assignments")
        if asgs is not None:
            non_none = [a for a in asgs if a is not None]
            names: list[str] = []
            for a in non_none:
                rn = str(a.__dict__.get("ResourceName", "") or "")
                if rn and rn not in names:
                    names.append(rn)
            object.__setattr__(task, "ResourceNames", ", ".join(names))
            fixed = float(task.__dict__.get("FixedCost", 0.0) or 0.0)
            total_asg_cost = sum(float(a.__dict__.get("Cost", 0.0) or 0.0) for a in non_none)
            task.Cost = round(total_asg_cost + fixed, 2)

        if res is not None:
            r_asgs = [a for a in res.__dict__.get("Assignments", []) if a is not None]
            object.__setattr__(
                res,
                "Work",
                round(sum(float(a.__dict__.get("Work", 0.0) or 0.0) for a in r_asgs), 2),
            )
            object.__setattr__(
                res,
                "Cost",
                round(sum(float(a.__dict__.get("Cost", 0.0) or 0.0) for a in r_asgs), 2),
            )

    def __setattr__(self, name: str, value: Any) -> None:
        object.__setattr__(self, name, value)
        if (
            self.__dict__.get("_initialized", False)
            and self.__dict__.get("_dynamic_calc", False)
            and name in {"Units", "Cost"}
        ):
            self._recalc_dynamic(name)


@dataclass
class FakeCOMResource:
    """Simula un objeto ``MSProject.Resource`` (soporta Work, Material, Cost y error COM 1101)."""

    ID: int
    UniqueID: int
    Name: str
    Type: int = 0
    Group: str = ""
    MaterialLabel: str = ""
    MaxUnits: Any = 1.0
    PeakUnits: Any = 0.0
    Overallocated: bool = False
    Work: float = 0.0
    ActualWork: float = 0.0
    RemainingWork: float | None = None
    OvertimeWork: float = 0.0
    StandardRate: Any = None
    OvertimeRate: Any = None
    CostPerUse: Any = None
    Cost: float = 0.0
    ActualCost: float = 0.0
    RemainingCost: float | None = None
    BaselineCost: float | None = None
    Start: str | None = None
    Finish: str | None = None
    Assignments: list[FakeCOMAssignment | None] = field(default_factory=list)
    timescale_map: dict[tuple[int, int], list[FakeTimeScaleValue]] | None = None
    raise_on_max_units: bool = False
    _enforce_type_errors: bool = False
    _owner_project: Any = field(default=None, init=False, repr=False, compare=False)
    _initialized: bool = field(default=False, init=False, repr=False, compare=False)

    def __post_init__(self) -> None:
        object.__setattr__(self, "_initialized", True)

    def __getattribute__(self, name: str) -> Any:
        if name in ("MaxUnits", "PeakUnits", "OvertimeRate") and object.__getattribute__(
            self, "raise_on_max_units"
        ):
            raise FakeCOMError(1101, "Property not applicable to material/cost resource")
        return object.__getattribute__(self, name)

    def __setattr__(self, name: str, value: Any) -> None:
        if self.__dict__.get("_initialized", False) and self.__dict__.get(
            "_enforce_type_errors", False
        ):
            res_type = int(self.__dict__.get("Type", 0))
            if name == "Type":
                object.__setattr__(self, name, value)
                object.__setattr__(self, "raise_on_max_units", int(value) in (1, 2))
                return
            if name in ("MaxUnits", "PeakUnits", "OvertimeRate") and (
                res_type in (1, 2) or self.__dict__.get("raise_on_max_units", False)
            ):
                raise FakeCOMError(1101, f"Property {name} is not valid for resource type {res_type}")
            if name in ("StandardRate", "CostPerUse") and res_type == 2:
                raise FakeCOMError(1101, f"Property {name} is not valid for Cost resource")
            if name == "MaterialLabel" and res_type != 1:
                raise FakeCOMError(1101, "MaterialLabel is only valid for Material resource")
        object.__setattr__(self, name, value)

    def TimeScaleData(
        self,
        start_dt: Any,
        end_dt: Any,
        data_type: int,
        timescale_unit: int,
    ) -> list[FakeTimeScaleValue]:
        ts_map = object.__getattribute__(self, "timescale_map")
        if ts_map is None:
            raise NotImplementedError("TimeScaleData no configurado en este mock")
        return list(ts_map.get((int(data_type), int(timescale_unit)), []))


class FakeCOMResourcesCollection:
    """Simula ``ActiveProject.Resources`` incluyendo ``Add()``."""

    def __init__(
        self,
        items: list[FakeCOMResource | None] | None = None,
        owner_project: Any = None,
    ) -> None:
        self._items: list[FakeCOMResource | None] = list(items or [])
        self._owner_project = owner_project
        for res in self._items:
            if res is not None:
                object.__setattr__(res, "_owner_project", owner_project)

    def __iter__(self):
        return iter(self._items)

    def __len__(self) -> int:
        return len(self._items)

    def __getitem__(self, idx: int) -> FakeCOMResource | None:
        return self._items[idx]

    def Add(self, name: str) -> FakeCOMResource:
        non_none = [r for r in self._items if r is not None]
        next_id = max((int(r.__dict__.get("ID", 0)) for r in non_none), default=0) + 1
        next_uid = max((int(r.__dict__.get("UniqueID", 200)) for r in non_none), default=200) + 1
        new_res = FakeCOMResource(
            ID=next_id,
            UniqueID=next_uid,
            Name=name,
            _enforce_type_errors=True,
        )
        object.__setattr__(new_res, "_owner_project", self._owner_project)
        self._items.append(new_res)
        return new_res


@dataclass
class FakeCOMTaskDependency:
    """Simula un objeto COM ``MSProject.TaskDependency``."""

    From: FakeCOMTask
    To: FakeCOMTask
    Type: int = 1
    Lag: float = 0.0
    _owner_collection: Any = field(default=None, init=False, repr=False, compare=False)
    _initialized: bool = field(default=False, init=False, repr=False, compare=False)

    def __post_init__(self) -> None:
        object.__setattr__(self, "_initialized", True)

    def __setattr__(self, name: str, value: Any) -> None:
        object.__setattr__(self, name, value)
        if self.__dict__.get("_initialized", False) and name in {"Type", "Lag"}:
            owner = self.__dict__.get("_owner_collection")
            if owner is not None:
                owner.sync_owner()

    def Delete(self) -> None:
        owner = self.__dict__.get("_owner_collection")
        if owner is not None and self in owner._items:
            owner._items.remove(self)
            owner.sync_owner()


class FakeCOMTaskDependenciesCollection:
    """Simula ``Task.TaskDependencies`` con soporte de tipos ``FF/FS/SF/SS`` y lag."""

    def __init__(self, owner_task: FakeCOMTask) -> None:
        self._owner_task = owner_task
        self._items: list[FakeCOMTaskDependency] = []

    def __iter__(self):
        return iter(self._items)

    def __len__(self) -> int:
        return len(self._items)

    def format_predecessors(self) -> str:
        owner = self._owner_task
        tasks_col = owner.__dict__.get("_owner_collection")
        proj = getattr(tasks_col, "_owner_project", None) if tasks_col is not None else None
        hours = float(getattr(proj, "HoursPerDay", 8.0) or 8.0)
        mins_per_day = hours * 60.0
        type_map = {0: "FF", 1: "FS", 2: "SF", 3: "SS"}
        tokens: list[str] = []
        for dep in self._items:
            if dep.To is not owner:
                continue
            pred_id = int(dep.From.ID)
            dep_type = int(dep.Type)
            lag_mins = float(dep.Lag or 0.0)
            lag_days = round(lag_mins / mins_per_day, 2) if mins_per_day > 0 else 0.0
            if dep_type == 1 and abs(lag_days) < 1e-6:
                tokens.append(str(pred_id))
            else:
                t_str = type_map.get(dep_type, "FS")
                lag_txt = f"{lag_days:+g}d" if abs(lag_days) >= 1e-6 else ""
                tokens.append(f"{pred_id}{t_str}{lag_txt}")
        return ",".join(tokens)

    def sync_owner(self) -> None:
        owner = self._owner_task
        incoming = [dep for dep in self._items if dep.To is owner]
        object.__setattr__(owner, "linked_predecessor_tasks", [d.From for d in incoming])
        object.__setattr__(
            owner, "linked_predecessor_ids", [int(d.From.ID) for d in incoming]
        )
        object.__setattr__(owner, "Predecessors", self.format_predecessors())
        tasks_col = owner.__dict__.get("_owner_collection")
        if tasks_col is not None:
            tasks_col.recompute_hierarchy()

    def Add(
        self,
        From: FakeCOMTask,
        Type: int = 1,
        Lag: float = 0.0,
    ) -> FakeCOMTaskDependency:
        dep = FakeCOMTaskDependency(
            From=From,
            To=self._owner_task,
            Type=int(Type),
            Lag=float(Lag or 0.0),
        )
        object.__setattr__(dep, "_owner_collection", self)
        self._items.append(dep)
        self.sync_owner()
        return dep


class FakeCOMAssignmentsCollection:
    """Simula ``Task.Assignments`` con soporte de ``Add(TaskID, ResourceID)``."""

    def __init__(
        self,
        owner_task: FakeCOMTask,
        items: list[FakeCOMAssignment | None] | None = None,
    ) -> None:
        self._owner_task = owner_task
        self._items: list[FakeCOMAssignment | None] = list(items or [])
        for asg in self._items:
            if asg is not None:
                object.__setattr__(asg, "_owner_task", owner_task)

    def __iter__(self):
        return iter(self._items)

    def __len__(self) -> int:
        return len(self._items)

    def __getitem__(self, idx: int) -> FakeCOMAssignment | None:
        return self._items[idx]

    def Add(
        self,
        TaskID: int | None = None,
        ResourceID: int | None = None,
        Units: float | None = None,
    ) -> FakeCOMAssignment:
        task = self._owner_task
        tasks_col = task.__dict__.get("_owner_collection")
        proj = getattr(tasks_col, "_owner_project", None) if tasks_col is not None else None
        target_res: FakeCOMResource | None = None
        if proj is not None and ResourceID is not None:
            for r in proj.Resources:
                if r is not None and int(r.__dict__.get("ID", 0)) == int(ResourceID):
                    target_res = r
                    break
        non_none = [a for a in self._items if a is not None]
        next_uid = max((int(a.UniqueID) for a in non_none), default=6000) + 1
        res_name = str(target_res.Name) if target_res is not None else f"Recurso {ResourceID}"
        eff_units = float(Units) if Units is not None else 1.0
        new_asg = FakeCOMAssignment(
            UniqueID=next_uid,
            TaskID=int(TaskID if TaskID is not None else task.ID),
            TaskName=str(task.Name),
            ResourceID=int(ResourceID or 0),
            ResourceName=res_name,
            Units=eff_units,
            Work=0.0,
            RemainingWork=0.0,
            Start=str(task.Start),
            Finish=str(task.Finish),
        )
        object.__setattr__(new_asg, "_owner_task", task)
        object.__setattr__(new_asg, "_owner_resource", target_res)
        object.__setattr__(new_asg, "_dynamic_calc", True)
        self._items.append(new_asg)
        if target_res is not None and new_asg not in target_res.Assignments:
            target_res.Assignments.append(new_asg)
        new_asg._recalc_dynamic("Units")
        return new_asg


@dataclass
class FakeCOMTask:
    """Representa un objeto COM ``MSProject.Task`` simulado."""

    ID: int
    UniqueID: int
    Name: str
    Duration: float = 480.0
    PercentComplete: float = 0.0
    ActualStart: str | None = None
    ActualFinish: str | None = None
    RemainingDuration: float | None = None
    Cost: float = 0.0
    BaselineCost: float = 0.0
    ActualCost: float = 0.0
    FixedCost: float | None = None
    BCWP: float = 0.0
    Work: float = 0.0
    ActualWork: float = 0.0
    Critical: bool = False
    Summary: bool = False
    Milestone: bool = False
    OutlineLevel: int = 1
    Start: str = "2026-06-01T08:00:00"
    Finish: str = "2026-06-01T17:00:00"
    Predecessors: str = ""
    TotalSlack: float | None = None
    FreeSlack: float | None = None
    BaselineStart: str | None = None
    BaselineFinish: str | None = None
    BaselineDuration: float | None = None
    ResourceNames: str = ""
    Notes: str = ""
    Assignments: Any = field(default_factory=list)
    timescale_map: dict[tuple[int, int], list[FakeTimeScaleValue]] | None = None
    linked_predecessor_ids: list[int] = field(default_factory=list)
    linked_predecessor_tasks: list[FakeCOMTask] = field(default_factory=list)
    enforce_readonly_summary: bool = False
    TaskDependencies: Any = field(default=None, init=False, repr=False, compare=False)
    _owner_collection: Any = field(default=None, init=False, repr=False, compare=False)
    _initialized: bool = field(default=False, init=False, repr=False, compare=False)

    def __post_init__(self) -> None:
        raw_asgs = self.__dict__.get("Assignments", [])
        if not isinstance(raw_asgs, FakeCOMAssignmentsCollection):
            object.__setattr__(
                self,
                "Assignments",
                FakeCOMAssignmentsCollection(self, list(raw_asgs or [])),
            )
        object.__setattr__(self, "TaskDependencies", FakeCOMTaskDependenciesCollection(self))
        object.__setattr__(self, "_initialized", True)

    def __setattr__(self, name: str, value: Any) -> None:
        initialized = self.__dict__.get("_initialized", False)
        if (
            initialized
            and name == "Summary"
            and self.__dict__.get("enforce_readonly_summary", False)
        ):
            raise AttributeError(
                "COM (-2146827187): La propiedad Task.Summary es de solo lectura en MS Project."
            )
        object.__setattr__(self, name, value)
        if initialized and name == "ActualFinish" and value is not None:
            object.__setattr__(self, "PercentComplete", 100.0)
            object.__setattr__(self, "RemainingDuration", 0.0)
        if initialized and name in {"OutlineLevel", "Duration", "Cost", "Milestone"}:
            owner = self.__dict__.get("_owner_collection")
            if owner is not None:
                owner.recompute_hierarchy()

    def LinkPredecessors(self, pred_task: FakeCOMTask) -> None:
        deps = self.__dict__.get("TaskDependencies")
        if deps is not None:
            already = any(
                d.To is self and d.From is pred_task for d in deps._items
            )
            if not already:
                deps.Add(pred_task, 1, 0.0)
            return
        if pred_task not in self.linked_predecessor_tasks:
            self.linked_predecessor_tasks.append(pred_task)
        pred_id = int(pred_task.ID)
        if pred_id not in self.linked_predecessor_ids:
            self.linked_predecessor_ids.append(pred_id)
        if self.linked_predecessor_tasks:
            self.Predecessors = ",".join(
                str(int(t.ID)) for t in self.linked_predecessor_tasks
            )
        else:
            self.Predecessors = ",".join(str(i) for i in self.linked_predecessor_ids)
        owner = self.__dict__.get("_owner_collection")
        if owner is not None:
            owner.recompute_hierarchy()

    def TimeScaleData(
        self,
        start_dt: Any,
        end_dt: Any,
        data_type: int,
        timescale_unit: int,
    ) -> list[FakeTimeScaleValue]:
        if self.timescale_map is None:
            raise NotImplementedError("TimeScaleData no configurado en este mock")
        return list(self.timescale_map.get((int(data_type), int(timescale_unit)), []))

    def Delete(self) -> None:
        owner = self.__dict__.get("_owner_collection")
        if owner is not None and self in owner._items:
            owner._items.remove(self)
            owner.recompute_hierarchy()


class FakeCOMTasksCollection:
    """Simula ``ActiveProject.Tasks`` incluyendo filas ``None`` intermedias de MS Project."""

    def __init__(
        self,
        items: list[FakeCOMTask | None] | None = None,
        enforce_readonly_summary: bool = False,
        owner_project: Any = None,
    ) -> None:
        self._items: list[FakeCOMTask | None] = list(items or [])
        self._enforce_readonly_summary = enforce_readonly_summary
        self._owner_project = owner_project
        self._recomputing = False
        self._needs_sequential_ids = False
        self.recompute_calls: int = 0
        self._legacy_summary_ids: set[int] = {
            id(t) for t in self._items if t is not None and bool(t.Summary)
        }
        id_map: dict[int, FakeCOMTask] = {
            int(t.ID): t for t in self._items if t is not None
        }
        for task in self._items:
            if task is None:
                continue
            object.__setattr__(task, "_owner_collection", self)
            if enforce_readonly_summary:
                object.__setattr__(task, "enforce_readonly_summary", True)
            if task.Predecessors and not task.linked_predecessor_tasks:
                raw_parts = [p.strip() for p in task.Predecessors.split(",") if p.strip()]
                if raw_parts and all(p.isdigit() and int(p) in id_map for p in raw_parts):
                    preds = [id_map[int(p)] for p in raw_parts]
                    object.__setattr__(task, "linked_predecessor_tasks", preds)
                    object.__setattr__(
                        task,
                        "linked_predecessor_ids",
                        [int(p.ID) for p in preds],
                    )
                    deps = task.__dict__.get("TaskDependencies")
                    if deps is not None and not deps._items:
                        for pred_obj in preds:
                            dep = FakeCOMTaskDependency(
                                From=pred_obj, To=task, Type=1, Lag=0.0
                            )
                            object.__setattr__(dep, "_owner_collection", deps)
                            deps._items.append(dep)

    def __iter__(self):
        return iter(self._items)

    def __len__(self) -> int:
        return len(self._items)

    def recompute_hierarchy(self, force: bool = False) -> None:
        """Recalcula ``ID``, ``Predecessors``, ``Summary`` y agregados jerárquicos."""
        if self._recomputing:
            return
        if not force:
            proj = self._owner_project
            app = getattr(proj, "_app", None) if proj is not None else None
            if app is not None and getattr(app, "Calculation", -1) == 0:
                return
        self._recomputing = True
        self.recompute_calls += 1
        try:
            non_none = [t for t in self._items if t is not None]
            if not non_none:
                return

            if self._needs_sequential_ids or [int(t.ID) for t in non_none[:-1]] == list(
                range(1, len(non_none))
            ):
                for idx, task in enumerate(non_none, start=1):
                    object.__setattr__(task, "ID", idx)

            non_none_set = {id(t) for t in non_none}
            id_to_task = {int(t.ID): t for t in non_none}

            for task in non_none:
                deps = task.__dict__.get("TaskDependencies")
                if deps is not None and deps._items:
                    valid_deps = [
                        d
                        for d in deps._items
                        if d.To is task and id(d.From) in non_none_set
                    ]
                    deps._items = valid_deps
                    object.__setattr__(
                        task, "linked_predecessor_tasks", [d.From for d in valid_deps]
                    )
                    object.__setattr__(
                        task, "linked_predecessor_ids", [int(d.From.ID) for d in valid_deps]
                    )
                    object.__setattr__(task, "Predecessors", deps.format_predecessors())
                elif task.linked_predecessor_tasks:
                    preds = [
                        pred
                        for pred in task.linked_predecessor_tasks
                        if id(pred) in non_none_set
                    ]
                    pred_ids = [int(pred.ID) for pred in preds]
                    object.__setattr__(task, "linked_predecessor_tasks", preds)
                    object.__setattr__(task, "linked_predecessor_ids", pred_ids)
                    object.__setattr__(
                        task,
                        "Predecessors",
                        ",".join(str(i) for i in pred_ids),
                    )

            for i in range(len(non_none) - 1, -1, -1):
                task = non_none[i]
                level = int(task.OutlineLevel)
                has_children = (
                    i + 1 < len(non_none) and int(non_none[i + 1].OutlineLevel) > level
                )
                object.__setattr__(task, "Summary", has_children)
                if has_children and id(task) not in self._legacy_summary_ids:
                    direct_children: list[FakeCOMTask] = []
                    j = i + 1
                    while j < len(non_none) and int(non_none[j].OutlineLevel) > level:
                        child = non_none[j]
                        if int(child.OutlineLevel) == level + 1:
                            direct_children.append(child)
                        j += 1

                    rolled_cost = sum(float(c.Cost or 0.0) for c in direct_children)
                    object.__setattr__(task, "Cost", rolled_cost)

                    direct_set = {id(c) for c in direct_children}
                    early_finish: dict[int, float] = {}
                    for child in direct_children:
                        dep_tasks = list(child.linked_predecessor_tasks)
                        if not dep_tasks and child.Predecessors:
                            for raw in child.Predecessors.split(","):
                                raw = raw.strip()
                                if raw.isdigit() and int(raw) in id_to_task:
                                    dep_tasks.append(id_to_task[int(raw)])
                        start_offset = max(
                            (
                                early_finish.get(id(dep), 0.0)
                                for dep in dep_tasks
                                if id(dep) in direct_set
                            ),
                            default=0.0,
                        )
                        early_finish[id(child)] = start_offset + float(child.Duration or 0.0)

                    object.__setattr__(
                        task,
                        "Duration",
                        max(early_finish.values(), default=0.0),
                    )
                    starts = [str(c.Start) for c in direct_children if c.Start]
                    finishes = [str(c.Finish) for c in direct_children if c.Finish]
                    if starts:
                        object.__setattr__(task, "Start", min(starts))
                    if finishes:
                        object.__setattr__(task, "Finish", max(finishes))
        finally:
            self._recomputing = False

    def Add(self, name: str, before: int | None = None) -> FakeCOMTask:
        non_none = [t for t in self._items if t is not None]
        next_uid = max((int(t.UniqueID) for t in non_none), default=1000) + 1
        next_id = max((int(t.ID) for t in non_none), default=0) + 1

        if before is None:
            inherited_level = int(non_none[-1].OutlineLevel) if non_none else 1
            insert_idx = len(self._items)
        else:
            self._needs_sequential_ids = True
            insert_idx = max(0, min(len(self._items), int(before) - 1))
            ref_task = self._items[insert_idx] if insert_idx < len(self._items) else None
            if ref_task is None:
                prev_tasks = [t for t in self._items[:insert_idx] if t is not None]
                ref_task = prev_tasks[-1] if prev_tasks else None
            inherited_level = int(ref_task.OutlineLevel) if ref_task is not None else 1

        new_task = FakeCOMTask(
            ID=next_id,
            UniqueID=next_uid,
            Name=name,
            OutlineLevel=inherited_level,
            enforce_readonly_summary=self._enforce_readonly_summary,
        )
        object.__setattr__(new_task, "_owner_collection", self)
        self._items.insert(insert_idx, new_task)
        self.recompute_hierarchy()
        return new_task


class FakeCOMProject:
    """Simula ``MSProject.Application.ActiveProject``."""

    def __init__(
        self,
        name: str = "Metro_Granada_Churriana.mpp",
        hours_per_day: float = 8.0,
        tasks: list[FakeCOMTask | None] | None = None,
        resources: list[FakeCOMResource | None] | None = None,
        start: str = "2026-06-01T08:00:00",
        finish: str = "2026-08-31T17:00:00",
        project_summary_task: FakeCOMTask | None = None,
        enforce_readonly_summary: bool = False,
    ) -> None:
        self.Name = name
        self.HoursPerDay = hours_per_day
        self.Tasks = FakeCOMTasksCollection(
            tasks,
            enforce_readonly_summary=enforce_readonly_summary,
            owner_project=self,
        )
        self.Resources = FakeCOMResourcesCollection(resources, owner_project=self)
        self.Start = start
        self.Finish = finish
        self.ProjectSummaryTask = project_summary_task
        self._app: Any = None


class FakeCOMApplication:
    """Simula ``MSProject.Application``."""

    def __init__(self, active_project: FakeCOMProject | None = None) -> None:
        object.__setattr__(self, "_initialized", False)
        self.ActiveProject = active_project
        self.ScreenUpdating: bool = True
        self.Calculation: int = -1
        self.undo_history: list[tuple[str, str]] = []
        self._active_undo_label: str | None = None
        self.calculate_project_calls: int = 0
        self.screen_updating_transitions: list[bool] = []
        self.calculation_transitions: list[int] = []
        if active_project is not None:
            active_project._app = self
        object.__setattr__(self, "_initialized", True)

    def __setattr__(self, name: str, value: Any) -> None:
        initialized = self.__dict__.get("_initialized", False)
        if initialized and name == "ScreenUpdating":
            self.screen_updating_transitions.append(bool(value))
        elif initialized and name == "Calculation":
            val_int = int(value)
            self.calculation_transitions.append(val_int)
            object.__setattr__(self, name, val_int)
            proj = self.__dict__.get("ActiveProject")
            if val_int == -1 and proj is not None:
                proj.Tasks.recompute_hierarchy(force=True)
            return
        elif initialized and name == "ActiveProject" and value is not None:
            value._app = self
        object.__setattr__(self, name, value)

    def OpenUndoTransaction(self, label: str) -> bool:
        self._active_undo_label = str(label)
        self.undo_history.append(("open", self._active_undo_label))
        return True

    def CloseUndoTransaction(self) -> None:
        label = self._active_undo_label or ""
        self._active_undo_label = None
        self.undo_history.append(("close", label))

    def CalculateProject(self) -> None:
        self.calculate_project_calls += 1
        if self.ActiveProject is not None:
            self.ActiveProject.Tasks.recompute_hierarchy(force=True)


@pytest.fixture(scope="session")
def xlsm_path() -> Path:
    assert DEFAULT_EXCEL_TEMPLATE_PATH.exists(), (
        f"No existe la plantilla en {DEFAULT_EXCEL_TEMPLATE_PATH}"
    )
    return DEFAULT_EXCEL_TEMPLATE_PATH


@pytest.fixture(scope="session")
def excel_engine(xlsm_path: Path) -> ExcelCalculationEngine:
    return ExcelCalculationEngine(workbook_path=xlsm_path)


@pytest.fixture()
def sample_com_project() -> FakeCOMProject:
    asg_jefe_t2 = FakeCOMAssignment(
        UniqueID=5001,
        TaskID=2,
        TaskName="Desmontaje de señal vertical",
        ResourceID=1,
        ResourceName="Jefe de Obra",
        Units=1.0,
        Work=4800.0,  # 80 h
        ActualWork=4800.0,  # 80 h
        RemainingWork=0.0,
        PercentWorkComplete=100.0,
        Cost=1772.55,
        ActualCost=1772.55,
        Start="2026-06-01T08:00:00",
        Finish="2026-06-12T17:00:00",
    )
    asg_jefe_t3 = FakeCOMAssignment(
        UniqueID=5002,
        TaskID=3,
        TaskName="Excavación en cajeado",
        ResourceID=1,
        ResourceName="Jefe de Obra",
        Units=1.0,
        Work=9600.0,  # 160 h
        ActualWork=4800.0,  # 80 h
        RemainingWork=4800.0,
        PercentWorkComplete=50.0,
        Cost=80000.0,
        ActualCost=40000.0,
        Start="2026-06-01T08:00:00",
        Finish="2026-06-26T17:00:00",
    )
    asg_topografo_t4 = FakeCOMAssignment(
        UniqueID=5003,
        TaskID=4,
        TaskName="Señalización provisional",
        ResourceID=2,
        ResourceName="Topógrafo",
        Units=0.5,
        Work=1200.0,  # 20 h
        ActualWork=0.0,
        RemainingWork=1200.0,
        PercentWorkComplete=0.0,
        Cost=2500.0,
        ActualCost=0.0,
        Start="2026-07-01T08:00:00",
        Finish="2026-07-07T17:00:00",
    )
    asg_hormigon_t3 = FakeCOMAssignment(
        UniqueID=5004,
        TaskID=3,
        TaskName="Excavación en cajeado",
        ResourceID=3,
        ResourceName="Hormigón HA-25",
        Units=1.0,
        Work=0.0,
        ActualWork=0.0,
        Cost=89321.86,
        Start="2026-06-01T08:00:00",
        Finish="2026-06-26T17:00:00",
    )

    tasks: list[FakeCOMTask | None] = [
        FakeCOMTask(
            ID=1,
            UniqueID=101,
            Name="Fase 01 - Demoliciones",
            Duration=4800.0,
            PercentComplete=50.0,
            Cost=999999.0,  # Debe excluirse al ser Summary=True
            Critical=True,
            Summary=True,
            OutlineLevel=1,
            Start="2026-06-01T08:00:00",
            Finish="2026-06-26T17:00:00",
        ),
        None,  # Fila vacía intermedia en el Gantt de MS Project
        FakeCOMTask(
            ID=2,
            UniqueID=102,
            Name="Desmontaje de señal vertical",
            Duration=4800.0,  # 10 días (8h/día)
            PercentComplete=100.0,
            Cost=1772.55,
            BaselineCost=1700.0,
            ActualCost=1772.55,
            Work=4800.0,
            ActualWork=4800.0,
            Critical=True,
            Summary=False,
            OutlineLevel=2,
            Start="2026-06-01T08:00:00",
            Finish="2026-06-12T17:00:00",
            Assignments=[asg_jefe_t2],
        ),
        FakeCOMTask(
            ID=3,
            UniqueID=103,
            Name="Excavación en cajeado",
            Duration=9600.0,  # 20 días
            PercentComplete=50.0,
            Cost=169321.86,
            BaselineCost=160000.0,
            ActualCost=85000.0,
            Work=9600.0,
            ActualWork=4800.0,
            Critical=True,
            Summary=False,
            OutlineLevel=2,
            Start="2026-06-01T08:00:00",
            Finish="2026-06-26T17:00:00",
            Predecessors="2",
            Assignments=[asg_jefe_t3, asg_hormigon_t3],
        ),
        FakeCOMTask(
            ID=4,
            UniqueID=104,
            Name="Señalización provisional",
            Duration=2400.0,  # 5 días
            PercentComplete=0.0,
            Cost=5000.0,
            BaselineCost=5000.0,
            ActualCost=0.0,
            Work=1200.0,
            ActualWork=0.0,
            Critical=False,
            Summary=False,
            OutlineLevel=1,
            Start="2026-07-01T08:00:00",
            Finish="2026-07-07T17:00:00",
            Assignments=[asg_topografo_t4],
        ),
    ]

    resources: list[FakeCOMResource | None] = [
        None,  # MS Project permite huecos None en Resources
        FakeCOMResource(
            ID=1,
            UniqueID=201,
            Name="Jefe de Obra",
            Type=0,
            Group="Dirección Técnica",
            MaxUnits=1.0,
            PeakUnits=2.0,
            Overallocated=True,
            Work=14400.0,  # 240 h (solape 80h + 160h en junio > 176h capacidad)
            ActualWork=9600.0,
            RemainingWork=4800.0,
            OvertimeWork=480.0,
            StandardRate="50,00 €/hora",
            Cost=81772.55,
            ActualCost=41772.55,
            Assignments=[asg_jefe_t2, asg_jefe_t3],
        ),
        FakeCOMResource(
            ID=2,
            UniqueID=202,
            Name="Topógrafo",
            Type=0,
            Group="Topografía",
            MaxUnits=1.0,
            PeakUnits=0.5,
            Overallocated=False,
            Work=1200.0,  # 20 h en julio (sin sobreasignación)
            ActualWork=0.0,
            RemainingWork=1200.0,
            StandardRate="35,00 €/hora",
            Cost=2500.0,
            Assignments=[asg_topografo_t4],
        ),
        FakeCOMResource(
            ID=3,
            UniqueID=203,
            Name="Hormigón HA-25",
            Type=1,  # Material: MaxUnits dispara FakeCOMError(1101) si se consulta
            Group="Materiales",
            MaterialLabel="m³",
            StandardRate="105,00 €/m³",
            Cost=89321.86,
            Assignments=[asg_hormigon_t3],
            raise_on_max_units=True,
        ),
    ]

    return FakeCOMProject(
        tasks=tasks,
        resources=resources,
        start="2026-06-01T08:00:00",
        finish="2026-07-31T17:00:00",
    )


@pytest.fixture()
def sample_com_app(sample_com_project: FakeCOMProject) -> FakeCOMApplication:
    return FakeCOMApplication(active_project=sample_com_project)
