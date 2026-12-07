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


@dataclass
class FakeCOMResource:
    """Simula un objeto ``MSProject.Resource`` (soporta Work, Material y error COM 1101)."""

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

    def __getattribute__(self, name: str) -> Any:
        if name in ("MaxUnits", "PeakUnits", "OvertimeRate") and object.__getattribute__(
            self, "raise_on_max_units"
        ):
            raise FakeCOMError(1101, "Property not applicable to material resource")
        return object.__getattribute__(self, name)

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


@dataclass
class FakeCOMTask:
    """Representa un objeto COM ``MSProject.Task`` simulado."""

    ID: int
    UniqueID: int
    Name: str
    Duration: float = 480.0
    PercentComplete: float = 0.0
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
    Assignments: list[FakeCOMAssignment | None] = field(default_factory=list)
    timescale_map: dict[tuple[int, int], list[FakeTimeScaleValue]] | None = None
    linked_predecessor_ids: list[int] = field(default_factory=list)
    linked_predecessor_tasks: list[FakeCOMTask] = field(default_factory=list)
    enforce_readonly_summary: bool = False
    _owner_collection: Any = field(default=None, init=False, repr=False, compare=False)
    _initialized: bool = field(default=False, init=False, repr=False, compare=False)

    def __post_init__(self) -> None:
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
        if initialized and name in {"OutlineLevel", "Duration", "Cost", "Milestone"}:
            owner = self.__dict__.get("_owner_collection")
            if owner is not None:
                owner.recompute_hierarchy()

    def LinkPredecessors(self, pred_task: FakeCOMTask) -> None:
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


class FakeCOMTasksCollection:
    """Simula ``ActiveProject.Tasks`` incluyendo filas ``None`` intermedias de MS Project."""

    def __init__(
        self,
        items: list[FakeCOMTask | None] | None = None,
        enforce_readonly_summary: bool = False,
    ) -> None:
        self._items: list[FakeCOMTask | None] = list(items or [])
        self._enforce_readonly_summary = enforce_readonly_summary
        self._recomputing = False
        self._needs_sequential_ids = False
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

    def __iter__(self):
        return iter(self._items)

    def __len__(self) -> int:
        return len(self._items)

    def recompute_hierarchy(self) -> None:
        """Recalcula ``ID``, ``Predecessors``, ``Summary`` y agregados jerárquicos."""
        if self._recomputing:
            return
        self._recomputing = True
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
                if task.linked_predecessor_tasks:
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
        )
        self.Resources = list(resources or [])
        self.Start = start
        self.Finish = finish
        self.ProjectSummaryTask = project_summary_task


class FakeCOMApplication:
    """Simula ``MSProject.Application``."""

    def __init__(self, active_project: FakeCOMProject | None = None) -> None:
        self.ActiveProject = active_project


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
