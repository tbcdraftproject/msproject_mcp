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
    Assignments: list[FakeCOMAssignment | None] = field(default_factory=list)
    timescale_map: dict[tuple[int, int], list[FakeTimeScaleValue]] | None = None
    linked_predecessor_ids: list[int] = field(default_factory=list)

    def LinkPredecessors(self, pred_task: FakeCOMTask) -> None:
        pred_id = int(pred_task.ID)
        if pred_id not in self.linked_predecessor_ids:
            self.linked_predecessor_ids.append(pred_id)
        self.Predecessors = ",".join(str(i) for i in self.linked_predecessor_ids)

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

    def __init__(self, items: list[FakeCOMTask | None] | None = None) -> None:
        self._items: list[FakeCOMTask | None] = list(items or [])

    def __iter__(self):
        return iter(self._items)

    def __len__(self) -> int:
        return len(self._items)

    def Add(self, name: str) -> FakeCOMTask:
        existing_ids = [t.ID for t in self._items if t is not None]
        next_id = max(existing_ids, default=0) + 1
        new_task = FakeCOMTask(
            ID=next_id,
            UniqueID=1000 + next_id,
            Name=name,
        )
        self._items.append(new_task)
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
    ) -> None:
        self.Name = name
        self.HoursPerDay = hours_per_day
        self.Tasks = FakeCOMTasksCollection(tasks)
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
