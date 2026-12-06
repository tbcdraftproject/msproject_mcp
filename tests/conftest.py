"""Fixtures compartidos para la suite de pruebas de ``msproject_mcp``."""

from __future__ import annotations

from dataclasses import dataclass, field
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
class FakeCOMTask:
    """Representa un objeto COM ``MSProject.Task`` simulado."""

    ID: int
    UniqueID: int
    Name: str
    Duration: float = 480.0
    PercentComplete: float = 0.0
    Cost: float = 0.0
    Critical: bool = False
    Summary: bool = False
    Start: str = "2026-06-01T08:00:00"
    Finish: str = "2026-06-01T17:00:00"
    Predecessors: str = ""
    linked_predecessor_ids: list[int] = field(default_factory=list)

    def LinkPredecessors(self, pred_task: FakeCOMTask) -> None:
        pred_id = int(pred_task.ID)
        if pred_id not in self.linked_predecessor_ids:
            self.linked_predecessor_ids.append(pred_id)
        self.Predecessors = ",".join(str(i) for i in self.linked_predecessor_ids)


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
    ) -> None:
        self.Name = name
        self.HoursPerDay = hours_per_day
        self.Tasks = FakeCOMTasksCollection(tasks)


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
        ),
        None,  # Fila vacía intermedia en el Gantt de MS Project
        FakeCOMTask(
            ID=2,
            UniqueID=102,
            Name="Desmontaje de señal vertical",
            Duration=4800.0,  # 10 días (8h/día)
            PercentComplete=100.0,
            Cost=1772.55,
            Critical=True,
            Summary=False,
        ),
        FakeCOMTask(
            ID=3,
            UniqueID=103,
            Name="Excavación en cajeado",
            Duration=9600.0,  # 20 días
            PercentComplete=50.0,
            Cost=169321.86,
            Critical=True,
            Summary=False,
            Predecessors="2",
        ),
        FakeCOMTask(
            ID=4,
            UniqueID=104,
            Name="Señalización provisional",
            Duration=2400.0,  # 5 días
            PercentComplete=0.0,
            Cost=5000.0,
            Critical=False,
            Summary=False,
        ),
    ]
    return FakeCOMProject(tasks=tasks)


@pytest.fixture()
def sample_com_app(sample_com_project: FakeCOMProject) -> FakeCOMApplication:
    return FakeCOMApplication(active_project=sample_com_project)
