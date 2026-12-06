"""Pruebas unitarias de ``DesktopCOMAdapter`` (mock COM) y ``ProjectOnlineCSOMAdapter``."""

from __future__ import annotations

import builtins
import sys
import types
from typing import Any

import pytest

from msproject_mcp.project_adapter import (
    DesktopCOMAdapter,
    MSProjectCOMError,
    MSProjectNotRunningError,
    NoActiveProjectError,
    ProjectAdapterProtocol,
    ProjectOnlineConfig,
    ProjectOnlineCSOMAdapter,
    TaskNotFoundError,
)
from tests.conftest import FakeCOMApplication, FakeCOMError, FakeCOMProject


def test_adapters_implement_protocol(sample_com_app: FakeCOMApplication) -> None:
    desktop = DesktopCOMAdapter(com_loader=lambda: sample_com_app)
    cloud = ProjectOnlineCSOMAdapter(
        config=ProjectOnlineConfig(
            site_url="https://contoso.sharepoint.com/sites/pwa",
            project_id="proj-123",
        )
    )
    assert isinstance(desktop, ProjectAdapterProtocol)
    assert isinstance(cloud, ProjectAdapterProtocol)


def test_desktop_get_active_object_with_dispatch_fallback(
    monkeypatch: pytest.MonkeyPatch,
    sample_com_app: FakeCOMApplication,
) -> None:
    calls: list[tuple[str, str]] = []

    fake_pythoncom = types.ModuleType("pythoncom")
    fake_pythoncom.CoInitialize = lambda: calls.append(("CoInitialize", ""))  # type: ignore[attr-defined]

    fake_pywintypes = types.ModuleType("pywintypes")
    fake_pywintypes.com_error = FakeCOMError  # type: ignore[attr-defined]

    fake_win32com = types.ModuleType("win32com")
    fake_win32_client = types.ModuleType("win32com.client")

    def fake_get_active(prog_id: str) -> Any:
        calls.append(("GetActiveObject", prog_id))
        raise FakeCOMError(-2147221021, "Operation unavailable")

    def fake_dispatch(prog_id: str) -> Any:
        calls.append(("Dispatch", prog_id))
        return sample_com_app

    fake_win32_client.GetActiveObject = fake_get_active  # type: ignore[attr-defined]
    fake_win32_client.Dispatch = fake_dispatch  # type: ignore[attr-defined]
    fake_win32com.client = fake_win32_client  # type: ignore[attr-defined]

    monkeypatch.setitem(sys.modules, "pythoncom", fake_pythoncom)
    monkeypatch.setitem(sys.modules, "pywintypes", fake_pywintypes)
    monkeypatch.setitem(sys.modules, "win32com", fake_win32com)
    monkeypatch.setitem(sys.modules, "win32com.client", fake_win32_client)

    adapter = DesktopCOMAdapter(allow_dispatch_fallback=True)
    report = adapter.get_project_status_summary()

    assert report.project_name == "Metro_Granada_Churriana.mpp"
    assert ("GetActiveObject", "MSProject.Application") in calls
    assert ("Dispatch", "MSProject.Application") in calls


def test_desktop_summary_excludes_none_and_summary_tasks(
    sample_com_app: FakeCOMApplication,
) -> None:
    adapter = DesktopCOMAdapter(com_loader=lambda: sample_com_app)
    report = adapter.get_project_status_summary()

    assert report.status == "ok"
    assert report.total_tasks == 3
    assert report.summary_tasks_excluded == 1
    assert report.completed_tasks == 1
    assert report.in_progress_tasks == 1
    assert report.not_started_tasks == 1
    # Avance ponderado: (10*100 + 20*50 + 5*0) / 35 = 2000 / 35 = 57.14
    assert report.overall_percent_complete == pytest.approx(57.14)
    assert report.total_cost == pytest.approx(1772.55 + 169321.86 + 5000.0)
    assert report.critical_path_count == 2
    assert [t.id for t in report.critical_path_tasks] == [2, 3]


def test_desktop_create_task_converts_minutes_and_links_predecessor(
    sample_com_app: FakeCOMApplication,
    sample_com_project: FakeCOMProject,
) -> None:
    adapter = DesktopCOMAdapter(com_loader=lambda: sample_com_app)
    created = adapter.create_task(
        nombre="Prelosa prefabricada",
        duracion_dias=12.5,
        predecesora_id=3,
        coste=14979.91,
    )

    assert created.status == "ok"
    assert created.task_id == 5
    assert created.duration_days == pytest.approx(12.5)
    assert created.duration_minutes == pytest.approx(12.5 * 8.0 * 60.0)
    assert created.predecessors == [3]
    assert created.cost == pytest.approx(14979.91)

    added_task = [t for t in sample_com_project.Tasks if t is not None and t.ID == 5][0]
    assert added_task.Duration == pytest.approx(6000.0)
    assert added_task.Predecessors == "3"


def test_desktop_missing_predecessor_does_not_create_orphan_task(
    sample_com_app: FakeCOMApplication,
    sample_com_project: FakeCOMProject,
) -> None:
    initial_count = len([t for t in sample_com_project.Tasks if t is not None])
    adapter = DesktopCOMAdapter(com_loader=lambda: sample_com_app)

    with pytest.raises(TaskNotFoundError):
        adapter.create_task(
            nombre="Tarea huérfana",
            duracion_dias=3.0,
            predecesora_id=999,
        )

    final_count = len([t for t in sample_com_project.Tasks if t is not None])
    assert final_count == initial_count


def test_desktop_handles_no_active_project_and_com_errors() -> None:
    adapter_no_proj = DesktopCOMAdapter(
        com_loader=lambda: FakeCOMApplication(active_project=None)
    )
    with pytest.raises(NoActiveProjectError):
        adapter_no_proj.get_project_status_summary()

    def failing_loader() -> Any:
        raise FakeCOMError(-2147352567, "RPC server unavailable")

    adapter_com_err = DesktopCOMAdapter(com_loader=failing_loader)
    with pytest.raises(MSProjectCOMError) as exc_info:
        adapter_com_err.create_task("Test", 1.0)
    err_dict = exc_info.value.to_error_dict()
    assert err_dict["status"] == "error"
    assert err_dict["error_code"] == "com_error"
    assert err_dict["details"]["hresult_hex"] == "0x80020009"


def test_desktop_missing_pywin32_on_linux_raises_structured_error(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    real_import = builtins.__import__

    def fake_import(name: str, *args: Any, **kwargs: Any) -> Any:
        if name in ("pythoncom", "pywintypes", "win32com", "win32com.client"):
            raise ImportError(f"No module named {name!r}")
        return real_import(name, *args, **kwargs)

    monkeypatch.setattr(builtins, "__import__", fake_import)
    adapter = DesktopCOMAdapter()
    with pytest.raises(MSProjectNotRunningError):
        adapter.get_project_status_summary()


def test_project_online_csom_checkout_draft_publish_checkin_flow() -> None:
    calls: list[tuple[str, str, dict[str, Any] | None]] = []

    def fake_transport(
        method: str,
        url: str,
        headers: dict[str, str],
        payload: dict[str, Any] | None,
    ) -> tuple[int, dict[str, Any]]:
        assert "Authorization" in headers
        calls.append((method, url, payload))
        if url.endswith("/Draft/Tasks"):
            return 200, {
                "d": {
                    "results": [
                        {"Id": "guid-pred-1", "TaskIndex": 1, "Name": "Inicio"}
                    ]
                }
            }
        if url.endswith("/Draft/Tasks/add"):
            return 201, {
                "d": {
                    "Id": payload["Id"],
                    "TaskIndex": 2,
                    "Name": payload["Name"],
                }
            }
        if url.endswith("/Tasks"):
            return 200, {
                "d": {
                    "results": [
                        {
                            "Id": "guid-1",
                            "TaskIndex": 1,
                            "Name": "Excavación",
                            "Duration": "5d",
                            "PercentComplete": 100.0,
                            "Cost": 25000.0,
                            "IsCritical": True,
                            "IsSummary": False,
                        }
                    ]
                }
            }
        if url.endswith("/TaskLinks"):
            return 200, {"d": {"results": []}}
        if url.endswith("Projects('proj-guid')"):
            return 200, {"d": {"Name": "Proyecto Cloud"}}
        return 200, {"d": {}}

    adapter = ProjectOnlineCSOMAdapter(
        config=ProjectOnlineConfig(
            site_url="https://contoso.sharepoint.com/sites/pwa",
            project_id="proj-guid",
            bearer_token="tok-abc",
            request_digest="digest-xyz",
        ),
        http_transport=fake_transport,
    )

    created = adapter.create_task(
        nombre="Cimentación pilotes",
        duracion_dias=15.0,
        predecesora_id=1,
        coste=271032.35,
    )
    assert created.status == "ok"
    assert created.task_id == 2
    assert created.predecessors == [1]

    suffixes = [c[1].split("Projects('proj-guid')")[-1] for c in calls]
    assert suffixes == [
        "/checkOut()",
        "/Draft/Tasks",
        "/Draft/Tasks/add",
        "/Draft/TaskLinks/add",
        "/Draft/publish(true)",
        "/Draft/checkIn(true)",
    ]

    summary = adapter.get_project_status_summary()
    assert summary.project_name == "Proyecto Cloud"
    assert summary.total_tasks == 1
    assert summary.completed_tasks == 1


def test_project_online_csom_always_checks_in_on_error() -> None:
    calls: list[str] = []

    def failing_transport(
        method: str,
        url: str,
        headers: dict[str, str],
        payload: dict[str, Any] | None,
    ) -> tuple[int, dict[str, Any]]:
        suffix = url.split("Projects('proj-guid')")[-1]
        calls.append(suffix)
        if suffix == "/Draft/Tasks":
            return 200, {"d": {"results": []}}  # Predecesora 99 no existe
        return 200, {"d": {}}

    adapter = ProjectOnlineCSOMAdapter(
        config=ProjectOnlineConfig(
            site_url="https://contoso.sharepoint.com/sites/pwa",
            project_id="proj-guid",
            bearer_token="tok-abc",
        ),
        http_transport=failing_transport,
    )

    with pytest.raises(TaskNotFoundError):
        adapter.create_task(nombre="Falla", duracion_dias=2.0, predecesora_id=99)

    assert calls == ["/checkOut()", "/Draft/Tasks", "/Draft/checkIn(true)"]
