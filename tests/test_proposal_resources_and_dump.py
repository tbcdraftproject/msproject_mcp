"""Pruebas de planificación automática de recursos (APU .bc3 + banco ingenieril), tarifas, sobreasignaciones y volcado atómico."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import httpx
import pytest

from msproject_mcp import server, summarize_tool_result
from msproject_mcp.inspector import create_inspector_app
from msproject_mcp.project_adapter import (
    DesktopCOMAdapter,
    MSProjectAdapterError,
    validate_wbs_tree_import_request,
)
from msproject_mcp.proposal_store import ProposalStore
from msproject_mcp.resource_planner import _sanitize_msproject_resource_name
from tests.conftest import FakeCOMApplication, FakeCOMProject


def _bc3_with_apu_and_special_chars() -> str:
    """BC3 con descompuesto APU (MO tipo 1, Maquinaria tipo 2, Material tipo 3) y caracteres prohibidos COM 1101."""
    return (
        "~V|TBC|FIEBDC-3/2024\\20122026|Presto|Obra APU Demo||UTF-8|2|\n"
        "~K|\\2\\2\\3\\2\\2\\2\\2\\2\\EUR|6\\13\\6\\0\\21|\n"
        "~C|OBRA##||Obra APU Demo|0|20122026|0|\n"
        "~C|CAP01#||Cimentaciones y Estructura|0|20122026|0|\n"
        "~C|SUB01A#||Zapata Sector Norte|0|20122026|0|\n"
        "~C|SUB01B#||Zapata Sector Sur|0|20122026|0|\n"
        "~C|P_HORM|m3|Hormigón armado HA-30 en zapata|0|20122026|0|\n"
        "~C|MO_OFI|h|Oficial 1ª estructura [cuadrilla A, B]; turno|26.0|20122026|1|\n"
        "~C|MQ_BOM|h|Bomba hormigón [pluma 32m, móvil]|90.0|20122026|2|\n"
        "~C|MT_HA|m3|Hormigón HA-30 puesto en obra|95.0|20122026|3|\n"
        "~D|OBRA##|CAP01#\\1\\1\\|\n"
        "~D|CAP01#|SUB01A#\\1\\1\\SUB01B#\\1\\1\\|\n"
        "~D|SUB01A#|P_HORM\\1\\120\\|\n"
        "~D|SUB01B#|P_HORM\\1\\120\\|\n"
        "~D|P_HORM|MO_OFI\\1\\1.6\\MQ_BOM\\1\\0.4\\MT_HA\\1\\1.05\\|\n"
    )


def _bc3_without_apu_for_overalloc() -> str:
    """BC3 sin APU para probar síntesis del banco ingenieril, picos concurrentes y nivelación FC."""
    return (
        "~V|TBC|FIEBDC-3/2024|DemoBank|Obra Tierras Concurrente||UTF-8|2|\n"
        "~K|\\2\\2\\3\\2\\2\\2\\2\\2\\EUR|6\\0\\0\\0\\21|\n"
        "~C|OBRA##||Obra Tierras|0||0|\n"
        "~C|CAP01#||Explanación|0||0|\n"
        "~C|SUB01A#||Desmonte Norte|0||0|\n"
        "~C|SUB01B#||Terraplén Sur|0||0|\n"
        "~C|P_EXC1|m3|Excavación en desmonte mecánico|15.0||0|\n"
        "~C|P_EXC2|m3|Excavación y terraplén compactado|14.0||0|\n"
        "~D|OBRA##|CAP01#\\1\\1\\|\n"
        "~D|CAP01#|SUB01A#\\1\\1\\SUB01B#\\1\\1\\|\n"
        "~D|SUB01A#|P_EXC1\\1\\4000\\|\n"
        "~D|SUB01B#|P_EXC2\\1\\4000\\|\n"
    )


@pytest.fixture()
def isolated_env(tmp_path: Path):
    store = ProposalStore(persist_dir=tmp_path / "propuestas")
    server.set_proposal_store(store)
    server.set_excel_engine(None)
    server.set_project_adapter(None)
    try:
        yield tmp_path, store
    finally:
        server.set_proposal_store(None)
        server.set_excel_engine(None)
        server.set_project_adapter(None)


def test_resource_name_sanitization_removes_com_1101_chars() -> None:
    raw = "Oficial 1ª [cuadrilla A, B]; turno\tprincipal"
    clean = _sanitize_msproject_resource_name(raw, "MO1")
    for bad in ("[", "]", ",", ";", "\t", "\n"):
        assert bad not in clean


def test_apu_bc3_extraction_materials_and_atomic_com_dump(
    isolated_env: tuple[Path, ProposalStore],
) -> None:
    tmp_path, _store = isolated_env
    bc3_path = tmp_path / "apu_demo.bc3"
    bc3_path.write_text(_bc3_with_apu_and_special_chars(), encoding="utf-8")

    created = server.proponer_elementos_ejecucion(
        ruta_bc3=str(bc3_path),
        criterio_condensacion="subcapitulos",
        modo_red="secuencial",
        aplicar_criterio_ingenieril=True,
    )
    assert created["status"] == "ok"
    pid = created["propuesta_id"]

    # Consultar plan por defecto (APU mano de obra + maquinaria, sin materiales)
    rplan = server.planificar_recursos_propuesta(propuesta_id=pid, accion="consultar")
    assert rplan["status"] == "ok"
    assert rplan["apu_bc3_disponible"] is True
    assert rplan["resumen"]["elementos_desde_apu_bc3"] == 2
    assert rplan["resumen"]["elementos_desde_banco"] == 0
    assert rplan["resumen"]["sobreasignados_count"] == 0  # FS+0d consecutivos sin falso positivo
    assert "total_recursos_activos=" in summarize_tool_result("planificar_recursos_propuesta", rplan)

    cat_names = [r["nombre_recurso"] for r in rplan["catalogo_recursos"]]
    assert cat_names
    for nm in cat_names:
        for bad in ("[", "]", ",", ";"):
            assert bad not in nm

    # Activar materiales APU y volcar en modo conciliar_bac sin errores COM 1101
    rplan_mat = server.planificar_recursos_propuesta(
        propuesta_id=pid,
        accion="configurar",
        incluir_materiales_apu=True,
    )
    assert rplan_mat["status"] == "ok"
    assert any(r["tipo_recurso"] == "material" for r in rplan_mat["catalogo_recursos"])

    # Verificar que consultar_propuesta incluye recursos_previstos
    el_code = created["elementos_vista_previa"][0]["codigo_elemento"]
    det = server.consultar_propuesta_elementos(propuesta_id=pid, codigo_elemento=el_code)
    assert det["status"] == "ok"
    assert len(det["recursos_previstos"]["recursos"]) >= 2

    # Vista previa HITL incluye resumen_recursos
    preview = server.volcar_propuesta_ms_project(
        propuesta_id=pid,
        asignar_recursos=True,
        modo_coste_recursos="conciliar_bac",
        confirmado=False,
    )
    assert preview["status"] == "pending_confirmation"
    assert preview["proposed_action"]["asignar_recursos"] is True
    assert preview["proposed_action"]["resumen_recursos"]["total_asignaciones"] >= 4
    assert "Recursos:" in preview["message"]

    fake_proj = FakeCOMProject(name="ObraAPU.mpp", tasks=[])
    fake_app = FakeCOMApplication(active_project=fake_proj)
    server.set_project_adapter(DesktopCOMAdapter(com_loader=lambda: fake_app))

    dumped = server.volcar_propuesta_ms_project(
        propuesta_id=pid,
        asignar_recursos=True,
        modo_coste_recursos="conciliar_bac",
        confirmado=True,
    )
    assert dumped["status"] == "ok"
    assert dumped["resources_created"] == 3
    assert dumped["assignments_created"] == 6
    assert dumped["cost_reconciliation_mode"] == "conciliar_bac"
    assert dumped["total_cost"] == pytest.approx(created["bac_total_con_ci"], abs=0.05)

    op_tasks = [t for t in fake_proj.Tasks if not t.Summary and not t.Milestone]
    assert len(op_tasks) == 2
    for t in op_tasks:
        assert getattr(t, "EffortDriven", True) is False
        assert t.ResourceNames != ""
    assert "assignments_created=6" in summarize_tool_result("volcar_propuesta_ms_project", dumped)


def test_overalloc_detection_capacity_adjust_leveling_and_undo(
    isolated_env: tuple[Path, ProposalStore],
) -> None:
    tmp_path, _store = isolated_env
    bc3_path = tmp_path / "bank_demo.bc3"
    bc3_path.write_text(_bc3_without_apu_for_overalloc(), encoding="utf-8")

    created = server.proponer_elementos_ejecucion(
        ruta_bc3=str(bc3_path),
        criterio_condensacion="subcapitulos",
        modo_red="ninguna",
        aplicar_criterio_ingenieril=True,
    )
    assert created["status"] == "ok"
    pid = created["propuesta_id"]
    c1 = created["elementos_vista_previa"][0]["codigo_elemento"]
    c2 = created["elementos_vista_previa"][1]["codigo_elemento"]

    # Forzar 3 cuadrillas en cada EE concurrente -> pico 6 ud > cap máx 4 ud (sobreasignado!)
    server.editar_propuesta_elementos(
        propuesta_id=pid,
        operaciones=[
            {"accion": "modificar_elemento", "codigo_elemento": c1, "num_equipos": 3.0},
            {"accion": "modificar_elemento", "codigo_elemento": c2, "num_equipos": 3.0},
        ],
    )
    r_over = server.planificar_recursos_propuesta(propuesta_id=pid, accion="consultar")
    assert r_over["status"] == "ok"
    assert r_over["resumen"]["elementos_desde_banco"] == 2
    assert r_over["resumen"]["sobreasignados_count"] >= 1
    assert any(o["pico_unidades"] == pytest.approx(6.0) for o in r_over["sobreasignaciones"])

    # Editar factor de tarifa y comprobar undo
    base_cost = r_over["resumen"]["coste_recursos_estimado"]
    r_scaled = server.planificar_recursos_propuesta(
        propuesta_id=pid,
        accion="configurar",
        factor_tarifa=1.5,
    )
    assert r_scaled["status"] == "ok"
    assert r_scaled["resumen"]["coste_recursos_estimado"] > base_cost
    assert server.editar_propuesta_elementos(propuesta_id=pid, accion="deshacer")["status"] == "ok"
    r_reverted = server.planificar_recursos_propuesta(propuesta_id=pid, accion="consultar")
    assert r_reverted["resumen"]["coste_recursos_estimado"] == pytest.approx(base_cost, abs=0.05)

    # Remedio 1: ajustar capacidad máxima al pico
    r_cap = server.planificar_recursos_propuesta(
        propuesta_id=pid, accion="ajustar_capacidad_al_pico"
    )
    assert r_cap["status"] == "ok"
    assert r_cap["resumen"]["sobreasignados_count"] == 0

    # Deshacer capacidad y probar Remedio 2: nivelar frentes concurrentes (FC)
    assert server.editar_propuesta_elementos(propuesta_id=pid, accion="deshacer")["status"] == "ok"
    r_lvl = server.planificar_recursos_propuesta(
        propuesta_id=pid, accion="nivelar_sobreasignaciones"
    )
    assert r_lvl["status"] == "ok"
    assert r_lvl["resumen"]["sobreasignados_count"] == 0
    # Verificar que se añadió vínculo FC entre los dos frentes
    det_c2 = server.consultar_propuesta_elementos(propuesta_id=pid, codigo_elemento=c2)
    assert any(c1 in p for p in det_c2["elemento"]["predecesoras_internas"])

    # Deshacer nivelación restaura red paralela con sobreasignación
    assert server.editar_propuesta_elementos(propuesta_id=pid, accion="deshacer")["status"] == "ok"
    r_back = server.planificar_recursos_propuesta(propuesta_id=pid, accion="consultar")
    assert r_back["resumen"]["sobreasignados_count"] >= 1


def test_dump_cost_modes_solo_horas_coste_recursos_and_disabled(
    isolated_env: tuple[Path, ProposalStore],
) -> None:
    tmp_path, _store = isolated_env
    bc3_path = tmp_path / "modes_demo.bc3"
    bc3_path.write_text(_bc3_with_apu_and_special_chars(), encoding="utf-8")
    created = server.proponer_elementos_ejecucion(
        ruta_bc3=str(bc3_path),
        criterio_condensacion="subcapitulos",
        modo_red="secuencial",
    )
    pid = created["propuesta_id"]

    # Modo solo_horas: StandardRate=0, Work>0, Task.Cost == BAC
    proj_h = FakeCOMProject(name="SoloHoras.mpp", tasks=[])
    server.set_project_adapter(DesktopCOMAdapter(com_loader=lambda: FakeCOMApplication(proj_h)))
    res_h = server.volcar_propuesta_ms_project(
        propuesta_id=pid,
        asignar_recursos=True,
        modo_coste_recursos="solo_horas",
        confirmado=True,
    )
    assert res_h["status"] == "ok"
    assert res_h["total_cost"] == pytest.approx(created["bac_total_con_ci"], abs=0.05)
    assert all(float(r.StandardRate or 0.0) == 0.0 for r in proj_h.Resources)
    assert any(float(r.Work or 0.0) > 0.0 for r in proj_h.Resources)

    # Modo coste_recursos: FixedCost=0, Task.Cost == sum(Assignment.Cost)
    proj_c = FakeCOMProject(name="CosteRec.mpp", tasks=[])
    server.set_project_adapter(DesktopCOMAdapter(com_loader=lambda: FakeCOMApplication(proj_c)))
    res_c = server.volcar_propuesta_ms_project(
        propuesta_id=pid,
        asignar_recursos=True,
        modo_coste_recursos="coste_recursos",
        confirmado=True,
    )
    assert res_c["status"] == "ok"
    op_c = [t for t in proj_c.Tasks if not t.Summary and not t.Milestone]
    for t in op_c:
        asg_sum = sum(float(a.Cost or 0.0) for a in t.Assignments if a is not None)
        assert float(t.FixedCost or 0.0) == 0.0
        assert float(t.Cost or 0.0) == pytest.approx(asg_sum, abs=0.05)

    # asignar_recursos=False: no crea recursos
    proj_n = FakeCOMProject(name="SinRec.mpp", tasks=[])
    server.set_project_adapter(DesktopCOMAdapter(com_loader=lambda: FakeCOMApplication(proj_n)))
    res_n = server.volcar_propuesta_ms_project(
        propuesta_id=pid,
        asignar_recursos=False,
        confirmado=True,
    )
    assert res_n["status"] == "ok"
    assert res_n["resources_created"] == 0
    assert res_n["assignments_created"] == 0
    assert len(list(proj_n.Resources)) == 0


def test_pbl_chapter_020201_bank_resources(
    isolated_env: tuple[Path, ProposalStore],
) -> None:
    created = server.proponer_elementos_ejecucion(
        hoja="PBL ",
        codigo_capitulo="02.02.01",
        criterio_condensacion="subcapitulos",
        modo_red="constructiva",
        aplicar_criterio_ingenieril=True,
    )
    if created.get("status") != "ok":
        pytest.skip(f"Plantilla Excel no disponible: {created.get('message')}")
    pid = created["propuesta_id"]

    rplan = server.planificar_recursos_propuesta(propuesta_id=pid, accion="consultar")
    assert rplan["status"] == "ok"
    assert rplan["resumen"]["elementos_desde_banco"] == created["total_elementos_ejecucion"]
    assert rplan["resumen"]["total_horas_trabajo"] > 0.0
    assert rplan["resumen"]["total_asignaciones"] >= created["total_elementos_ejecucion"]


def test_validate_wbs_rejects_resources_on_summary_node() -> None:
    with pytest.raises(MSProjectAdapterError) as exc_info:
        validate_wbs_tree_import_request(
            nodes=[
                {
                    "code": "CAP1",
                    "name": "Capítulo 1",
                    "task_type": "resumen",
                    "relative_level": 0,
                    "resource_assignments": [
                        {"nombre_recurso": "Cuadrilla X", "tipo_recurso": "trabajo", "unidades": 1.0}
                    ],
                },
                {"code": "T1", "name": "Tarea 1", "task_type": "normal", "relative_level": 1},
            ]
        )
    assert exc_info.value.error_code == "cannot_assign_resource_to_summary"


@pytest.mark.asyncio
async def test_inspector_html_contains_resources_modal_controls(
    isolated_env: tuple[Path, ProposalStore],
) -> None:
    tmp_path, _store = isolated_env
    app = create_inspector_app(
        dotenv_path=tmp_path / ".env",
        bc3_upload_dir=tmp_path / "bc3_imports",
    )
    transport = httpx.ASGITransport(app=app)
    async with httpx.AsyncClient(transport=transport, base_url="http://test") as client:
        res = await client.get("/")
    assert res.status_code == 200
    html = res.text
    for token in (
        "resPropBtn",
        "resourcesModal",
        "dumpAsignarRecursos",
        "dumpModoCosteRecursos",
        "planificar_recursos_propuesta",
        "ajustar_capacidad_al_pico",
        "nivelar_sobreasignaciones",
    ):
        assert token in html
