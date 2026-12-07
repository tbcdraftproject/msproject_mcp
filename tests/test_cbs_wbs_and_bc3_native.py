"""Pruebas de lector nativo FIEBDC-3 (.bc3), condensación CBS–WBS, Regla 1 y trazabilidad."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

import pytest

from msproject_mcp import server
from msproject_mcp.bc3_parser import parse_bc3_file
from msproject_mcp.cbs_wbs_condenser import condensar_cbs_a_elementos_ejecucion
from msproject_mcp.gemini_client import MSProjectGeminiOrchestrator
from msproject_mcp.project_adapter import (
    DesktopCOMAdapter,
    ProjectOnlineCSOMAdapter,
    ProjectOnlineConfig,
    validate_wbs_tree_import_request,
)
from tests.conftest import FakeCOMApplication, FakeCOMProject
from tests.test_summary_and_milestones import (
    _FakeCandidate,
    _FakeContent,
    _FakeFunctionCall,
    _FakeGenerateResponse,
    _FakePart,
    _RecordingCSOMTransport,
    _StubGenAIClient,
)


def _sample_native_bc3_text(charset_tag: str = "ANSI") -> str:
    return (
        f"~V|TBC|FIEBDC-3/2024\\07122026|PrestoDemo|Obra Civil Estación||{charset_tag}|2|\n"
        "~K|\\2\\2\\3\\2\\2\\2\\2\\2\\EUR|6\\13\\6\\0\\21|\n"
        "~C|OBRA##||Estación y Urbanización Sector Sur|0|07122026|0|\n"
        "~C|CAP01#||Cimentación y Estructura de Estación|0|07122026|0|\n"
        "~C|SUB01A#||Subestructura Planta Baja y Primera|0|07122026|0|\n"
        "~C|SUB01B#||Instalación de Bombeo|0|07122026|0|\n"
        "~C|P001|m3|Cimentación hormigón armado HA-30|0|07122026|0|\n"
        "~C|P002|ud|Estación de bombeo sumergible|2500.0|07122026|0|\n"
        "~C|MO_OFI|h|Oficial 1ª estructura|24.0|07122026|1|\n"
        "~C|MQ_BOM|h|Autobomba de hormigón|90.0|07122026|2|\n"
        "~C|MT_HOR|m3|Hormigón HA-30 puesto en obra|95.0|07122026|3|\n"
        "~D|OBRA##|CAP01#\\1\\1\\|\n"
        "~D|CAP01#|SUB01A#\\1\\1\\SUB01B#\\1\\1\\|\n"
        "~D|SUB01A#|P001\\\\|\n"
        "~D|SUB01B#|P002\\1\\2\\|\n"
        "~D|P001|MO_OFI\\1\\1.5\\MQ_BOM\\1\\0.25\\MT_HOR\\1\\1.05\\|\n"
        "~M|SUB01A#\\P001|1|100|"
        "0\\[ZONA:Planta Baja] DGC_PRE_05_PartidaXMedicion=Z1\\40\\\\\\\\"
        "0\\[ZONA:Planta Primera] DGC_PRE_05_PartidaXMedicion=Z2\\60\\\\\\\\"
        "1\\Subtotal ignorado\\100\\\\\\\\|\n"
        "~M|SUB01B#\\P002|1|2|0\\[ZONA:Planta Baja] Bombeo cámara\\2\\\\\\\\|\n"
        "~T|P001|Hormigón armado vibrado y curado según Código Estructural.|\n"
        "~L|P001|Pliego técnico de hormigón estructural|\n"
    )


@pytest.fixture()
def isolated_cbs(tmp_path: Path, monkeypatch: pytest.MonkeyPatch):
    try:
        yield tmp_path, monkeypatch
    finally:
        server.set_excel_engine(None)
        server.set_project_adapter(None)


def test_native_bc3_parser_records_v_k_c_d_m_t_encodings_and_apu(
    isolated_cbs: tuple[Path, pytest.MonkeyPatch],
) -> None:
    tmp_path, _ = isolated_cbs
    # 1. Codificación CP1252
    bc3_1252 = tmp_path / "obra_cp1252.bc3"
    bc3_1252.write_bytes(_sample_native_bc3_text("ANSI").encode("cp1252"))
    res_1252 = server.analizar_archivo_bc3(
        ruta_bc3=str(bc3_1252),
        naturaleza="todos",
        incluir_mediciones_y_apu=True,
    )
    assert res_1252["status"] == "ok"
    assert res_1252["encoding_used"] == "cp1252"
    assert res_1252["header"]["version_formato"] == "FIEBDC-3/2024"
    assert res_1252["coefficients"]["coef_costes_indirectos"] == pytest.approx(1.06)
    assert res_1252["pliegos_count"] == 1
    assert res_1252["zonas_detectadas"] == ["Planta Baja", "Planta Primera"]

    # Precio unitario de P001 calculado desde APU: 1.5*24 + 0.25*90 + 1.05*95 = 36 + 22.5 + 99.75 = 158.25
    # Cantidad medida de P001 (sin duplicar el subtotal tipo=1): 40 + 60 = 100
    # P001 PEM = 15825.00; P002 PEM = 2 * 2500 = 5000.00 -> Total PEM = 20825.00
    assert res_1252["total_pem"] == pytest.approx(20825.0)
    assert res_1252["total_con_ci"] == pytest.approx(round(20825.0 * 1.06, 2))

    p001 = next(i for i in res_1252["items"] if i["codigo"] == "P001")
    assert p001["cantidad"] == pytest.approx(100.0)
    assert p001["precio_unitario_pem"] == pytest.approx(158.25)
    assert p001["recurso_critico_codigo"] == "MO_OFI"
    assert p001["recurso_critico_horas_por_ud"] == pytest.approx(1.5)
    assert p001["lineas_medicion"][0]["etiqueta_zona_o_edt"] == "Planta Baja"
    assert (
        p001["lineas_medicion"][0]["parametro_bim"] == "DGC_PRE_05_PartidaXMedicion=Z1"
    )
    assert "Código Estructural" in p001["texto_descriptivo"]

    # Filtro por capítulo no punteado CAP01 debe traer descendientes SUB01A, SUB01B, P001, P002
    cap01_res = server.analizar_archivo_bc3(
        ruta_bc3=str(bc3_1252),
        capitulo="CAP01",
        naturaleza="partidas",
    )
    assert [i["codigo"] for i in cap01_res["items"]] == ["P001", "P002"]

    # 2. Codificación CP850 (DOS) autodetectada desde ~V
    bc3_850 = tmp_path / "obra_cp850.bc3"
    bc3_850.write_bytes(_sample_native_bc3_text("850").encode("cp850"))
    res_850 = server.analizar_archivo_bc3(
        ruta_bc3=str(bc3_850),
        texto="estacion bombeo",
        naturaleza="partidas",
    )
    assert res_850["status"] == "ok"
    assert res_850["encoding_used"] == "cp850"
    assert [i["codigo"] for i in res_850["items"]] == ["P002"]


def test_condensation_parallel_max_vs_sequential_sum_formulas_in_formualizer(
    isolated_cbs: tuple[Path, pytest.MonkeyPatch],
) -> None:
    tmp_path, _ = isolated_cbs
    bc3_path = tmp_path / "estructura_planta.bc3"
    bc3_path.write_text(
        "~V|TBC|FIEBDC-3/2020|Test|Estructura||UTF-8|2|\n"
        "~K|\\2\\2\\3\\2\\2\\2\\2\\2\\EUR|0\\0\\0\\0\\0|\n"
        "~C|ROOT##||Edificio Piloto|0||0|\n"
        "~C|EST#||Estructura Planta Primera|0||0|\n"
        "~C|ENCO|m2|Encofrado losa planta 1ª|50||0|\n"
        "~C|FERR|kg|Acero corrugado B500S|2.5||0|\n"
        "~C|HORM|m3|Hormigón HA-25 vertido|110||0|\n"
        "~D|ROOT##|EST#\\1\\1\\|\n"
        "~D|EST#|ENCO\\1\\400\\FERR\\1\\12000\\HORM\\1\\180\\|\n",
        encoding="utf-8",
    )
    doc = parse_bc3_file(bc3_path)

    # 1. Relación interna PARALELA: D(E_k) = max(400/(50*2)=4, 12000/(1000*2)=6, 180/(45*2)=2) = 6.0 días
    plan_par = condensar_cbs_a_elementos_ejecucion(
        bc3_doc=doc,
        codigo_capitulo="EST",
        criterio_condensacion="subcapitulos",
        relacion_interna="paralelo",
        num_equipos=2.0,
        rendimientos_por_partida={"ENCO": 50.0, "FERR": 1000.0, "HORM": 45.0},
    )
    assert plan_par["status"] == "ok"
    el_par = plan_par["elementos"][0]
    assert el_par["duracion_dias"] == pytest.approx(6.0)
    assert el_par["partida_conductora_codigo"] == "FERR"
    assert el_par["bac_coste_con_ci"] == pytest.approx(400 * 50 + 12000 * 2.5 + 180 * 110)

    # 2. Relación interna SECUENCIAL: D(E_k) = 4 + 6 + 2 = 12.0 días
    plan_seq = condensar_cbs_a_elementos_ejecucion(
        bc3_doc=doc,
        codigo_capitulo="EST",
        criterio_condensacion="subcapitulos",
        relacion_interna="secuencial",
        num_equipos=2.0,
        rendimientos_por_partida={"ENCO": 50.0, "FERR": 1000.0, "HORM": 45.0},
    )
    assert plan_seq["status"] == "ok"
    assert plan_seq["elementos"][0]["duracion_dias"] == pytest.approx(12.0)

    # 3. División por cero en R_i captura #DIV/0! desde formualizer
    plan_div0 = condensar_cbs_a_elementos_ejecucion(
        bc3_doc=doc,
        codigo_capitulo="EST",
        rendimientos_por_partida={"FERR": 0.0},
    )
    assert plan_div0["status"] == "error"
    assert plan_div0["error_code"] == "excel_formula_error"
    assert any(err["error_excel"] == "#DIV/0!" for err in plan_div0["errores_formula"])

    # 4. Duración desde recurso crítico APU nativo .bc3: 16 ud * 2 h/ud / 8 h/día = 4.0 días
    bc3_apu = tmp_path / "apu_critico.bc3"
    bc3_apu.write_text(
        "~V|TBC|FIEBDC-3/2020|Test|APU||UTF-8|2|\n"
        "~K|\\2\\2\\3\\2\\2\\2\\2\\2\\EUR|0\\0\\0\\0\\0|\n"
        "~C|ROOT##||Obra APU|0||0|\n"
        "~C|CAP#||Instalaciones|0||0|\n"
        "~C|INST1|ud|Cuadro eléctrico|500||0|\n"
        "~C|OF_ELE|h|Oficial electricista|30||1|\n"
        "~D|ROOT##|CAP#\\1\\1\\|\n"
        "~D|CAP#|INST1\\1\\16\\|\n"
        "~D|INST1|OF_ELE\\1\\2\\|\n",
        encoding="utf-8",
    )
    plan_apu = condensar_cbs_a_elementos_ejecucion(
        bc3_doc=parse_bc3_file(bc3_apu),
        codigo_capitulo="CAP",
        horas_jornada=8.0,
        num_equipos=1.0,
        usar_rendimiento_apu_bc3=True,
    )
    assert plan_apu["status"] == "ok"
    assert plan_apu["elementos"][0]["duracion_dias"] == pytest.approx(4.0)
    assert (
        plan_apu["elementos"][0]["partidas_detalle"][0]["modo_duracion_componente"]
        == "apu_bc3_recurso_critico"
    )


def test_condensation_cross_chapter_subcontract_lots_and_constructive_systems_excel(
    isolated_cbs: tuple[Path, pytest.MonkeyPatch],
) -> None:
    # 1. Lotes de subcontrata transversales entre capítulos distintos (01.02 + 02.02.01.02/03)
    manual_lots = server.condensar_elementos_ejecucion_ms_project(
        hoja="PBL ",
        criterio_condensacion="personalizado",
        elementos_ejecucion=[
            {
                "codigo_elemento": "EE-TIE-ESTR",
                "nombre": "Lote Subcontrata Excavación y Tierras",
                "subcontrata_o_lote": "UTE Movimiento de Tierras",
                "codigos_partidas": ["C320a0e", "C330d0bcbe", "C330e0bcbe", "C65800ad"],
                "relacion_interna": "paralelo",
            },
            {
                "codigo_elemento": "EE-PTE-DILAR",
                "nombre": "Lote Subcontrata Pilas, Estribos y Tablero Dilar",
                "subcontrata_o_lote": "Estructuras Especiales S.A.",
                "codigos_capitulos": ["02.02.01.02", "02.02.01.03"],
                "relacion_interna": "secuencial",
            },
        ],
        confirmado=False,
    )
    assert manual_lots["status"] == "pending_confirmation"
    prop = manual_lots["proposed_action"]
    assert prop["operation"] == "condense_cbs_to_wbs_elements"
    assert prop["total_elementos_ejecucion"] == 2
    assert prop["ratio_condensacion"] > 2.0
    assert prop["cobertura_presupuestaria_pct"] == pytest.approx(100.0)

    # 2. Clasificación automática lotes_subcontrata en alcance multicanal 01 + 02.02
    auto_lots = server.condensar_elementos_ejecucion_ms_project(
        hoja="PBL ",
        codigos_capitulos=["01", "02.02"],
        criterio_condensacion="lotes_subcontrata",
        confirmado=False,
    )
    assert auto_lots["status"] == "pending_confirmation"
    prop_auto = auto_lots["proposed_action"]
    assert prop_auto["total_elementos_ejecucion"] <= 9
    assert prop_auto["ratio_condensacion"] > 2.0
    assert prop_auto["cobertura_presupuestaria_pct"] == pytest.approx(100.0)

    # 3. Clasificación automática sistemas_constructivos sobre 02.02
    sys_plan = server.condensar_elementos_ejecucion_ms_project(
        hoja="PBL ",
        codigo_capitulo="02.02",
        criterio_condensacion="sistemas_constructivos",
        confirmado=False,
    )
    assert sys_plan["status"] == "pending_confirmation"
    prop_sys = sys_plan["proposed_action"]
    assert prop_sys["cobertura_presupuestaria_pct"] == pytest.approx(100.0)
    assert prop_sys["ratio_condensacion"] > 2.0


def test_condensation_spatial_zonification_weights_and_bc3_measurement_lines(
    isolated_cbs: tuple[Path, pytest.MonkeyPatch],
) -> None:
    tmp_path, _ = isolated_cbs
    # 1. Zonificación proporcional por pesos (0.4 + 0.6) en Excel 01.02 cuadra BAC exacto
    zoned_excel = server.condensar_elementos_ejecucion_ms_project(
        hoja="PBL ",
        codigo_capitulo="01.02",
        criterio_condensacion="zonificacion",
        zonas=[
            {"codigo_zona": "Z-NORTE", "nombre": "Sector Norte", "peso": 0.4},
            {"codigo_zona": "Z-SUR", "nombre": "Sector Sur", "peso": 0.6},
        ],
        confirmado=False,
    )
    assert zoned_excel["status"] == "pending_confirmation"
    prop_z = zoned_excel["proposed_action"]
    assert prop_z["total_elementos_ejecucion"] == 2
    assert prop_z["cobertura_presupuestaria_pct"] == pytest.approx(100.0)
    assert prop_z["bac_total_con_ci"] == pytest.approx(prop_z["coste_alcance_origen_con_ci"])

    # 2. Exceso de medición (> 100%) debe disparar error cbs_over_allocation
    over_alloc = server.condensar_elementos_ejecucion_ms_project(
        hoja="PBL ",
        codigo_capitulo="01.02",
        criterio_condensacion="zonificacion",
        zonas=[
            {"nombre": "Sector A", "peso": 0.7},
            {"nombre": "Sector B", "peso": 0.6},
        ],
        confirmado=False,
    )
    assert over_alloc["status"] == "error"
    assert over_alloc["error_code"] == "cbs_over_allocation"

    # 3. Zonificación automática desde líneas ~M del archivo .bc3 + volcado DAG con predecesoras_internas
    bc3_path = tmp_path / "zonas_m.bc3"
    bc3_path.write_text(_sample_native_bc3_text("UTF-8"), encoding="utf-8")

    project = FakeCOMProject(name="ZonasBC3.mpp", enforce_readonly_summary=True)
    server.set_project_adapter(
        DesktopCOMAdapter(com_loader=lambda: FakeCOMApplication(project))
    )

    dag_plan = server.condensar_elementos_ejecucion_ms_project(
        ruta_bc3=str(bc3_path),
        criterio_condensacion="personalizado",
        elementos_ejecucion=[
            {
                "codigo_elemento": "PB-EST",
                "nombre": "Planta Baja - Estructura y Bombeo",
                "zona": "Planta Baja",
                "filtro_medicion_zona": "Planta Baja",
                "codigos_partidas": ["P001", "P002"],
                "relacion_interna": "paralelo",
            },
            {
                "codigo_elemento": "P1-EST",
                "nombre": "Planta Primera - Estructura",
                "zona": "Planta Primera",
                "filtro_medicion_zona": "Planta Primera",
                "codigos_partidas": ["P001"],
                "relacion_interna": "paralelo",
                "predecesoras_internas": ["PB-EST"],
            },
        ],
        confirmado=True,
    )
    assert dag_plan["status"] == "ok"
    assert dag_plan["cbs_condensation_plan"]["cobertura_presupuestaria_pct"] == pytest.approx(100.0)
    ops = [c for c in dag_plan["created_tasks"] if c["task_type"] == "normal"]
    miles = [c for c in dag_plan["created_tasks"] if c["task_type"] == "hito"]
    assert ops[1]["predecessors"] == str(ops[0]["task_id"])
    assert miles[0]["predecessors"] == str(ops[1]["task_id"])

    # 4. Verificar detección de ciclo DAG en validate_wbs_tree_import_request
    from msproject_mcp.project_adapter import MSProjectAdapterError

    with pytest.raises(MSProjectAdapterError) as exc_info:
        validate_wbs_tree_import_request(
            nodes=[
                {"code": "R", "name": "Raíz", "task_type": "resumen", "relative_level": 0},
                {"code": "A", "name": "A", "task_type": "normal", "relative_level": 1, "duration_days": 2, "predecessor_codes": ["B"]},
                {"code": "B", "name": "B", "task_type": "normal", "relative_level": 1, "duration_days": 3, "predecessor_codes": ["A"]},
            ]
        )
    assert exc_info.value.error_code == "wbs_dependency_cycle"


def test_cbs_wbs_traceability_in_ms_project_notes_status_report_and_cpm(
    isolated_cbs: tuple[Path, pytest.MonkeyPatch],
) -> None:
    project = FakeCOMProject(name="TrazabilidadCBS.mpp", enforce_readonly_summary=True)
    server.set_project_adapter(
        DesktopCOMAdapter(com_loader=lambda: FakeCOMApplication(project))
    )

    preview = server.condensar_elementos_ejecucion_ms_project(
        hoja="PBL ",
        codigo_capitulo="02.02.01",
        criterio_condensacion="subcapitulos",
        relacion_interna="paralelo",
        confirmado=False,
    )
    assert preview["status"] == "pending_confirmation"
    assert preview["proposed_action"]["total_elementos_ejecucion"] == 3
    assert preview["proposed_action"]["total_partidas_alcance_origen"] == 26
    assert len([t for t in project.Tasks if t is not None]) == 0

    executed = server.condensar_elementos_ejecucion_ms_project(
        hoja="PBL ",
        codigo_capitulo="02.02.01",
        criterio_condensacion="subcapitulos",
        relacion_interna="paralelo",
        confirmado=True,
    )
    assert executed["status"] == "ok"
    assert executed["operational_tasks_created"] == 3

    # Comprobar [CBS_TRACE:{...}] en Task.Notes de los elementos creados
    com_ops = [t for t in project.Tasks if t is not None and not t.Summary and not t.Milestone]
    assert len(com_ops) == 3
    assert all("[CBS_TRACE:" in t.Notes for t in com_ops)

    # Marcar la cadena como crítica para comprobar critical_path_cbs_codes en el informe
    for t in com_ops:
        t.Critical = True

    status_report = json.loads(server.generar_informe_estado_proyecto())
    assert status_report["status"] == "ok"
    assert status_report["cbs_linked_tasks_count"] == 3
    assert status_report["total_condensed_partidas_count"] == 26
    assert status_report["unique_cbs_partida_codes_count"] == 23
    assert status_report["cbs_traced_cost"] == pytest.approx(1449827.25)
    assert status_report["critical_path_cbs_codes"] == [
        "02.02.01.01",
        "02.02.01.02",
        "02.02.01.03",
    ]


@pytest.mark.asyncio
async def test_rule1_blocks_degenerate_1to1_condensation_and_csom_gemini_hitl_flow(
    isolated_cbs: tuple[Path, pytest.MonkeyPatch],
) -> None:
    # 1. Bloqueo Regla 1 ante intento de crear 16 elementos 1:1 en condensar_elementos_ejecucion_ms_project
    from msproject_mcp.excel_engine import ExcelCalculationEngine

    eng = ExcelCalculationEngine()
    p_search = eng.buscar_presupuesto(hoja="PBL ", capitulo="02.02.01", naturaleza="partidas", limite=20)
    sixteen_codes = [item["codigo"] for item in p_search["items"][:16]]
    degenerate = [
        {"codigo_elemento": f"E{i+1}", "nombre": f"Partida {c}", "codigos_partidas": [c]}
        for i, c in enumerate(sixteen_codes)
    ]
    blocked = server.condensar_elementos_ejecucion_ms_project(
        hoja="PBL ",
        codigo_capitulo="02.02.01",
        criterio_condensacion="personalizado",
        elementos_ejecucion=degenerate,
        confirmado=False,
    )
    assert blocked["status"] == "error"
    assert blocked["error_code"] == "cbs_1to1_mapping_blocked"

    # 2. Volcado CSOM verificando Notes con [CBS_TRACE] y enlaces en Draft/TaskLinks/add
    transport = _RecordingCSOMTransport()
    server.set_project_adapter(
        ProjectOnlineCSOMAdapter(
            config=ProjectOnlineConfig(
                site_url="https://contoso.sharepoint.com/sites/pwa",
                project_id="proj-cbs-csom",
                bearer_token="fake-token",
            ),
            http_transport=transport,
        )
    )
    csom_out = server.condensar_elementos_ejecucion_ms_project(
        hoja="PBL ",
        codigo_capitulo="02.02.01",
        criterio_condensacion="subcapitulos",
        confirmado=True,
    )
    assert csom_out["status"] == "ok"
    assert csom_out["operational_tasks_created"] == 3
    task_payloads = [
        p
        for m, u, p in transport.calls
        if m == "POST" and u.endswith("/Draft/Tasks/add") and p is not None
    ]
    traced_payloads = [p for p in task_payloads if "[CBS_TRACE:" in str(p.get("Notes") or "")]
    assert len(traced_payloads) == 3

    # 3. Bucle HITL de Gemini para condensar_elementos_ejecucion_ms_project
    project = FakeCOMProject(name="GeminiCBS.mpp", enforce_readonly_summary=True)
    server.set_project_adapter(
        DesktopCOMAdapter(com_loader=lambda: FakeCOMApplication(project))
    )
    stub_client = _StubGenAIClient(
        responses=[
            _FakeGenerateResponse(
                candidates=[
                    _FakeCandidate(
                        content=_FakeContent(
                            parts=[
                                _FakePart(
                                    function_call=_FakeFunctionCall(
                                        name="condensar_elementos_ejecucion_ms_project",
                                        args={
                                            "hoja": "PBL ",
                                            "codigo_capitulo": "02.02.01",
                                            "criterio_condensacion": "subcapitulos",
                                            "relacion_interna": "paralelo",
                                            "confirmado": False,
                                        },
                                    )
                                )
                            ]
                        )
                    )
                ]
            ),
            _FakeGenerateResponse(
                candidates=[
                    _FakeCandidate(
                        content=_FakeContent(
                            parts=[_FakePart(text="Condensación ejecutada en MS Project.")]
                        )
                    )
                ],
                text="Condensación ejecutada en MS Project.",
            ),
        ]
    )
    orchestrator = MSProjectGeminiOrchestrator(genai_client=stub_client, in_process=True)
    proposals: list[dict[str, Any]] = []

    def _approve(prop: dict[str, Any]) -> bool:
        proposals.append(prop)
        return True

    gem_res = await orchestrator.run_prompt(
        "Condensa el capítulo 02.02.01 por subcapítulos en MS Project.",
        confirmation_handler=_approve,
    )
    assert len(proposals) == 1
    assert proposals[0]["operation"] == "condense_cbs_to_wbs_elements"
    assert any(
        c["name"] == "condensar_elementos_ejecucion_ms_project"
        and c["args"].get("confirmado") is True
        and c["result"].get("status") == "ok"
        for c in gem_res.tool_calls_executed
    )

    # 4. Recurso de conocimiento de dominio
    know = json.loads(server.obtener_base_conocimiento_cbs_wbs_recurso())
    assert know["status"] == "ok"
    assert len(know["criterios_condensacion_cbs_wbs"]) == 4
    assert len(know["reglas_operativas_mcp"]) == 5
