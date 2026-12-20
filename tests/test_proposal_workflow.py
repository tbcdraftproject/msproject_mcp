"""Pruebas del flujo editable BC3/Excel → Propuesta EE → Consulta/Cuestionamiento → Edición → Volcado MS Project."""

from __future__ import annotations

import base64
import io
import json
import zipfile
from pathlib import Path
from typing import Any
from urllib.parse import quote

import httpx
import pytest

from msproject_mcp import server, summarize_tool_result
from msproject_mcp.gemini_client import create_in_process_mcp_session
from msproject_mcp.inspector import create_inspector_app
from msproject_mcp.project_adapter import DesktopCOMAdapter
from msproject_mcp.proposal_store import ProposalStore
from tests.conftest import FakeCOMApplication, FakeCOMProject


def _multi_chapter_bc3_with_dups() -> str:
    """BC3 con 3 subcapítulos, código repetido P_REP en 2 subcapítulos, hormigón y hamaca LOE."""
    return (
        "~V|TBC|FIEBDC-3/2024\\07122026|TestProp|Estación y Vial Demo||UTF-8|2|\n"
        "~K|\\2\\2\\3\\2\\2\\2\\2\\2\\EUR|6\\13\\6\\0\\21|\n"
        "~C|OBRA##||Obra Demo Editable|0|07122026|0|\n"
        "~C|CAP01#||Estructura y Cimentación|0|07122026|0|\n"
        "~C|SUB01A#||Zapata y Armadura Norte|0|07122026|0|\n"
        "~C|SUB01B#||Pila y Hormigón Sur|0|07122026|0|\n"
        "~C|CAP02#||Servicios y Apoyo de Obra|0|07122026|0|\n"
        "~C|P_HORM|m3|Hormigón armado HA-30 en zapata|120.0|07122026|0|\n"
        "~C|P_ENCO|m2|Encofrado metálico vertical|40.0|07122026|0|\n"
        "~C|P_ACERO|kg|Acero corrugado B500S|2.2|07122026|0|\n"
        "~C|P_REP|m3|Excavación en zanja mecánica|15.0|07122026|0|\n"
        "~C|P_LOE|mes|Alquiler caseta vigilancia y apoyo|2000.0|07122026|0|\n"
        "~D|OBRA##|CAP01#\\1\\1\\CAP02#\\1\\1\\|\n"
        "~D|CAP01#|SUB01A#\\1\\1\\SUB01B#\\1\\1\\|\n"
        "~D|SUB01A#|P_HORM\\1\\150\\P_ENCO\\1\\300\\P_REP\\1\\200\\|\n"
        "~D|SUB01B#|P_ACERO\\1\\10000\\P_REP\\1\\100\\|\n"
        "~D|CAP02#|P_LOE\\1\\12\\|\n"
    )


def _large_1to1_bc3(count: int = 18) -> str:
    lines = [
        "~V|TBC|FIEBDC-3/2024|Test1to1|Obra Grande||UTF-8|2|",
        "~K|\\2\\2\\3\\2\\2\\2\\2\\2\\EUR|0\\0\\0\\0\\0|",
        "~C|OBRA##||Obra Grande|0||0|",
        "~C|CAP01#||Capítulo Único|0||0|",
    ]
    decomp: list[str] = []
    for i in range(1, count + 1):
        code = f"P{i:02d}"
        lines.append(f"~C|{code}|m3|Partida excavación bloque {i}|20.0||0|")
        decomp.append(f"{code}\\1\\100\\")
    lines.append("~D|OBRA##|CAP01#\\1\\1\\|")
    lines.append("~D|CAP01#|" + "".join(decomp) + "|")
    return "\n".join(lines) + "\n"


@pytest.fixture()
def isolated_proposal_env(tmp_path: Path):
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


def test_proposal_lifecycle_consult_question_edit_rollback_undo_and_dump(
    isolated_proposal_env: tuple[Path, ProposalStore],
) -> None:
    tmp_path, _store = isolated_proposal_env
    bc3_path = tmp_path / "obra_demo.bc3"
    bc3_path.write_text(_multi_chapter_bc3_with_dups(), encoding="utf-8")

    # 1. Crear propuesta desde BC3 nativo
    created = server.proponer_elementos_ejecucion(
        ruta_bc3=str(bc3_path),
        criterio_condensacion="subcapitulos",
        modo_red="secuencial",
        aplicar_criterio_ingenieril=True,
    )
    assert created["status"] == "ok"
    pid = created["propuesta_id"]
    assert pid == "PROP-0001"
    assert created["version"] == 1
    assert created["cobertura_presupuestaria_pct"] == pytest.approx(100.0)
    assert created["total_elementos_ejecucion"] == 3
    assert created["total_partidas_alcance_origen"] == 6
    assert created["total_observaciones_cuestionables"] >= 1
    assert "propuesta_id=PROP-0001" in summarize_tool_result("proponer_elementos_ejecucion", created)

    # 2. Consultar listado, filtros y detalle con justificación + contrafactual MAX vs SUM
    listed = server.consultar_propuesta_elementos(listar_propuestas=True)
    assert listed["status"] == "ok"
    assert listed["total_propuestas"] == 1
    assert listed["propuesta_activa_id"] == pid

    by_cap = server.consultar_propuesta_elementos(propuesta_id=pid, capitulo="SUB01A")
    assert len(by_cap["elementos_vista_previa"]) == 1
    ee_a = by_cap["elementos_vista_previa"][0]["codigo_elemento"]

    by_txt = server.consultar_propuesta_elementos(propuesta_id=pid, texto="acero")
    assert len(by_txt["elementos_vista_previa"]) == 1
    ee_b = by_txt["elementos_vista_previa"][0]["codigo_elemento"]

    detail_a = server.consultar_propuesta_elementos(propuesta_id=pid, codigo_elemento=ee_a)
    assert detail_a["status"] == "ok"
    just = detail_a["justificacion_ingenieril"]
    assert just["duracion_si_secuencial_dias"] > just["duracion_si_paralelo_dias"]
    assert "Partida conductora" in just["justificacion_texto"]
    dur_a_par = float(detail_a["elemento"]["duracion_dias"])
    # Verificar que cada ocurrencia de P_REP tiene un orden_origen distinto
    rep_a = next(d for d in detail_a["elemento"]["partidas_detalle"] if d["codigo"] == "P_REP")
    detail_b = server.consultar_propuesta_elementos(propuesta_id=pid, codigo_elemento=ee_b)
    rep_b = next(d for d in detail_b["elemento"]["partidas_detalle"] if d["codigo"] == "P_REP")
    assert rep_a["orden_origen"] != rep_b["orden_origen"]

    # 3. Renombrar y cambiar paralelo -> secuencial (duración sube a la suma)
    edited_seq = server.editar_propuesta_elementos(
        propuesta_id=pid,
        accion="modificar_elemento",
        codigo_elemento=ee_a,
        nuevo_nombre="Cimentación Norte Revisada",
        relacion_interna="secuencial",
        notas_usuario="Revisado por jefe de obra",
    )
    assert edited_seq["status"] == "ok"
    assert edited_seq["version"] == 2
    assert edited_seq["cobertura_presupuestaria_pct"] == pytest.approx(100.0)
    detail_a2 = server.consultar_propuesta_elementos(propuesta_id=pid, codigo_elemento=ee_a)
    assert detail_a2["elemento"]["nombre_tarea"] == "Cimentación Norte Revisada"
    assert detail_a2["elemento"]["duracion_dias"] > dur_a_par

    # 4. Override de rendimiento por #orden SOLO en ee_a sin alterar P_REP en ee_b
    rend_b_before = rep_b["rendimiento_aplicado"]
    edited_ov = server.editar_propuesta_elementos(
        propuesta_id=pid,
        accion="ajustar_partidas",
        codigo_elemento=ee_a,
        rendimientos_por_partida={f"#{rep_a['orden_origen']}": 10.0},
        equipos_por_partida={f"#{rep_a['orden_origen']}": 2.0},
    )
    assert edited_ov["status"] == "ok"
    det_a3 = server.consultar_propuesta_elementos(propuesta_id=pid, codigo_elemento=ee_a)
    det_b3 = server.consultar_propuesta_elementos(propuesta_id=pid, codigo_elemento=ee_b)
    rep_a3 = next(d for d in det_a3["elemento"]["partidas_detalle"] if d["codigo"] == "P_REP")
    rep_b3 = next(d for d in det_b3["elemento"]["partidas_detalle"] if d["codigo"] == "P_REP")
    assert rep_a3["rendimiento_aplicado"] == pytest.approx(10.0)
    assert rep_a3["num_equipos"] == pytest.approx(2.0)
    assert rep_b3["rendimiento_aplicado"] == rend_b_before

    # 5. Mover una partida de ee_a a ee_b -> BAC sigue 100%
    enco_det = next(d for d in det_a3["elemento"]["partidas_detalle"] if d["codigo"] == "P_ENCO")
    moved = server.editar_propuesta_elementos(
        propuesta_id=pid,
        accion="mover_partidas",
        origen_codigo_elemento=ee_a,
        destino_codigo_elemento=ee_b,
        ordenes_partidas=[enco_det["orden_origen"]],
    )
    assert moved["status"] == "ok"
    assert moved["cobertura_presupuestaria_pct"] == pytest.approx(100.0)

    # 6. Dividir ee_b por factor_division=0.5 con vínculo FC -> BAC sigue 100%
    split_res = server.editar_propuesta_elementos(
        propuesta_id=pid,
        accion="dividir",
        codigo_elemento=ee_b,
        nuevo_codigo="EE-SUR-2",
        nuevo_nombre="Pila Sur Fase 2",
        factor_division=0.5,
        vinculo_division="FC",
    )
    assert split_res["status"] == "ok"
    assert split_res["total_elementos_ejecucion"] == 4
    assert split_res["cobertura_presupuestaria_pct"] == pytest.approx(100.0)
    det_s2 = server.consultar_propuesta_elementos(propuesta_id=pid, codigo_elemento="EE-SUR-2")
    assert any(ee_b in p for p in det_s2["elemento"]["predecesoras_internas"])

    # 7. Fusionar ee_b + EE-SUR-2 -> vuelven a ser 3 EEs y BAC 100%
    merged = server.editar_propuesta_elementos(
        propuesta_id=pid,
        accion="fusionar",
        codigos_elementos=[ee_b, "EE-SUR-2"],
        nuevo_nombre="Pila Sur Fusionada",
    )
    assert merged["status"] == "ok"
    assert merged["total_elementos_ejecucion"] == 3
    assert merged["cobertura_presupuestaria_pct"] == pytest.approx(100.0)

    # 8. Eliminar ee_b -> cobertura < 100% y partidas_sin_asignar lo detecta
    ver_before_del = merged["version"]
    deleted = server.editar_propuesta_elementos(
        propuesta_id=pid,
        accion="eliminar_elemento",
        codigo_elemento=ee_b,
    )
    assert deleted["status"] == "ok"
    assert deleted["cobertura_presupuestaria_pct"] < 99.0
    unas = server.consultar_propuesta_elementos(propuesta_id=pid, solo_sin_asignar=True)
    assert unas["status"] == "ok"
    assert unas["total_sin_asignar"] >= 1
    assert any(u["codigo"] == "P_ACERO" for u in unas["partidas_sin_asignar"])

    # 9. Bloqueo con permitir_cobertura_parcial=False
    blocked_dump = server.volcar_propuesta_ms_project(
        propuesta_id=pid,
        permitir_cobertura_parcial=False,
        confirmado=False,
    )
    assert blocked_dump["status"] == "error"
    assert blocked_dump["error_code"] == "incomplete_budget_coverage"

    # 10. Deshacer restauración -> cobertura vuelve a 100%
    undone = server.editar_propuesta_elementos(propuesta_id=pid, accion="deshacer")
    assert undone["status"] == "ok"
    assert undone["version"] > ver_before_del
    assert undone["cobertura_presupuestaria_pct"] == pytest.approx(100.0)

    # 11. Rollback atómico ante sobreasignación (>100%)
    ver_safe = undone["version"]
    over_err = server.editar_propuesta_elementos(
        propuesta_id=pid,
        accion="crear_elemento",
        nuevo_nombre="Duplicado ilegal",
        codigos_partidas=["P_ACERO"],
        extraer_de_existentes=False,
    )
    assert over_err["status"] == "error"
    assert over_err["error_code"] == "cbs_over_allocation"
    check_safe = server.consultar_propuesta_elementos(propuesta_id=pid)
    assert check_safe["version"] == ver_safe
    assert check_safe["cobertura_presupuestaria_pct"] == pytest.approx(100.0)

    # 12. Volcado HITL a FakeCOM MS Project
    fake_proj = FakeCOMProject(name="ObraPropuesta.mpp", tasks=[])
    fake_app = FakeCOMApplication(active_project=fake_proj)
    server.set_project_adapter(DesktopCOMAdapter(com_loader=lambda: fake_app))

    preview = server.volcar_propuesta_ms_project(propuesta_id=pid, confirmado=False)
    assert preview["status"] == "pending_confirmation"
    assert preview["requires_user_confirmation"] is True
    assert preview["proposed_action"]["operation"] == "dump_editable_proposal_to_ms_project"
    assert len(list(fake_proj.Tasks)) == 0

    executed = server.volcar_propuesta_ms_project(propuesta_id=pid, confirmado=True)
    assert executed["status"] == "ok"
    assert executed["operational_tasks_created"] == 3
    assert executed["propuesta_volcada"]["propuesta_id"] == pid
    tasks = list(fake_proj.Tasks)
    assert any("Cimentación Norte Revisada" in t.Name for t in tasks)
    assert any("[CBS_TRACE:" in (t.Notes or "") for t in tasks)
    assert any("Nota usuario: Revisado por jefe de obra" in (t.Notes or "") for t in tasks)


def test_atomic_rollback_on_rule1_massive_1to1_split(
    isolated_proposal_env: tuple[Path, ProposalStore],
) -> None:
    tmp_path, _store = isolated_proposal_env
    bc3_path = tmp_path / "obra_18.bc3"
    bc3_path.write_text(_large_1to1_bc3(18), encoding="utf-8")

    created = server.proponer_elementos_ejecucion(
        ruta_bc3=str(bc3_path),
        criterio_condensacion="subcapitulos",
        modo_red="secuencial",
    )
    assert created["status"] == "ok"
    pid = created["propuesta_id"]
    ee_only = created["elementos_vista_previa"][0]["codigo_elemento"]

    # Dividir en lote hasta crear 18 tareas 1:1 debe bloquearse por Regla 1 y hacer rollback
    ops = [
        {
            "accion": "dividir",
            "codigo_elemento": ee_only,
            "nuevo_codigo": f"UNO-{i:02d}",
            "nuevo_nombre": f"Suelta {i}",
            "codigos_partidas": [f"P{i:02d}"],
        }
        for i in range(1, 18)
    ]
    blocked = server.editar_propuesta_elementos(propuesta_id=pid, operaciones=ops)
    assert blocked["status"] == "error"
    assert blocked["error_code"] == "cbs_1to1_mapping_blocked"

    after = server.consultar_propuesta_elementos(propuesta_id=pid)
    assert after["version"] == 1
    assert after["total_elementos_ejecucion"] == 1


def test_full_pbl_excel_proposal_handles_duplicate_codes_and_preserves_hierarchy(
    isolated_proposal_env: tuple[Path, ProposalStore],
) -> None:
    created = server.proponer_elementos_ejecucion(
        hoja="PBL ",
        criterio_condensacion="subcapitulos_y_lotes",
        modo_red="constructiva",
        aplicar_criterio_ingenieril=True,
    )
    assert created["status"] == "ok"
    pid = created["propuesta_id"]
    assert created["cobertura_presupuestaria_pct"] == pytest.approx(100.0)
    assert created["total_resumenes"] > 5

    els = created["elementos_vista_previa"]
    assert len(els) >= 2
    c0 = els[0]["codigo_elemento"]
    c1 = els[1]["codigo_elemento"]

    # Editar (renombrar + fusionar) en el PBL real con códigos repetidos (C321b0ac x49)
    edited = server.editar_propuesta_elementos(
        propuesta_id=pid,
        operaciones=[
            {"accion": "renombrar", "codigo_elemento": c0, "nuevo_nombre": "EE 0 Revisado"},
            {"accion": "fusionar", "codigos_elementos": [c0, c1], "nuevo_nombre": "EE 0+1 Fusionado"},
        ],
    )
    assert edited["status"] == "ok"
    assert edited["cobertura_presupuestaria_pct"] == pytest.approx(100.0)
    assert edited["total_resumenes"] > 5


@pytest.mark.asyncio
async def test_inspector_bc3_upload_and_stdio_proposal_roundtrip(
    isolated_proposal_env: tuple[Path, ProposalStore],
) -> None:
    tmp_path, _store = isolated_proposal_env
    bc3_bytes = _multi_chapter_bc3_with_dups().encode("utf-8")

    # 1. Endpoint HTTP /api/propuesta/upload-bc3 (raw bytes y JSON base64)
    app = create_inspector_app(bc3_upload_dir=tmp_path / "uploads")
    async with httpx.AsyncClient(
        transport=httpx.ASGITransport(app=app),
        base_url="http://testserver",
    ) as client:
        up_raw = await client.post(
            "/api/propuesta/upload-bc3?filename=subida_raw.bc3",
            content=bc3_bytes,
            headers={"Content-Type": "application/octet-stream"},
        )
        assert up_raw.status_code == 200
        raw_payload = up_raw.json()
        assert raw_payload["status"] == "ok"
        assert raw_payload["total_partidas"] == 6
        ruta_saved = raw_payload["ruta_bc3"]

        up_b64 = await client.post(
            "/api/propuesta/upload-bc3",
            json={
                "filename": "../hack/subida_b64.bc3",
                "content_base64": base64.b64encode(bc3_bytes).decode("ascii"),
            },
        )
        assert up_b64.status_code == 200
        assert up_b64.json()["status"] == "ok"
        assert Path(up_b64.json()["ruta_bc3"]).name == "subida_b64.bc3"

        up_bad = await client.post(
            "/api/propuesta/upload-bc3?filename=vacio.bc3",
            content=b"",
        )
        assert up_bad.status_code == 400

        # Zip con .bc3 de nombre Unicode (sin cabecera X-Filename)
        zip_buf = io.BytesIO()
        with zipfile.ZipFile(zip_buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("Proyecto – Estación.bc3", bc3_bytes)
        up_zip = await client.post(
            f"/api/propuesta/upload-bc3?filename={quote('paquete – obra.zip')}",
            content=zip_buf.getvalue(),
            headers={"Content-Type": "application/octet-stream"},
        )
        assert up_zip.status_code == 200
        zip_payload = up_zip.json()
        assert zip_payload["status"] == "ok"
        assert zip_payload["total_partidas"] == 6
        assert zip_payload["ruta_bc3"].endswith(".bc3")

        # Zip sin ningún .bc3 -> 400
        bad_zip_buf = io.BytesIO()
        with zipfile.ZipFile(bad_zip_buf, "w") as zf:
            zf.writestr("notas.txt", b"sin presupuesto")
        up_bad_zip = await client.post(
            "/api/propuesta/upload-bc3?filename=solo_txt.zip",
            content=bad_zip_buf.getvalue(),
            headers={"Content-Type": "application/octet-stream"},
        )
        assert up_bad_zip.status_code == 400

        # Wrapper .bc3.txt -> normalizado a .bc3
        up_txt = await client.post(
            "/api/propuesta/upload-bc3?filename=renombrado.bc3.txt",
            content=bc3_bytes,
            headers={"Content-Type": "application/octet-stream"},
        )
        assert up_txt.status_code == 200
        assert Path(up_txt.json()["ruta_bc3"]).name == "renombrado.bc3"

        # 2. Roundtrip /api/call-tool con proponer (incluyendo ruta entre comillas estilo Windows)
        prop_res = await client.post(
            "/api/call-tool",
            json={
                "name": "proponer_elementos_ejecucion",
                "arguments": {"ruta_bc3": f'"{ruta_saved}"', "criterio_condensacion": "subcapitulos"},
            },
        )
        assert prop_res.status_code == 200
        prop_out = prop_res.json()["output"]
        assert prop_out["status"] == "ok"
        assert prop_out["cobertura_presupuestaria_pct"] == pytest.approx(100.0)

        # 3. Verificar pestaña Propuesta BC3 -> EE en HTML
        page = await client.get("/")
        assert page.status_code == 200
        assert "tabProposalBtn" in page.text
        assert "proposalView" in page.text

    # 4. Flujo en sesión MCP in-process (mismo protocolo JSON-RPC)
    async with create_in_process_mcp_session() as (session, _init_res):
        dump_res = await session.call_tool(
            "volcar_propuesta_ms_project",
            arguments={"confirmado": False},
        )
        dump_payload = json.loads(dump_res.content[0].text)
        assert dump_payload["status"] == "pending_confirmation"
        assert dump_payload["requires_user_confirmation"] is True
