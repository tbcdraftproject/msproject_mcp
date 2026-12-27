"""Pruebas sintéticas de subida web Excel Presto (.xlsx/.xlsm), ruta_excel persistente y auditoría directa XML MSPDI."""

from __future__ import annotations

import base64
from pathlib import Path

import httpx
import pytest

from msproject_mcp import server as mcp_server
from msproject_mcp.excel_engine import ExcelCalculationEngine
from msproject_mcp.inspector import create_inspector_app
from msproject_mcp.mspdi_auditor import audit_mspdi_xml_bytes
from msproject_mcp.mspdi_exporter import export_proposal_to_mspdi_xml
from msproject_mcp.proposal_store import ProposalStore
from tests.test_presto_excel_and_mspdi_export import _build_synthetic_presto_xlsx


@pytest.mark.asyncio
async def test_upload_excel_endpoint_binary_json_and_errors(tmp_path: Path) -> None:
    xlsx = _build_synthetic_presto_xlsx(tmp_path / "presto_web.xlsx")
    raw = xlsx.read_bytes()
    upload_dir = tmp_path / "excel_uploads"
    app = create_inspector_app(excel_upload_dir=upload_dir)
    transport = httpx.ASGITransport(app=app)

    async with httpx.AsyncClient(transport=transport, base_url="http://testserver") as client:
        # Subida binaria directa
        r_bin = await client.post(
            "/api/propuesta/upload-excel",
            params={"filename": "Obra Presto Demo.xlsx"},
            content=raw,
            headers={"Content-Type": "application/octet-stream"},
        )
        assert r_bin.status_code == 200
        d_bin = r_bin.json()
        assert d_bin["status"] == "ok"
        assert d_bin["hoja_recomendada"] == "Hoja1"
        assert Path(d_bin["ruta_excel"]).is_file()
        hoja = next(h for h in d_bin["hojas"] if h["nombre"] == "Hoja1")
        assert hoja["es_presupuesto"] is True
        assert hoja["ci_embebido"] is True
        assert hoja["coef_ci"] == pytest.approx(1.06, abs=1e-4)
        assert hoja["total_partidas"] == 2
        assert hoja["total_con_ci"] == pytest.approx(1241.80, abs=0.01)

        # Subida JSON base64
        r_json = await client.post(
            "/api/propuesta/upload-excel",
            json={
                "filename": "obra_json.xlsx",
                "content_base64": base64.b64encode(raw).decode("ascii"),
            },
        )
        assert r_json.status_code == 200
        assert r_json.json()["hoja_recomendada"] == "Hoja1"

        # Vacío -> 400
        r_empty = await client.post(
            "/api/propuesta/upload-excel",
            params={"filename": "vacio.xlsx"},
            content=b"",
        )
        assert r_empty.status_code == 400

        # Corrupto -> 400 y sin residuo en disco
        r_bad = await client.post(
            "/api/propuesta/upload-excel",
            params={"filename": "corrupto_unico.xlsx"},
            content=b"not an excel file",
        )
        assert r_bad.status_code == 400
        assert not (upload_dir / "corrupto_unico.xlsx").exists()


def test_ruta_excel_persists_across_edit_and_resource_leveling(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    xlsx = _build_synthetic_presto_xlsx(tmp_path / "presto_persist.xlsx")
    store = ProposalStore(persist_dir=tmp_path / "props")
    monkeypatch.setattr(mcp_server, "get_proposal_store", lambda: store)

    created = mcp_server.proponer_elementos_ejecucion(
        ruta_excel=str(xlsx),
        hoja="Hoja1",
        criterio_condensacion="subcapitulos",
        modo_red="constructiva",
    )
    assert created["status"] == "ok"
    assert created["bac_total_con_ci"] == pytest.approx(1241.80, abs=0.01)
    pid = created["propuesta_id"]

    snap = store.get_proposal_snapshot(pid)
    assert snap is not None
    assert Path(snap["config"]["ruta_excel"]).resolve() == xlsx.resolve()

    # Editar y nivelar usando get_excel_engine_for_path sin tocar el Excel por defecto del repo
    edited = mcp_server.editar_propuesta_elementos(
        propuesta_id=pid,
        accion="ajustar_parametros",
        plazo_objetivo_meses=1.0,
        regenerar_red=True,
    )
    assert edited["status"] == "ok"
    assert edited["bac_total_con_ci"] == pytest.approx(1241.80, abs=0.01)

    leveled = mcp_server.planificar_recursos_propuesta(
        propuesta_id=pid,
        accion="nivelar_sobreasignaciones",
    )
    assert leveled["status"] == "ok"
    assert leveled["resumen"]["bac_total_con_ci"] == pytest.approx(1241.80, abs=0.01)


def test_audit_mspdi_xml_valid_and_defective(tmp_path: Path) -> None:
    xlsx = _build_synthetic_presto_xlsx(tmp_path / "presto_xml_audit.xlsx")
    eng = ExcelCalculationEngine(xlsx)
    store = ProposalStore(persist_dir=tmp_path / "props_audit")
    created = store.crear_propuesta(
        excel_engine=eng,
        hoja="Hoja1",
        criterio_condensacion="subcapitulos",
        modo_red="constructiva",
        nombre_resumen_raiz="Obra XML Auditada",
    )
    xml_str, _meta = export_proposal_to_mspdi_xml(
        store,
        created["propuesta_id"],
        fecha_inicio="2027-01-18",
        asignar_recursos=True,
        modo_coste_recursos="solo_horas",
    )

    rep = audit_mspdi_xml_bytes(xml_str.encode("utf-8"), source_name="demo.xml")
    assert rep["status"] == "ok"
    assert rep["fuente"] == "mspdi_xml"
    assert rep["project_name"] == "Obra XML Auditada"
    assert rep["coste_total"] == pytest.approx(1241.80, abs=0.01)
    assert rep["total_tareas_hoja"] >= 2
    assert rep["total_recursos"] >= 2
    assert rep["curva_s"]["serie_mensual"][-1]["acumulado_pct"] == pytest.approx(100.0, abs=0.01)
    assert len(rep["indicadores_dcma"]) >= 10

    # XML defectuoso intencionado: sin namespace, tarea sin predecesora, adelanto negativo (-2d) y duración 60d (>44d)
    bad_xml = b"""<?xml version="1.0" encoding="UTF-8"?>
    <Project>
      <Name>Proyecto Defectuoso</Name>
      <MinutesPerDay>480</MinutesPerDay>
      <Tasks>
        <Task>
          <UID>1</UID><ID>1</ID><Name>Excavacion larga</Name>
          <OutlineLevel>1</OutlineLevel><Summary>0</Summary><Milestone>0</Milestone>
          <Start>2027-01-18T08:00:00</Start><Finish>2027-04-09T17:00:00</Finish>
          <Duration>PT480H0M0S</Duration><Cost>10000</Cost>
        </Task>
        <Task>
          <UID>2</UID><ID>2</ID><Name>Hormigonado solapado</Name>
          <OutlineLevel>1</OutlineLevel><Summary>0</Summary><Milestone>0</Milestone>
          <Start>2027-04-08T08:00:00</Start><Finish>2027-04-16T17:00:00</Finish>
          <Duration>PT56H0M0S</Duration><Cost>5000</Cost>
          <PredecessorLink>
            <PredecessorUID>1</PredecessorUID><Type>1</Type><LinkLag>-9600</LinkLag>
          </PredecessorLink>
        </Task>
        <Task>
          <UID>3</UID><ID>3</ID><Name>Tarea aislada</Name>
          <OutlineLevel>1</OutlineLevel><Summary>0</Summary><Milestone>0</Milestone>
          <Start>2027-01-18T08:00:00</Start><Finish>2027-01-22T17:00:00</Finish>
          <Duration>PT40H0M0S</Duration><Cost>2000</Cost>
        </Task>
        <Task>
          <UID>4</UID><ID>4</ID><Name>Segunda tarea aislada</Name>
          <OutlineLevel>1</OutlineLevel><Summary>0</Summary><Milestone>0</Milestone>
          <Start>2027-02-01T08:00:00</Start><Finish>2027-02-05T17:00:00</Finish>
          <Duration>PT40H0M0S</Duration><Cost>1500</Cost>
        </Task>
      </Tasks>
    </Project>"""
    bad_rep = audit_mspdi_xml_bytes(bad_xml, source_name="defectos.xml")
    ind_map = {i["id"]: i for i in bad_rep["indicadores_dcma"]}
    assert ind_map["DCMA-01a"]["cumple"] is False
    assert ind_map["DCMA-02"]["cumple"] is False
    assert ind_map["DCMA-08"]["cumple"] is False
    assert bad_rep["indice_calidad_global"] < 90.0


@pytest.mark.asyncio
async def test_inspector_auditar_xml_endpoint_and_html(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    xlsx = _build_synthetic_presto_xlsx(tmp_path / "presto_api_xml.xlsx")
    eng = ExcelCalculationEngine(xlsx)
    store = ProposalStore(persist_dir=tmp_path / "props_api_xml")
    created = store.crear_propuesta(
        excel_engine=eng,
        hoja="Hoja1",
        criterio_condensacion="subcapitulos",
        modo_red="constructiva",
    )
    xml_str, _meta = export_proposal_to_mspdi_xml(
        store,
        created["propuesta_id"],
        fecha_inicio="2027-01-18",
        asignar_recursos=True,
        modo_coste_recursos="solo_horas",
    )
    monkeypatch.delenv("GEMINI_API_KEY", raising=False)
    app = create_inspector_app(server_env={"GEMINI_API_KEY": ""})
    transport = httpx.ASGITransport(app=app)

    async with httpx.AsyncClient(transport=transport, base_url="http://testserver") as client:
        r_html = await client.get("/")
        assert r_html.status_code == 200
        assert "/api/propuesta/upload-excel" in r_html.text
        assert "/api/propuesta/auditar-xml" in r_html.text
        assert "xmlAuditModal" in r_html.text

        # Sin API key -> fallback determinista limpio (200)
        r_ok = await client.post(
            "/api/propuesta/auditar-xml",
            params={"filename": "obra.xml", "usar_ia": "1"},
            content=xml_str.encode("utf-8"),
            headers={"Content-Type": "application/octet-stream"},
        )
        assert r_ok.status_code == 200
        data = r_ok.json()
        assert data["status"] == "ok"
        assert data["dictamen_ia"]["fuente"] == "motor_determinista"
        assert data["aviso_ia"] is not None

        # XML inválido -> 400
        r_bad = await client.post(
            "/api/propuesta/auditar-xml",
            params={"filename": "malo.xml", "usar_ia": "0"},
            content=b"<not-a-project/>",
        )
        assert r_bad.status_code == 400
        assert r_bad.json()["error_code"] == "xml_parse_error"
