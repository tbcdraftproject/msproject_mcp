"""Pruebas sintéticas de Excel Presto (Presupuesto y Mediciones), lote LOTE-SEG y exportador MSPDI XML."""

from __future__ import annotations

import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime
from pathlib import Path

import httpx
import pytest

from msproject_mcp import server as mcp_server
from msproject_mcp.excel_engine import ExcelCalculationEngine
from msproject_mcp.inspector import create_inspector_app
from msproject_mcp.mspdi_exporter import export_proposal_to_mspdi_xml
from msproject_mcp.proposal_store import ProposalStore
from msproject_mcp.resource_planner import _infer_lot_code_for_element


def _build_synthetic_presto_xlsx(path: Path) -> Path:
    """Crea un .xlsx sintético formato Presto 'Presupuesto y Mediciones' (6% CI embebido, fullPrecision=0)."""
    shared_strings = [
        "Código",
        "Nat",
        "Ud",
        "Resumen",
        "Comentario",
        "N",
        "Longitud",
        "Anchura",
        "Altura",
        "Cantidad",
        "CanPres",
        "Pres",
        "ImpPres",
        "01",
        "Capítulo",
        "Obra civil sintética",
        "01.01",
        "Movimiento de tierras",
        "P0101",
        "Partida",
        "m3",
        "Excavación en zanja sintética",
        "01.02",
        "Seguridad y salud",
        "P0201",
        "ud",
        "Protecciones colectivas y barandilla metálica",
    ]
    ss_idx = {s: i for i, s in enumerate(shared_strings)}

    def _s_cell(ref: str, text: str) -> str:
        return f'<c r="{ref}" t="s"><v>{ss_idx[text]}</v></c>'

    def _n_cell(ref: str, val: float | int) -> str:
        return f'<c r="{ref}"><v>{val}</v></c>'

    def _f_cell(ref: str, formula: str, cached: float) -> str:
        return f'<c r="{ref}"><f>{formula}</f><v>{cached}</v></c>'

    # Partida P0101: PEM unit = 10.00 -> Pres (c/6% CI) = 1.06*10 = 10.60, CanPres = 100.5 -> cached ImpPres = 1065.30
    # Nota: con fullPrecision="0", simular un céntimo redondeado a display: P0201 PEM=50.00 -> 53.00 * 3.33 = 176.49 (vs 176.50 cacheado)
    # Total esperado exacto cacheado: 1065.30 + 176.50 = 1241.80 €
    rows_xml = [
        '<row r="1">' + _s_cell("A1", "Obra civil sintética") + "</row>",
        (
            '<row r="3">'
            + _s_cell("A3", "Código")
            + _s_cell("B3", "Nat")
            + _s_cell("C3", "Ud")
            + _s_cell("D3", "Resumen")
            + _s_cell("E3", "Comentario")
            + _s_cell("F3", "N")
            + _s_cell("G3", "Longitud")
            + _s_cell("H3", "Anchura")
            + _s_cell("I3", "Altura")
            + _s_cell("J3", "Cantidad")
            + _s_cell("K3", "CanPres")
            + _s_cell("L3", "Pres")
            + _s_cell("M3", "ImpPres")
            + "</row>"
        ),
        (
            '<row r="4">'
            + _s_cell("A4", "01")
            + _s_cell("B4", "Capítulo")
            + _s_cell("D4", "Obra civil sintética")
            + _f_cell("M4", "M5+M8", 1241.80)
            + "</row>"
        ),
        (
            '<row r="5">'
            + _s_cell("A5", "01.01")
            + _s_cell("B5", "Capítulo")
            + _s_cell("D5", "Movimiento de tierras")
            + _f_cell("M5", "M6", 1065.30)
            + "</row>"
        ),
        (
            '<row r="6">'
            + _s_cell("A6", "P0101")
            + _s_cell("B6", "Partida")
            + _s_cell("C6", "m3")
            + _s_cell("D6", "Excavación en zanja sintética")
            + _n_cell("K6", 100.5)
            + _f_cell("L6", "1.06*10", 10.60)
            + _f_cell("M6", "K6*L6", 1065.30)
            + "</row>"
        ),
        (
            '<row r="7">'
            + _s_cell("A7", "01.02")
            + _s_cell("B7", "Capítulo")
            + _s_cell("D7", "Seguridad y salud")
            + _f_cell("M7", "M8", 176.50)
            + "</row>"
        ),
        (
            '<row r="8">'
            + _s_cell("A8", "P0201")
            + _s_cell("B8", "Partida")
            + _s_cell("C8", "ud")
            + _s_cell("D8", "Protecciones colectivas y barandilla metálica")
            + _n_cell("K8", 3.33)
            + _f_cell("L8", "1.06*50", 53.00)
            + _f_cell("M8", "K8*L8", 176.50)
            + "</row>"
        ),
    ]

    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/sharedStrings.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
        '<Override PartName="/xl/styles.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        "</Types>"
    )
    rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="xl/workbook.xml"/>'
        "</Relationships>"
    )
    workbook = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheets><sheet name="Hoja1" sheetId="1" r:id="rId1"/></sheets>'
        '<calcPr calcId="191029" fullPrecision="0"/>'
        "</workbook>"
    )
    wb_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
        'Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" '
        'Target="sharedStrings.xml"/>'
        '<Relationship Id="rId3" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
        'Target="styles.xml"/>'
        "</Relationships>"
    )
    styles = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
        '<fills count="2"><fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill></fills>'
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>'
        "</styleSheet>"
    )
    si_xml = "".join(f"<si><t>{s}</t></si>" for s in shared_strings)
    shared_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        f'count="{len(shared_strings)}" uniqueCount="{len(shared_strings)}">{si_xml}</sst>'
    )
    sheet1 = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        "<sheetData>" + "".join(rows_xml) + "</sheetData></worksheet>"
    )

    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", rels)
        zf.writestr("xl/workbook.xml", workbook)
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        zf.writestr("xl/styles.xml", styles)
        zf.writestr("xl/sharedStrings.xml", shared_xml)
        zf.writestr("xl/worksheets/sheet1.xml", sheet1)
    return path


def test_presto_excel_detects_embedded_ci_and_exact_cached_totals(tmp_path: Path) -> None:
    xlsx = _build_synthetic_presto_xlsx(tmp_path / "presto_sintetico.xlsx")
    eng = ExcelCalculationEngine(xlsx)
    layout = eng._layouts["Hoja1"]
    assert layout.ci_already_included is True
    assert layout.detected_ci_factor == pytest.approx(1.06, abs=1e-4)

    res = eng.buscar_presupuesto(hoja="Hoja1", naturaleza="partidas", limite=20)
    assert res["status"] == "ok"
    assert res["coef_costes_indirectos"] == pytest.approx(1.06, abs=1e-4)
    total_ci = round(sum(it["coste"] for it in res["items"]), 2)
    assert total_ci == pytest.approx(1241.80, abs=0.01)

    calc = eng.calcular_parametros_tarea(
        hoja="Hoja1",
        parametros_entrada={"codigo": "P0101", "rendimiento_diario": 20.0},
    )
    assert calc["status"] == "ok"
    assert calc["coste"] == pytest.approx(1065.30, abs=0.01)
    assert calc["coste_pem"] == pytest.approx(1005.00, abs=0.02)

    store = ProposalStore(persist_dir=tmp_path / "props")
    prop = store.crear_propuesta(
        excel_engine=eng,
        hoja="Hoja1",
        criterio_condensacion="subcapitulos",
        modo_red="constructiva",
    )
    assert prop["status"] == "ok"
    assert prop["bac_total_con_ci"] == pytest.approx(1241.80, abs=0.01)
    assert prop["cobertura_presupuestaria_pct"] == pytest.approx(100.0, abs=0.01)


def test_infer_lot_code_prioritizes_lote_seg_over_part_keywords() -> None:
    el_ss = {
        "nombre_tarea": "[07.02] PROTECCIONES COLECTIVAS",
        "capitulo_origen_wbs": "07.02",
        "lot_code": "LOTE-MET",
        "partidas_detalle": [{"resumen": "Barandilla metálica de acero laminado"}],
    }
    el_rcd = {
        "nombre_tarea": "[04.09] GESTIÓN DE RESIDUOS",
        "capitulo_origen_wbs": "04.09",
        "lot_code": "LOTE-TIE",
        "partidas_detalle": [{"resumen": "Carga y transporte de tierras de excavación"}],
    }
    assert _infer_lot_code_for_element(el_ss) == "LOTE-SEG"
    assert _infer_lot_code_for_element(el_rcd) == "LOTE-SEG"


def test_export_mspdi_xml_solo_horas_and_conciliar_bac(tmp_path: Path) -> None:
    xlsx = _build_synthetic_presto_xlsx(tmp_path / "presto_export.xlsx")
    eng = ExcelCalculationEngine(xlsx)
    store = ProposalStore(persist_dir=tmp_path / "props_xml")
    created = store.crear_propuesta(
        excel_engine=eng,
        hoja="Hoja1",
        criterio_condensacion="subcapitulos",
        modo_red="constructiva",
        nombre_resumen_raiz="Proyecto Sintético MSPDI",
    )
    pid = created["propuesta_id"]

    # Modo solo_horas: garantiza FixedCost == Cost == BAC exacto y tarifas a 0.00
    xml_path = tmp_path / "salida.xml"
    xml_str, meta = export_proposal_to_mspdi_xml(
        store,
        pid,
        output_path=xml_path,
        fecha_inicio="2027-01-16",  # Sábado -> debe moverse a lunes 2027-01-18
        asignar_recursos=True,
        modo_coste_recursos="solo_horas",
    )
    assert xml_path.exists()
    assert meta["bac_total_con_ci"] == pytest.approx(1241.80, abs=0.01)
    assert meta["fecha_inicio"] == "2027-01-18"

    ns = {"p": "http://schemas.microsoft.com/project"}
    root = ET.fromstring(xml_str.encode("utf-8"))
    assert root.tag == "{http://schemas.microsoft.com/project}Project"
    assert root.findtext("p:SaveVersion", namespaces=ns) == "14"
    assert root.findtext("p:CalendarUID", namespaces=ns) == "1"

    t0 = root.find("p:Tasks/p:Task[p:UID='0']", ns)
    assert t0 is not None
    assert float(t0.findtext("p:Cost", default="0", namespaces=ns)) == pytest.approx(1241.80, abs=0.01)
    assert t0.findtext("p:Work", namespaces=ns) not in (None, "", "PT0H0M0S")

    cbs_notes = 0
    pred_links = 0
    for t in root.findall("p:Tasks/p:Task", ns):
        if t.findtext("p:UID", namespaces=ns) == "0":
            continue
        for dt_tag in ("p:Start", "p:Finish"):
            raw = t.findtext(dt_tag, default="", namespaces=ns)
            assert raw
            assert datetime.fromisoformat(raw).weekday() < 5
        assert t.find("p:Work", ns) is not None
        if t.findtext("p:Summary", namespaces=ns) != "1":
            notes = t.findtext("p:Notes", default="", namespaces=ns) or ""
            if "[CBS_TRACE:" in notes:
                cbs_notes += 1
        pred_links += len(t.findall("p:PredecessorLink", ns))

    assert cbs_notes >= 2
    assert pred_links >= 1
    assert len(root.findall("p:Resources/p:Resource", ns)) >= 2
    assert len(root.findall("p:Assignments/p:Assignment", ns)) >= 2
    for res in root.findall("p:Resources/p:Resource", ns):
        if res.findtext("p:UID", namespaces=ns) != "0":
            assert float(res.findtext("p:StandardRate", default="99", namespaces=ns)) == 0.0

    # Modo conciliar_bac: también genera XML válido y conserva nodos/recursos
    xml_conc, meta_conc = export_proposal_to_mspdi_xml(
        store,
        pid,
        fecha_inicio="2027-01-18",
        asignar_recursos=True,
        modo_coste_recursos="conciliar_bac",
    )
    root_conc = ET.fromstring(xml_conc.encode("utf-8"))
    assert root_conc.findtext("p:SaveVersion", namespaces=ns) == "14"
    assert meta_conc["modo_coste_recursos"] == "conciliar_bac"


@pytest.mark.asyncio
async def test_inspector_mspdi_endpoint_and_ui_button(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    xlsx = _build_synthetic_presto_xlsx(tmp_path / "presto_api.xlsx")
    eng = ExcelCalculationEngine(xlsx)
    store = ProposalStore(persist_dir=tmp_path / "props_api")
    created = store.crear_propuesta(
        excel_engine=eng,
        hoja="Hoja1",
        criterio_condensacion="subcapitulos",
        modo_red="constructiva",
    )
    pid = created["propuesta_id"]
    monkeypatch.setattr(mcp_server, "get_proposal_store", lambda: store)

    app = create_inspector_app()
    transport = httpx.ASGITransport(app=app)
    async with httpx.AsyncClient(transport=transport, base_url="http://testserver") as client:
        r_html = await client.get("/")
        assert r_html.status_code == 200
        assert "exportProposalMspdiXml" in r_html.text

        r_xml = await client.get(
            "/api/propuesta/exportar-mspdi",
            params={"propuesta_id": pid, "fecha_inicio": "2027-01-18", "modo_coste_recursos": "solo_horas"},
        )
        assert r_xml.status_code == 200
        assert "application/xml" in r_xml.headers.get("content-type", "")
        assert "attachment;" in r_xml.headers.get("content-disposition", "")
        assert 'SaveVersion>14<' in r_xml.text
