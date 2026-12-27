"""Pruebas unitarias e integración para Calendarios Laborales (España/CCAA), Escenarios What-If y Dashboard HTML offline."""

from __future__ import annotations

from datetime import date, datetime, time
from pathlib import Path
import re
import shutil
import subprocess
import xml.etree.ElementTree as ET

import httpx
import pytest

from msproject_mcp import server
from msproject_mcp.dashboard_exporter import export_proposal_dashboard_html
from msproject_mcp.inspector import create_inspector_app
from msproject_mcp.mspdi_auditor import audit_mspdi_xml_bytes
from msproject_mcp.mspdi_exporter import export_proposal_to_mspdi_xml
from msproject_mcp.proposal_store import ProposalStore
from msproject_mcp.work_calendar import (
    advance_work_minutes,
    build_mspdi_exceptions,
    easter_sunday,
    list_calendar_profiles,
    resolve_holidays_for_years,
)

_MSPDI_NS = {"p": "http://schemas.microsoft.com/project"}


def _synthetic_bc3_obra_civil() -> str:
    """BC3 sintético con partidas de obra civil y Seguridad y Salud para pruebas de calendario y What-If."""
    return (
        "~V|TBC|FIEBDC-3/2024\\20122026|Presto|Obra Demo Calendario||UTF-8|2|\n"
        "~K|\\2\\2\\3\\2\\2\\2\\2\\2\\EUR|6\\13\\6\\0\\21|\n"
        "~C|OBRA##||Obra Demo Calendario|0|20122026|0|\n"
        "~C|CAP01#||Movimiento de Tierras|0|20122026|0|\n"
        "~C|CAP02#||Estructuras|0|20122026|0|\n"
        "~C|CAP03#||Firmes y Pavimentos|0|20122026|0|\n"
        "~C|CAP04#||Seguridad y Salud|0|20122026|0|\n"
        "~C|P_EXC|m3|Excavación en desmonte terreno medio|18.5|20122026|0|\n"
        "~C|P_RELL|m3|Relleno compactado con zahorra artificial|26.0|20122026|0|\n"
        "~C|P_HA|m3|Hormigón armado HA-30 en zapata y alzados|210.0|20122026|0|\n"
        "~C|P_AC|kg|Acero corrugado B-500S elaborado|1.95|20122026|0|\n"
        "~C|P_FIRM|m2|Mezcla bituminosa en caliente capa rodadura|19.5|20122026|0|\n"
        "~C|P_SYS|mes|Coordinación seguridad y salud en obra|2200.0|20122026|0|\n"
        "~D|OBRA##|CAP01#\\1\\1\\CAP02#\\1\\1\\CAP03#\\1\\1\\CAP04#\\1\\1\\|\n"
        "~D|CAP01#|P_EXC\\1\\3200\\P_RELL\\1\\1800\\|\n"
        "~D|CAP02#|P_HA\\1\\450\\P_AC\\1\\36000\\|\n"
        "~D|CAP03#|P_FIRM\\1\\5500\\|\n"
        "~D|CAP04#|P_SYS\\1\\5\\|\n"
    )


@pytest.fixture()
def isolated_store(tmp_path: Path):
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


def test_easter_and_spanish_ccaa_holidays() -> None:
    assert easter_sunday(2026) == date(2026, 4, 5)
    assert easter_sunday(2027) == date(2027, 3, 28)
    assert easter_sunday(2028) == date(2028, 4, 16)

    profiles = list_calendar_profiles()
    profile_ids = {p["id"] for p in profiles}
    assert "estandar_sin_festivos" in profile_ids
    assert "es_nacional" in profile_ids
    assert "es_madrid" in profile_ids
    assert "es_cataluna" in profile_ids
    assert len(profiles) >= 20  # estándar + nacional + 17 CCAA + Ceuta/Melilla

    # Madrid 2027: Jueves Santo (25 mar), Viernes Santo (26 mar), 2 de mayo cae domingo -> traslado lunes 3 mayo
    mad_cfg = {
        "perfil": "es_madrid",
        "jornada_verano": "ninguna",
        "incluir_puentes_convenio": True,
        "trasladar_domingos": True,
        "festivos_extra": ["05-15:San Isidro", "2027-09-09:Fiesta Local"],
    }
    mad_2027 = resolve_holidays_for_years(mad_cfg, [2027])
    assert date(2027, 3, 25) in mad_2027
    assert date(2027, 3, 26) in mad_2027
    assert date(2027, 5, 2) in mad_2027
    assert date(2027, 5, 3) in mad_2027  # traslado de domingo
    assert "Traslado" in mad_2027[date(2027, 5, 3)]
    assert date(2027, 5, 15) in mad_2027
    assert date(2027, 9, 9) in mad_2027
    assert date(2027, 12, 24) in mad_2027
    assert date(2027, 12, 31) in mad_2027

    # Cataluña 2027: Lunes de Pascua (29 mar), Sant Joan (24 jun), Diada (11 sep), Sant Esteve (26 dic -> traslado 27 dic)
    cat_2027 = resolve_holidays_for_years(
        {"perfil": "es_cataluna", "trasladar_domingos": True}, [2027]
    )
    assert date(2027, 3, 29) in cat_2027
    assert date(2027, 6, 24) in cat_2027
    assert date(2027, 9, 11) in cat_2027
    assert date(2027, 12, 26) in cat_2027
    assert date(2027, 12, 27) in cat_2027


def test_summer_intensive_and_disjoint_mspdi_exceptions() -> None:
    base_dt = datetime(2027, 7, 14, 8, 0)
    # 10 jornadas equivalentes de 480 min = 4800 min
    finish_std = advance_work_minutes(
        base_dt, 4800, {"perfil": "estandar_sin_festivos", "jornada_verano": "ninguna"}
    )
    finish_summer = advance_work_minutes(
        base_dt, 4800, {"perfil": "es_nacional", "jornada_verano": "intensiva_7h"}
    )
    assert finish_summer > finish_std

    # Verificar que las excepciones MSPDI estén ordenadas, sean disjuntas y NUNCA incluyan sábados ni domingos
    exs = build_mspdi_exceptions(
        date(2027, 1, 1),
        date(2028, 12, 31),
        {
            "perfil": "es_madrid",
            "jornada_verano": "intensiva_7h",
            "incluir_puentes_convenio": True,
            "trasladar_domingos": True,
        },
    )
    assert len(exs) >= 20
    prev_end: date | None = None
    has_summer_work_block = False
    for exc in exs:
        d_from = date.fromisoformat(exc["from_date"])
        d_to = date.fromisoformat(exc["to_date"])
        assert d_from <= d_to
        if prev_end is not None:
            assert prev_end < d_from, f"Excepciones solapadas o desordenadas: {prev_end} vs {d_from}"
        cur = d_from
        while cur <= d_to:
            assert cur.weekday() < 5, f"Excepción incluye fin de semana: {cur} ({exc['name']})"
            cur = date.fromordinal(cur.toordinal() + 1)
        if exc["day_working"] == 1:
            has_summer_work_block = True
            assert exc["working_times"] == [("08:00:00", "15:00:00")]
        prev_end = d_to
    assert has_summer_work_block


def test_mspdi_export_with_work_calendar_and_auditor_roundtrip(
    isolated_store: tuple[Path, ProposalStore],
) -> None:
    tmp_path, store = isolated_store
    bc3 = tmp_path / "obra_cal.bc3"
    bc3.write_text(_synthetic_bc3_obra_civil(), encoding="utf-8")

    created = server.proponer_elementos_ejecucion(
        ruta_bc3=str(bc3),
        criterio_condensacion="subcapitulos",
        modo_red="constructiva",
    )
    assert created["status"] == "ok"
    pid = created["propuesta_id"]

    cal_cfg = {
        "perfil": "es_madrid",
        "jornada_verano": "intensiva_7h",
        "incluir_puentes_convenio": True,
        "trasladar_domingos": True,
        "festivos_extra": ["05-15:San Isidro"],
    }
    updated = store.configurar_calendario(
        propuesta_id=pid,
        calendario_config=cal_cfg,
        fecha_inicio_referencia="2027-03-22",
    )
    assert updated["status"] == "ok"
    assert updated["calendario"]["personalizado"] is True
    assert updated["calendario"]["festivos_en_plazo_count"] >= 2

    xml_str, meta = export_proposal_to_mspdi_xml(
        store,
        pid,
        fecha_inicio="2027-03-22",
        asignar_recursos=True,
        modo_coste_recursos="solo_horas",
    )
    assert meta["calendario_excepciones_mspdi"] > 0
    assert abs(meta["bac_total_con_ci"] - created["bac_total_con_ci"]) < 0.05

    root = ET.fromstring(xml_str.encode("utf-8"))
    exc_nodes = root.findall(".//p:Calendar/p:Exceptions/p:Exception", _MSPDI_NS)
    assert len(exc_nodes) == meta["calendario_excepciones_mspdi"]

    holidays = resolve_holidays_for_years(cal_cfg, [2027, 2028, 2029])
    for t_el in root.findall("./p:Tasks/p:Task", _MSPDI_NS):
        is_summary = (t_el.findtext("p:Summary", default="0", namespaces=_MSPDI_NS) == "1")
        if is_summary:
            continue
        for tag in ("Start", "Finish"):
            raw_dt = t_el.findtext(f"p:{tag}", default="", namespaces=_MSPDI_NS)
            assert raw_dt
            d_val = date.fromisoformat(raw_dt[:10])
            assert d_val.weekday() < 5, f"Tarea cae en fin de semana: {d_val}"
            assert d_val not in holidays, f"Tarea cae en festivo {holidays[d_val]}: {d_val}"

    audit = audit_mspdi_xml_bytes(xml_str.encode("utf-8"), source_name="obra_cal.xml")
    assert audit["status"] == "ok"
    assert audit["calendario_excepciones_count"] == meta["calendario_excepciones_mspdi"]
    assert "Madrid" in audit["calendario_nombre"]


def test_whatif_clone_and_compare_proposals(
    isolated_store: tuple[Path, ProposalStore],
) -> None:
    tmp_path, store = isolated_store
    bc3 = tmp_path / "obra_whatif.bc3"
    bc3.write_text(_synthetic_bc3_obra_civil(), encoding="utf-8")

    base = server.proponer_elementos_ejecucion(
        ruta_bc3=str(bc3),
        criterio_condensacion="subcapitulos",
        modo_red="constructiva",
    )
    assert base["status"] == "ok"
    base_pid = base["propuesta_id"]

    cloned = server.editar_propuesta_elementos(
        propuesta_id=base_pid,
        accion="clonar",
        nuevo_nombre="Acelerado 2T",
        num_equipos=1.8,
        turnos_por_dia=2.0,
    )
    assert cloned["status"] == "ok"
    comp_pid = cloned["propuesta_id"]
    assert comp_pid != base_pid
    assert cloned["clonado_de"] == base_pid
    assert cloned["escenario_etiqueta"] == "Acelerado 2T"
    assert abs(cloned["bac_total_con_ci"] - base["bac_total_con_ci"]) < 0.05
    assert cloned["duracion_estimada_red_dias"] < base["duracion_estimada_red_dias"]

    cmp_res = server.consultar_propuesta_elementos(
        propuesta_id=base_pid,
        comparar_con_propuesta_id=comp_pid,
    )
    assert cmp_res["status"] == "ok"
    assert cmp_res["deltas"]["duracion_dias"] < 0
    assert abs(cmp_res["deltas"]["bac_total_con_ci"]) < 0.05
    assert len(cmp_res["curva_s_comparada"]) >= 1
    assert len(cmp_res["diferencias_elementos"]) >= 1


@pytest.mark.anyio
async def test_offline_dashboard_exporter_and_http_endpoints(
    isolated_store: tuple[Path, ProposalStore],
    tmp_path: Path,
) -> None:
    bc3 = tmp_path / "obra_dash.bc3"
    bc3.write_text(_synthetic_bc3_obra_civil(), encoding="utf-8")

    created = server.proponer_elementos_ejecucion(
        ruta_bc3=str(bc3),
        criterio_condensacion="subcapitulos",
        modo_red="constructiva",
    )
    assert created["status"] == "ok"
    base_pid = created["propuesta_id"]

    store = isolated_store[1]
    html_single, meta_single = export_proposal_dashboard_html(store, base_pid, fecha_inicio="2027-01-11")
    assert meta_single["propuesta_id"] == base_pid
    assert "https://" not in html_single
    assert "http://" not in html_single
    assert "DCMA-" in html_single

    # Validar sintaxis JS embebida con node --check si está disponible
    m_script = re.search(r"<script>([\s\S]*?)</script>", html_single)
    assert m_script is not None
    if shutil.which("node"):
        js_tmp = tmp_path / "dashboard_check.js"
        js_tmp.write_text(m_script.group(1), encoding="utf-8")
        proc = subprocess.run(
            ["node", "--check", str(js_tmp)],
            capture_output=True,
            text=True,
            check=False,
        )
        assert proc.returncode == 0, f"node --check falló en Dashboard HTML: {proc.stderr}"

    app = create_inspector_app()
    transport = httpx.ASGITransport(app=app)
    async with httpx.AsyncClient(transport=transport, base_url="http://testserver") as client:
        r_cals = await client.get("/api/propuesta/calendarios")
        assert r_cals.status_code == 200
        assert any(p["id"] == "es_madrid" for p in r_cals.json()["perfiles"])

        r_set = await client.post(
            "/api/propuesta/calendario",
            json={
                "propuesta_id": base_pid,
                "fecha_inicio": "2027-03-22",
                "calendario_config": {
                    "perfil": "es_madrid",
                    "jornada_verano": "intensiva_7h",
                    "incluir_puentes_convenio": True,
                },
            },
        )
        assert r_set.status_code == 200
        assert r_set.json()["calendario"]["personalizado"] is True

        r_clone = await client.post(
            "/api/propuesta/clonar",
            json={
                "propuesta_id": base_pid,
                "etiqueta_escenario": "Rápido x1.5",
                "factor_equipos": 1.5,
                "activar": False,
            },
        )
        assert r_clone.status_code == 200
        comp_pid = r_clone.json()["propuesta_id"]
        assert comp_pid != base_pid

        r_cmp = await client.get(
            f"/api/propuesta/comparar?base_id={base_pid}&comp_id={comp_pid}&fecha_inicio=2027-03-22"
        )
        assert r_cmp.status_code == 200
        cmp_json = r_cmp.json()
        assert cmp_json["deltas"]["duracion_dias"] < 0
        assert cmp_json["curva_s_comparada"]

        r_dash = await client.get(
            f"/api/propuesta/exportar-dashboard?propuesta_id={comp_pid}&comparar_con={base_pid}&fecha_inicio=2027-03-22"
        )
        assert r_dash.status_code == 200
        assert "text/html" in r_dash.headers["content-type"]
        dash_html = r_dash.text
        assert "Comparativa What-If" in dash_html
        assert "Rápido x1.5" in dash_html
        assert "https://" not in dash_html
