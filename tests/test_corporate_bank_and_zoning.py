"""Pruebas unitarias e integración para Banco Corporativo de Rendimientos/Tarifas, Zonificación/Tramos y Edición Directa Mini-Gantt."""

from __future__ import annotations

from pathlib import Path

import httpx
import pytest

from msproject_mcp import server
from msproject_mcp.corporate_bank import CorporateBankStore, DEFAULT_BANK_ID
from msproject_mcp.inspector import create_inspector_app
from msproject_mcp.proposal_store import ProposalStore


def _synthetic_bc3_zoning_obra() -> str:
    """BC3 sintético con excavación -> colector -> pavimento + Seguridad y Salud (LOE)."""
    return (
        "~V|TBC|FIEBDC-3/2024\\20122026|Presto|Obra Colector Demo||UTF-8|2|\n"
        "~K|\\2\\2\\3\\2\\2\\2\\2\\2\\EUR|6\\13\\6\\0\\21|\n"
        "~C|OBRA##||Obra Colector Demo|0|20122026|0|\n"
        "~C|CAP01#||Movimiento de Tierras|0|20122026|0|\n"
        "~C|CAP02#||Saneamiento y Colectores|0|20122026|0|\n"
        "~C|CAP03#||Firmes y Pavimentos|0|20122026|0|\n"
        "~C|CAP04#||Seguridad y Salud|0|20122026|0|\n"
        "~C|P_EXC|m3|Excavación en zanja terreno medio|22.0|20122026|0|\n"
        "~C|P_COL|m|Colector PVC corrugado DN400|110.0|20122026|0|\n"
        "~C|P_FIRM|m2|Pavimento asfáltico reposición vial|24.0|20122026|0|\n"
        "~C|P_SYS|mes|Coordinación seguridad y salud en obra|2000.0|20122026|0|\n"
        "~D|OBRA##|CAP01#\\1\\1\\CAP02#\\1\\1\\CAP03#\\1\\1\\CAP04#\\1\\1\\|\n"
        "~D|CAP01#|P_EXC\\1\\2500\\|\n"
        "~D|CAP02#|P_COL\\1\\600\\|\n"
        "~D|CAP03#|P_FIRM\\1\\3200\\|\n"
        "~D|CAP04#|P_SYS\\1\\5\\|\n"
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


def test_corporate_bank_presets_save_json_and_csv_roundtrip(tmp_path: Path) -> None:
    bstore = CorporateBankStore(persist_dir=tmp_path / "bancos")
    listed = bstore.list_banks()
    assert listed["status"] == "ok"
    ids = {b["bank_id"] for b in listed["bancos"]}
    assert {
        DEFAULT_BANK_ID,
        "obra_hidraulica_saneamiento",
        "urbanizacion_viales",
        "edificacion_residencial",
        "carreteras_lineal",
    }.issubset(ids)

    # No se pueden eliminar bancos predefinidos
    with pytest.raises(ValueError):
        bstore.delete_custom_bank(DEFAULT_BANK_ID)

    # Guardar banco personalizado
    custom = bstore.save_custom_bank(
        {
            "bank_id": "mi_empresa_hidraulica",
            "nombre": "Mi Empresa Hidráulica",
            "descripcion": "Ratios reales de obra",
            "lotes_oficio": {
                "LOTE-DRE": {"prod_diaria_eur": 3900.0, "max_equipos_frente": 5, "cuadrilla_tipo": "Cuadrilla colector empresa"},
            },
            "rendimientos_fisicos": [
                {"lote": "LOTE-DRE", "unidad": "m", "palabras_clave": ["colector"], "rendimiento_diario": 20.0, "forzar": True},
            ],
            "recursos_cuadrillas": [
                {
                    "lote": "LOTE-DRE",
                    "codigo_recurso": "CUAD-DRE-EMP",
                    "nombre_recurso": "Cuadrilla Colectores Propia",
                    "grupo": "Mano de Obra",
                    "subtipo": "mano_obra",
                    "tarifa_estandar": 85.0,
                    "unidades_maximas": 6.0,
                }
            ],
        },
        activar=True,
    )
    assert custom["bank_id"] == "mi_empresa_hidraulica"
    assert not custom["es_predefinido"]
    assert bstore.active_bank_id == "mi_empresa_hidraulica"

    # Exportar e importar JSON
    j_txt, _ = bstore.export_bank_json("mi_empresa_hidraulica")
    imp_j = bstore.import_bank(j_txt, formato="json", bank_id="importado_json", nombre="Importado JSON")
    assert imp_j["lotes_oficio"]["LOTE-DRE"]["prod_diaria_eur"] == pytest.approx(3900.0)
    assert imp_j["recursos_cuadrillas"][0]["tarifa_estandar"] == pytest.approx(85.0)
    assert imp_j["recursos_cuadrillas"][0]["unidades_maximas"] == pytest.approx(6.0)

    # Exportar e importar CSV (;)
    c_txt, _ = bstore.export_bank_csv("mi_empresa_hidraulica")
    assert ";" in c_txt
    imp_c = bstore.import_bank(c_txt, formato="csv", bank_id="importado_csv", nombre="Importado CSV")
    assert imp_c["lotes_oficio"]["LOTE-DRE"]["prod_diaria_eur"] == pytest.approx(3900.0)
    assert imp_c["rendimientos_fisicos"][0]["rendimiento_diario"] == pytest.approx(20.0)
    assert imp_c["recursos_cuadrillas"][0]["tarifa_estandar"] == pytest.approx(85.0)

    # Persistencia en disco y borrado
    reloaded = CorporateBankStore(persist_dir=tmp_path / "bancos")
    assert reloaded.get_bank("mi_empresa_hidraulica")["recursos_cuadrillas"][0]["tarifa_estandar"] == pytest.approx(85.0)
    reloaded.delete_custom_bank("mi_empresa_hidraulica")
    assert reloaded.active_bank_id == DEFAULT_BANK_ID


def test_corporate_bank_affects_proposal_durations_and_resource_rates(
    isolated_env: tuple[Path, ProposalStore],
) -> None:
    tmp_path, store = isolated_env
    bc3 = tmp_path / "obra_banco.bc3"
    bc3.write_text(_synthetic_bc3_zoning_obra(), encoding="utf-8")

    # Banco personalizado muy lento con tarifa propia alta
    store.bank_store.save_custom_bank(
        {
            "bank_id": "lento_caro",
            "nombre": "Banco Lento y Tarifas Altas",
            "lotes_oficio": {
                "LOTE-DRE": {"prod_diaria_eur": 3000.0, "max_equipos_frente": 2, "cuadrilla_tipo": "Cuadrilla lenta"},
            },
            "rendimientos_fisicos": [
                {"lote": "LOTE-DRE", "unidad": "m", "palabras_clave": ["colector"], "rendimiento_diario": 12.0, "forzar": True},
            ],
            "recursos_cuadrillas": [
                {
                    "lote": "LOTE-DRE",
                    "codigo_recurso": "CUAD-DRE-PRO",
                    "nombre_recurso": "Cuadrilla Especial Colectores",
                    "grupo": "Mano de Obra",
                    "subtipo": "mano_obra",
                    "tarifa_estandar": 92.0,
                    "unidades_maximas": 5.0,
                }
            ],
        }
    )

    p_std = server.proponer_elementos_ejecucion(
        ruta_bc3=str(bc3),
        criterio_condensacion="subcapitulos",
        modo_red="constructiva",
        banco_id=DEFAULT_BANK_ID,
    )
    assert p_std["status"] == "ok"
    pid = p_std["propuesta_id"]
    base_dur = p_std["duracion_estimada_red_dias"]
    base_bac = p_std["bac_total_con_ci"]

    # Aplicar banco personalizado vía editar_propuesta_elementos
    p_slow = server.editar_propuesta_elementos(
        propuesta_id=pid,
        accion="aplicar_banco",
        banco_id="lento_caro",
    )
    assert p_slow["status"] == "ok"
    assert p_slow["banco_id"] == "lento_caro"
    assert abs(p_slow["bac_total_con_ci"] - base_bac) < 0.05
    assert p_slow["duracion_estimada_red_dias"] > base_dur

    # Verificar tarifas en planificar_recursos_propuesta
    r_plan = server.planificar_recursos_propuesta(propuesta_id=pid, accion="consultar")
    assert r_plan["status"] == "ok"
    assert r_plan["resumen"]["banco_id"] == "lento_caro"
    assert any(
        r["codigo_recurso"] == "CUAD-DRE-PRO" and r["tarifa_estandar"] == pytest.approx(92.0)
        for r in r_plan["catalogo_recursos"]
    )

    # Deshacer restaura banco estándar y plazo original
    undone = server.editar_propuesta_elementos(propuesta_id=pid, accion="deshacer")
    assert undone["status"] == "ok"
    assert undone["banco_id"] == DEFAULT_BANK_ID
    assert undone["duracion_estimada_red_dias"] == pytest.approx(base_dur, abs=0.05)


def test_zoning_assistant_splits_elements_preserves_100pct_bac_and_zone_links(
    isolated_env: tuple[Path, ProposalStore],
) -> None:
    tmp_path, _store = isolated_env
    bc3 = tmp_path / "obra_zonas.bc3"
    bc3.write_text(_synthetic_bc3_zoning_obra(), encoding="utf-8")

    created = server.proponer_elementos_ejecucion(
        ruta_bc3=str(bc3),
        criterio_condensacion="subcapitulos",
        modo_red="constructiva",
    )
    assert created["status"] == "ok"
    pid = created["propuesta_id"]
    els_orig = created["elementos_vista_previa"]
    prod_orig = [e for e in els_orig if not e["es_loe"]]
    loe_orig = [e for e in els_orig if e["es_loe"]]
    assert len(prod_orig) == 3
    assert len(loe_orig) == 1
    orig_bac = created["bac_total_con_ci"]

    zoned = server.editar_propuesta_elementos(
        propuesta_id=pid,
        accion="zonificar",
        zonas=[
            {"codigo": "T1", "nombre": "Tramo 1", "peso": 30},
            {"codigo": "T2", "nombre": "Tramo 2", "peso": 45},
            {"codigo": "T3", "nombre": "Tramo 3", "peso": 25},
        ],
        vinculo_division="CC",
        retardo_dias=4.0,
    )
    assert zoned["status"] == "ok"
    assert zoned["zonificacion_aplicada"]["elementos_origen"] == 3
    assert zoned["zonificacion_aplicada"]["elementos_generados"] == 9
    assert abs(zoned["bac_total_con_ci"] - orig_bac) < 0.05
    assert zoned["cobertura_presupuestaria_pct"] >= 99.99

    els_z = zoned["elementos_vista_previa"]
    prod_z = [e for e in els_z if not e["es_loe"]]
    loe_z = [e for e in els_z if e["es_loe"]]
    assert len(prod_z) == 9
    assert len(loe_z) == 1  # Hamaca LOE conservada sin dividir

    # Comprobar vínculos intra-oficio CC+4d y vínculos inter-oficio por tramo (T2 depende de T2, no de T3)
    by_code = {e["codigo_elemento"]: e for e in prod_z}
    exc_base = prod_orig[0]["codigo_elemento"]
    col_base = prod_orig[1]["codigo_elemento"]
    assert any(f"{exc_base}-T1:CC+4d" in p for p in by_code[f"{exc_base}-T2"]["predecesoras_internas"])
    assert any(f"{exc_base}-T2:CC+4d" in p for p in by_code[f"{exc_base}-T3"]["predecesoras_internas"])
    col_t2_preds = by_code[f"{col_base}-T2"]["predecesoras_internas"]
    assert any(p.startswith(f"{exc_base}-T2:") for p in col_t2_preds)
    assert not any(p.startswith(f"{exc_base}-T3:") for p in col_t2_preds)

    # Deshacer restaura exactamente los 4 EE originales (3 productivos + 1 LOE)
    undone = server.editar_propuesta_elementos(propuesta_id=pid, accion="deshacer")
    assert undone["status"] == "ok"
    assert undone["total_elementos_ejecucion"] == len(els_orig)
    assert abs(undone["bac_total_con_ci"] - orig_bac) < 0.05


@pytest.mark.anyio
async def test_inspector_bank_zoning_and_gantt_quick_edit_endpoints(
    isolated_env: tuple[Path, ProposalStore],
    tmp_path: Path,
) -> None:
    bc3 = tmp_path / "obra_http.bc3"
    bc3.write_text(_synthetic_bc3_zoning_obra(), encoding="utf-8")
    created = server.proponer_elementos_ejecucion(
        ruta_bc3=str(bc3),
        criterio_condensacion="subcapitulos",
        modo_red="constructiva",
    )
    assert created["status"] == "ok"
    pid = created["propuesta_id"]

    app = create_inspector_app()
    transport = httpx.ASGITransport(app=app)
    async with httpx.AsyncClient(transport=transport, base_url="http://testserver") as client:
        r_html = await client.get("/")
        assert r_html.status_code == 200
        for tok in (
            "openCorporateBankModal",
            "openZoningModal",
            "toggleGanttLinkMode",
            "saveGanttQuickEdit",
            "startGanttBarResize",
        ):
            assert tok in r_html.text

        r_banks = await client.get("/api/bancos")
        assert r_banks.status_code == 200
        assert len(r_banks.json()["bancos"]) >= 5

        r_det = await client.get("/api/bancos/detalle?bank_id=carreteras_lineal")
        assert r_det.status_code == 200
        assert r_det.json()["banco"]["bank_id"] == "carreteras_lineal"

        r_save = await client.post(
            "/api/bancos",
            json={
                "bank_id": "api_custom",
                "nombre": "API Custom Bank",
                "lotes_oficio": {"LOTE-FIR": {"prod_diaria_eur": 20000.0, "max_equipos_frente": 4, "cuadrilla_tipo": "Tren API"}},
            },
        )
        assert r_save.status_code == 200
        assert r_save.json()["banco"]["bank_id"] == "api_custom"

        r_exp = await client.get("/api/bancos/exportar?bank_id=api_custom&formato=csv")
        assert r_exp.status_code == 200
        assert "LOTE-FIR" in r_exp.text

        r_imp = await client.post(
            "/api/bancos/importar",
            json={"contenido": r_exp.text, "formato": "csv", "bank_id": "api_imp", "nombre": "API Importado"},
        )
        assert r_imp.status_code == 200
        assert r_imp.json()["banco"]["bank_id"] == "api_imp"

        r_apply = await client.post(
            "/api/propuesta/banco",
            json={"propuesta_id": pid, "banco_id": "api_custom"},
        )
        assert r_apply.status_code == 200
        assert r_apply.json()["banco_id"] == "api_custom"

        r_zone = await client.post(
            "/api/propuesta/zonificar",
            json={
                "propuesta_id": pid,
                "alcance": "todos_productivos",
                "vinculo_entre_tramos": "FC",
                "decalaje_dias": 0,
                "tramos": [
                    {"codigo": "F1", "nombre": "Fase 1", "peso": 40},
                    {"codigo": "F2", "nombre": "Fase 2", "peso": 60},
                ],
            },
        )
        assert r_zone.status_code == 200
        assert r_zone.json()["zonificacion_aplicada"]["elementos_generados"] == 6

        r_del = await client.delete("/api/bancos?bank_id=api_imp")
        assert r_del.status_code == 200
