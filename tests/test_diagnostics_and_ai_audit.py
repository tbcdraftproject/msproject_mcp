"""Pruebas del diagnóstico pasivo de entorno Windows y la auditoría IA con sugerencias en 1 clic."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import httpx
import pytest

from msproject_mcp import server, summarize_tool_result
from msproject_mcp.diagnostics import collect_environment_diagnostics
from msproject_mcp.inspector import create_inspector_app
from msproject_mcp.project_adapter import (
    DesktopCOMAdapter,
    MSProjectCOMError,
    NoActiveProjectError,
)
from msproject_mcp.proposal_store import ProposalStore


def _audit_test_bc3() -> str:
    return (
        "~V|TBC|FIEBDC-3/2024\\07122026|AuditDemo|Obra Auditoría Demo||UTF-8|2|\n"
        "~K|\\2\\2\\3\\2\\2\\2\\2\\2\\EUR|6\\13\\6\\0\\21|\n"
        "~C|OBRA##||Obra Auditoría Demo|0|07122026|0|\n"
        "~C|CAP01#||Estructuras y Cimentaciones|0|07122026|0|\n"
        "~C|SUB01A#||Excavación y Zapata Norte|0|07122026|0|\n"
        "~C|SUB01B#||Hormigón y Tablero Principal|0|07122026|0|\n"
        "~C|CAP02#||Viales y Urbanización|0|07122026|0|\n"
        "~C|SUB02A#||Firme y Señalización|0|07122026|0|\n"
        "~C|SUB02B#||Remates Menores 1|0|07122026|0|\n"
        "~C|P_EXC|m3|Excavación en zanja mecánica|18.0|07122026|0|\n"
        "~C|P_HORM|m3|Hormigón armado HA-30 en zapata|135.0|07122026|0|\n"
        "~C|P_ACER|kg|Acero corrugado B500S|2.4|07122026|0|\n"
        "~C|P_FIRM|m2|Firme aglomerado asfáltico|28.0|07122026|0|\n"
        "~C|P_REM|ud|Arqueta registro menor|150.0|07122026|0|\n"
        "~D|OBRA##|CAP01#\\1\\1\\CAP02#\\1\\1\\|\n"
        "~D|CAP01#|SUB01A#\\1\\1\\SUB01B#\\1\\1\\|\n"
        "~D|CAP02#|SUB02A#\\1\\1\\SUB02B#\\1\\1\\|\n"
        "~D|SUB01A#|P_EXC\\1\\3600\\|\n"
        "~D|SUB01B#|P_HORM\\1\\250\\P_ACER\\1\\25000\\|\n"
        "~D|SUB02A#|P_FIRM\\1\\1800\\|\n"
        "~D|SUB02B#|P_REM\\1\\2\\|\n"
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


@pytest.mark.asyncio
async def test_diagnostics_disabled_com_and_missing_api_key_via_endpoint(
    isolated_env: tuple[Path, ProposalStore],
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    tmp_path, _store = isolated_env
    monkeypatch.delenv("GEMINI_API_KEY", raising=False)
    monkeypatch.setenv("MSPROJECT_DISABLE_COM", "1")
    app = create_inspector_app(
        server_env={"MSPROJECT_DISABLE_COM": "1", "GEMINI_API_KEY": ""},
        dotenv_path=tmp_path / ".env",
        bc3_upload_dir=tmp_path / "bc3_imports",
    )
    transport = httpx.ASGITransport(app=app)
    async with httpx.AsyncClient(transport=transport, base_url="http://test") as client:
        res = await client.get("/api/diagnostics")
    assert res.status_code == 200
    data = res.json()
    assert data["status"] == "ok"
    assert data["estado_global"] == "warn"
    checks = {c["id"]: c for c in data["checks"]}
    assert checks["msproject_com"]["estado"] == "warn"
    assert checks["msproject_com"]["codigo"] == "com_disabled"
    assert "MSPROJECT_DISABLE_COM" in checks["msproject_com"]["solucion"]
    assert checks["gemini_api"]["estado"] == "warn"
    assert checks["gemini_api"]["codigo"] == "api_key_missing"
    assert "Clave API" in checks["gemini_api"]["solucion"]
    assert checks["python_runtime"]["estado"] == "ok"


def test_diagnostics_active_com_project_and_mcp_tool(
    isolated_env: tuple[Path, ProposalStore],
    sample_com_app: Any,
) -> None:
    tmp_path, _store = isolated_env
    adapter = DesktopCOMAdapter(com_loader=lambda: sample_com_app)
    server.set_project_adapter(adapter)
    report = server.diagnosticar_entorno_ms_project()
    assert report["status"] == "ok"
    checks = {c["id"]: c for c in report["checks"]}
    com_chk = checks["msproject_com"]
    assert com_chk["estado"] == "ok"
    assert com_chk["codigo"] == "active_project_ready"
    assert com_chk["datos"]["total_tasks"] >= 1
    assert "estado_global=" in summarize_tool_result("diagnosticar_entorno_ms_project", report)

    direct = collect_environment_diagnostics(
        project_adapter=adapter,
        dotenv_path=tmp_path / ".env",
        bc3_upload_dir=tmp_path / "bc3_imports",
        proposals_dir=tmp_path / "propuestas",
    )
    assert direct["status"] == "ok"


def test_diagnostics_privilege_mismatch_hresult_0x80080005(tmp_path: Path) -> None:
    def _raise_priv_mismatch() -> Any:
        raise MSProjectCOMError(
            "Error en ejecución de servidor (-2146959355)",
            hresult=-2146959355,
        )

    adapter = DesktopCOMAdapter(com_loader=_raise_priv_mismatch)
    report = collect_environment_diagnostics(
        project_adapter=adapter,
        dotenv_path=tmp_path / ".env",
        bc3_upload_dir=tmp_path / "bc3_imports",
        proposals_dir=tmp_path / "propuestas",
    )
    assert report["estado_global"] == "error"
    checks = {c["id"]: c for c in report["checks"]}
    com_chk = checks["msproject_com"]
    assert com_chk["estado"] == "error"
    assert com_chk["codigo"] == "com_privilege_mismatch"
    assert "Administrador" in com_chk["solucion"]
    assert "0x80080005" in com_chk["solucion"]


def test_diagnostics_no_active_project_warning(tmp_path: Path) -> None:
    def _raise_no_proj() -> Any:
        raise NoActiveProjectError()

    adapter = DesktopCOMAdapter(com_loader=_raise_no_proj)
    report = collect_environment_diagnostics(
        project_adapter=adapter,
        dotenv_path=tmp_path / ".env",
        bc3_upload_dir=tmp_path / "bc3_imports",
        proposals_dir=tmp_path / "propuestas",
    )
    checks = {c["id"]: c for c in report["checks"]}
    com_chk = checks["msproject_com"]
    assert com_chk["estado"] == "warn"
    assert com_chk["codigo"] == "no_active_project"
    assert ".mpp" in com_chk["solucion"]


def test_deterministic_proposal_audit_and_one_click_fixes_bc3(
    isolated_env: tuple[Path, ProposalStore],
) -> None:
    tmp_path, _store = isolated_env
    bc3_path = tmp_path / "audit_demo.bc3"
    bc3_path.write_text(_audit_test_bc3(), encoding="utf-8")

    created = server.proponer_elementos_ejecucion(
        ruta_bc3=str(bc3_path),
        criterio_condensacion="subcapitulos",
        modo_red="secuencial",
        aplicar_criterio_ingenieril=True,
    )
    assert created["status"] == "ok"
    pid = created["propuesta_id"]

    # Eliminar un EE para provocar cobertura parcial y comprobar sugerencia DET-COB
    first_code = created["elementos_vista_previa"][-1]["codigo_elemento"]
    deleted = server.editar_propuesta_elementos(
        propuesta_id=pid,
        accion="eliminar_elemento",
        codigo_elemento=first_code,
    )
    assert deleted["status"] == "ok"
    assert deleted["cobertura_presupuestaria_pct"] < 100.0

    audit = server.auditar_propuesta_elementos(propuesta_id=pid)
    assert audit["status"] == "ok"
    assert 0.0 <= audit["indice_calidad_global"] <= 100.0
    assert any(
        f["codigo"] == "COBERTURA_PRESUPUESTARIA_INCOMPLETA"
        for f in audit["hallazgos_ingenieriles"]
    )
    assert "indice_calidad_global=" in summarize_tool_result("auditar_propuesta_elementos", audit)
    cob_sug = next(s for s in audit["sugerencias_aplicables"] if s["categoria"] == "cobertura")

    applied = server.editar_propuesta_elementos(
        propuesta_id=pid,
        operaciones=cob_sug["operaciones"],
    )
    assert applied["status"] == "ok"
    assert applied["cobertura_presupuestaria_pct"] == pytest.approx(100.0)

    # Deshacer debe revertir a la cobertura parcial
    undone = server.editar_propuesta_elementos(propuesta_id=pid, accion="deshacer")
    assert undone["status"] == "ok"
    assert undone["cobertura_presupuestaria_pct"] < 100.0

    # Comprobar que forzar una duración muy larga genera sugerencia de refuerzo de cuadrillas
    long_code = applied["elementos_vista_previa"][0]["codigo_elemento"]
    slowed = server.editar_propuesta_elementos(
        propuesta_id=pid,
        accion="modificar_elemento",
        codigo_elemento=long_code,
        num_equipos=0.25,
    )
    assert slowed["status"] == "ok"
    audit2 = server.auditar_propuesta_elementos(propuesta_id=pid, duracion_maxima_dias=12.0)
    dur_sugs = [s for s in audit2["sugerencias_aplicables"] if s["categoria"] == "duracion"]
    assert dur_sugs
    fix_dur = server.editar_propuesta_elementos(
        propuesta_id=pid,
        operaciones=dur_sugs[0]["operaciones"],
    )
    assert fix_dur["status"] == "ok"
    before_d = next(
        e["duracion_dias"]
        for e in slowed["elementos_vista_previa"]
        if e["codigo_elemento"] == dur_sugs[0]["codigos_afectados"][0]
    )
    after_d = next(
        e["duracion_dias"]
        for e in fix_dur["elementos_vista_previa"]
        if e["codigo_elemento"] == dur_sugs[0]["codigos_afectados"][0]
    )
    assert after_d < before_d


def test_deterministic_proposal_audit_on_pbl_chapter_020201(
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
        pytest.skip(f"Plantilla Excel no disponible en entorno: {created.get('message')}")
    pid = created["propuesta_id"]

    audit = server.auditar_propuesta_elementos(propuesta_id=pid)
    assert audit["status"] == "ok"
    assert 0.0 <= audit["indice_calidad_global"] <= 100.0
    assert len(audit["indicadores_dcma"]) >= 10
    assert audit["elementos_criticos_count"] >= 1

    # Todas las sugerencias deterministas devueltas deben ser ejecutables sin error
    for sug in audit["sugerencias_aplicables"]:
        res = server.editar_propuesta_elementos(propuesta_id=pid, operaciones=sug["operaciones"])
        assert res["status"] == "ok", f"Falló sugerencia {sug['id']}: {res}"
        server.editar_propuesta_elementos(propuesta_id=pid, accion="deshacer")


@pytest.mark.asyncio
async def test_api_audit_proposal_without_api_key_falls_back_gracefully(
    isolated_env: tuple[Path, ProposalStore],
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    tmp_path, _store = isolated_env
    bc3_path = tmp_path / "fallback.bc3"
    bc3_path.write_text(_audit_test_bc3(), encoding="utf-8")
    created = server.proponer_elementos_ejecucion(
        ruta_bc3=str(bc3_path),
        criterio_condensacion="subcapitulos",
    )
    pid = created["propuesta_id"]

    monkeypatch.delenv("GEMINI_API_KEY", raising=False)
    app = create_inspector_app(
        server_env={"GEMINI_API_KEY": ""},
        dotenv_path=tmp_path / ".env",
        bc3_upload_dir=tmp_path / "bc3_imports",
    )
    transport = httpx.ASGITransport(app=app)
    async with httpx.AsyncClient(transport=transport, base_url="http://test") as client:
        res = await client.post(
            "/api/propuesta/auditar",
            json={"propuesta_id": pid, "usar_ia": True},
        )
    assert res.status_code == 200
    data = res.json()
    assert data["status"] == "ok"
    assert data["dictamen_ia"]["fuente"] == "motor_determinista"
    assert data["aviso_ia"]
    assert "GEMINI_API_KEY" in data["aviso_ia"]


@pytest.mark.asyncio
async def test_api_audit_proposal_merges_valid_ai_suggestion_and_filters_hallucinated(
    isolated_env: tuple[Path, ProposalStore],
) -> None:
    tmp_path, _store = isolated_env
    bc3_path = tmp_path / "ai_merge.bc3"
    bc3_path.write_text(_audit_test_bc3(), encoding="utf-8")
    created = server.proponer_elementos_ejecucion(
        ruta_bc3=str(bc3_path),
        criterio_condensacion="subcapitulos",
    )
    pid = created["propuesta_id"]
    real_code = created["elementos_vista_previa"][0]["codigo_elemento"]

    async def _fake_ai_auditor(dossier: dict[str, Any], model: str) -> dict[str, Any]:
        assert dossier["propuesta_id"] == pid
        assert dossier["elementos_disponibles"]
        return {
            "modelo_usado": model,
            "resumen_ejecutivo": "Red coherente, conviene reforzar el primer frente crítico.",
            "puntos_fuertes": ["100% de cobertura presupuestaria"],
            "riesgos_clave": ["Holgura reducida en arranque"],
            "sugerencias_ia": [
                {
                    "severidad": "media",
                    "titulo": f"Añadir nota técnica en {real_code}",
                    "motivo": "Revisar acceso de maquinaria antes del inicio.",
                    "impacto_estimado": "Mejora trazabilidad en MS Project.",
                    "operaciones": [
                        {
                            "accion": "modificar_elemento",
                            "codigo_elemento": real_code,
                            "notas_usuario": "Validado por auditoría IA",
                        }
                    ],
                },
                {
                    "severidad": "alta",
                    "titulo": "Editar tarea alucinada",
                    "motivo": "Código inexistente",
                    "impacto_estimado": "Ninguno",
                    "operaciones": [
                        {
                            "accion": "modificar_elemento",
                            "codigo_elemento": "EE-FANTASMA-999",
                            "num_equipos": 2,
                        }
                    ],
                },
            ],
        }

    app = create_inspector_app(
        server_env={"GEMINI_API_KEY": "fake-key"},
        dotenv_path=tmp_path / ".env",
        bc3_upload_dir=tmp_path / "bc3_imports",
        ai_proposal_auditor=_fake_ai_auditor,
    )
    transport = httpx.ASGITransport(app=app)
    async with httpx.AsyncClient(transport=transport, base_url="http://test") as client:
        res = await client.post(
            "/api/propuesta/auditar",
            json={"propuesta_id": pid, "usar_ia": True, "model": "gemini-3.6-flash"},
        )
    assert res.status_code == 200
    data = res.json()
    assert data["status"] == "ok"
    assert data["dictamen_ia"]["fuente"] == "ia_gemini"
    assert data["sugerencias_ia_descartadas"] == 1
    ia_sugs = [s for s in data["sugerencias_aplicables"] if s["origen"] == "ia_gemini"]
    assert len(ia_sugs) == 1
    assert ia_sugs[0]["codigos_afectados"] == [real_code]

    # Ejecutar en 1 clic la sugerencia IA validada
    applied = server.editar_propuesta_elementos(
        propuesta_id=pid,
        operaciones=ia_sugs[0]["operaciones"],
    )
    assert applied["status"] == "ok"


@pytest.mark.asyncio
async def test_inspector_html_contains_diagnostics_and_audit_controls(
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
        "diagHeaderBtn",
        "diagModal",
        "auditPropBtn",
        "auditModal",
        "auditApplySelectedBtn",
        "/api/diagnostics",
        "/api/propuesta/auditar",
        "Aplicar en 1 clic",
    ):
        assert token in html
