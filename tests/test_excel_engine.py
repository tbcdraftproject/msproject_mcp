"""Pruebas reales del motor Excel ``formualizer`` sobre el libro presupuestario."""

from __future__ import annotations

import pytest

from msproject_mcp.excel_engine import ExcelCalculationEngine


def test_c301c1a_partida_pbl_con_costes_indirectos(
    excel_engine: ExcelCalculationEngine,
) -> None:
    result = excel_engine.calcular_parametros_tarea(
        hoja="PBL ",
        parametros_entrada={
            "codigo": "C301c1a",
            "rendimiento_diario": 10.0,
            "num_equipos": 1,
        },
    )
    assert result["status"] == "ok"
    assert result["hoja"] == "PBL "
    assert result["modo_calculo"] == "partida_rendimiento_fisico"
    assert result["codigo"] == "C301c1a"
    assert result["naturaleza"] == "Partida"
    assert result["unidad"] == "ud"
    assert result["cantidad"] == pytest.approx(135.0)
    assert result["precio_unitario_pem"] == pytest.approx(12.39)
    assert result["coef_costes_indirectos"] == pytest.approx(1.06)
    assert result["precio_unitario_con_ci"] == pytest.approx(13.13)
    assert result["coste_pem"] == pytest.approx(1672.65)
    assert result["coste"] == pytest.approx(1772.55)
    assert result["duracion_dias"] == pytest.approx(13.5)


def test_c822a0001_partida_unidad_temporal_mes(
    excel_engine: ExcelCalculationEngine,
) -> None:
    result = excel_engine.calcular_parametros_tarea(
        hoja="PBL",  # Alias sin espacio final
        parametros_entrada={
            "codigo": "C822a0001",
            "dias_laborables_mes": 22,
            "num_equipos": 1,
        },
    )
    assert result["status"] == "ok"
    assert result["hoja"] == "PBL "
    assert result["modo_calculo"] == "partida_unidad_temporal_mes"
    assert result["unidad"] == "mes"
    assert result["cantidad"] == pytest.approx(7.0)
    assert result["duracion_dias"] == pytest.approx(154.0)
    assert result["coste_pem"] == pytest.approx(64527.68)
    assert result["coste"] == pytest.approx(68399.31)


def test_capitulo_01_02_produccion_economica_y_cascada_pem(
    excel_engine: ExcelCalculationEngine,
) -> None:
    result = excel_engine.calcular_parametros_tarea(
        hoja="PBL ",
        parametros_entrada={
            "codigo": "01.02",
            "produccion_diaria_eur": 5000.0,
            "num_equipos": 1,
        },
    )
    assert result["status"] == "ok"
    assert result["naturaleza"] == "Capítulo"
    assert result["modo_calculo"] == "capitulo_produccion_economica"
    assert result["coste_pem"] == pytest.approx(954513.20)
    assert result["coste"] == pytest.approx(1011783.99)
    assert result["duracion_dias"] == pytest.approx(202.4)
    assert result["total_proyecto_pem"] == pytest.approx(22905785.49)


def test_desambiguacion_codigo_repetido_por_capitulo(
    excel_engine: ExcelCalculationEngine,
) -> None:
    cap1 = excel_engine.calcular_parametros_tarea(
        hoja="PEM",
        parametros_entrada={"codigo": "C320a0e", "capitulo": "01.02", "rendimiento_diario": 500.0},
    )
    cap8 = excel_engine.calcular_parametros_tarea(
        hoja="PEM",
        parametros_entrada={"codigo": "C320a0e", "capitulo": "08.02", "rendimiento_diario": 500.0},
    )
    assert cap1["status"] == "ok"
    assert cap8["status"] == "ok"
    assert cap1["fila"] == 29
    assert cap8["fila"] == 600
    assert cap1["cantidad"] == pytest.approx(28362.12)
    assert cap8["cantidad"] == pytest.approx(2313.519)
    assert cap1["duracion_dias"] != cap8["duracion_dias"]


def test_mutacion_en_memoria_y_aislamiento_entre_invocaciones(
    excel_engine: ExcelCalculationEngine,
) -> None:
    mutated = excel_engine.calcular_parametros_tarea(
        hoja="PBL ",
        parametros_entrada={
            "codigo": "C301c1a",
            "cantidad": 200.0,
            "coef_costes_indirectos": 1.10,
            "rendimiento_diario": 20.0,
            "num_equipos": 2,
        },
    )
    assert mutated["status"] == "ok"
    assert mutated["cantidad"] == pytest.approx(200.0)
    assert mutated["coef_costes_indirectos"] == pytest.approx(1.10)
    assert mutated["precio_unitario_con_ci"] == pytest.approx(13.63)  # ROUND(12.39*1.10, 2)
    assert mutated["coste_pem"] == pytest.approx(2478.0)  # 200 * 12.39
    assert mutated["coste"] == pytest.approx(2726.0)  # 200 * 13.63
    assert mutated["duracion_dias"] == pytest.approx(5.0)  # 200 / (20 * 2)
    # Verifica que la cascada en PEM (Total R_A_I_Z) también se actualizó
    assert mutated["total_proyecto_pem"] == pytest.approx(22905785.49 + (2478.0 - 1672.65))

    # Una llamada posterior debe partir intacta desde la plantilla en memoria
    clean = excel_engine.calcular_parametros_tarea(
        hoja="PBL ",
        parametros_entrada={"codigo": "C301c1a", "rendimiento_diario": 10.0},
    )
    assert clean["status"] == "ok"
    assert clean["cantidad"] == pytest.approx(135.0)
    assert clean["coef_costes_indirectos"] == pytest.approx(1.06)
    assert clean["total_proyecto_pem"] == pytest.approx(22905785.49)


def test_captura_error_division_por_cero_rendimiento(
    excel_engine: ExcelCalculationEngine,
) -> None:
    result = excel_engine.calcular_parametros_tarea(
        hoja="PBL ",
        parametros_entrada={
            "codigo": "C301c1a",
            "rendimiento_diario": 0.0,
        },
    )
    assert result["status"] == "error"
    assert result["duracion_dias"] is None
    assert len(result["errores_formula"]) == 1
    assert result["errores_formula"][0]["error_excel"] == "#DIV/0!"


def test_captura_error_formula_personalizada_y_modo_generico_a1(
    excel_engine: ExcelCalculationEngine,
) -> None:
    err_res = excel_engine.calcular_parametros_tarea(
        hoja="PBL ",
        parametros_entrada={
            "F12": 200.0,
            "formulas_personalizadas": {"Z1": "=1/0"},
            "celda_coste": "J12",
            "celdas_salida": ["Z1"],
        },
    )
    assert err_res["status"] == "error"
    assert any(e["error_excel"] == "#DIV/0!" and e["celda"] == "Z1" for e in err_res["errores_formula"])

    ok_res = excel_engine.calcular_parametros_tarea(
        hoja="PBL ",
        parametros_entrada={
            "F12": 200.0,
            "formulas_personalizadas": {"Z2": "=ROUNDUP(F12/25, 1)"},
            "celda_duracion": "Z2",
            "celda_coste": "J12",
        },
    )
    assert ok_res["status"] == "ok"
    assert ok_res["duracion_dias"] == pytest.approx(8.0)
    assert ok_res["coste"] == pytest.approx(200.0 * 13.13)


def test_hoja_inexistente_devuelve_error_estructurado(
    excel_engine: ExcelCalculationEngine,
) -> None:
    result = excel_engine.calcular_parametros_tarea(
        hoja="HojaInventada",
        parametros_entrada={"codigo": "C301c1a"},
    )
    assert result["status"] == "error"
    assert result["modo_calculo"] == "sheet_not_found"
