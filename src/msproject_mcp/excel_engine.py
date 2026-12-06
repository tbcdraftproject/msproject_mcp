"""Motor de cálculo auxiliar en Excel basado en ``formualizer``.

Carga plantillas ``.xlsx`` / ``.xlsm`` en memoria (core Rust), muta celdas de
entrada, ejecuta el grafo incremental de dependencias mediante ``recalc()`` y
devuelve valores evaluados tipados capturando errores de fórmula sin romper el
servidor MCP.
"""

from __future__ import annotations

import logging
import os
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Literal

import formualizer as fz
from pydantic import BaseModel, ConfigDict, Field, ValidationError, model_validator

from msproject_mcp import configure_stderr_logging

logger = configure_stderr_logging(logger_name="msproject_mcp.excel_engine")

DEFAULT_EXCEL_TEMPLATE_PATH = (
    Path(__file__).resolve().parents[2]
    / "data"
    / "216_2023.CON_PRESUPUESTO_ConCostesIndirectos_v2.xlsm"
)

_CELL_REF_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)$")

_EXCEL_ERROR_MAP: dict[str, str] = {
    "Div": "#DIV/0!",
    "Value": "#VALUE!",
    "Ref": "#REF!",
    "Name": "#NAME?",
    "NA": "#N/A",
    "Num": "#NUM!",
    "Null": "#NULL!",
    "Spill": "#SPILL!",
    "Calc": "#CALC!",
}


def col_letter_to_index(col_letters: str) -> int:
    """Convierte letras de columna Excel (``A``, ``AA``, ``XFD``) a índice 1-based."""
    idx = 0
    for ch in col_letters.upper():
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    if idx < 1 or idx > 16384:
        raise ValueError(f"Columna Excel fuera de rango: {col_letters!r}")
    return idx


def col_index_to_letter(col_index: int) -> str:
    """Convierte un índice de columna 1-based a letras Excel (``1 -> 'A'``)."""
    if col_index < 1 or col_index > 16384:
        raise ValueError(f"Índice de columna fuera de rango: {col_index}")
    letters: list[str] = []
    n = col_index
    while n > 0:
        n, rem = divmod(n - 1, 26)
        letters.append(chr(ord("A") + rem))
    return "".join(reversed(letters))


def parse_cell_ref(ref: str) -> tuple[int, int]:
    """Convierte una referencia A1 (p. ej. ``'H5'`` o ``'$I$12'``) en ``(fila, col)`` 1-based."""
    match = _CELL_REF_RE.match(ref.strip())
    if not match:
        raise ValueError(f"Referencia de celda inválida: {ref!r}")
    col_letters, row_str = match.groups()
    return int(row_str), col_letter_to_index(col_letters)


def _quote_sheet_name(sheet_name: str) -> str:
    escaped = sheet_name.replace("'", "''")
    return f"'{escaped}'"


def _extract_formula_error(value: Any) -> str | None:
    """Detecta valores de error devueltos por ``formualizer`` y devuelve el código Excel."""
    if isinstance(value, dict) and value.get("type") == "Error":
        kind = str(value.get("kind", "Unknown"))
        return _EXCEL_ERROR_MAP.get(kind, f"#{kind.upper()}!")
    if isinstance(value, str) and value.startswith("#") and (
        value.endswith("!") or value.endswith("?") or value == "#N/A"
    ):
        return value
    return None


def _to_json_scalar(value: Any) -> Any:
    """Convierte valores devueltos por ``formualizer`` a tipos escalares JSON seguros."""
    if value is None or isinstance(value, (bool, int, float, str)):
        return value
    if isinstance(value, dict):
        return {str(k): _to_json_scalar(v) for k, v in value.items()}
    if isinstance(value, (list, tuple)):
        return [_to_json_scalar(v) for v in value]
    return str(value)


class ParametrosEntradaExcel(BaseModel):
    """Esquema validado de parámetros de entrada para ``calcular_parametros_tarea_excel``."""

    model_config = ConfigDict(extra="forbid")

    codigo: str | None = Field(
        default=None,
        description="Código de partida o capítulo BC3/Presto (ej. 'C301c1a', '01.02').",
    )
    fila: int | None = Field(
        default=None,
        ge=1,
        description="Número de fila 1-based en la hoja si no se busca por código.",
    )
    capitulo: str | None = Field(
        default=None,
        description="Código de capítulo padre para desambiguar códigos repetidos (ej. '01.02' u '08.02').",
    )
    ocurrencia: int = Field(
        default=1,
        ge=1,
        description="Índice 1-based de ocurrencia si el mismo código aparece en varios capítulos.",
    )
    cantidad: float | None = Field(
        default=None,
        description="Nueva medición/cantidad (CanPres) a inyectar antes de recalcular.",
    )
    precio_unitario: float | None = Field(
        default=None,
        description="Nuevo precio unitario PEM (Pres) a inyectar antes de recalcular.",
    )
    coef_costes_indirectos: float | None = Field(
        default=None,
        description="Nuevo coeficiente de Costes Indirectos (ej. 1.06 en H5/I5).",
    )
    rendimiento_diario: float | None = Field(
        default=None,
        description="Rendimiento diario por equipo (unidades/día) para Partidas.",
    )
    produccion_diaria_eur: float | None = Field(
        default=None,
        description="Ratio de producción/certificación económica diaria (€/día) por equipo.",
    )
    num_equipos: float = Field(
        default=1.0,
        description="Número de equipos o cuadrillas trabajando en paralelo.",
    )
    dias_laborables_mes: float = Field(
        default=22.0,
        description="Factor de días laborables por mes para partidas medidas en 'mes'.",
    )
    celdas: dict[str, float | int | str | bool] | None = Field(
        default=None,
        description="Mapa explícito {celda_A1: valor} a mutar directamente en la hoja.",
    )
    formulas_personalizadas: dict[str, str] | None = Field(
        default=None,
        description="Mapa opcional {celda_A1: formula_excel} a evaluar tras las mutaciones.",
    )
    celda_duracion: str | None = Field(
        default=None,
        description="Celda A1 de salida para duración en modo genérico sin código/fila.",
    )
    celda_coste: str | None = Field(
        default=None,
        description="Celda A1 de salida para coste principal en modo genérico.",
    )
    celda_coste_pem: str | None = Field(
        default=None,
        description="Celda A1 opcional de salida para coste PEM en modo genérico.",
    )
    celdas_salida: list[str] | None = Field(
        default=None,
        description="Lista adicional de celdas A1 a leer y devolver tras el recálculo.",
    )

    @model_validator(mode="before")
    @classmethod
    def _normalize_root_cell_refs(cls, data: Any) -> Any:
        """Permite pasar coordenadas A1 directamente en el diccionario raíz."""
        if not isinstance(data, dict):
            return data
        known_fields = set(cls.model_fields.keys())
        normalized: dict[str, Any] = {}
        extracted_cells: dict[str, Any] = {}
        for key, value in data.items():
            if key in known_fields:
                normalized[key] = value
            elif isinstance(key, str) and _CELL_REF_RE.match(key.strip()):
                extracted_cells[key.strip().upper().replace("$", "")] = value
            else:
                normalized[key] = value
        if extracted_cells:
            existing = dict(normalized.get("celdas") or {})
            existing.update(extracted_cells)
            normalized["celdas"] = existing
        return normalized


class ErrorFormulaDetalle(BaseModel):
    """Detalle de un error de fórmula Excel capturado durante el recálculo."""

    hoja: str
    celda: str
    error_excel: str
    formula: str | None = None


class ResultadoCalculoExcel(BaseModel):
    """Resultado estructurado y tipado de ``ExcelCalculationEngine``."""

    status: Literal["ok", "error"]
    hoja: str
    modo_calculo: str
    codigo: str | None = None
    naturaleza: str | None = None
    unidad: str | None = None
    resumen: str | None = None
    capitulo_padre: str | None = None
    fila: int | None = None
    duracion_dias: float | None = None
    coste: float | None = None
    coste_pem: float | None = None
    coef_costes_indirectos: float | None = None
    cantidad: float | None = None
    precio_unitario_pem: float | None = None
    precio_unitario_con_ci: float | None = None
    total_proyecto_pem: float | None = None
    valores_celdas: dict[str, Any] = Field(default_factory=dict)
    errores_formula: list[ErrorFormulaDetalle] = Field(default_factory=list)
    mensaje: str | None = None


@dataclass(frozen=True)
class _SheetLayout:
    kind: Literal["pem", "pbl", "generic"]
    code_col: int
    nat_col: int
    ud_col: int
    resumen_col: int
    can_col: int
    pres_col: int
    imp_col: int
    ci_precio_col: int | None
    ci_imp_col: int | None
    ci_coef_row: int
    ci_coef_col: int
    header_row: int


@dataclass(frozen=True)
class _IndexedRow:
    sheet_name: str
    row: int
    codigo: str
    naturaleza: str
    unidad: str
    resumen: str
    capitulo_padre: str | None
    ocurrencia_codigo: int


class ExcelCalculationEngine:
    """Motor de evaluación de hojas Excel en memoria usando ``formualizer``."""

    _CALC_SHEET = "_MCP_Calc"

    def __init__(self, workbook_path: str | Path | None = None) -> None:
        resolved = self._resolve_workbook_path(workbook_path)
        if not resolved.exists():
            raise FileNotFoundError(
                f"No se encontró el libro Excel auxiliar en: {resolved}"
            )
        self.workbook_path: Path = resolved
        self._workbook_bytes: bytes = self.workbook_path.read_bytes()
        self._sheet_names_cache: list[str] | None = None
        self._layouts: dict[str, _SheetLayout] = {}
        self._row_index: dict[str, list[_IndexedRow]] = {}
        self._total_raiz_row: dict[str, int] = {}
        self._build_metadata_index()

    @staticmethod
    def _resolve_workbook_path(workbook_path: str | Path | None) -> Path:
        if workbook_path is not None:
            return Path(workbook_path).expanduser().resolve()
        env_path = os.environ.get("MSPROJECT_EXCEL_PATH")
        if env_path:
            return Path(env_path).expanduser().resolve()
        return DEFAULT_EXCEL_TEMPLATE_PATH.resolve()

    def _load_workbook(self) -> fz.Workbook:
        return fz.load_workbook_bytes(self._workbook_bytes)

    @staticmethod
    def _get_sheet_names(wb: fz.Workbook) -> list[str]:
        names = wb.sheet_names
        if callable(names):
            return list(names())
        return list(names)

    def list_sheets(self) -> list[str]:
        """Devuelve la lista exacta de hojas del libro cargado."""
        if self._sheet_names_cache is None:
            wb = self._load_workbook()
            self._sheet_names_cache = self._get_sheet_names(wb)
        return list(self._sheet_names_cache)

    def resolve_sheet_name(self, hoja: str) -> str:
        """Resuelve el nombre real de una hoja tolerando espacios o alias comunes."""
        sheets = self.list_sheets()
        if hoja in sheets:
            return hoja

        normalized_target = hoja.strip().lower()
        alias_map = {
            "pem": "pem bc3 sinnegros",
            "pbl": "pbl",
        }
        normalized_target = alias_map.get(normalized_target, normalized_target)

        for candidate in sheets:
            if candidate.strip().lower() == normalized_target:
                return candidate

        raise ValueError(
            f"La hoja {hoja!r} no existe en el libro. Hojas disponibles: {sheets}"
        )

    def _build_metadata_index(self) -> None:
        wb = self._load_workbook()
        self._sheet_names_cache = self._get_sheet_names(wb)
        for sheet_name in self._sheet_names_cache:
            layout = self._detect_layout(wb, sheet_name)
            self._layouts[sheet_name] = layout
            if layout.kind in ("pem", "pbl"):
                self._index_budget_sheet(wb, sheet_name, layout)

    @staticmethod
    def _detect_layout(wb: fz.Workbook, sheet_name: str) -> _SheetLayout:
        sh = wb.sheet(sheet_name)
        preview = sh.get_values(fz.RangeAddress(sheet_name, 1, 1, 15, 11))
        for r_idx, row_vals in enumerate(preview, start=1):
            norm = [str(v).strip() if v is not None else "" for v in row_vals]
            if (
                len(norm) >= 7
                and norm[0] == "Código"
                and norm[1] == "Nat"
                and norm[4] == "CanPres"
            ):
                return _SheetLayout(
                    kind="pem",
                    code_col=1,
                    nat_col=2,
                    ud_col=3,
                    resumen_col=4,
                    can_col=5,
                    pres_col=6,
                    imp_col=7,
                    ci_precio_col=8,
                    ci_imp_col=None,
                    ci_coef_row=5,
                    ci_coef_col=8,
                    header_row=r_idx,
                )
            if (
                len(norm) >= 8
                and norm[1] == "Código"
                and norm[2] == "Nat"
                and norm[5] == "CanPres"
            ):
                return _SheetLayout(
                    kind="pbl",
                    code_col=2,
                    nat_col=3,
                    ud_col=4,
                    resumen_col=5,
                    can_col=6,
                    pres_col=7,
                    imp_col=8,
                    ci_precio_col=9,
                    ci_imp_col=10,
                    ci_coef_row=5,
                    ci_coef_col=9,
                    header_row=r_idx,
                )
        return _SheetLayout(
            kind="generic",
            code_col=1,
            nat_col=2,
            ud_col=3,
            resumen_col=4,
            can_col=5,
            pres_col=6,
            imp_col=7,
            ci_precio_col=None,
            ci_imp_col=None,
            ci_coef_row=1,
            ci_coef_col=1,
            header_row=1,
        )

    def _index_budget_sheet(
        self, wb: fz.Workbook, sheet_name: str, layout: _SheetLayout
    ) -> None:
        sh = wb.sheet(sheet_name)
        entries: list[_IndexedRow] = []
        code_counts: dict[str, int] = {}
        current_chapter: str | None = None
        start_row = layout.header_row + 1
        max_col = max(layout.imp_col, layout.ci_imp_col or layout.imp_col)

        chunk_start = start_row
        consecutive_empty = 0
        while chunk_start <= 10000:
            chunk_end = chunk_start + 499
            rows = sh.get_values(
                fz.RangeAddress(sheet_name, chunk_start, 1, chunk_end, max_col)
            )
            for offset, row_vals in enumerate(rows):
                row_num = chunk_start + offset
                if all(v is None or str(v).strip() == "" for v in row_vals):
                    consecutive_empty += 1
                    if consecutive_empty >= 30 and entries:
                        self._row_index[sheet_name] = entries
                        return
                    continue
                consecutive_empty = 0

                code_raw = row_vals[layout.code_col - 1]
                nat_raw = row_vals[layout.nat_col - 1]
                ud_raw = row_vals[layout.ud_col - 1]
                resumen_raw = row_vals[layout.resumen_col - 1]

                resumen = str(resumen_raw).strip() if resumen_raw is not None else ""
                if resumen == "Total R_A_I_Z":
                    self._total_raiz_row[sheet_name] = row_num

                if code_raw is None or str(code_raw).strip() == "":
                    continue
                if nat_raw not in ("Capítulo", "Partida"):
                    continue

                code = str(code_raw).strip()
                nat = str(nat_raw).strip()
                ud = str(ud_raw).strip() if ud_raw is not None else ""

                if nat == "Capítulo":
                    current_chapter = code
                    parent_cap = code
                else:
                    parent_cap = current_chapter

                occ = code_counts.get(code, 0) + 1
                code_counts[code] = occ
                entries.append(
                    _IndexedRow(
                        sheet_name=sheet_name,
                        row=row_num,
                        codigo=code,
                        naturaleza=nat,
                        unidad=ud,
                        resumen=resumen,
                        capitulo_padre=parent_cap,
                        ocurrencia_codigo=occ,
                    )
                )
            chunk_start = chunk_end + 1

        self._row_index[sheet_name] = entries

    def _find_pem_sheet(self) -> str | None:
        for name, layout in self._layouts.items():
            if layout.kind == "pem":
                return name
        return None

    def _find_pbl_sheet(self) -> str | None:
        for name, layout in self._layouts.items():
            if layout.kind == "pbl":
                return name
        return None

    def _resolve_indexed_row(
        self,
        sheet_name: str,
        params: ParametrosEntradaExcel,
    ) -> _IndexedRow | None:
        entries = self._row_index.get(sheet_name, [])
        if not entries:
            return None

        if params.fila is not None:
            for item in entries:
                if item.row == params.fila:
                    return item
            raise ValueError(
                f"La fila {params.fila} no corresponde a una Partida o Capítulo válido en {sheet_name!r}."
            )

        if params.codigo is not None:
            target_code = params.codigo.strip()
            matches = [e for e in entries if e.codigo == target_code]
            if not matches:
                matches = [
                    e for e in entries if e.codigo.lower() == target_code.lower()
                ]
            if not matches:
                raise ValueError(
                    f"No se encontró el código {params.codigo!r} en la hoja {sheet_name!r}."
                )
            if params.capitulo is not None:
                cap_target = params.capitulo.strip()
                cap_matches = [
                    e
                    for e in matches
                    if e.capitulo_padre == cap_target
                    or (e.capitulo_padre and e.capitulo_padre.startswith(cap_target))
                ]
                if not cap_matches:
                    raise ValueError(
                        f"El código {params.codigo!r} no existe bajo el capítulo {params.capitulo!r} en {sheet_name!r}."
                    )
                matches = cap_matches
            if params.ocurrencia > len(matches):
                raise ValueError(
                    f"La ocurrencia {params.ocurrencia} supera las {len(matches)} coincidencias "
                    f"de {params.codigo!r} en {sheet_name!r}."
                )
            return matches[params.ocurrencia - 1]

        return None

    def _find_paired_row(
        self,
        source_entry: _IndexedRow,
        other_sheet: str | None,
    ) -> _IndexedRow | None:
        if other_sheet is None:
            return None
        if other_sheet == source_entry.sheet_name:
            return source_entry
        candidates = [
            e
            for e in self._row_index.get(other_sheet, [])
            if e.codigo == source_entry.codigo
            and e.naturaleza == source_entry.naturaleza
        ]
        if not candidates:
            return None
        for item in candidates:
            if item.ocurrencia_codigo == source_entry.ocurrencia_codigo:
                return item
        if source_entry.capitulo_padre:
            for item in candidates:
                if item.capitulo_padre == source_entry.capitulo_padre:
                    return item
        return candidates[0]

    @staticmethod
    def recalculate(wb: fz.Workbook) -> Any:
        """Ejecuta el recálculo del grafo de dependencias en ``formualizer``."""
        return wb.recalc()

    @staticmethod
    def _evaluate_and_check_errors(
        wb: fz.Workbook,
        sheet_name: str,
        cell_ref: str,
        errors: list[ErrorFormulaDetalle],
    ) -> Any:
        row, col = parse_cell_ref(cell_ref)
        val = wb.evaluate_cell(sheet_name, row, col)
        err_code = _extract_formula_error(val)
        if err_code is not None:
            formula_txt = wb.get_formula(sheet_name, row, col)
            errors.append(
                ErrorFormulaDetalle(
                    hoja=sheet_name,
                    celda=cell_ref.upper().replace("$", ""),
                    error_excel=err_code,
                    formula=formula_txt if isinstance(formula_txt, str) else None,
                )
            )
            return err_code
        return _to_json_scalar(val)

    def _apply_cell_mutations(
        self,
        wb: fz.Workbook,
        target_sheet: str,
        params: ParametrosEntradaExcel,
    ) -> list[str]:
        applied: list[str] = []
        if params.celdas:
            for ref, value in params.celdas.items():
                row, col = parse_cell_ref(ref)
                wb.set_value(target_sheet, row, col, value)
                applied.append(f"{target_sheet}!{ref.upper().replace('$', '')}")
        if params.formulas_personalizadas:
            for ref, formula in params.formulas_personalizadas.items():
                row, col = parse_cell_ref(ref)
                formula_str = formula if formula.startswith("=") else f"={formula}"
                wb.set_formula(target_sheet, row, col, formula_str)
                applied.append(f"{target_sheet}!{ref.upper().replace('$', '')}")
        return applied

    def calcular_parametros_tarea(
        self,
        hoja: str,
        parametros_entrada: dict[str, Any],
    ) -> dict[str, Any]:
        """Muta entradas en memoria, recalcula con ``formualizer`` y devuelve resultados tipados."""
        try:
            params = ParametrosEntradaExcel.model_validate(parametros_entrada)
        except ValidationError as exc:
            return ResultadoCalculoExcel(
                status="error",
                hoja=hoja,
                modo_calculo="validation_error",
                mensaje=f"Parámetros de entrada inválidos: {exc}",
            ).model_dump(mode="json")

        try:
            target_sheet = self.resolve_sheet_name(hoja)
        except ValueError as exc:
            return ResultadoCalculoExcel(
                status="error",
                hoja=hoja,
                modo_calculo="sheet_not_found",
                mensaje=str(exc),
            ).model_dump(mode="json")

        wb = self._load_workbook()
        layout = self._layouts[target_sheet]

        try:
            entry = self._resolve_indexed_row(target_sheet, params)
        except ValueError as exc:
            return ResultadoCalculoExcel(
                status="error",
                hoja=target_sheet,
                modo_calculo="lookup_error",
                mensaje=str(exc),
            ).model_dump(mode="json")

        # Modo genérico (sin código ni fila presupuestaria)
        if entry is None:
            return self._run_generic_mode(wb, target_sheet, params)

        return self._run_budget_mode(wb, target_sheet, layout, entry, params)

    def _run_generic_mode(
        self,
        wb: fz.Workbook,
        target_sheet: str,
        params: ParametrosEntradaExcel,
    ) -> dict[str, Any]:
        try:
            self._apply_cell_mutations(wb, target_sheet, params)
            self.recalculate(wb)
        except Exception as exc:
            logger.exception("Error evaluando libro Excel en modo genérico")
            return ResultadoCalculoExcel(
                status="error",
                hoja=target_sheet,
                modo_calculo="generico_celdas",
                mensaje=f"Error ejecutando formualizer: {exc}",
            ).model_dump(mode="json")

        errors: list[ErrorFormulaDetalle] = []
        valores_celdas: dict[str, Any] = {}

        refs_to_read: list[str] = []
        for ref in [params.celda_duracion, params.celda_coste, params.celda_coste_pem]:
            if ref:
                refs_to_read.append(ref)
        if params.celdas_salida:
            refs_to_read.extend(params.celdas_salida)
        if params.formulas_personalizadas:
            refs_to_read.extend(params.formulas_personalizadas.keys())

        seen_refs: set[str] = set()
        for ref in refs_to_read:
            norm_ref = ref.strip().upper().replace("$", "")
            if norm_ref in seen_refs:
                continue
            seen_refs.add(norm_ref)
            try:
                valores_celdas[norm_ref] = self._evaluate_and_check_errors(
                    wb, target_sheet, norm_ref, errors
                )
            except ValueError as exc:
                return ResultadoCalculoExcel(
                    status="error",
                    hoja=target_sheet,
                    modo_calculo="generico_celdas",
                    mensaje=str(exc),
                ).model_dump(mode="json")

        duracion_val = (
            valores_celdas.get(params.celda_duracion.strip().upper().replace("$", ""))
            if params.celda_duracion
            else None
        )
        coste_val = (
            valores_celdas.get(params.celda_coste.strip().upper().replace("$", ""))
            if params.celda_coste
            else None
        )
        coste_pem_val = (
            valores_celdas.get(params.celda_coste_pem.strip().upper().replace("$", ""))
            if params.celda_coste_pem
            else None
        )

        if errors:
            return ResultadoCalculoExcel(
                status="error",
                hoja=target_sheet,
                modo_calculo="generico_celdas",
                duracion_dias=None,
                coste=None,
                coste_pem=None,
                valores_celdas=valores_celdas,
                errores_formula=errors,
                mensaje="Se detectaron errores de fórmula al recalcular en Excel.",
            ).model_dump(mode="json")

        return ResultadoCalculoExcel(
            status="ok",
            hoja=target_sheet,
            modo_calculo="generico_celdas",
            duracion_dias=float(duracion_val) if isinstance(duracion_val, (int, float)) else None,
            coste=float(coste_val) if isinstance(coste_val, (int, float)) else None,
            coste_pem=float(coste_pem_val) if isinstance(coste_pem_val, (int, float)) else None,
            valores_celdas=valores_celdas,
        ).model_dump(mode="json")

    def _run_budget_mode(
        self,
        wb: fz.Workbook,
        target_sheet: str,
        layout: _SheetLayout,
        entry: _IndexedRow,
        params: ParametrosEntradaExcel,
    ) -> dict[str, Any]:
        pem_sheet = self._find_pem_sheet()
        pbl_sheet = self._find_pbl_sheet()
        pem_entry = self._find_paired_row(entry, pem_sheet)
        pbl_entry = self._find_paired_row(entry, pbl_sheet)

        try:
            # 1. Aplicar mutaciones explícitas de celdas / fórmulas personalizadas
            self._apply_cell_mutations(wb, target_sheet, params)

            # 2. Aplicar mutaciones de dominio presupuestario en hoja destino y emparejada
            if params.coef_costes_indirectos is not None:
                if pem_sheet is not None:
                    pem_layout = self._layouts[pem_sheet]
                    wb.set_value(
                        pem_sheet,
                        pem_layout.ci_coef_row,
                        pem_layout.ci_coef_col,
                        float(params.coef_costes_indirectos),
                    )
                if pbl_sheet is not None:
                    pbl_layout = self._layouts[pbl_sheet]
                    wb.set_value(
                        pbl_sheet,
                        pbl_layout.ci_coef_row,
                        pbl_layout.ci_coef_col,
                        float(params.coef_costes_indirectos),
                    )

            if params.cantidad is not None:
                wb.set_value(
                    target_sheet, entry.row, layout.can_col, float(params.cantidad)
                )
                if pem_entry is not None and pem_sheet is not None and pem_sheet != target_sheet:
                    wb.set_value(
                        pem_sheet,
                        pem_entry.row,
                        self._layouts[pem_sheet].can_col,
                        float(params.cantidad),
                    )
                if pbl_entry is not None and pbl_sheet is not None and pbl_sheet != target_sheet:
                    wb.set_value(
                        pbl_sheet,
                        pbl_entry.row,
                        self._layouts[pbl_sheet].can_col,
                        float(params.cantidad),
                    )

            if params.precio_unitario is not None:
                wb.set_value(
                    target_sheet, entry.row, layout.pres_col, float(params.precio_unitario)
                )
                if pem_entry is not None and pem_sheet is not None and pem_sheet != target_sheet:
                    wb.set_value(
                        pem_sheet,
                        pem_entry.row,
                        self._layouts[pem_sheet].pres_col,
                        float(params.precio_unitario),
                    )
                if pbl_entry is not None and pbl_sheet is not None and pbl_sheet != target_sheet:
                    wb.set_value(
                        pbl_sheet,
                        pbl_entry.row,
                        self._layouts[pbl_sheet].pres_col,
                        float(params.precio_unitario),
                    )

            # 3. Construir hoja de cálculo en memoria con fórmulas reales para duración y costes
            calc = self._CALC_SHEET
            if calc not in self._get_sheet_names(wb):
                wb.add_sheet(calc)

            q_target = _quote_sheet_name(target_sheet)
            can_ref = f"{q_target}!{col_index_to_letter(layout.can_col)}{entry.row}"
            pres_ref = f"{q_target}!{col_index_to_letter(layout.pres_col)}{entry.row}"

            if pbl_sheet is not None:
                pbl_layout = self._layouts[pbl_sheet]
                ci_ref = (
                    f"{_quote_sheet_name(pbl_sheet)}!"
                    f"${col_index_to_letter(pbl_layout.ci_coef_col)}${pbl_layout.ci_coef_row}"
                )
            else:
                ci_ref = (
                    f"{q_target}!${col_index_to_letter(layout.ci_coef_col)}${layout.ci_coef_row}"
                )

            wb.set_value(calc, 2, 1, "Cantidad")
            wb.set_value(calc, 3, 1, "PrecioUnitarioPEM")
            wb.set_value(calc, 4, 1, "CoeficienteCI")
            wb.set_value(calc, 5, 1, "CostePEM")
            wb.set_value(calc, 6, 1, "PrecioUnitarioConCI")
            wb.set_value(calc, 7, 1, "CosteConCI")
            wb.set_value(calc, 8, 1, "DuracionDias")
            wb.set_value(calc, 9, 1, "NumEquipos")
            wb.set_value(calc, 10, 1, "DiasLaborablesMes")
            wb.set_value(calc, 11, 1, "RendimientoDiario")
            wb.set_value(calc, 12, 1, "ProduccionDiariaEUR")

            wb.set_formula(calc, 2, 2, f"={can_ref}")
            wb.set_formula(calc, 4, 2, f"={ci_ref}")
            wb.set_value(calc, 9, 2, float(params.num_equipos))
            wb.set_value(calc, 10, 2, float(params.dias_laborables_mes))

            if entry.naturaleza == "Capítulo":
                if pem_entry is not None and pem_sheet is not None:
                    pem_layout = self._layouts[pem_sheet]
                    pem_imp_ref = (
                        f"{_quote_sheet_name(pem_sheet)}!"
                        f"{col_index_to_letter(pem_layout.imp_col)}{pem_entry.row}"
                    )
                    wb.set_formula(calc, 5, 2, f"={pem_imp_ref}")
                else:
                    imp_ref = f"{q_target}!{col_index_to_letter(layout.imp_col)}{entry.row}"
                    wb.set_formula(calc, 5, 2, f"={imp_ref}")
                wb.set_formula(calc, 3, 2, "=B5")
                wb.set_formula(calc, 6, 2, "=ROUND(B3*B4, 2)")
                wb.set_formula(calc, 7, 2, "=ROUND(B5*B4, 2)")
            else:
                wb.set_formula(calc, 3, 2, f"={pres_ref}")
                if pem_entry is not None and pem_sheet is not None:
                    pem_layout = self._layouts[pem_sheet]
                    pem_imp_ref = (
                        f"{_quote_sheet_name(pem_sheet)}!"
                        f"{col_index_to_letter(pem_layout.imp_col)}{pem_entry.row}"
                    )
                    wb.set_formula(calc, 5, 2, f"=ROUND({pem_imp_ref}, 2)")
                else:
                    wb.set_formula(calc, 5, 2, "=ROUND(B2*B3, 2)")

                if layout.kind == "pbl" and layout.ci_precio_col and layout.ci_imp_col:
                    pbl_pu_ci = f"{q_target}!{col_index_to_letter(layout.ci_precio_col)}{entry.row}"
                    pbl_imp_ci = f"{q_target}!{col_index_to_letter(layout.ci_imp_col)}{entry.row}"
                    wb.set_formula(calc, 6, 2, f"={pbl_pu_ci}")
                    wb.set_formula(calc, 7, 2, f"=ROUND({pbl_imp_ci}, 2)")
                elif pbl_entry is not None and pbl_sheet is not None:
                    pbl_layout = self._layouts[pbl_sheet]
                    q_pbl = _quote_sheet_name(pbl_sheet)
                    pbl_pu_ci = f"{q_pbl}!{col_index_to_letter(pbl_layout.ci_precio_col or 9)}{pbl_entry.row}"
                    pbl_imp_ci = f"{q_pbl}!{col_index_to_letter(pbl_layout.ci_imp_col or 10)}{pbl_entry.row}"
                    wb.set_formula(calc, 6, 2, f"={pbl_pu_ci}")
                    wb.set_formula(calc, 7, 2, f"=ROUND({pbl_imp_ci}, 2)")
                else:
                    wb.set_formula(calc, 6, 2, "=ROUND(B3*B4, 2)")
                    wb.set_formula(calc, 7, 2, "=ROUND(B2*B6, 2)")

            # Fórmula de duración según modo acordado (Partida física/mes vs Capítulo económico)
            if entry.naturaleza == "Partida":
                if (
                    params.produccion_diaria_eur is not None
                    and params.rendimiento_diario is None
                ):
                    modo_calculo = "partida_produccion_economica"
                    wb.set_value(calc, 12, 2, float(params.produccion_diaria_eur))
                    wb.set_formula(calc, 8, 2, "=ROUNDUP(B7/(B12*B9), 1)")
                elif (
                    entry.unidad.lower() == "mes"
                    and params.rendimiento_diario is None
                ):
                    modo_calculo = "partida_unidad_temporal_mes"
                    wb.set_formula(calc, 8, 2, "=ROUND(B2*B10/B9, 2)")
                else:
                    modo_calculo = "partida_rendimiento_fisico"
                    rendimiento = (
                        float(params.rendimiento_diario)
                        if params.rendimiento_diario is not None
                        else 1.0
                    )
                    wb.set_value(calc, 11, 2, rendimiento)
                    wb.set_formula(calc, 8, 2, "=ROUNDUP(B2/(B11*B9), 1)")
            else:
                if (
                    params.rendimiento_diario is not None
                    and params.produccion_diaria_eur is None
                ):
                    modo_calculo = "capitulo_rendimiento_fisico"
                    wb.set_value(calc, 11, 2, float(params.rendimiento_diario))
                    wb.set_formula(calc, 8, 2, "=ROUNDUP(B2/(B11*B9), 1)")
                else:
                    modo_calculo = "capitulo_produccion_economica"
                    prod_eur = (
                        float(params.produccion_diaria_eur)
                        if params.produccion_diaria_eur is not None
                        else 5000.0
                    )
                    wb.set_value(calc, 12, 2, prod_eur)
                    wb.set_formula(calc, 8, 2, "=ROUNDUP(B7/(B12*B9), 1)")

            has_total_raiz = False
            if pem_sheet is not None and pem_sheet in self._total_raiz_row:
                raiz_row = self._total_raiz_row[pem_sheet]
                pem_imp_col = col_index_to_letter(self._layouts[pem_sheet].imp_col)
                wb.set_value(calc, 13, 1, "TotalProyectoPEM")
                wb.set_formula(
                    calc,
                    13,
                    2,
                    f"={_quote_sheet_name(pem_sheet)}!{pem_imp_col}{raiz_row}",
                )
                has_total_raiz = True

            # 4. Recálculo completo del grafo de dependencias en Rust
            self.recalculate(wb)
        except Exception as exc:
            logger.exception("Error preparando o recalculando fórmulas con formualizer")
            return ResultadoCalculoExcel(
                status="error",
                hoja=target_sheet,
                modo_calculo="engine_exception",
                codigo=entry.codigo,
                naturaleza=entry.naturaleza,
                unidad=entry.unidad,
                resumen=entry.resumen,
                capitulo_padre=entry.capitulo_padre,
                fila=entry.row,
                mensaje=f"Error ejecutando formualizer: {exc}",
            ).model_dump(mode="json")

        # 5. Evaluar y verificar errores de fórmula (#DIV/0!, #VALUE!, etc.)
        errors: list[ErrorFormulaDetalle] = []
        cantidad_val = self._evaluate_and_check_errors(wb, calc, "B2", errors)
        pu_pem_val = self._evaluate_and_check_errors(wb, calc, "B3", errors)
        coef_ci_val = self._evaluate_and_check_errors(wb, calc, "B4", errors)
        coste_pem_val = self._evaluate_and_check_errors(wb, calc, "B5", errors)
        pu_ci_val = self._evaluate_and_check_errors(wb, calc, "B6", errors)
        coste_ci_val = self._evaluate_and_check_errors(wb, calc, "B7", errors)
        duracion_val = self._evaluate_and_check_errors(wb, calc, "B8", errors)
        total_raiz_val = (
            self._evaluate_and_check_errors(wb, calc, "B13", errors)
            if has_total_raiz
            else None
        )

        valores_celdas: dict[str, Any] = {}
        extra_refs: list[str] = []
        if params.celdas_salida:
            extra_refs.extend(params.celdas_salida)
        if params.formulas_personalizadas:
            extra_refs.extend(params.formulas_personalizadas.keys())

        seen_refs: set[str] = set()
        for ref in extra_refs:
            norm_ref = ref.strip().upper().replace("$", "")
            if norm_ref in seen_refs:
                continue
            seen_refs.add(norm_ref)
            try:
                valores_celdas[norm_ref] = self._evaluate_and_check_errors(
                    wb, target_sheet, norm_ref, errors
                )
            except ValueError as exc:
                return ResultadoCalculoExcel(
                    status="error",
                    hoja=target_sheet,
                    modo_calculo=modo_calculo,
                    codigo=entry.codigo,
                    fila=entry.row,
                    mensaje=str(exc),
                ).model_dump(mode="json")

        if errors:
            return ResultadoCalculoExcel(
                status="error",
                hoja=target_sheet,
                modo_calculo=modo_calculo,
                codigo=entry.codigo,
                naturaleza=entry.naturaleza,
                unidad=entry.unidad,
                resumen=entry.resumen,
                capitulo_padre=entry.capitulo_padre,
                fila=entry.row,
                duracion_dias=None,
                coste=float(coste_ci_val) if isinstance(coste_ci_val, (int, float)) else None,
                coste_pem=float(coste_pem_val) if isinstance(coste_pem_val, (int, float)) else None,
                coef_costes_indirectos=float(coef_ci_val) if isinstance(coef_ci_val, (int, float)) else None,
                cantidad=float(cantidad_val) if isinstance(cantidad_val, (int, float)) else None,
                precio_unitario_pem=float(pu_pem_val) if isinstance(pu_pem_val, (int, float)) else None,
                precio_unitario_con_ci=float(pu_ci_val) if isinstance(pu_ci_val, (int, float)) else None,
                total_proyecto_pem=float(total_raiz_val) if isinstance(total_raiz_val, (int, float)) else None,
                valores_celdas=valores_celdas,
                errores_formula=errors,
                mensaje="Se detectaron errores de fórmula al recalcular en Excel.",
            ).model_dump(mode="json")

        return ResultadoCalculoExcel(
            status="ok",
            hoja=target_sheet,
            modo_calculo=modo_calculo,
            codigo=entry.codigo,
            naturaleza=entry.naturaleza,
            unidad=entry.unidad,
            resumen=entry.resumen,
            capitulo_padre=entry.capitulo_padre,
            fila=entry.row,
            duracion_dias=round(float(duracion_val), 2),
            coste=round(float(coste_ci_val), 2),
            coste_pem=round(float(coste_pem_val), 2),
            coef_costes_indirectos=round(float(coef_ci_val), 4),
            cantidad=float(cantidad_val),
            precio_unitario_pem=round(float(pu_pem_val), 4),
            precio_unitario_con_ci=round(float(pu_ci_val), 4),
            total_proyecto_pem=(
                round(float(total_raiz_val), 2)
                if isinstance(total_raiz_val, (int, float))
                else None
            ),
            valores_celdas=valores_celdas,
        ).model_dump(mode="json")
