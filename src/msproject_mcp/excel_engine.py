"""Motor de cálculo auxiliar en Excel basado en ``formualizer``.

Carga plantillas ``.xlsx`` / ``.xlsm`` en memoria (core Rust), muta celdas de
entrada, ejecuta el grafo incremental de dependencias mediante ``recalc()`` y
devuelve valores evaluados tipados capturando errores de fórmula sin romper el
servidor MCP.
"""

from __future__ import annotations

import io
import logging
import os
import re
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass, replace
from pathlib import Path
from typing import Any, Literal

import formualizer as fz
from pydantic import BaseModel, ConfigDict, Field, ValidationError, model_validator

from msproject_mcp import configure_stderr_logging
from msproject_mcp.analytics import append_cbs_trace_to_notes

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


def _normalize_budget_text(text: str) -> str:
    """Normaliza texto eliminando tildes y colapsando espacios para búsquedas BC3."""
    decomposed = unicodedata.normalize("NFD", str(text or ""))
    stripped = "".join(ch for ch in decomposed if unicodedata.category(ch) != "Mn")
    return " ".join(stripped.lower().split())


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


class PartidaCapituloResumenExcel(BaseModel):
    """Resumen evaluado de un capítulo o partida dentro del presupuesto BC3."""

    fila: int
    codigo: str
    naturaleza: Literal["Capítulo", "Partida"]
    nivel_wbs: int
    capitulo_padre: str | None = None
    unidad: str = ""
    resumen: str
    cantidad: float = 0.0
    precio_unitario_pem: float = 0.0
    coste_pem: float = 0.0
    precio_unitario_con_ci: float = 0.0
    coste: float = 0.0
    num_subcapitulos: int = 0
    num_partidas: int = 0


class ResultadoBusquedaPresupuestoExcel(BaseModel):
    """Resultado estructurado de búsqueda/exploración en el presupuesto BC3 Excel."""

    status: Literal["ok", "error"] = "ok"
    hoja: str
    coef_costes_indirectos: float = 1.0
    total_proyecto_pem: float | None = None
    total_coincidencias: int = 0
    devueltos: int = 0
    truncado: bool = False
    items: list[PartidaCapituloResumenExcel] = Field(default_factory=list)
    mensaje: str | None = None


class NodoPlanCapituloBC3(BaseModel):
    """Nodo normalizado (capítulo resumen, partida operativa o hito) del plan BC3."""

    orden: int
    fila_excel: int | None = None
    codigo: str | None = None
    nombre_tarea: str
    tipo_tarea: Literal["resumen", "normal", "hito"]
    nivel_relativo: int
    capitulo_padre_codigo: str | None = None
    unidad: str = ""
    cantidad: float | None = None
    precio_unitario_pem: float | None = None
    precio_unitario_con_ci: float | None = None
    coste_pem: float | None = None
    coste: float | None = None
    duracion_dias: float = 0.0
    modo_duracion: str = "resumen_agregado"
    num_equipos: float = 1.0
    rendimiento_aplicado: float | None = None
    notas: str = ""


class PlanImportacionCapituloExcel(BaseModel):
    """Plan completo evaluado con ``formualizer`` para volcar un capítulo BC3 a MS Project."""

    status: Literal["ok", "error"] = "ok"
    hoja: str
    capitulo_origen_codigo: str
    capitulo_origen_nombre: str
    modo_desglose: Literal["partidas", "solo_capitulos"] = "partidas"
    conservar_subcapitulos: bool = True
    coef_costes_indirectos: float = 1.0
    produccion_diaria_eur_defecto: float = 5000.0
    num_equipos_defecto: float = 1.0
    total_nodos: int = 0
    total_resumenes: int = 0
    total_tareas_operativas: int = 0
    total_hitos: int = 0
    coste_total_pem: float = 0.0
    coste_total_con_ci: float = 0.0
    duracion_estimada_secuencial_dias: float = 0.0
    duracion_estimada_con_vinculo_dias: float = 0.0
    nodos: list[NodoPlanCapituloBC3] = Field(default_factory=list)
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
    ci_already_included: bool = False
    detected_ci_factor: float = 1.0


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
        self._cached_budget_values: dict[str, dict[int, tuple[float | None, float | None, float | None]]] = {}
        self._full_precision_zero: bool = False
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

    def _inspect_presto_sheet_xml(
        self,
        sheet_name: str,
        layout: _SheetLayout,
    ) -> tuple[bool, float, dict[int, tuple[float | None, float | None, float | None]]]:
        """Inspecciona en memoria el XML de una hoja Presto para detectar fullPrecision=0 y factor CI."""
        full_prec_zero = False
        ci_counts: dict[str, int] = {}
        cached_rows: dict[int, tuple[float | None, float | None, float | None]] = {}
        try:
            with zipfile.ZipFile(io.BytesIO(self._workbook_bytes)) as zf:
                names = set(zf.namelist())
                if "xl/workbook.xml" not in names or "xl/_rels/workbook.xml.rels" not in names:
                    return False, 1.0, {}
                ns_m = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
                wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
                calc_pr = wb_root.find("m:calcPr", ns_m)
                if calc_pr is not None and str(calc_pr.attrib.get("fullPrecision", "")).strip() == "0":
                    full_prec_zero = True

                rel_id: str | None = None
                rid_attr = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
                for sh_el in wb_root.findall(".//m:sheets/m:sheet", ns_m):
                    if sh_el.attrib.get("name") == sheet_name:
                        rel_id = sh_el.attrib.get(rid_attr)
                        break
                if not rel_id:
                    return full_prec_zero, 1.0, {}

                rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
                target_path: str | None = None
                for rel_el in rels_root:
                    if rel_el.attrib.get("Id") == rel_id:
                        raw_t = str(rel_el.attrib.get("Target") or "").lstrip("/")
                        target_path = raw_t if raw_t.startswith("xl/") else f"xl/{raw_t}"
                        break
                if not target_path or target_path not in names:
                    return full_prec_zero, 1.0, {}

                sst: list[str] = []
                if "xl/sharedStrings.xml" in names:
                    sst_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
                    for si in sst_root.findall("m:si", ns_m):
                        sst.append("".join(t.text or "" for t in si.findall(".//m:t", ns_m)))

                code_col_let = col_index_to_letter(layout.code_col)
                nat_col_let = col_index_to_letter(layout.nat_col)
                can_col_let = col_index_to_letter(layout.can_col)
                pres_col_let = col_index_to_letter(layout.pres_col)
                imp_col_let = col_index_to_letter(layout.imp_col)

                sh_root = ET.fromstring(zf.read(target_path))
                ci_re = re.compile(r"^\s*=?\s*(1\.\d+)\s*\*")

                def _parse_num(raw_s: str | None) -> float | None:
                    if raw_s is None or not str(raw_s).strip():
                        return None
                    try:
                        return float(raw_s)
                    except ValueError:
                        return None

                for row_el in sh_root.findall(".//m:sheetData/m:row", ns_m):
                    rnum_raw = row_el.attrib.get("r")
                    if not rnum_raw:
                        continue
                    rnum = int(rnum_raw)
                    row_vals: dict[str, str | None] = {}
                    row_fms: dict[str, str] = {}
                    for c_el in row_el.findall("m:c", ns_m):
                        ref = c_el.attrib.get("r") or ""
                        col_let = "".join(ch for ch in ref if ch.isalpha())
                        if col_let not in (code_col_let, nat_col_let, can_col_let, pres_col_let, imp_col_let):
                            continue
                        t_attr = c_el.attrib.get("t", "")
                        v_el = c_el.find("m:v", ns_m)
                        f_el = c_el.find("m:f", ns_m)
                        val: str | None = None
                        if v_el is not None and v_el.text is not None:
                            if t_attr == "s":
                                idx_s = int(v_el.text)
                                val = sst[idx_s] if 0 <= idx_s < len(sst) else None
                            else:
                                val = v_el.text
                        elif t_attr == "inlineStr":
                            val = "".join(x.text or "" for x in c_el.findall(".//m:t", ns_m))
                        row_vals[col_let] = val
                        if f_el is not None and f_el.text:
                            row_fms[col_let] = f_el.text

                    pres_fm = row_fms.get(pres_col_let)
                    if pres_fm:
                        m_ci = ci_re.match(pres_fm)
                        if m_ci:
                            fac_s = m_ci.group(1)
                            ci_counts[fac_s] = ci_counts.get(fac_s, 0) + 1

                    if full_prec_zero:
                        nat_s = str(row_vals.get(nat_col_let) or "").strip()
                        code_s = str(row_vals.get(code_col_let) or "").strip()
                        if code_s and nat_s in ("Capítulo", "Partida"):
                            cached_rows[rnum] = (
                                _parse_num(row_vals.get(can_col_let)),
                                _parse_num(row_vals.get(pres_col_let)),
                                _parse_num(row_vals.get(imp_col_let)),
                            )
        except Exception as exc:
            logger.debug("No se pudo inspeccionar XML de %s: %s", sheet_name, exc)
            return False, 1.0, {}

        ci_factor = 1.0
        if ci_counts:
            best_fac = max(ci_counts.items(), key=lambda kv: kv[1])[0]
            ci_factor = round(float(best_fac), 4)
        return full_prec_zero, ci_factor, cached_rows

    def _build_metadata_index(self) -> None:
        wb = self._load_workbook()
        self._sheet_names_cache = self._get_sheet_names(wb)
        for sheet_name in self._sheet_names_cache:
            layout = self._detect_layout(wb, sheet_name)
            if layout.ci_already_included:
                fp_zero, ci_fac, cached = self._inspect_presto_sheet_xml(sheet_name, layout)
                if fp_zero:
                    self._full_precision_zero = True
                    self._cached_budget_values[sheet_name] = cached
                layout = replace(layout, detected_ci_factor=ci_fac)
            self._layouts[sheet_name] = layout
            if layout.kind in ("pem", "pbl"):
                self._index_budget_sheet(wb, sheet_name, layout)

    @staticmethod
    def _detect_layout(wb: fz.Workbook, sheet_name: str) -> _SheetLayout:
        sh = wb.sheet(sheet_name)
        preview = sh.get_values(fz.RangeAddress(sheet_name, 1, 1, 25, 16))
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
            # Detección generalizada para exportaciones Presto "Presupuesto y Mediciones"
            norm_map: dict[str, int] = {}
            for col_i, cell_txt in enumerate(norm, start=1):
                key = _normalize_budget_text(cell_txt)
                if key and key not in norm_map:
                    norm_map[key] = col_i
            required_keys = ("codigo", "nat", "ud", "resumen", "canpres", "pres", "imppres")
            if all(k in norm_map for k in required_keys):
                return _SheetLayout(
                    kind="pem",
                    code_col=norm_map["codigo"],
                    nat_col=norm_map["nat"],
                    ud_col=norm_map["ud"],
                    resumen_col=norm_map["resumen"],
                    can_col=norm_map["canpres"],
                    pres_col=norm_map["pres"],
                    imp_col=norm_map["imppres"],
                    ci_precio_col=None,
                    ci_imp_col=None,
                    ci_coef_row=r_idx,
                    ci_coef_col=norm_map["pres"],
                    header_row=r_idx,
                    ci_already_included=True,
                    detected_ci_factor=1.0,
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
            elif layout.ci_already_included:
                ci_ref = None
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
            if ci_ref is not None:
                wb.set_formula(calc, 4, 2, f"={ci_ref}")
            else:
                eff_ci = (
                    float(params.coef_costes_indirectos)
                    if params.coef_costes_indirectos is not None
                    else float(layout.detected_ci_factor or 1.0)
                )
                wb.set_value(calc, 4, 2, eff_ci)
            wb.set_value(calc, 9, 2, float(params.num_equipos))
            wb.set_value(calc, 10, 2, float(params.dias_laborables_mes))

            if entry.naturaleza == "Capítulo":
                if pem_entry is not None and pem_sheet is not None and not layout.ci_already_included:
                    pem_layout = self._layouts[pem_sheet]
                    pem_imp_ref = (
                        f"{_quote_sheet_name(pem_sheet)}!"
                        f"{col_index_to_letter(pem_layout.imp_col)}{pem_entry.row}"
                    )
                    wb.set_formula(calc, 5, 2, f"={pem_imp_ref}")
                    wb.set_formula(calc, 3, 2, "=B5")
                    wb.set_formula(calc, 6, 2, "=ROUND(B3*B4, 2)")
                    wb.set_formula(calc, 7, 2, "=ROUND(B5*B4, 2)")
                elif layout.ci_already_included:
                    imp_ref = f"{q_target}!{col_index_to_letter(layout.imp_col)}{entry.row}"
                    wb.set_formula(calc, 7, 2, f"=ROUND({imp_ref}, 2)")
                    wb.set_formula(calc, 6, 2, "=B7")
                    wb.set_formula(calc, 5, 2, "=ROUND(B7/B4, 2)")
                    wb.set_formula(calc, 3, 2, "=B5")
                else:
                    imp_ref = f"{q_target}!{col_index_to_letter(layout.imp_col)}{entry.row}"
                    wb.set_formula(calc, 5, 2, f"={imp_ref}")
                    wb.set_formula(calc, 3, 2, "=B5")
                    wb.set_formula(calc, 6, 2, "=ROUND(B3*B4, 2)")
                    wb.set_formula(calc, 7, 2, "=ROUND(B5*B4, 2)")
            else:
                if layout.ci_already_included and pbl_sheet is None:
                    imp_ref = f"{q_target}!{col_index_to_letter(layout.imp_col)}{entry.row}"
                    wb.set_formula(calc, 6, 2, f"={pres_ref}")
                    wb.set_formula(calc, 7, 2, f"=ROUND({imp_ref}, 2)")
                    wb.set_formula(calc, 3, 2, "=ROUND(B6/B4, 4)")
                    wb.set_formula(calc, 5, 2, "=ROUND(B7/B4, 2)")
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

    _CHAPTER_CALC_SHEET = "_MCP_Chapter_Calc"

    def _resolve_default_budget_sheet(self, hoja: str | None = None) -> str:
        if hoja is not None and str(hoja).strip():
            return self.resolve_sheet_name(hoja)
        found = self._find_pbl_sheet() or self._find_pem_sheet()
        if found is None:
            raise ValueError(
                f"No hay hojas de presupuesto BC3 (PEM/PBL) en el libro. Hojas: {self.list_sheets()}"
            )
        return found

    @staticmethod
    def _chapter_parent_map(
        entries: list[_IndexedRow],
    ) -> tuple[dict[str, str | None], dict[str, int]]:
        cap_codes = {e.codigo for e in entries if e.naturaleza == "Capítulo"}
        parent_of: dict[str, str | None] = {}
        level_of: dict[str, int] = {}

        # Ordenamos por longitud para garantizar que padres estén calculados antes
        for code in sorted(cap_codes, key=lambda c: (c.count("."), len(c), c)):
            parent_code: str | None = None
            candidate = code
            while "." in candidate:
                candidate = candidate.rsplit(".", 1)[0]
                if candidate in cap_codes:
                    parent_code = candidate
                    break
            parent_of[code] = parent_code
            level_of[code] = (level_of[parent_code] + 1) if parent_code is not None else 1

        return parent_of, level_of

    @staticmethod
    def _eval_numeric(
        wb: fz.Workbook,
        sheet_name: str,
        row: int,
        col: int,
    ) -> float | None:
        val = _to_json_scalar(wb.evaluate_cell(sheet_name, row, col))
        if isinstance(val, (int, float)) and not isinstance(val, bool):
            return float(val)
        return None

    @staticmethod
    def _match_partida_override(
        mapping: dict[str, float] | None,
        entry: _IndexedRow,
    ) -> float | None:
        if not mapping:
            return None
        lowered = {str(k).strip().lower(): v for k, v in mapping.items()}
        row_key = f"fila:{entry.row}"
        if row_key in lowered:
            return float(lowered[row_key])
        if entry.capitulo_padre:
            scoped_key = f"{entry.capitulo_padre.lower()}:{entry.codigo.lower()}"
            if scoped_key in lowered:
                return float(lowered[scoped_key])
        code_key = entry.codigo.lower()
        if code_key in lowered:
            return float(lowered[code_key])
        return None

    def buscar_presupuesto(
        self,
        *,
        hoja: str | None = None,
        texto: str | None = None,
        capitulo: str | None = None,
        naturaleza: Literal["todos", "capitulos", "partidas"] = "todos",
        nivel_maximo_capitulo: int | None = None,
        limite: int = 50,
        _sin_limite_interno: bool = False,
    ) -> dict[str, Any]:
        """Explora el árbol de capítulos BC3 o busca partidas por texto/código con costes evaluados."""
        try:
            target_sheet = self._resolve_default_budget_sheet(hoja)
        except ValueError as exc:
            return ResultadoBusquedaPresupuestoExcel(
                status="error",
                hoja=str(hoja or ""),
                mensaje=str(exc),
            ).model_dump(mode="json")

        nat_clean = str(naturaleza or "todos").strip().lower()
        if nat_clean not in ("todos", "capitulos", "partidas"):
            return ResultadoBusquedaPresupuestoExcel(
                status="error",
                hoja=target_sheet,
                mensaje=(
                    f"Valor de 'naturaleza' inválido: {naturaleza!r}. "
                    "Usa 'todos', 'capitulos' o 'partidas'."
                ),
            ).model_dump(mode="json")

        entries = self._row_index.get(target_sheet, [])
        if not entries:
            return ResultadoBusquedaPresupuestoExcel(
                status="error",
                hoja=target_sheet,
                mensaje=f"La hoja {target_sheet!r} no contiene un índice presupuestario BC3.",
            ).model_dump(mode="json")

        wb = self._load_workbook()
        self.recalculate(wb)

        pem_sheet = self._find_pem_sheet()
        pbl_sheet = self._find_pbl_sheet()
        target_layout = self._layouts[target_sheet]
        pem_layout = self._layouts[pem_sheet] if pem_sheet else None
        pbl_layout = self._layouts[pbl_sheet] if pbl_sheet else None

        if pbl_sheet is not None and pbl_layout is not None:
            coef_raw = self._eval_numeric(
                wb, pbl_sheet, pbl_layout.ci_coef_row, pbl_layout.ci_coef_col
            )
        elif target_layout.ci_already_included:
            coef_raw = float(target_layout.detected_ci_factor or 1.0)
        else:
            coef_raw = self._eval_numeric(
                wb, target_sheet, target_layout.ci_coef_row, target_layout.ci_coef_col
            )
        coef_ci = round(coef_raw, 4) if coef_raw is not None and coef_raw > 0 else 1.0

        total_proyecto_pem: float | None = None
        if pem_sheet is not None and pem_sheet in self._total_raiz_row and pem_layout is not None:
            raiz_val = self._eval_numeric(
                wb, pem_sheet, self._total_raiz_row[pem_sheet], pem_layout.imp_col
            )
            if raiz_val is not None:
                total_proyecto_pem = round(raiz_val, 2)

        parent_of_cap, level_of_cap = self._chapter_parent_map(entries)
        cap_codes_list = [e.codigo for e in entries if e.naturaleza == "Capítulo"]
        partidas_list = [e for e in entries if e.naturaleza == "Partida"]

        subcap_counts: dict[str, int] = {
            c: sum(1 for other in cap_codes_list if other.startswith(f"{c}."))
            for c in cap_codes_list
        }
        partida_counts: dict[str, int] = {
            c: sum(
                1
                for p in partidas_list
                if p.capitulo_padre is not None
                and (p.capitulo_padre == c or p.capitulo_padre.startswith(f"{c}."))
            )
            for c in cap_codes_list
        }

        cap_filter = capitulo.strip().lower() if isinstance(capitulo, str) and capitulo.strip() else None
        tokens = _normalize_budget_text(texto).split() if texto and str(texto).strip() else []

        filtered: list[tuple[_IndexedRow, int, str | None]] = []
        for entry in entries:
            if entry.naturaleza == "Capítulo":
                wbs_lvl = level_of_cap.get(entry.codigo, 1)
                parent_code = parent_of_cap.get(entry.codigo)
                if cap_filter is not None:
                    c_low = entry.codigo.lower()
                    if c_low != cap_filter and not c_low.startswith(f"{cap_filter}."):
                        continue
            else:
                parent_code = entry.capitulo_padre
                wbs_lvl = (level_of_cap.get(parent_code, 1) + 1) if parent_code else 2
                if cap_filter is not None:
                    p_low = (parent_code or "").lower()
                    if p_low != cap_filter and not p_low.startswith(f"{cap_filter}."):
                        continue

            if nat_clean == "capitulos" and entry.naturaleza != "Capítulo":
                continue
            if nat_clean == "partidas" and entry.naturaleza != "Partida":
                continue
            if nivel_maximo_capitulo is not None and wbs_lvl > int(nivel_maximo_capitulo):
                continue

            if tokens:
                haystack = _normalize_budget_text(f"{entry.codigo} {entry.resumen}")
                if not all(tok in haystack for tok in tokens):
                    continue

            filtered.append((entry, wbs_lvl, parent_code))

        total_matches = len(filtered)
        eff_limit = (
            max(1, int(limite))
            if _sin_limite_interno
            else max(1, min(500, int(limite)))
        )
        sliced = filtered[:eff_limit]

        items_out: list[PartidaCapituloResumenExcel] = []
        for entry, wbs_lvl, parent_code in sliced:
            pem_entry = self._find_paired_row(entry, pem_sheet)
            pbl_entry = self._find_paired_row(entry, pbl_sheet)

            cached_tuple = (
                self._cached_budget_values.get(target_sheet, {}).get(entry.row)
                if (target_layout.ci_already_included and self._full_precision_zero)
                else None
            )
            if cached_tuple is not None:
                c_can, c_pres, c_imp = cached_tuple
                can_val = c_can if c_can is not None else (self._eval_numeric(wb, target_sheet, entry.row, target_layout.can_col) or 0.0)
                pu_raw_val = c_pres if c_pres is not None else (self._eval_numeric(wb, target_sheet, entry.row, target_layout.pres_col) or 0.0)
                imp_raw_val = c_imp if c_imp is not None else (self._eval_numeric(wb, target_sheet, entry.row, target_layout.imp_col) or 0.0)
            else:
                can_val = self._eval_numeric(wb, target_sheet, entry.row, target_layout.can_col) or 0.0
                pu_raw_val = self._eval_numeric(wb, target_sheet, entry.row, target_layout.pres_col) or 0.0
                imp_raw_val = self._eval_numeric(wb, target_sheet, entry.row, target_layout.imp_col) or 0.0

            pu_ci_val: float | None = None
            imp_ci_val: float | None = None
            if target_layout.ci_already_included and pbl_sheet is None:
                imp_ci_val = round(imp_raw_val, 2)
                pu_ci_val = round(pu_raw_val, 4)
                imp_pem_val = round(imp_ci_val / coef_ci, 2) if coef_ci > 0 else imp_ci_val
                pu_pem_val = round(pu_ci_val / coef_ci, 4) if coef_ci > 0 else pu_ci_val
            else:
                pu_pem_val = pu_raw_val
                if pem_entry is not None and pem_sheet is not None and pem_layout is not None:
                    imp_pem_val = (
                        self._eval_numeric(wb, pem_sheet, pem_entry.row, pem_layout.imp_col) or 0.0
                    )
                else:
                    imp_pem_val = imp_raw_val

            if entry.naturaleza == "Capítulo" and imp_pem_val > 0 and pu_pem_val == 0:
                pu_pem_val = imp_pem_val

            if imp_ci_val is None and pbl_entry is not None and pbl_sheet is not None and pbl_layout is not None:
                if pbl_layout.ci_imp_col is not None:
                    imp_ci_val = self._eval_numeric(
                        wb, pbl_sheet, pbl_entry.row, pbl_layout.ci_imp_col
                    )
                if pbl_layout.ci_precio_col is not None:
                    pu_ci_val = self._eval_numeric(
                        wb, pbl_sheet, pbl_entry.row, pbl_layout.ci_precio_col
                    )

            if imp_ci_val is None:
                imp_ci_val = round(imp_pem_val * coef_ci, 2)
            if pu_ci_val is None:
                pu_ci_val = round(pu_pem_val * coef_ci, 4)

            items_out.append(
                PartidaCapituloResumenExcel(
                    fila=entry.row,
                    codigo=entry.codigo,
                    naturaleza=entry.naturaleza,  # type: ignore[arg-type]
                    nivel_wbs=wbs_lvl,
                    capitulo_padre=parent_code,
                    unidad=entry.unidad,
                    resumen=entry.resumen,
                    cantidad=round(can_val, 4),
                    precio_unitario_pem=round(pu_pem_val, 4),
                    coste_pem=round(imp_pem_val, 2),
                    precio_unitario_con_ci=round(pu_ci_val, 4),
                    coste=round(imp_ci_val, 2),
                    num_subcapitulos=(
                        subcap_counts.get(entry.codigo, 0)
                        if entry.naturaleza == "Capítulo"
                        else 0
                    ),
                    num_partidas=(
                        partida_counts.get(entry.codigo, 0)
                        if entry.naturaleza == "Capítulo"
                        else 0
                    ),
                )
            )

        return ResultadoBusquedaPresupuestoExcel(
            status="ok",
            hoja=target_sheet,
            coef_costes_indirectos=coef_ci,
            total_proyecto_pem=total_proyecto_pem,
            total_coincidencias=total_matches,
            devueltos=len(items_out),
            truncado=(total_matches > len(items_out)),
            items=items_out,
        ).model_dump(mode="json")

    def preparar_plan_capitulo_bc3(
        self,
        *,
        hoja: str | None = None,
        codigo_capitulo: str | None = None,
        nombre_capitulo: str | None = None,
        codigos_partidas: list[str] | None = None,
        modo_desglose: Literal["partidas", "solo_capitulos"] = "partidas",
        conservar_subcapitulos: bool = True,
        incluir_hito_fin_capitulo: bool = True,
        vincular_partidas_secuencialmente: bool = True,
        tipo_vinculo: Literal["FS", "SS", "FF", "SF"] = "FS",
        retardo_dias: float = 0.0,
        produccion_diaria_eur: float = 5000.0,
        num_equipos: float = 1.0,
        dias_laborables_mes: float = 22.0,
        duracion_minima_dias: float = 0.5,
        coef_costes_indirectos: float | None = None,
        rendimientos_por_partida: dict[str, float] | None = None,
        duraciones_fijas_por_partida: dict[str, float] | None = None,
        equipos_por_partida: dict[str, float] | None = None,
        cantidades_por_partida: dict[str, float] | None = None,
        precios_por_partida: dict[str, float] | None = None,
        nombre_resumen_personalizado: str | None = None,
    ) -> dict[str, Any]:
        """Evalúa con ``formualizer`` un capítulo o selección BC3 completo y genera el plan WBS."""
        clean_mode = str(modo_desglose or "partidas").strip().lower()
        if clean_mode not in ("partidas", "solo_capitulos"):
            return PlanImportacionCapituloExcel(
                status="error",
                hoja=str(hoja or ""),
                capitulo_origen_codigo=str(codigo_capitulo or ""),
                capitulo_origen_nombre=str(nombre_capitulo or ""),
                mensaje=f"modo_desglose inválido: {modo_desglose!r}. Usa 'partidas' o 'solo_capitulos'.",
            ).model_dump(mode="json")

        if float(produccion_diaria_eur) <= 0.0:
            return PlanImportacionCapituloExcel(
                status="error",
                hoja=str(hoja or ""),
                capitulo_origen_codigo=str(codigo_capitulo or ""),
                capitulo_origen_nombre=str(nombre_capitulo or ""),
                mensaje=f"produccion_diaria_eur debe ser > 0 (recibido: {produccion_diaria_eur}).",
            ).model_dump(mode="json")

        if float(num_equipos) <= 0.0:
            return PlanImportacionCapituloExcel(
                status="error",
                hoja=str(hoja or ""),
                capitulo_origen_codigo=str(codigo_capitulo or ""),
                capitulo_origen_nombre=str(nombre_capitulo or ""),
                mensaje=f"num_equipos debe ser > 0 (recibido: {num_equipos}).",
            ).model_dump(mode="json")

        if float(dias_laborables_mes) <= 0.0 or float(duracion_minima_dias) < 0.0:
            return PlanImportacionCapituloExcel(
                status="error",
                hoja=str(hoja or ""),
                capitulo_origen_codigo=str(codigo_capitulo or ""),
                capitulo_origen_nombre=str(nombre_capitulo or ""),
                mensaje="dias_laborables_mes debe ser > 0 y duracion_minima_dias >= 0.",
            ).model_dump(mode="json")

        clean_cap_code = (
            codigo_capitulo.strip()
            if isinstance(codigo_capitulo, str) and codigo_capitulo.strip()
            else None
        )
        clean_cap_name = (
            nombre_capitulo.strip()
            if isinstance(nombre_capitulo, str) and nombre_capitulo.strip()
            else None
        )
        clean_selected_codes = [
            str(c).strip()
            for c in (codigos_partidas or [])
            if isinstance(c, str) and str(c).strip()
        ]
        if (
            clean_cap_code is None
            and clean_cap_name is None
            and not clean_selected_codes
        ):
            return PlanImportacionCapituloExcel(
                status="error",
                hoja=str(hoja or ""),
                capitulo_origen_codigo="",
                capitulo_origen_nombre="",
                mensaje=(
                    "Debes indicar 'codigo_capitulo', 'nombre_capitulo' o una lista "
                    "'codigos_partidas'."
                ),
            ).model_dump(mode="json")

        try:
            target_sheet = self._resolve_default_budget_sheet(hoja)
        except ValueError as exc:
            return PlanImportacionCapituloExcel(
                status="error",
                hoja=str(hoja or ""),
                capitulo_origen_codigo=str(clean_cap_code or ""),
                capitulo_origen_nombre=str(clean_cap_name or ""),
                mensaje=str(exc),
            ).model_dump(mode="json")

        entries = self._row_index.get(target_sheet, [])
        if not entries:
            return PlanImportacionCapituloExcel(
                status="error",
                hoja=target_sheet,
                capitulo_origen_codigo=str(clean_cap_code or ""),
                capitulo_origen_nombre=str(clean_cap_name or ""),
                mensaje=f"La hoja {target_sheet!r} no contiene estructura BC3.",
            ).model_dump(mode="json")

        parent_of_cap, level_of_cap = self._chapter_parent_map(entries)
        chapters = [e for e in entries if e.naturaleza == "Capítulo"]
        anchor: _IndexedRow | None = None

        if clean_cap_code is not None:
            exact_cap = [e for e in chapters if e.codigo == clean_cap_code]
            if not exact_cap:
                exact_cap = [
                    e for e in chapters if e.codigo.lower() == clean_cap_code.lower()
                ]
            if not exact_cap:
                return PlanImportacionCapituloExcel(
                    status="error",
                    hoja=target_sheet,
                    capitulo_origen_codigo=clean_cap_code,
                    capitulo_origen_nombre=str(clean_cap_name or ""),
                    mensaje=(
                        f"No se encontró el capítulo {clean_cap_code!r} en {target_sheet!r}."
                    ),
                ).model_dump(mode="json")
            anchor = exact_cap[0]
        elif clean_cap_name is not None:
            q_norm = _normalize_budget_text(clean_cap_name)
            exact_name = [
                e for e in chapters if _normalize_budget_text(e.resumen) == q_norm
            ]
            if len(exact_name) == 1:
                anchor = exact_name[0]
            else:
                q_tokens = q_norm.split()
                partial = [
                    e
                    for e in chapters
                    if all(
                        tok in _normalize_budget_text(f"{e.codigo} {e.resumen}")
                        for tok in q_tokens
                    )
                ]
                if not partial:
                    return PlanImportacionCapituloExcel(
                        status="error",
                        hoja=target_sheet,
                        capitulo_origen_codigo="",
                        capitulo_origen_nombre=clean_cap_name,
                        mensaje=(
                            f"No se encontró ningún capítulo coincidente con {clean_cap_name!r} "
                            f"en {target_sheet!r}."
                        ),
                    ).model_dump(mode="json")
                if len(partial) > 1:
                    opts = "; ".join(f"{e.codigo} ({e.resumen})" for e in partial[:8])
                    return PlanImportacionCapituloExcel(
                        status="error",
                        hoja=target_sheet,
                        capitulo_origen_codigo="",
                        capitulo_origen_nombre=clean_cap_name,
                        mensaje=(
                            f"Múltiples capítulos coinciden con {clean_cap_name!r}: {opts}. "
                            "Indica 'codigo_capitulo' para desambiguar."
                        ),
                    ).model_dump(mode="json")
                anchor = partial[0]

        op_entries: list[_IndexedRow] = []
        subtree_chapters: list[_IndexedRow] = []
        is_single_lump_sum_anchor = False

        if clean_selected_codes:
            pool = entries
            if anchor is not None:
                anc_low = anchor.codigo.lower()
                pool = [
                    e
                    for e in entries
                    if e.naturaleza == "Partida"
                    and e.capitulo_padre is not None
                    and (
                        e.capitulo_padre.lower() == anc_low
                        or e.capitulo_padre.lower().startswith(f"{anc_low}.")
                    )
                ]
            else:
                pool = [e for e in entries if e.naturaleza == "Partida"]

            seen_rows: set[int] = set()
            for token in clean_selected_codes:
                matched_item: _IndexedRow | None = None
                t_low = token.lower()
                if t_low.startswith("fila:") and t_low[5:].isdigit():
                    r_target = int(t_low[5:])
                    for e in pool:
                        if e.row == r_target:
                            matched_item = e
                            break
                elif ":" in token:
                    cap_part, code_part = token.split(":", 1)
                    cp_low = cap_part.strip().lower()
                    cd_low = code_part.strip().lower()
                    for e in pool:
                        if e.codigo.lower() == cd_low and (e.capitulo_padre or "").lower() == cp_low:
                            matched_item = e
                            break
                else:
                    for e in pool:
                        if e.codigo.lower() == t_low:
                            matched_item = e
                            break
                if matched_item is None:
                    return PlanImportacionCapituloExcel(
                        status="error",
                        hoja=target_sheet,
                        capitulo_origen_codigo=anchor.codigo if anchor else "SELECCION",
                        capitulo_origen_nombre=anchor.resumen if anchor else "Selección BC3",
                        mensaje=f"No se encontró la partida {token!r} en {target_sheet!r}.",
                    ).model_dump(mode="json")
                if matched_item.row not in seen_rows:
                    seen_rows.add(matched_item.row)
                    op_entries.append(matched_item)

            root_code = anchor.codigo if anchor else "SELECCION"
            root_title = (
                nombre_resumen_personalizado.strip()
                if isinstance(nombre_resumen_personalizado, str)
                and nombre_resumen_personalizado.strip()
                else (
                    f"[{anchor.codigo}] {anchor.resumen}"
                    if anchor is not None
                    else "Selección de Partidas BC3"
                )
            )
            effective_preserve_subchapters = False
        else:
            assert anchor is not None
            anc_code = anchor.codigo
            anc_low = anc_code.lower()
            subtree_entries = [
                e
                for e in entries
                if (
                    e.naturaleza == "Capítulo"
                    and (
                        e.codigo.lower() == anc_low
                        or e.codigo.lower().startswith(f"{anc_low}.")
                    )
                )
                or (
                    e.naturaleza == "Partida"
                    and e.capitulo_padre is not None
                    and (
                        e.capitulo_padre.lower() == anc_low
                        or e.capitulo_padre.lower().startswith(f"{anc_low}.")
                    )
                )
            ]
            subtree_chapters = [e for e in subtree_entries if e.naturaleza == "Capítulo"]
            sub_partidas = [e for e in subtree_entries if e.naturaleza == "Partida"]

            if clean_mode == "solo_capitulos":
                leaf_caps = [
                    c
                    for c in subtree_chapters
                    if not any(
                        other.codigo.lower().startswith(f"{c.codigo.lower()}.")
                        for other in subtree_chapters
                        if other.codigo != c.codigo
                    )
                ]
                if len(leaf_caps) == 1 and leaf_caps[0].codigo == anc_code:
                    is_single_lump_sum_anchor = True
                    op_entries = [anchor]
                else:
                    op_entries = leaf_caps
            else:
                if sub_partidas:
                    op_entries = sub_partidas
                else:
                    # Capítulo a tanto alzado sin partidas hijas (p. ej. '10 ESTUDIO DE SEGURIDAD Y SALUD')
                    is_single_lump_sum_anchor = True
                    op_entries = [anchor]

            root_code = anchor.codigo
            root_title = (
                nombre_resumen_personalizado.strip()
                if isinstance(nombre_resumen_personalizado, str)
                and nombre_resumen_personalizado.strip()
                else f"[{anchor.codigo}] {anchor.resumen}"
            )
            effective_preserve_subchapters = bool(conservar_subcapitulos) and (
                not is_single_lump_sum_anchor
            )

        # Evaluación en lote en memoria con formualizer
        wb = self._load_workbook()
        target_layout = self._layouts[target_sheet]
        pem_sheet = self._find_pem_sheet()
        pbl_sheet = self._find_pbl_sheet()
        pem_layout = self._layouts[pem_sheet] if pem_sheet else None
        pbl_layout = self._layouts[pbl_sheet] if pbl_sheet else None

        if coef_costes_indirectos is not None:
            if pem_sheet is not None and pem_layout is not None:
                wb.set_value(
                    pem_sheet,
                    pem_layout.ci_coef_row,
                    pem_layout.ci_coef_col,
                    float(coef_costes_indirectos),
                )
            if pbl_sheet is not None and pbl_layout is not None:
                wb.set_value(
                    pbl_sheet,
                    pbl_layout.ci_coef_row,
                    pbl_layout.ci_coef_col,
                    float(coef_costes_indirectos),
                )

        if cantidades_por_partida or precios_por_partida:
            for op in op_entries:
                can_ov = self._match_partida_override(cantidades_por_partida, op)
                pres_ov = self._match_partida_override(precios_por_partida, op)
                if can_ov is None and pres_ov is None:
                    continue
                pem_e = self._find_paired_row(op, pem_sheet)
                pbl_e = self._find_paired_row(op, pbl_sheet)
                if can_ov is not None:
                    wb.set_value(target_sheet, op.row, target_layout.can_col, float(can_ov))
                    if pem_e is not None and pem_sheet and pem_layout and pem_sheet != target_sheet:
                        wb.set_value(pem_sheet, pem_e.row, pem_layout.can_col, float(can_ov))
                    if pbl_e is not None and pbl_sheet and pbl_layout and pbl_sheet != target_sheet:
                        wb.set_value(pbl_sheet, pbl_e.row, pbl_layout.can_col, float(can_ov))
                if pres_ov is not None:
                    wb.set_value(target_sheet, op.row, target_layout.pres_col, float(pres_ov))
                    if pem_e is not None and pem_sheet and pem_layout and pem_sheet != target_sheet:
                        wb.set_value(pem_sheet, pem_e.row, pem_layout.pres_col, float(pres_ov))
                    if pbl_e is not None and pbl_sheet and pbl_layout and pbl_sheet != target_sheet:
                        wb.set_value(pbl_sheet, pbl_e.row, pbl_layout.pres_col, float(pres_ov))

        calc = self._CHAPTER_CALC_SHEET
        if calc not in self._get_sheet_names(wb):
            wb.add_sheet(calc)

        q_target = _quote_sheet_name(target_sheet)
        if pbl_sheet is not None and pbl_layout is not None:
            ci_ref = (
                f"{_quote_sheet_name(pbl_sheet)}!"
                f"${col_index_to_letter(pbl_layout.ci_coef_col)}${pbl_layout.ci_coef_row}"
            )
        elif target_layout.ci_already_included:
            ci_ref = None
        else:
            ci_ref = (
                f"{q_target}!${col_index_to_letter(target_layout.ci_coef_col)}${target_layout.ci_coef_row}"
            )

        for col_i, hdr in enumerate(
            [
                "Cantidad",
                "PrecioPEM",
                "CoefCI",
                "CostePEM",
                "PrecioCI",
                "CosteCI",
                "Equipos",
                "DuracionDias",
                "FactorDuracion",
            ],
            start=1,
        ):
            wb.set_value(calc, 1, col_i, hdr)

        row_modes: list[tuple[str, float | None, float]] = []
        min_dur_val = round(float(duracion_minima_dias), 2)

        for idx, op in enumerate(op_entries):
            r = idx + 2
            pem_e = self._find_paired_row(op, pem_sheet)
            pbl_e = self._find_paired_row(op, pbl_sheet)
            can_ref = f"{q_target}!{col_index_to_letter(target_layout.can_col)}{op.row}"
            pres_ref = f"{q_target}!{col_index_to_letter(target_layout.pres_col)}{op.row}"

            wb.set_formula(calc, r, 1, f"={can_ref}")
            if ci_ref is not None:
                wb.set_formula(calc, r, 3, f"={ci_ref}")
            else:
                eff_ci_chap = (
                    float(coef_costes_indirectos)
                    if coef_costes_indirectos is not None
                    else float(target_layout.detected_ci_factor or 1.0)
                )
                wb.set_value(calc, r, 3, eff_ci_chap)

            if op.naturaleza == "Capítulo":
                if target_layout.ci_already_included and pbl_sheet is None:
                    imp_ref = f"{q_target}!{col_index_to_letter(target_layout.imp_col)}{op.row}"
                    wb.set_formula(calc, r, 6, f"=ROUND({imp_ref}, 2)")
                    wb.set_formula(calc, r, 5, f"=F{r}")
                    wb.set_formula(calc, r, 4, f"=ROUND(F{r}/C{r}, 2)")
                    wb.set_formula(calc, r, 2, f"=D{r}")
                else:
                    if pem_e is not None and pem_sheet is not None and pem_layout is not None:
                        pem_imp_ref = (
                            f"{_quote_sheet_name(pem_sheet)}!"
                            f"{col_index_to_letter(pem_layout.imp_col)}{pem_e.row}"
                        )
                        wb.set_formula(calc, r, 4, f"=ROUND({pem_imp_ref}, 2)")
                    else:
                        imp_ref = f"{q_target}!{col_index_to_letter(target_layout.imp_col)}{op.row}"
                        wb.set_formula(calc, r, 4, f"=ROUND({imp_ref}, 2)")
                    wb.set_formula(calc, r, 2, f"=D{r}")
                    wb.set_formula(calc, r, 5, f"=ROUND(B{r}*C{r}, 4)")
                    wb.set_formula(calc, r, 6, f"=ROUND(D{r}*C{r}, 2)")
            elif target_layout.ci_already_included and pbl_sheet is None:
                imp_ref = f"{q_target}!{col_index_to_letter(target_layout.imp_col)}{op.row}"
                wb.set_formula(calc, r, 5, f"={pres_ref}")
                wb.set_formula(calc, r, 6, f"=ROUND({imp_ref}, 2)")
                wb.set_formula(calc, r, 2, f"=ROUND(E{r}/C{r}, 4)")
                wb.set_formula(calc, r, 4, f"=ROUND(F{r}/C{r}, 2)")
            else:
                wb.set_formula(calc, r, 2, f"={pres_ref}")
                if pem_e is not None and pem_sheet is not None and pem_layout is not None:
                    pem_imp_ref = (
                        f"{_quote_sheet_name(pem_sheet)}!"
                        f"{col_index_to_letter(pem_layout.imp_col)}{pem_e.row}"
                    )
                    wb.set_formula(calc, r, 4, f"=ROUND({pem_imp_ref}, 2)")
                else:
                    wb.set_formula(calc, r, 4, f"=ROUND(A{r}*B{r}, 2)")

                if pbl_e is not None and pbl_sheet is not None and pbl_layout is not None and pbl_layout.ci_precio_col and pbl_layout.ci_imp_col:
                    q_pbl = _quote_sheet_name(pbl_sheet)
                    pbl_pu_ci = f"{q_pbl}!{col_index_to_letter(pbl_layout.ci_precio_col)}{pbl_e.row}"
                    pbl_imp_ci = f"{q_pbl}!{col_index_to_letter(pbl_layout.ci_imp_col)}{pbl_e.row}"
                    wb.set_formula(
                        calc,
                        r,
                        5,
                        f"=IF(ISNUMBER({pbl_pu_ci}), {pbl_pu_ci}, ROUND(B{r}*C{r}, 4))",
                    )
                    wb.set_formula(
                        calc,
                        r,
                        6,
                        f"=IF(ISNUMBER({pbl_imp_ci}), ROUND({pbl_imp_ci}, 2), ROUND(D{r}*C{r}, 2))",
                    )
                else:
                    wb.set_formula(calc, r, 5, f"=ROUND(B{r}*C{r}, 4)")
                    wb.set_formula(calc, r, 6, f"=ROUND(A{r}*E{r}, 2)")

            eq_val = self._match_partida_override(equipos_por_partida, op)
            eff_eq = float(eq_val) if eq_val is not None else float(num_equipos)
            if eff_eq <= 0.0:
                return PlanImportacionCapituloExcel(
                    status="error",
                    hoja=target_sheet,
                    capitulo_origen_codigo=root_code,
                    capitulo_origen_nombre=root_title,
                    mensaje=f"num_equipos debe ser > 0 para {op.codigo} (recibido: {eff_eq}).",
                ).model_dump(mode="json")
            wb.set_value(calc, r, 7, eff_eq)

            fixed_d = self._match_partida_override(duraciones_fijas_por_partida, op)
            rend_d = self._match_partida_override(rendimientos_por_partida, op)
            if fixed_d is not None:
                if float(fixed_d) < 0.0:
                    return PlanImportacionCapituloExcel(
                        status="error",
                        hoja=target_sheet,
                        capitulo_origen_codigo=root_code,
                        capitulo_origen_nombre=root_title,
                        mensaje=f"Duración fija negativa inválida para {op.codigo}: {fixed_d}.",
                    ).model_dump(mode="json")
                wb.set_value(calc, r, 8, float(fixed_d))
                wb.set_value(calc, r, 9, float(fixed_d))
                row_modes.append(("duracion_fija", None, eff_eq))
            elif rend_d is not None:
                wb.set_value(calc, r, 9, float(rend_d))
                wb.set_formula(calc, r, 8, f"=ROUNDUP(A{r}/(I{r}*G{r}), 1)")
                row_modes.append(("rendimiento_fisico", float(rend_d), eff_eq))
            elif op.naturaleza == "Partida" and op.unidad.strip().lower() == "mes":
                wb.set_value(calc, r, 9, float(dias_laborables_mes))
                wb.set_formula(calc, r, 8, f"=ROUND(A{r}*I{r}/G{r}, 2)")
                row_modes.append(("unidad_temporal_mes", float(dias_laborables_mes), eff_eq))
            else:
                wb.set_value(calc, r, 9, float(produccion_diaria_eur))
                wb.set_formula(
                    calc,
                    r,
                    8,
                    f"=MAX({min_dur_val}, ROUNDUP(F{r}/(I{r}*G{r}), 1))",
                )
                row_modes.append(("produccion_economica", float(produccion_diaria_eur), eff_eq))

        self.recalculate(wb)

        errors: list[ErrorFormulaDetalle] = []
        coef_eval = self._evaluate_and_check_errors(wb, calc, "C2", errors)
        evaluated_rows: list[dict[str, Any]] = []
        for idx, op in enumerate(op_entries):
            r = idx + 2
            can_v = self._evaluate_and_check_errors(wb, calc, f"A{r}", errors)
            pu_pem_v = self._evaluate_and_check_errors(wb, calc, f"B{r}", errors)
            c_pem_v = self._evaluate_and_check_errors(wb, calc, f"D{r}", errors)
            pu_ci_v = self._evaluate_and_check_errors(wb, calc, f"E{r}", errors)
            c_ci_v = self._evaluate_and_check_errors(wb, calc, f"F{r}", errors)
            dur_v = self._evaluate_and_check_errors(wb, calc, f"H{r}", errors)
            m_dur, m_rend, m_eq = row_modes[idx]
            evaluated_rows.append(
                {
                    "entry": op,
                    "cantidad": can_v,
                    "pu_pem": pu_pem_v,
                    "coste_pem": c_pem_v,
                    "pu_ci": pu_ci_v,
                    "coste_ci": c_ci_v,
                    "duracion": dur_v,
                    "modo": m_dur,
                    "rendimiento": m_rend,
                    "equipos": m_eq,
                }
            )

        if errors:
            return PlanImportacionCapituloExcel(
                status="error",
                hoja=target_sheet,
                capitulo_origen_codigo=root_code,
                capitulo_origen_nombre=root_title,
                modo_desglose=clean_mode,  # type: ignore[arg-type]
                conservar_subcapitulos=effective_preserve_subchapters,
                errores_formula=errors,
                mensaje="Se detectaron errores de fórmula al recalcular el capítulo en Excel.",
            ).model_dump(mode="json")

        coef_final = round(float(coef_eval), 4) if isinstance(coef_eval, (int, float)) else 1.0
        eval_by_row: dict[int, dict[str, Any]] = {
            item["entry"].row: item for item in evaluated_rows
        }

        # Construcción del árbol WBS en preorden
        nodos: list[NodoPlanCapituloBC3] = []

        if is_single_lump_sum_anchor and not incluir_hito_fin_capitulo:
            ev = evaluated_rows[0]
            op = ev["entry"]
            c_pem = round(float(ev["coste_pem"]), 2)
            c_ci = round(float(ev["coste_ci"]), 2)
            d_val = round(float(ev["duracion"]), 2)
            can_f = float(ev["cantidad"])
            pu_pem_f = round(float(ev["pu_pem"]), 4)
            pu_ci_f = round(float(ev["pu_ci"]), 4)
            raw_note = f"BC3 {op.codigo} | Fila Excel {op.row} | Coste PEM {c_pem:.2f} €"
            child_codes = [
                e.codigo
                for e in entries
                if e.naturaleza == "Partida"
                and e.capitulo_padre is not None
                and (
                    e.capitulo_padre == op.codigo
                    or e.capitulo_padre.startswith(f"{op.codigo}.")
                )
            ] or [op.codigo]
            enriched_note = append_cbs_trace_to_notes(
                raw_note,
                ee_code=op.codigo,
                cbs_account=op.codigo,
                criterion="subcapitulos" if op.naturaleza == "Capítulo" else "seleccion_acotada",
                relation="condensado_capitulo" if op.naturaleza == "Capítulo" else "individual",
                bac=c_ci,
                pem=c_pem,
                partida_codes=child_codes,
                partidas_total_count=len(child_codes),
            )
            nodos.append(
                NodoPlanCapituloBC3(
                    orden=1,
                    fila_excel=op.row,
                    codigo=op.codigo,
                    nombre_tarea=root_title,
                    tipo_tarea="normal",
                    nivel_relativo=0,
                    capitulo_padre_codigo=None,
                    unidad=op.unidad,
                    cantidad=can_f,
                    precio_unitario_pem=pu_pem_f,
                    precio_unitario_con_ci=pu_ci_f,
                    coste_pem=c_pem,
                    coste=c_ci,
                    duracion_dias=d_val,
                    modo_duracion=ev["modo"],
                    num_equipos=ev["equipos"],
                    rendimiento_aplicado=ev["rendimiento"],
                    notas=enriched_note,
                )
            )
        else:
            def _make_op_node(ev: dict[str, Any], rel_level: int, task_title: str | None = None) -> NodoPlanCapituloBC3:
                op_e: _IndexedRow = ev["entry"]
                c_pem_v = round(float(ev["coste_pem"]), 2)
                c_ci_v = round(float(ev["coste_ci"]), 2)
                d_v = round(float(ev["duracion"]), 2)
                can_v = float(ev["cantidad"])
                pu_pem_v = round(float(ev["pu_pem"]), 4)
                pu_ci_v = round(float(ev["pu_ci"]), 4)
                ud_txt = f" {op_e.unidad}" if op_e.unidad else ""
                note_parts = [
                    f"BC3 {op_e.codigo}",
                    f"Fila {op_e.row}",
                    f"Medición {can_v:g}{ud_txt}",
                    f"PEM {c_pem_v:.2f} €",
                    f"Con CI {c_ci_v:.2f} €",
                ]
                if op_e.naturaleza == "Capítulo":
                    trace_codes = [
                        e.codigo
                        for e in entries
                        if e.naturaleza == "Partida"
                        and e.capitulo_padre is not None
                        and (
                            e.capitulo_padre == op_e.codigo
                            or e.capitulo_padre.startswith(f"{op_e.codigo}.")
                        )
                    ] or [op_e.codigo]
                    crit_lbl = "subcapitulos"
                    rel_lbl = "condensado_capitulo"
                else:
                    trace_codes = [op_e.codigo]
                    crit_lbl = "seleccion_acotada"
                    rel_lbl = "individual"
                enriched_note = append_cbs_trace_to_notes(
                    " | ".join(note_parts),
                    ee_code=op_e.codigo,
                    cbs_account=op_e.codigo,
                    criterion=crit_lbl,
                    relation=rel_lbl,
                    bac=c_ci_v,
                    pem=c_pem_v,
                    partida_codes=trace_codes,
                    partidas_total_count=len(trace_codes),
                )
                return NodoPlanCapituloBC3(
                    orden=0,
                    fila_excel=op_e.row,
                    codigo=op_e.codigo,
                    nombre_tarea=task_title or f"[{op_e.codigo}] {op_e.resumen}",
                    tipo_tarea="normal",
                    nivel_relativo=rel_level,
                    capitulo_padre_codigo=op_e.capitulo_padre,
                    unidad=op_e.unidad,
                    cantidad=can_v,
                    precio_unitario_pem=pu_pem_v,
                    precio_unitario_con_ci=pu_ci_v,
                    coste_pem=c_pem_v,
                    coste=c_ci_v,
                    duracion_dias=d_v,
                    modo_duracion=ev["modo"],
                    num_equipos=ev["equipos"],
                    rendimiento_aplicado=ev["rendimiento"],
                    notas=enriched_note,
                )

            if is_single_lump_sum_anchor:
                ev = evaluated_rows[0]
                op = ev["entry"]
                c_pem = round(float(ev["coste_pem"]), 2)
                c_ci = round(float(ev["coste_ci"]), 2)
                nodos.append(
                    NodoPlanCapituloBC3(
                        orden=1,
                        fila_excel=op.row,
                        codigo=op.codigo,
                        nombre_tarea=root_title,
                        tipo_tarea="resumen",
                        nivel_relativo=0,
                        capitulo_padre_codigo=parent_of_cap.get(op.codigo),
                        coste_pem=c_pem,
                        coste=c_ci,
                        notas=f"Capítulo BC3 {op.codigo} (fila {op.row})",
                    )
                )
                nodos.append(_make_op_node(ev, 1, f"Ejecución {op.resumen}"))
            elif effective_preserve_subchapters:
                anchor_lvl = level_of_cap.get(root_code, 1)
                op_row_set = set(eval_by_row.keys())
                # Qué capítulos del subárbol tienen al menos una fila operativa descendiente (o directa)
                active_cap_codes: set[str] = {root_code}
                for ev in evaluated_rows:
                    op_e: _IndexedRow = ev["entry"]
                    if op_e.naturaleza == "Capítulo":
                        cur = parent_of_cap.get(op_e.codigo)
                    else:
                        cur = op_e.capitulo_padre
                    while cur is not None:
                        active_cap_codes.add(cur)
                        if cur == root_code:
                            break
                        cur = parent_of_cap.get(cur)

                cap_totals_pem: dict[str, float] = {c: 0.0 for c in active_cap_codes}
                cap_totals_ci: dict[str, float] = {c: 0.0 for c in active_cap_codes}
                for ev in evaluated_rows:
                    op_e = ev["entry"]
                    cp = round(float(ev["coste_pem"]), 2)
                    cc = round(float(ev["coste_ci"]), 2)
                    cur = op_e.codigo if op_e.naturaleza == "Capítulo" else op_e.capitulo_padre
                    while cur is not None:
                        if cur in cap_totals_pem:
                            cap_totals_pem[cur] += cp
                            cap_totals_ci[cur] += cc
                        if cur == root_code:
                            break
                        cur = parent_of_cap.get(cur)

                # Emitir subárbol en orden natural del archivo Excel
                for row_e in entries:
                    if row_e.naturaleza == "Capítulo":
                        if (
                            row_e.row in op_row_set
                            and clean_mode == "solo_capitulos"
                            and row_e.codigo != root_code
                        ):
                            rel_lvl = max(
                                1,
                                level_of_cap.get(row_e.codigo, anchor_lvl + 1) - anchor_lvl,
                            )
                            nodos.append(_make_op_node(eval_by_row[row_e.row], rel_lvl))
                            continue
                        if row_e.codigo not in active_cap_codes:
                            continue
                        rel_lvl = max(0, level_of_cap.get(row_e.codigo, anchor_lvl) - anchor_lvl)
                        if row_e.codigo == root_code:
                            rel_lvl = 0
                        t_title = (
                            root_title
                            if row_e.codigo == root_code
                            else f"[{row_e.codigo}] {row_e.resumen}"
                        )
                        nodos.append(
                            NodoPlanCapituloBC3(
                                orden=0,
                                fila_excel=row_e.row,
                                codigo=row_e.codigo,
                                nombre_tarea=t_title,
                                tipo_tarea="resumen",
                                nivel_relativo=rel_lvl,
                                capitulo_padre_codigo=parent_of_cap.get(row_e.codigo),
                                coste_pem=round(cap_totals_pem.get(row_e.codigo, 0.0), 2),
                                coste=round(cap_totals_ci.get(row_e.codigo, 0.0), 2),
                                notas=f"Capítulo BC3 {row_e.codigo} (fila {row_e.row})",
                            )
                        )
                    elif row_e.row in op_row_set:
                        p_cap = row_e.capitulo_padre or root_code
                        p_lvl = level_of_cap.get(p_cap, anchor_lvl)
                        rel_lvl = max(1, (p_lvl - anchor_lvl) + 1)
                        nodos.append(_make_op_node(eval_by_row[row_e.row], rel_lvl))
            else:
                # Estructura plana bajo raíz resumen único
                sum_pem = round(sum(float(ev["coste_pem"]) for ev in evaluated_rows), 2)
                sum_ci = round(sum(float(ev["coste_ci"]) for ev in evaluated_rows), 2)
                nodos.append(
                    NodoPlanCapituloBC3(
                        orden=0,
                        fila_excel=anchor.row if anchor is not None else None,
                        codigo=root_code,
                        nombre_tarea=root_title,
                        tipo_tarea="resumen",
                        nivel_relativo=0,
                        capitulo_padre_codigo=parent_of_cap.get(root_code) if anchor else None,
                        coste_pem=sum_pem,
                        coste=sum_ci,
                        notas=f"Capítulo BC3 {root_code}",
                    )
                )
                for ev in evaluated_rows:
                    nodos.append(_make_op_node(ev, 1))

            if incluir_hito_fin_capitulo and nodos and nodos[0].tipo_tarea == "resumen":
                clean_title = root_title
                nodos.append(
                    NodoPlanCapituloBC3(
                        orden=0,
                        codigo=f"HITO-{root_code}",
                        nombre_tarea=f"Hito: Fin {clean_title}",
                        tipo_tarea="hito",
                        nivel_relativo=1,
                        capitulo_padre_codigo=root_code,
                        duracion_dias=0.0,
                        modo_duracion="hito",
                        coste_pem=0.0,
                        coste=0.0,
                        notas=f"Hito de cierre del capítulo BC3 {root_code}",
                    )
                )

            for idx, node in enumerate(nodos, start=1):
                node.orden = idx

        op_nodes = [n for n in nodos if n.tipo_tarea == "normal"]
        sum_nodes = [n for n in nodos if n.tipo_tarea == "resumen"]
        mile_nodes = [n for n in nodos if n.tipo_tarea == "hito"]

        total_pem = round(sum(float(n.coste_pem or 0.0) for n in op_nodes), 2)
        total_ci = round(sum(float(n.coste or 0.0) for n in op_nodes), 2)
        seq_sum_days = round(sum(float(n.duracion_dias) for n in op_nodes), 2)

        if not op_nodes:
            linked_span = 0.0
        elif not vincular_partidas_secuencialmente:
            linked_span = round(max(float(n.duracion_dias) for n in op_nodes), 2)
        else:
            prev_es = 0.0
            prev_ef = float(op_nodes[0].duracion_dias)
            max_ef = prev_ef
            lag = float(retardo_dias)
            ltype = str(tipo_vinculo or "FS").upper()
            for node in op_nodes[1:]:
                dur_curr = float(node.duracion_dias)
                if ltype == "FS":
                    es_curr = prev_ef + lag
                elif ltype == "SS":
                    es_curr = prev_es + lag
                elif ltype == "FF":
                    es_curr = prev_ef + lag - dur_curr
                else:  # SF
                    es_curr = prev_es + lag - dur_curr
                es_curr = max(0.0, es_curr)
                ef_curr = es_curr + dur_curr
                if ef_curr > max_ef:
                    max_ef = ef_curr
                prev_es, prev_ef = es_curr, ef_curr
            linked_span = round(max_ef, 2)

        return PlanImportacionCapituloExcel(
            status="ok",
            hoja=target_sheet,
            capitulo_origen_codigo=root_code,
            capitulo_origen_nombre=root_title,
            modo_desglose=clean_mode,  # type: ignore[arg-type]
            conservar_subcapitulos=effective_preserve_subchapters,
            coef_costes_indirectos=coef_final,
            produccion_diaria_eur_defecto=round(float(produccion_diaria_eur), 2),
            num_equipos_defecto=round(float(num_equipos), 2),
            total_nodos=len(nodos),
            total_resumenes=len(sum_nodes),
            total_tareas_operativas=len(op_nodes),
            total_hitos=len(mile_nodes),
            coste_total_pem=total_pem,
            coste_total_con_ci=total_ci,
            duracion_estimada_secuencial_dias=seq_sum_days,
            duracion_estimada_con_vinculo_dias=linked_span,
            nodos=nodos,
        ).model_dump(mode="json")
