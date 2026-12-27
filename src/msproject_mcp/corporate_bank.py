"""Banco corporativo personalizable de rendimientos, cuadrillas y tarifas (stdlib puro).

Permite guardar, editar, exportar e importar plantillas JSON/CSV propias de empresa
(p. ej. *Obra Hidráulica*, *Urbanización*, *Edificación*, *Carreteras*) que sobreescriben
de forma persistente y trazable los ratios de ``engineering_rules`` y las tarifas/capacidades
de ``resource_planner`` sin modificar el código fuente.
"""

from __future__ import annotations

import copy
import csv
import io
import json
from pathlib import Path
import re
import threading
from typing import Any

from msproject_mcp.engineering_rules import _PHYSICAL_YIELDS, _TRADE_BANK

DEFAULT_BANK_ID = "estandar_obra_civil"
_BANK_ID_RE = re.compile(r"^[a-z0-9][a-z0-9_-]{1,48}$")
_CSV_HEADER = [
    "tipo_fila",
    "lote",
    "codigo_o_unidad",
    "nombre_o_palabras_clave",
    "grupo_o_subtipo",
    "valor_principal",
    "capacidad_max_equipos",
]

# Catálogo base alineado con resource_planner._TRADE_CREW_CATALOG (sin import circular)
_BASE_CREWS_LIST: list[dict[str, Any]] = [
    {"lote": "LOTE-DEM", "codigo_recurso": "CUAD-DEM", "nombre_recurso": "Cuadrilla demolición y peonaje", "grupo": "Mano de Obra", "subtipo": "mano_obra", "tarifa_estandar": 52.0, "unidades_maximas": float(_TRADE_BANK["LOTE-DEM"][1])},
    {"lote": "LOTE-DEM", "codigo_recurso": "MAQ-DEM", "nombre_recurso": "Retroexcavadora con martillo hidráulico", "grupo": "Maquinaria", "subtipo": "maquinaria", "tarifa_estandar": 78.0, "unidades_maximas": float(_TRADE_BANK["LOTE-DEM"][1])},
    {"lote": "LOTE-TIE", "codigo_recurso": "CUAD-TIE", "nombre_recurso": "Cuadrilla movimiento de tierras", "grupo": "Mano de Obra", "subtipo": "mano_obra", "tarifa_estandar": 46.0, "unidades_maximas": float(_TRADE_BANK["LOTE-TIE"][1])},
    {"lote": "LOTE-TIE", "codigo_recurso": "MAQ-TIE", "nombre_recurso": "Equipo excavadora y camiones dumper", "grupo": "Maquinaria", "subtipo": "maquinaria", "tarifa_estandar": 95.0, "unidades_maximas": float(_TRADE_BANK["LOTE-TIE"][1])},
    {"lote": "LOTE-DRE", "codigo_recurso": "CUAD-DRE", "nombre_recurso": "Cuadrilla drenaje y colectores", "grupo": "Mano de Obra", "subtipo": "mano_obra", "tarifa_estandar": 54.0, "unidades_maximas": float(_TRADE_BANK["LOTE-DRE"][1])},
    {"lote": "LOTE-DRE", "codigo_recurso": "MAQ-DRE", "nombre_recurso": "Retroexcavadora de zanja y compactador", "grupo": "Maquinaria", "subtipo": "maquinaria", "tarifa_estandar": 72.0, "unidades_maximas": float(_TRADE_BANK["LOTE-DRE"][1])},
    {"lote": "LOTE-EST", "codigo_recurso": "CUAD-EST", "nombre_recurso": "Cuadrilla estructuras (encofrado - ferralla - hormigón)", "grupo": "Mano de Obra", "subtipo": "mano_obra", "tarifa_estandar": 68.0, "unidades_maximas": float(_TRADE_BANK["LOTE-EST"][1])},
    {"lote": "LOTE-EST", "codigo_recurso": "MAQ-EST", "nombre_recurso": "Grúa torre y bomba de hormigón", "grupo": "Maquinaria", "subtipo": "maquinaria", "tarifa_estandar": 88.0, "unidades_maximas": float(_TRADE_BANK["LOTE-EST"][1])},
    {"lote": "LOTE-MET", "codigo_recurso": "CUAD-MET", "nombre_recurso": "Cuadrilla montaje estructura metálica", "grupo": "Mano de Obra", "subtipo": "mano_obra", "tarifa_estandar": 64.0, "unidades_maximas": float(_TRADE_BANK["LOTE-MET"][1])},
    {"lote": "LOTE-MET", "codigo_recurso": "MAQ-MET", "nombre_recurso": "Grúa autopropulsada de montaje", "grupo": "Maquinaria", "subtipo": "maquinaria", "tarifa_estandar": 92.0, "unidades_maximas": float(_TRADE_BANK["LOTE-MET"][1])},
    {"lote": "LOTE-FIR", "codigo_recurso": "CUAD-FIR", "nombre_recurso": "Cuadrilla firmes y pavimentos", "grupo": "Mano de Obra", "subtipo": "mano_obra", "tarifa_estandar": 58.0, "unidades_maximas": float(_TRADE_BANK["LOTE-FIR"][1])},
    {"lote": "LOTE-FIR", "codigo_recurso": "MAQ-FIR", "nombre_recurso": "Tren extendedora y compactadores", "grupo": "Maquinaria", "subtipo": "maquinaria", "tarifa_estandar": 115.0, "unidades_maximas": float(_TRADE_BANK["LOTE-FIR"][1])},
    {"lote": "LOTE-INS", "codigo_recurso": "CUAD-INS", "nombre_recurso": "Cuadrilla instalaciones eléctricas y sistemas", "grupo": "Mano de Obra", "subtipo": "mano_obra", "tarifa_estandar": 62.0, "unidades_maximas": float(_TRADE_BANK["LOTE-INS"][1])},
    {"lote": "LOTE-INS", "codigo_recurso": "MAQ-INS", "nombre_recurso": "Plataforma elevadora y equipo tendido", "grupo": "Maquinaria", "subtipo": "maquinaria", "tarifa_estandar": 48.0, "unidades_maximas": float(_TRADE_BANK["LOTE-INS"][1])},
    {"lote": "LOTE-SEG", "codigo_recurso": "EQ-SEG", "nombre_recurso": "Equipo seguridad - salud y control LOE", "grupo": "Soporte LOE", "subtipo": "mano_obra", "tarifa_estandar": 38.0, "unidades_maximas": float(_TRADE_BANK["LOTE-SEG"][1])},
    {"lote": "LOTE-URB", "codigo_recurso": "CUAD-URB", "nombre_recurso": "Cuadrilla urbanización y remates", "grupo": "Mano de Obra", "subtipo": "mano_obra", "tarifa_estandar": 50.0, "unidades_maximas": float(_TRADE_BANK["LOTE-URB"][1])},
    {"lote": "LOTE-URB", "codigo_recurso": "MAQ-URB", "nombre_recurso": "Minicargadora y camión grúa ligero", "grupo": "Maquinaria", "subtipo": "maquinaria", "tarifa_estandar": 55.0, "unidades_maximas": float(_TRADE_BANK["LOTE-URB"][1])},
]


def _slugify(text: str) -> str:
    raw = str(text or "").strip().lower()
    raw = (
        raw.replace("á", "a")
        .replace("é", "e")
        .replace("í", "i")
        .replace("ó", "o")
        .replace("ú", "u")
        .replace("ñ", "n")
        .replace("ü", "u")
    )
    slug = re.sub(r"[^a-z0-9_-]+", "_", raw).strip("_-")
    slug = re.sub(r"_+", "_", slug)
    if len(slug) < 2:
        slug = f"banco_{slug}" if slug else "banco_empresa"
    return slug[:48].rstrip("_-")


def _build_default_bank() -> dict[str, Any]:
    lotes: dict[str, dict[str, Any]] = {}
    for code, (prod_eur, max_eq, desc) in _TRADE_BANK.items():
        lotes[code] = {
            "prod_diaria_eur": float(prod_eur),
            "max_equipos_frente": int(max_eq),
            "cuadrilla_tipo": str(desc),
        }
    yields: list[dict[str, Any]] = []
    for lot, unit, kws, rend in _PHYSICAL_YIELDS:
        yields.append(
            {
                "lote": str(lot),
                "unidad": str(unit),
                "palabras_clave": [str(k) for k in kws],
                "rendimiento_diario": float(rend),
                "forzar": False,
            }
        )
    return {
        "bank_id": DEFAULT_BANK_ID,
        "nombre": "Estándar Ingeniería (por defecto)",
        "descripcion": "Ratios paramétricos base del motor ingenieril y catálogo de cuadrillas estándar.",
        "es_predefinido": True,
        "lotes_oficio": lotes,
        "rendimientos_fisicos": yields,
        "recursos_cuadrillas": copy.deepcopy(_BASE_CREWS_LIST),
    }


def _derive_builtin(
    bank_id: str,
    nombre: str,
    descripcion: str,
    *,
    lote_overrides: dict[str, dict[str, Any]] | None = None,
    yield_overrides: list[dict[str, Any]] | None = None,
    crew_overrides: dict[str, dict[str, Any]] | None = None,
) -> dict[str, Any]:
    b = _build_default_bank()
    b["bank_id"] = bank_id
    b["nombre"] = nombre
    b["descripcion"] = descripcion
    b["es_predefinido"] = True
    for lot_code, ov in (lote_overrides or {}).items():
        if lot_code in b["lotes_oficio"]:
            b["lotes_oficio"][lot_code].update(ov)
    if yield_overrides:
        for yov in yield_overrides:
            matched = False
            l_tgt = str(yov["lote"])
            u_tgt = str(yov["unidad"]).lower()
            kw_tgt = [str(k).lower() for k in (yov.get("palabras_clave") or [])]
            for item in b["rendimientos_fisicos"]:
                if (
                    item["lote"] == l_tgt
                    and item["unidad"].lower() == u_tgt
                    and [k.lower() for k in item["palabras_clave"]] == kw_tgt
                ):
                    item["rendimiento_diario"] = float(yov["rendimiento_diario"])
                    if "forzar" in yov:
                        item["forzar"] = bool(yov["forzar"])
                    matched = True
                    break
            if not matched:
                b["rendimientos_fisicos"].insert(0, copy.deepcopy(yov))
    if crew_overrides:
        for c in b["recursos_cuadrillas"]:
            ov = crew_overrides.get(c["codigo_recurso"])
            if ov:
                c.update(ov)
    return b


BUILTIN_BANKS: dict[str, dict[str, Any]] = {
    DEFAULT_BANK_ID: _build_default_bank(),
    "obra_hidraulica_saneamiento": _derive_builtin(
        "obra_hidraulica_saneamiento",
        "Obra Hidráulica y Saneamiento",
        "Colectores, zanjas profundas, pozos, estaciones de bombeo y reposiciones urbanas.",
        lote_overrides={
            "LOTE-DRE": {"prod_diaria_eur": 4600.0, "max_equipos_frente": 4},
            "LOTE-TIE": {"prod_diaria_eur": 10500.0, "max_equipos_frente": 4},
        },
        yield_overrides=[
            {"lote": "LOTE-DRE", "unidad": "m", "palabras_clave": ["colector", "tuber", "cuneta", "dren"], "rendimiento_diario": 30.0, "forzar": False},
            {"lote": "LOTE-DRE", "unidad": "ud", "palabras_clave": ["arquet", "pozo", "imbornal"], "rendimiento_diario": 2.0, "forzar": False},
            {"lote": "LOTE-TIE", "unidad": "m3", "palabras_clave": ["zanja", "cimient"], "rendimiento_diario": 140.0, "forzar": False},
        ],
        crew_overrides={
            "CUAD-DRE": {"tarifa_estandar": 58.0, "unidades_maximas": 4.0},
            "MAQ-DRE": {"tarifa_estandar": 78.0, "unidades_maximas": 4.0},
            "CUAD-TIE": {"tarifa_estandar": 49.0, "unidades_maximas": 4.0},
            "MAQ-TIE": {"tarifa_estandar": 98.0, "unidades_maximas": 4.0},
        },
    ),
    "urbanizacion_viales": _derive_builtin(
        "urbanizacion_viales",
        "Urbanización y Viales Urbanos",
        "Calles y entornos urbanos con afecciones de servicios, aceras, bordillos y remates.",
        lote_overrides={
            "LOTE-TIE": {"prod_diaria_eur": 11500.0, "max_equipos_frente": 3},
            "LOTE-FIR": {"prod_diaria_eur": 13500.0, "max_equipos_frente": 3},
            "LOTE-URB": {"prod_diaria_eur": 4800.0, "max_equipos_frente": 4},
        },
        yield_overrides=[
            {"lote": "LOTE-TIE", "unidad": "m3", "palabras_clave": [], "rendimiento_diario": 750.0, "forzar": False},
            {"lote": "LOTE-FIR", "unidad": "m2", "palabras_clave": [], "rendimiento_diario": 450.0, "forzar": False},
            {"lote": "LOTE-FIR", "unidad": "m", "palabras_clave": ["bordillo"], "rendimiento_diario": 100.0, "forzar": False},
        ],
        crew_overrides={
            "CUAD-URB": {"tarifa_estandar": 54.0, "unidades_maximas": 4.0},
            "MAQ-URB": {"tarifa_estandar": 60.0, "unidades_maximas": 4.0},
            "CUAD-FIR": {"tarifa_estandar": 60.0, "unidades_maximas": 3.0},
        },
    ),
    "edificacion_residencial": _derive_builtin(
        "edificacion_residencial",
        "Edificación y Estructuras",
        "Obra de edificación con énfasis en encofrado, ferralla, hormigonado e instalaciones.",
        lote_overrides={
            "LOTE-EST": {"prod_diaria_eur": 7800.0, "max_equipos_frente": 4},
            "LOTE-INS": {"prod_diaria_eur": 5200.0, "max_equipos_frente": 4},
        },
        yield_overrides=[
            {"lote": "LOTE-EST", "unidad": "m2", "palabras_clave": ["encofr"], "rendimiento_diario": 44.0, "forzar": False},
            {"lote": "LOTE-EST", "unidad": "m3", "palabras_clave": ["hormig"], "rendimiento_diario": 45.0, "forzar": False},
            {"lote": "LOTE-EST", "unidad": "kg", "palabras_clave": [], "rendimiento_diario": 1500.0, "forzar": False},
        ],
        crew_overrides={
            "CUAD-EST": {"tarifa_estandar": 72.0, "unidades_maximas": 4.0},
            "MAQ-EST": {"tarifa_estandar": 94.0, "unidades_maximas": 4.0},
            "CUAD-INS": {"tarifa_estandar": 65.0, "unidades_maximas": 4.0},
            "MAQ-INS": {"tarifa_estandar": 52.0, "unidades_maximas": 4.0},
        },
    ),
    "carreteras_lineal": _derive_builtin(
        "carreteras_lineal",
        "Carreteras y Obra Lineal",
        "Grandes desmontes, terraplenes y extendido de mezcla bituminosa en alto rendimiento.",
        lote_overrides={
            "LOTE-TIE": {"prod_diaria_eur": 21000.0, "max_equipos_frente": 6},
            "LOTE-FIR": {"prod_diaria_eur": 24000.0, "max_equipos_frente": 4},
        },
        yield_overrides=[
            {"lote": "LOTE-TIE", "unidad": "m3", "palabras_clave": [], "rendimiento_diario": 1800.0, "forzar": False},
            {"lote": "LOTE-TIE", "unidad": "m3", "palabras_clave": ["terraplen", "zahorra", "relleno", "pedraplen"], "rendimiento_diario": 1400.0, "forzar": False},
            {"lote": "LOTE-FIR", "unidad": "t", "palabras_clave": ["mezcla", "bitumin", "aglomerado", "filler"], "rendimiento_diario": 700.0, "forzar": False},
        ],
        crew_overrides={
            "CUAD-TIE": {"tarifa_estandar": 50.0, "unidades_maximas": 6.0},
            "MAQ-TIE": {"tarifa_estandar": 110.0, "unidades_maximas": 6.0},
            "CUAD-FIR": {"tarifa_estandar": 64.0, "unidades_maximas": 4.0},
            "MAQ-FIR": {"tarifa_estandar": 135.0, "unidades_maximas": 4.0},
        },
    ),
}


def normalize_bank_dict(raw: dict[str, Any], *, force_custom: bool = True) -> dict[str, Any]:
    """Valida y normaliza un diccionario de banco corporativo."""
    if not isinstance(raw, dict):
        raise ValueError("El banco corporativo debe ser un objeto JSON.")
    base = _build_default_bank()

    nombre = str(raw.get("nombre") or "Plantilla de Empresa").strip()[:90]
    if not nombre:
        raise ValueError("El nombre del banco corporativo es obligatorio.")
    descripcion = str(raw.get("descripcion") or "").strip()[:260]

    raw_id = str(raw.get("bank_id") or "").strip().lower()
    if raw_id:
        bank_id = _slugify(raw_id)
    else:
        bank_id = _slugify(nombre)
    if force_custom and bank_id in BUILTIN_BANKS:
        bank_id = _slugify(f"{bank_id}_empresa")
    if not _BANK_ID_RE.match(bank_id):
        raise ValueError(f"Identificador de banco inválido: {bank_id!r}.")

    # Lotes de oficio
    lotes_out: dict[str, dict[str, Any]] = copy.deepcopy(base["lotes_oficio"])
    raw_lotes = raw.get("lotes_oficio")
    if raw_lotes is not None:
        if not isinstance(raw_lotes, dict):
            raise ValueError("lotes_oficio debe ser un diccionario por código LOTE-*.")
        for l_code, l_val in raw_lotes.items():
            if not isinstance(l_val, dict):
                continue
            code_clean = str(l_code).strip().upper()
            if not code_clean:
                continue
            cur = lotes_out.get(code_clean, {"prod_diaria_eur": 5000.0, "max_equipos_frente": 2, "cuadrilla_tipo": code_clean})
            prod = float(l_val.get("prod_diaria_eur", cur["prod_diaria_eur"]))
            max_eq = int(round(float(l_val.get("max_equipos_frente", cur["max_equipos_frente"]))))
            if prod <= 0.0:
                raise ValueError(f"prod_diaria_eur debe ser > 0 para {code_clean}.")
            if max_eq < 1:
                raise ValueError(f"max_equipos_frente debe ser >= 1 para {code_clean}.")
            lotes_out[code_clean] = {
                "prod_diaria_eur": round(prod, 2),
                "max_equipos_frente": max_eq,
                "cuadrilla_tipo": str(l_val.get("cuadrilla_tipo", cur["cuadrilla_tipo"])).strip() or code_clean,
            }

    # Rendimientos físicos
    yields_out: list[dict[str, Any]]
    raw_yields = raw.get("rendimientos_fisicos")
    if raw_yields is None:
        yields_out = copy.deepcopy(base["rendimientos_fisicos"])
    else:
        if not isinstance(raw_yields, list):
            raise ValueError("rendimientos_fisicos debe ser una lista.")
        yields_out = []
        for idx, item in enumerate(raw_yields, start=1):
            if not isinstance(item, dict):
                continue
            lote = str(item.get("lote") or "").strip().upper()
            unidad = str(item.get("unidad") or "").strip()
            rend = float(item.get("rendimiento_diario") or 0.0)
            if not lote or not unidad:
                raise ValueError(f"Fila #{idx} de rendimientos_fisicos requiere 'lote' y 'unidad'.")
            if rend <= 0.0:
                raise ValueError(f"rendimiento_diario debe ser > 0 en fila #{idx} ({lote}/{unidad}).")
            kws_raw = item.get("palabras_clave")
            if isinstance(kws_raw, str):
                kws = [k.strip().lower() for k in re.split(r"[,|/]+", kws_raw) if k.strip()]
            elif isinstance(kws_raw, list):
                kws = [str(k).strip().lower() for k in kws_raw if str(k).strip()]
            else:
                kws = []
            yields_out.append(
                {
                    "lote": lote,
                    "unidad": unidad,
                    "palabras_clave": kws,
                    "rendimiento_diario": round(rend, 4),
                    "forzar": bool(item.get("forzar", False)),
                }
            )

    # Recursos / cuadrillas
    crews_out: list[dict[str, Any]]
    raw_crews = raw.get("recursos_cuadrillas")
    if raw_crews is None:
        crews_out = copy.deepcopy(base["recursos_cuadrillas"])
    else:
        if not isinstance(raw_crews, list):
            raise ValueError("recursos_cuadrillas debe ser una lista.")
        crews_out = []
        for idx, item in enumerate(raw_crews, start=1):
            if not isinstance(item, dict):
                continue
            lote = str(item.get("lote") or "LOTE-URB").strip().upper()
            cod = str(item.get("codigo_recurso") or "").strip().upper()
            nom = str(item.get("nombre_recurso") or cod).strip()
            if not cod or not nom:
                raise ValueError(f"Fila #{idx} de recursos_cuadrillas requiere 'codigo_recurso' y 'nombre_recurso'.")
            tarifa = float(item.get("tarifa_estandar") or 0.0)
            max_u = float(item.get("unidades_maximas") or 1.0)
            if tarifa < 0.0:
                raise ValueError(f"tarifa_estandar no puede ser negativa para {cod}.")
            if max_u < 0.1:
                raise ValueError(f"unidades_maximas debe ser >= 0.1 para {cod}.")
            subtipo = str(item.get("subtipo") or "mano_obra").strip().lower()
            if subtipo not in ("mano_obra", "maquinaria"):
                subtipo = "maquinaria" if "maq" in subtipo else "mano_obra"
            grupo = str(item.get("grupo") or ("Maquinaria" if subtipo == "maquinaria" else "Mano de Obra")).strip()
            crews_out.append(
                {
                    "lote": lote,
                    "codigo_recurso": cod,
                    "nombre_recurso": nom,
                    "grupo": grupo,
                    "subtipo": subtipo,
                    "tarifa_estandar": round(tarifa, 2),
                    "unidades_maximas": round(max_u, 2),
                }
            )

    return {
        "bank_id": bank_id,
        "nombre": nombre,
        "descripcion": descripcion,
        "es_predefinido": False if force_custom else bool(raw.get("es_predefinido", False)),
        "lotes_oficio": lotes_out,
        "rendimientos_fisicos": yields_out,
        "recursos_cuadrillas": crews_out,
    }


def _bank_to_csv(bank: dict[str, Any]) -> str:
    buf = io.StringIO()
    writer = csv.writer(buf, delimiter=";")
    writer.writerow(_CSV_HEADER)
    for l_code, info in sorted((bank.get("lotes_oficio") or {}).items()):
        writer.writerow(
            [
                "LOTE",
                l_code,
                "",
                str(info.get("cuadrilla_tipo") or ""),
                "",
                f"{float(info.get('prod_diaria_eur') or 0.0):g}",
                str(int(info.get("max_equipos_frente") or 1)),
            ]
        )
    for item in bank.get("rendimientos_fisicos") or []:
        kws = ",".join(str(k) for k in (item.get("palabras_clave") or []))
        writer.writerow(
            [
                "RENDIMIENTO",
                str(item.get("lote") or ""),
                str(item.get("unidad") or ""),
                kws,
                "forzar" if item.get("forzar") else "",
                f"{float(item.get('rendimiento_diario') or 0.0):g}",
                "",
            ]
        )
    for c in bank.get("recursos_cuadrillas") or []:
        writer.writerow(
            [
                "RECURSO",
                str(c.get("lote") or ""),
                str(c.get("codigo_recurso") or ""),
                str(c.get("nombre_recurso") or ""),
                f"{c.get('grupo', 'Mano de Obra')}|{c.get('subtipo', 'mano_obra')}",
                f"{float(c.get('tarifa_estandar') or 0.0):g}",
                f"{float(c.get('unidades_maximas') or 1.0):g}",
            ]
        )
    return buf.getvalue()


def _parse_csv_to_bank_dict(
    content: str,
    *,
    bank_id: str | None = None,
    nombre: str | None = None,
) -> dict[str, Any]:
    clean = content.lstrip("\ufeff").strip()
    if not clean:
        raise ValueError("El archivo CSV del banco está vacío.")
    first_line = clean.splitlines()[0]
    delim = ";" if first_line.count(";") >= first_line.count(",") else ","
    reader = csv.DictReader(io.StringIO(clean), delimiter=delim)
    base = _build_default_bank()
    lotes: dict[str, dict[str, Any]] = copy.deepcopy(base["lotes_oficio"])
    yields: list[dict[str, Any]] = []
    crews: list[dict[str, Any]] = []
    rows_seen = 0

    for row in reader:
        norm_row = {str(k or "").strip().lower(): str(v or "").strip() for k, v in row.items()}
        tipo = norm_row.get("tipo_fila", "").upper()
        if not tipo:
            continue
        rows_seen += 1
        lote = norm_row.get("lote", "").upper()
        cod_u = norm_row.get("codigo_o_unidad", "")
        nom_kw = norm_row.get("nombre_o_palabras_clave", "")
        grp_sub = norm_row.get("grupo_o_subtipo", "")
        val_txt = norm_row.get("valor_principal", "").replace(",", ".")
        cap_txt = norm_row.get("capacidad_max_equipos", "").replace(",", ".")

        if tipo == "LOTE" and lote:
            lotes[lote] = {
                "prod_diaria_eur": float(val_txt or 5000.0),
                "max_equipos_frente": int(round(float(cap_txt or 2))),
                "cuadrilla_tipo": nom_kw or lote,
            }
        elif tipo == "RENDIMIENTO" and lote and cod_u:
            kws = [k.strip().lower() for k in re.split(r"[,|/]+", nom_kw) if k.strip()]
            yields.append(
                {
                    "lote": lote,
                    "unidad": cod_u,
                    "palabras_clave": kws,
                    "rendimiento_diario": float(val_txt or 1.0),
                    "forzar": grp_sub.strip().lower() in ("forzar", "true", "1", "si", "sí"),
                }
            )
        elif tipo == "RECURSO" and lote and cod_u:
            if "|" in grp_sub:
                grp, sub = grp_sub.split("|", 1)
            else:
                grp = grp_sub or "Mano de Obra"
                sub = "maquinaria" if "maq" in grp.lower() else "mano_obra"
            crews.append(
                {
                    "lote": lote,
                    "codigo_recurso": cod_u.upper(),
                    "nombre_recurso": nom_kw or cod_u.upper(),
                    "grupo": grp.strip(),
                    "subtipo": sub.strip().lower(),
                    "tarifa_estandar": float(val_txt or 0.0),
                    "unidades_maximas": float(cap_txt or 1.0),
                }
            )

    if rows_seen == 0:
        raise ValueError("El CSV no contiene filas válidas (tipo_fila = LOTE / RENDIMIENTO / RECURSO).")

    return {
        "bank_id": bank_id or "",
        "nombre": nombre or "Banco Importado CSV",
        "descripcion": "Plantilla importada desde CSV.",
        "lotes_oficio": lotes,
        "rendimientos_fisicos": yields if yields else copy.deepcopy(base["rendimientos_fisicos"]),
        "recursos_cuadrillas": crews if crews else copy.deepcopy(base["recursos_cuadrillas"]),
    }


class CorporateBankStore:
    """Almacén thread-safe en memoria/JSON de bancos corporativos de rendimientos y tarifas."""

    def __init__(self, persist_dir: Path | None = None) -> None:
        self._lock = threading.RLock()
        self._persist_dir = Path(persist_dir) if persist_dir is not None else None
        self._custom_banks: dict[str, dict[str, Any]] = {}
        self._active_bank_id: str = DEFAULT_BANK_ID
        self._loaded: bool = False

    @property
    def active_bank_id(self) -> str:
        with self._lock:
            self._ensure_loaded()
            return self._active_bank_id

    def _ensure_loaded(self) -> None:
        if self._loaded:
            return
        self._loaded = True
        if self._persist_dir is None or not self._persist_dir.exists():
            return
        for path in sorted(self._persist_dir.glob("*.json")):
            if path.name.startswith("_"):
                continue
            try:
                raw = json.loads(path.read_text(encoding="utf-8"))
                norm = normalize_bank_dict(raw, force_custom=True)
                self._custom_banks[norm["bank_id"]] = norm
            except Exception:
                continue
        active_path = self._persist_dir / "_active.json"
        if active_path.is_file():
            try:
                meta = json.loads(active_path.read_text(encoding="utf-8"))
                cand = str(meta.get("active_bank_id") or "").strip()
                if cand in BUILTIN_BANKS or cand in self._custom_banks:
                    self._active_bank_id = cand
            except Exception:
                pass

    def _persist_active(self) -> None:
        if self._persist_dir is None:
            return
        self._persist_dir.mkdir(parents=True, exist_ok=True)
        (self._persist_dir / "_active.json").write_text(
            json.dumps({"active_bank_id": self._active_bank_id}, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

    def _summary_item(self, b: dict[str, Any]) -> dict[str, Any]:
        return {
            "bank_id": b["bank_id"],
            "nombre": b["nombre"],
            "descripcion": b.get("descripcion") or "",
            "es_predefinido": bool(b.get("es_predefinido", False)),
            "num_lotes": len(b.get("lotes_oficio") or {}),
            "num_rendimientos": len(b.get("rendimientos_fisicos") or []),
            "num_recursos": len(b.get("recursos_cuadrillas") or []),
            "activo": b["bank_id"] == self._active_bank_id,
        }

    def list_banks(self) -> dict[str, Any]:
        with self._lock:
            self._ensure_loaded()
            items = [self._summary_item(b) for b in BUILTIN_BANKS.values()]
            for bid in sorted(self._custom_banks.keys()):
                items.append(self._summary_item(self._custom_banks[bid]))
            return {
                "status": "ok",
                "active_bank_id": self._active_bank_id,
                "bancos": items,
            }

    def get_bank(self, bank_id: str | None = None) -> dict[str, Any]:
        with self._lock:
            self._ensure_loaded()
            target = str(bank_id or self._active_bank_id).strip()
            if target in BUILTIN_BANKS:
                return copy.deepcopy(BUILTIN_BANKS[target])
            if target in self._custom_banks:
                return copy.deepcopy(self._custom_banks[target])
            if bank_id is None:
                return copy.deepcopy(BUILTIN_BANKS[DEFAULT_BANK_ID])
            raise ValueError(f"No existe el banco corporativo {bank_id!r}.")

    def set_active_bank(self, bank_id: str) -> dict[str, Any]:
        with self._lock:
            self._ensure_loaded()
            target = str(bank_id or "").strip()
            if target not in BUILTIN_BANKS and target not in self._custom_banks:
                raise ValueError(f"No existe el banco corporativo {bank_id!r}.")
            self._active_bank_id = target
            self._persist_active()
            return self.get_bank(target)

    def save_custom_bank(self, raw_bank: dict[str, Any], *, activar: bool = False) -> dict[str, Any]:
        with self._lock:
            self._ensure_loaded()
            norm = normalize_bank_dict(raw_bank, force_custom=True)
            bid = norm["bank_id"]
            self._custom_banks[bid] = norm
            if self._persist_dir is not None:
                self._persist_dir.mkdir(parents=True, exist_ok=True)
                (self._persist_dir / f"{bid}.json").write_text(
                    json.dumps(norm, ensure_ascii=False, indent=2),
                    encoding="utf-8",
                )
            if activar:
                self._active_bank_id = bid
                self._persist_active()
            return copy.deepcopy(norm)

    def delete_custom_bank(self, bank_id: str) -> dict[str, Any]:
        with self._lock:
            self._ensure_loaded()
            target = str(bank_id or "").strip()
            if target in BUILTIN_BANKS:
                raise ValueError(f"No se puede eliminar el banco predefinido {target!r}.")
            if target not in self._custom_banks:
                raise ValueError(f"No existe el banco personalizado {target!r}.")
            del self._custom_banks[target]
            if self._persist_dir is not None:
                p = self._persist_dir / f"{target}.json"
                p.unlink(missing_ok=True)
            if self._active_bank_id == target:
                self._active_bank_id = DEFAULT_BANK_ID
                self._persist_active()
            return self.list_banks()

    def export_bank_json(self, bank_id: str) -> tuple[str, dict[str, Any]]:
        b = self.get_bank(bank_id)
        return json.dumps(b, ensure_ascii=False, indent=2), b

    def export_bank_csv(self, bank_id: str) -> tuple[str, dict[str, Any]]:
        b = self.get_bank(bank_id)
        return _bank_to_csv(b), b

    def import_bank(
        self,
        content: str,
        *,
        formato: str = "auto",
        bank_id: str | None = None,
        nombre: str | None = None,
        activar: bool = False,
    ) -> dict[str, Any]:
        raw_txt = str(content or "").lstrip("\ufeff").strip()
        if not raw_txt:
            raise ValueError("El contenido a importar está vacío.")
        fmt = str(formato or "auto").strip().lower()
        if fmt == "auto":
            fmt = "json" if raw_txt.startswith("{") else "csv"
        if fmt == "json":
            parsed = json.loads(raw_txt)
            if not isinstance(parsed, dict):
                raise ValueError("El JSON importado debe ser un objeto.")
            if bank_id:
                parsed["bank_id"] = bank_id
            if nombre:
                parsed["nombre"] = nombre
            return self.save_custom_bank(parsed, activar=activar)
        if fmt == "csv":
            parsed = _parse_csv_to_bank_dict(raw_txt, bank_id=bank_id, nombre=nombre)
            return self.save_custom_bank(parsed, activar=activar)
        raise ValueError(f"Formato de importación no soportado: {formato!r}. Usa 'json' o 'csv'.")
