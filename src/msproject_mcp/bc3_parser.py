"""Lector y evaluador nativo del estándar abierto FIEBDC-3 (archivos ``.bc3``).

Soporta autodetección de codificación (``UTF-8``, ``CP850``, ``CP1252``),
decodificación de registros ``~V``, ``~K``, ``~C``, ``~D``, ``~M``, ``~T`` y ``~L``,
análisis de descomposición APU (horas de mano de obra/maquinaria y recurso crítico),
etiquetas de zonificación/EDT/BIM en mediciones y evaluación determinista de
importes PEM/CI mediante ``formualizer``.
"""

from __future__ import annotations

import os
import re
import unicodedata
from pathlib import Path
from typing import Any, Literal

import formualizer as fz
from pydantic import BaseModel, Field

from msproject_mcp import configure_stderr_logging

logger = configure_stderr_logging(logger_name="msproject_mcp.bc3_parser")

_RECORD_START_RE = re.compile(r"(?m)^[ \t]*~([A-Za-z0-9_]+)\|")
_ZONE_BRACKET_RE = re.compile(
    r"\[(?:ZONA|FASE|EDT|WBS|SECTOR|TRAMO|PLANTA)\s*:\s*([^\]]+)\]",
    re.IGNORECASE,
)
_ZONE_PREFIX_RE = re.compile(
    r"(?:^|\b)(?:ZONA|FASE|EDT|WBS|SECTOR|TRAMO|PLANTA)\s*:\s*([^|;\[\]\n]+)",
    re.IGNORECASE,
)
_BIM_PARAM_RE = re.compile(
    r"(DGC_PRE_05_PartidaXMedicion\s*[:=]\s*[^\s|;\]]+|IFC_[A-Za-z0-9_\-:]+)",
    re.IGNORECASE,
)


def _norm_text(text: str) -> str:
    decomposed = unicodedata.normalize("NFD", str(text or ""))
    stripped = "".join(ch for ch in decomposed if unicodedata.category(ch) != "Mn")
    return " ".join(stripped.lower().split())


def _parse_bc3_float(raw: Any, default: float | None = 0.0) -> float | None:
    if raw is None:
        return default
    txt = str(raw).strip().replace(",", ".")
    if not txt:
        return default
    try:
        return float(txt)
    except ValueError:
        return default


def _parse_bc3_int(raw: Any, default: int = 0) -> int:
    if raw is None:
        return default
    txt = str(raw).strip()
    if not txt:
        return default
    try:
        return int(float(txt.replace(",", ".")))
    except ValueError:
        return default


def _clean_bc3_code(raw_code: str) -> str:
    return str(raw_code or "").strip().rstrip("#").strip()


class BC3HeaderInfo(BaseModel):
    """Metadatos de cabecera extraídos del registro ``~V``."""

    propiedad: str = ""
    version_formato: str = ""
    fecha: str = ""
    programa_emisor: str = ""
    rotulo_obra: str = ""
    juego_caracteres: str = ""
    tipo_informacion: str = ""


class BC3Coefficients(BaseModel):
    """Coeficientes globales económicos extraídos del registro ``~K``."""

    divisa: str = "EUR"
    ci_pct: float = 0.0
    gg_pct: float = 0.0
    bi_pct: float = 0.0
    baja_pct: float = 0.0
    iva_pct: float = 0.0
    coef_costes_indirectos: float = 1.0


class BC3APUComponent(BaseModel):
    """Componente de Análisis de Precios Unitarios (APU) dentro de ``~D``."""

    codigo: str
    tipo_bc3: int = 0
    naturaleza_apu: Literal[
        "mano_obra", "maquinaria", "materiales", "auxiliar", "porcentaje"
    ] = "materiales"
    unidad: str = ""
    resumen: str = ""
    factor: float = 1.0
    rendimiento: float = 1.0
    cantidad_por_ud: float = 1.0
    precio_unitario: float = 0.0
    importe_por_ud: float = 0.0


class BC3MeasurementLine(BaseModel):
    """Línea de medición detallada extraída del registro ``~M``."""

    indice: int
    tipo: int = 0
    comentario: str = ""
    etiqueta_zona_o_edt: str | None = None
    parametro_bim: str | None = None
    unidades: float | None = None
    longitud: float | None = None
    latitud: float | None = None
    altura: float | None = None
    parcial: float = 0.0


class BC3BudgetNode(BaseModel):
    """Nodo del presupuesto FIEBDC-3 evaluado con ``formualizer``."""

    orden: int
    codigo: str
    raw_code: str
    naturaleza: Literal["Capítulo", "Partida"]
    nivel_wbs: int
    capitulo_padre: str | None = None
    unidad: str = ""
    resumen: str = ""
    texto_descriptivo: str = ""
    cantidad: float = 0.0
    precio_unitario_pem: float = 0.0
    coste_pem: float = 0.0
    precio_unitario_con_ci: float = 0.0
    coste_con_ci: float = 0.0
    num_subcapitulos: int = 0
    num_partidas: int = 0
    mano_obra_horas_por_ud: float = 0.0
    maquinaria_horas_por_ud: float = 0.0
    recurso_critico_codigo: str | None = None
    recurso_critico_horas_por_ud: float = 0.0
    componentes_apu: list[BC3APUComponent] = Field(default_factory=list)
    lineas_medicion: list[BC3MeasurementLine] = Field(default_factory=list)
    medicion_total_declarada: float | None = None


class BC3Document(BaseModel):
    """Documento completo FIEBDC-3 (``.bc3``) parseado y valorado."""

    source_name: str
    encoding_used: str
    header: BC3HeaderInfo = Field(default_factory=BC3HeaderInfo)
    coefficients: BC3Coefficients = Field(default_factory=BC3Coefficients)
    root_code: str
    root_title: str
    total_pem: float = 0.0
    total_con_ci: float = 0.0
    total_capitulos: int = 0
    total_partidas: int = 0
    pliegos_count: int = 0
    zonas_detectadas: list[str] = Field(default_factory=list)
    nodes: list[BC3BudgetNode] = Field(default_factory=list)


def decode_bc3_bytes(raw: bytes) -> tuple[str, str]:
    """Decodifica bytes ``.bc3`` autodetectando ``UTF-8``, ``CP850`` y ``CP1252``."""
    if raw.startswith(b"\xef\xbb\xbf"):
        return raw.decode("utf-8-sig"), "utf-8-sig"

    head = raw[:1024].decode("latin-1", errors="ignore")
    v_match = re.search(r"(?im)^[ \t]*~V\|([^\r\n~]+)", head)
    declared_hint = ""
    if v_match:
        v_fields = v_match.group(1).split("|")
        joined_hint = " ".join(v_fields[1:]).upper()
        if "UTF-8" in joined_hint or "UTF8" in joined_hint:
            declared_hint = "utf-8"
        elif "850" in joined_hint or "DOS" in joined_hint or "437" in joined_hint:
            declared_hint = "cp850"
        elif "1252" in joined_hint or "ANSI" in joined_hint or "WINDOWS" in joined_hint:
            declared_hint = "cp1252"

    if declared_hint == "cp850":
        return raw.decode("cp850", errors="replace"), "cp850"
    if declared_hint == "cp1252":
        return raw.decode("cp1252", errors="replace"), "cp1252"

    try:
        return raw.decode("utf-8"), "utf-8"
    except UnicodeDecodeError:
        return raw.decode("cp1252", errors="replace"), "cp1252"


def _split_bc3_records(text: str) -> list[tuple[str, str]]:
    matches = list(_RECORD_START_RE.finditer(text))
    records: list[tuple[str, str]] = []
    for idx, match in enumerate(matches):
        tag = match.group(1).upper()
        start = match.end()
        end = matches[idx + 1].start() if idx + 1 < len(matches) else len(text)
        body = text[start:end].strip("\r\n")
        records.append((tag, body))
    return records


def _extract_zone_and_bim_tags(
    comment: str, extra_label: str = ""
) -> tuple[str | None, str | None]:
    combined = " ".join(part for part in (comment, extra_label) if part).strip()
    if not combined:
        return None, None

    zone_val: str | None = None
    m_bracket = _ZONE_BRACKET_RE.search(combined)
    if m_bracket:
        zone_val = m_bracket.group(1).strip()
    elif extra_label.strip():
        clean_extra = _BIM_PARAM_RE.sub("", extra_label).strip()
        if clean_extra:
            zone_val = clean_extra
    if zone_val is None:
        m_prefix = _ZONE_PREFIX_RE.search(combined)
        if m_prefix:
            zone_val = m_prefix.group(1).strip()

    bim_val: str | None = None
    m_bim = _BIM_PARAM_RE.search(combined)
    if m_bim:
        bim_val = m_bim.group(1).strip()

    return zone_val or None, bim_val or None


def _compute_measurement_partial(
    unidades: float | None,
    longitud: float | None,
    latitud: float | None,
    altura: float | None,
) -> float:
    dims = [d for d in (unidades, longitud, latitud, altura) if d is not None]
    if not dims:
        return 0.0
    prod = 1.0
    for d in dims:
        prod *= float(d)
    return round(prod, 6)


def parse_bc3_content(
    raw: bytes | str,
    source_name: str = "presupuesto.bc3",
    *,
    coef_costes_indirectos_override: float | None = None,
    cantidades_override: dict[str, float] | None = None,
    precios_override: dict[str, float] | None = None,
) -> BC3Document:
    """Parsea un presupuesto FIEBDC-3 (``.bc3``) y evalúa sus importes con ``formualizer``."""
    if isinstance(raw, bytes):
        text, encoding_used = decode_bc3_bytes(raw)
    else:
        text = str(raw)
        if text.startswith("\ufeff"):
            text = text.lstrip("\ufeff")
        encoding_used = "str"

    records = _split_bc3_records(text)
    header = BC3HeaderInfo()
    coeffs = BC3Coefficients()
    concepts: dict[str, dict[str, Any]] = {}
    concept_order: list[str] = []
    decompositions: dict[str, list[tuple[str, float, float, bool]]] = {}
    measurements: dict[tuple[str | None, str], dict[str, Any]] = {}
    pliegos_count = 0

    for tag, body in records:
        fields = [f.replace("\r", "").strip("\n") for f in body.split("|")]
        if tag == "V":
            prop = fields[0].strip() if len(fields) > 0 else ""
            ver_parts = fields[1].split("\\") if len(fields) > 1 else []
            ver_fmt = ver_parts[0].strip() if len(ver_parts) > 0 else ""
            fecha = ver_parts[1].strip() if len(ver_parts) > 1 else ""
            prog = fields[2].strip() if len(fields) > 2 else ""
            rot_parts = [p.strip() for p in fields[3].split("\\")] if len(fields) > 3 else []
            rotulo = next((p for p in rot_parts if p), "")
            charset = fields[4].strip() if len(fields) > 4 else ""
            tipo_info = ""
            for cand in fields[5:]:
                if cand.strip().isdigit():
                    tipo_info = cand.strip()
                    break
            header = BC3HeaderInfo(
                propiedad=prop,
                version_formato=ver_fmt,
                fecha=fecha,
                programa_emisor=prog,
                rotulo_obra=rotulo,
                juego_caracteres=charset,
                tipo_informacion=tipo_info,
            )

        elif tag == "K":
            fmt_sub = fields[0].split("\\") if len(fields) > 0 else []
            divisa = next((p.strip() for p in reversed(fmt_sub) if p.strip() and not p.strip().isdigit()), "EUR")
            pct_sub = fields[1].split("\\") if len(fields) > 1 else []
            ci_pct = float(_parse_bc3_float(pct_sub[0] if len(pct_sub) > 0 else None, 0.0) or 0.0)
            gg_pct = float(_parse_bc3_float(pct_sub[1] if len(pct_sub) > 1 else None, 0.0) or 0.0)
            bi_pct = float(_parse_bc3_float(pct_sub[2] if len(pct_sub) > 2 else None, 0.0) or 0.0)
            baja_pct = float(_parse_bc3_float(pct_sub[3] if len(pct_sub) > 3 else None, 0.0) or 0.0)
            iva_pct = float(_parse_bc3_float(pct_sub[4] if len(pct_sub) > 4 else None, 0.0) or 0.0)
            if not pct_sub and len(fields) >= 2:
                ci_pct = float(_parse_bc3_float(fields[1], 0.0) or 0.0)
            coeffs = BC3Coefficients(
                divisa=divisa or "EUR",
                ci_pct=round(ci_pct, 4),
                gg_pct=round(gg_pct, 4),
                bi_pct=round(bi_pct, 4),
                baja_pct=round(baja_pct, 4),
                iva_pct=round(iva_pct, 4),
                coef_costes_indirectos=round(1.0 + (ci_pct / 100.0), 6),
            )

        elif tag == "C":
            raw_code_token = fields[0].split("\\")[0].strip() if len(fields) > 0 else ""
            if not raw_code_token:
                continue
            clean_code = _clean_bc3_code(raw_code_token)
            unidad = fields[1].strip() if len(fields) > 1 else ""
            resumen = " ".join(fields[2].split()) if len(fields) > 2 else ""
            price_tokens = fields[3].split("\\") if len(fields) > 3 else []
            precio = float(_parse_bc3_float(price_tokens[0] if price_tokens else None, 0.0) or 0.0)
            tipo_raw = fields[5].strip() if len(fields) > 5 else "0"
            tipo_bc3 = _parse_bc3_int(tipo_raw, 0)
            is_root = raw_code_token.endswith("##")
            is_chapter = raw_code_token.endswith("#") and not is_root

            if raw_code_token not in concepts:
                concept_order.append(raw_code_token)
            concepts[raw_code_token] = {
                "raw_code": raw_code_token,
                "clean_code": clean_code,
                "unidad": unidad,
                "resumen": resumen,
                "precio": precio,
                "tipo_bc3": tipo_bc3,
                "is_root": is_root,
                "is_chapter": is_chapter,
                "texto": "",
            }

        elif tag == "D":
            parent_raw = fields[0].split("\\")[0].strip() if len(fields) > 0 else ""
            if not parent_raw:
                continue
            token_stream: list[str] = []
            for f in fields[1:]:
                stripped_f = f.strip()
                if not stripped_f:
                    continue
                token_stream.extend(t.strip() for t in stripped_f.split("\\"))
            # Normalizar cola vacía producida por "\" final estándar en FIEBDC-3
            while token_stream and token_stream[-1] == "" and len(token_stream) % 3 != 0:
                token_stream.pop()

            entries = decompositions.setdefault(parent_raw, [])
            for pos in range(0, len(token_stream), 3):
                c_raw = token_stream[pos].strip() if pos < len(token_stream) else ""
                if not c_raw:
                    continue
                f_str = token_stream[pos + 1] if pos + 1 < len(token_stream) else ""
                r_str = token_stream[pos + 2] if pos + 2 < len(token_stream) else ""
                explicit_qty = bool(f_str.strip() or r_str.strip())
                factor = float(_parse_bc3_float(f_str, 1.0) or 1.0)
                rend = float(_parse_bc3_float(r_str, 1.0) or 1.0)
                entries.append((c_raw, factor, rend, explicit_qty))

        elif tag == "M":
            pair_raw = fields[0].strip() if len(fields) > 0 else ""
            if "\\" in pair_raw:
                p_part, c_part = pair_raw.split("\\", 1)
                m_parent: str | None = p_part.strip()
                m_child = c_part.strip()
            else:
                m_parent = None
                m_child = pair_raw.strip()
            if not m_child:
                continue

            m_total_decl = _parse_bc3_float(fields[2] if len(fields) > 2 else None, None)
            m_lines_raw = fields[3] if len(fields) > 3 else ""
            extra_lbl = fields[4].strip() if len(fields) > 4 else ""
            tokens = [t.strip() for t in m_lines_raw.split("\\")]
            while tokens and tokens[-1] == "" and len(tokens) % 6 != 0:
                tokens.pop()

            lines_parsed: list[BC3MeasurementLine] = []
            for i in range(0, len(tokens), 6):
                chunk = tokens[i : i + 6]
                if len(chunk) < 2 and not any(chunk):
                    continue
                while len(chunk) < 6:
                    chunk.append("")
                t_raw, com, u_s, l_s, lat_s, alt_s = chunk
                if not any((t_raw, com, u_s, l_s, lat_s, alt_s)):
                    continue
                l_tipo = _parse_bc3_int(t_raw, 0)
                u_v = _parse_bc3_float(u_s, None)
                l_v = _parse_bc3_float(l_s, None)
                lat_v = _parse_bc3_float(lat_s, None)
                alt_v = _parse_bc3_float(alt_s, None)
                parcial = (
                    _compute_measurement_partial(u_v, l_v, lat_v, alt_v)
                    if l_tipo == 0
                    else 0.0
                )
                z_lbl, bim_lbl = _extract_zone_and_bim_tags(com, extra_lbl)
                lines_parsed.append(
                    BC3MeasurementLine(
                        indice=len(lines_parsed) + 1,
                        tipo=l_tipo,
                        comentario=com,
                        etiqueta_zona_o_edt=z_lbl,
                        parametro_bim=bim_lbl,
                        unidades=u_v,
                        longitud=l_v,
                        latitud=lat_v,
                        altura=alt_v,
                        parcial=parcial,
                    )
                )

            for key in ((m_parent, m_child), (None, m_child)):
                existing = measurements.get(key)
                if existing is None:
                    measurements[key] = {
                        "total_declarada": m_total_decl,
                        "lines": list(lines_parsed),
                    }
                elif key == (m_parent, m_child):
                    existing["lines"].extend(lines_parsed)
                    if m_total_decl is not None:
                        existing["total_declarada"] = m_total_decl

        elif tag == "T":
            t_raw = fields[0].split("\\")[0].strip() if len(fields) > 0 else ""
            t_text = " ".join(fields[1].split()) if len(fields) > 1 else ""
            if t_raw in concepts and t_text:
                concepts[t_raw]["texto"] = t_text
            else:
                t_clean = _clean_bc3_code(t_raw)
                for k, info in concepts.items():
                    if info["clean_code"] == t_clean and t_text:
                        info["texto"] = t_text
                        break

        elif tag == "L":
            pliegos_count += 1

    if coef_costes_indirectos_override is not None:
        coeffs.coef_costes_indirectos = round(float(coef_costes_indirectos_override), 6)

    # Resolver nodo raíz (##) y diccionario auxiliar de búsqueda por clean_code
    by_clean: dict[str, str] = {}
    for k in concept_order:
        by_clean.setdefault(concepts[k]["clean_code"], k)

    def _lookup_concept_key(code_token: str) -> str | None:
        if code_token in concepts:
            return code_token
        if code_token in decompositions:
            return code_token
        return by_clean.get(_clean_bc3_code(code_token))

    root_raw: str | None = next(
        (k for k in concept_order if concepts[k]["is_root"]), None
    )
    if root_raw is None:
        root_raw = next(
            (k for k in decompositions if k.endswith("##")), None
        )
    if root_raw is None:
        all_children = {c for children in decompositions.values() for c, _, _, _ in children}
        root_raw = next(
            (k for k in concept_order if k.endswith("#") and k not in all_children),
            concept_order[0] if concept_order else "OBRA##",
        )

    root_info = concepts.get(root_raw, {})
    root_code = _clean_bc3_code(root_raw) or "OBRA"
    root_title = str(
        root_info.get("resumen")
        or header.rotulo_obra
        or Path(source_name).stem
    ).strip()

    def _collect_apu_components(
        parent_token: str,
        multiplier: float = 1.0,
        visited: set[str] | None = None,
    ) -> list[BC3APUComponent]:
        seen = set(visited or set())
        if parent_token in seen:
            return []
        seen.add(parent_token)
        out: list[BC3APUComponent] = []
        for child_raw, fac, rend, _ in decompositions.get(parent_token, []):
            c_key = _lookup_concept_key(child_raw) or child_raw
            c_info = concepts.get(c_key, {})
            t_bc3 = int(c_info.get("tipo_bc3", 0))
            clean_c = _clean_bc3_code(c_key)
            qty_unit = multiplier * fac * rend
            if c_key in decompositions and t_bc3 == 0 and not c_key.startswith("%"):
                out.extend(_collect_apu_components(c_key, qty_unit, seen))
                continue
            if c_key.startswith("%"):
                nat_apu: Literal[
                    "mano_obra", "maquinaria", "materiales", "auxiliar", "porcentaje"
                ] = "porcentaje"
            elif t_bc3 == 1:
                nat_apu = "mano_obra"
            elif t_bc3 == 2:
                nat_apu = "maquinaria"
            elif t_bc3 == 0:
                nat_apu = "auxiliar"
            else:
                nat_apu = "materiales"

            pu = float(c_info.get("precio", 0.0) or 0.0)
            out.append(
                BC3APUComponent(
                    codigo=clean_c,
                    tipo_bc3=t_bc3,
                    naturaleza_apu=nat_apu,
                    unidad=str(c_info.get("unidad", "")),
                    resumen=str(c_info.get("resumen", clean_c)),
                    factor=round(fac, 4),
                    rendimiento=round(rend, 4),
                    cantidad_por_ud=round(qty_unit, 6),
                    precio_unitario=round(pu, 4),
                    importe_por_ud=round(qty_unit * pu, 4),
                )
            )
        return out

    # Recorrido jerárquico desde la raíz ## para generar nodos ordenados en preorden
    nodes_raw: list[BC3BudgetNode] = []
    chap_children_map: dict[str, list[tuple[str, str]]] = {}
    zones_seen: list[str] = []
    zones_set: set[str] = set()

    can_ov_low = {str(k).strip().lower(): float(v) for k, v in (cantidades_override or {}).items()}
    pre_ov_low = {str(k).strip().lower(): float(v) for k, v in (precios_override or {}).items()}

    def _traverse_budget(
        parent_token: str,
        parent_clean_code: str | None,
        level: int,
        visited_path: set[str],
    ) -> None:
        if parent_token in visited_path:
            return
        visited_path = set(visited_path) | {parent_token}

        for child_raw, fac, rend, explicit_qty in decompositions.get(parent_token, []):
            c_key = _lookup_concept_key(child_raw) or child_raw
            c_info = concepts.get(c_key, {})
            clean_c = _clean_bc3_code(c_key)
            c_is_chapter = bool(c_info.get("is_chapter")) or c_key.endswith("#")
            if not c_is_chapter and c_key in decompositions:
                # Es capítulo si alguno de sus hijos tiene '#'
                sub_children = decompositions[c_key]
                if any(sc_raw.endswith("#") for sc_raw, _, _, _ in sub_children):
                    c_is_chapter = True

            if c_is_chapter:
                if parent_clean_code is not None:
                    chap_children_map.setdefault(parent_clean_code, []).append(("cap", clean_c))
                nodes_raw.append(
                    BC3BudgetNode(
                        orden=0,
                        codigo=clean_c,
                        raw_code=c_key,
                        naturaleza="Capítulo",
                        nivel_wbs=level,
                        capitulo_padre=parent_clean_code,
                        unidad=str(c_info.get("unidad", "")),
                        resumen=str(c_info.get("resumen", clean_c)),
                        texto_descriptivo=str(c_info.get("texto", "")),
                        cantidad=1.0,
                    )
                )
                _traverse_budget(c_key, clean_c, level + 1, visited_path)
            else:
                if parent_clean_code is not None:
                    chap_children_map.setdefault(parent_clean_code, []).append(("part", clean_c))

                m_info = measurements.get((parent_token, c_key)) or measurements.get((None, c_key))
                m_lines: list[BC3MeasurementLine] = list(m_info["lines"]) if m_info else []
                m_decl: float | None = m_info["total_declarada"] if m_info else None
                for ml in m_lines:
                    if ml.etiqueta_zona_o_edt and ml.etiqueta_zona_o_edt not in zones_set:
                        zones_set.add(ml.etiqueta_zona_o_edt)
                        zones_seen.append(ml.etiqueta_zona_o_edt)

                m_sum = sum(ml.parcial for ml in m_lines if ml.tipo == 0)
                if clean_c.lower() in can_ov_low:
                    qty = float(can_ov_low[clean_c.lower()])
                elif explicit_qty:
                    qty = float(fac * rend)
                elif m_sum > 0:
                    qty = float(m_sum)
                elif m_decl is not None and m_decl > 0:
                    qty = float(m_decl)
                else:
                    qty = float(fac * rend)

                apu_comps = _collect_apu_components(c_key)
                mo_hours = sum(
                    comp.cantidad_por_ud
                    for comp in apu_comps
                    if comp.naturaleza_apu == "mano_obra"
                )
                maq_hours = sum(
                    comp.cantidad_por_ud
                    for comp in apu_comps
                    if comp.naturaleza_apu == "maquinaria"
                )
                crit_comp = max(
                    (
                        comp
                        for comp in apu_comps
                        if comp.naturaleza_apu in ("mano_obra", "maquinaria")
                        and comp.cantidad_por_ud > 0
                    ),
                    key=lambda x: x.cantidad_por_ud,
                    default=None,
                )

                raw_pu = float(c_info.get("precio", 0.0) or 0.0)
                if clean_c.lower() in pre_ov_low:
                    pu_pem = float(pre_ov_low[clean_c.lower()])
                elif raw_pu > 0:
                    pu_pem = raw_pu
                elif apu_comps:
                    pu_pem = round(sum(comp.importe_por_ud for comp in apu_comps), 4)
                else:
                    pu_pem = 0.0

                nodes_raw.append(
                    BC3BudgetNode(
                        orden=0,
                        codigo=clean_c,
                        raw_code=c_key,
                        naturaleza="Partida",
                        nivel_wbs=level,
                        capitulo_padre=parent_clean_code,
                        unidad=str(c_info.get("unidad", "")),
                        resumen=str(c_info.get("resumen", clean_c)),
                        texto_descriptivo=str(c_info.get("texto", "")),
                        cantidad=round(qty, 4),
                        precio_unitario_pem=round(pu_pem, 4),
                        mano_obra_horas_por_ud=round(mo_hours, 4),
                        maquinaria_horas_por_ud=round(maq_hours, 4),
                        recurso_critico_codigo=crit_comp.codigo if crit_comp else None,
                        recurso_critico_horas_por_ud=(
                            round(crit_comp.cantidad_por_ud, 4) if crit_comp else 0.0
                        ),
                        componentes_apu=apu_comps,
                        lineas_medicion=m_lines,
                        medicion_total_declarada=m_decl,
                    )
                )

    _traverse_budget(root_raw, None, 1, set())

    # Evaluación determinista en memoria con formualizer
    part_indices = [idx for idx, n in enumerate(nodes_raw) if n.naturaleza == "Partida"]
    if part_indices:
        wb = fz.Workbook()
        wb.add_sheet("BC3_EVAL")
        wb.set_value("BC3_EVAL", 1, 8, float(coeffs.coef_costes_indirectos))
        for pos, n_idx in enumerate(part_indices, start=2):
            node = nodes_raw[n_idx]
            wb.set_value("BC3_EVAL", pos, 1, float(node.cantidad))
            wb.set_value("BC3_EVAL", pos, 2, float(node.precio_unitario_pem))
            wb.set_formula("BC3_EVAL", pos, 3, f"=ROUND(A{pos}*B{pos}, 2)")
            wb.set_formula("BC3_EVAL", pos, 4, f"=ROUND(B{pos}*$H$1, 4)")
            wb.set_formula("BC3_EVAL", pos, 5, f"=ROUND(C{pos}*$H$1, 2)")
        wb.recalc()

        for pos, n_idx in enumerate(part_indices, start=2):
            node = nodes_raw[n_idx]
            c_pem = wb.evaluate_cell("BC3_EVAL", pos, 3)
            pu_ci = wb.evaluate_cell("BC3_EVAL", pos, 4)
            c_ci = wb.evaluate_cell("BC3_EVAL", pos, 5)
            node.coste_pem = round(float(c_pem), 2) if isinstance(c_pem, (int, float)) else 0.0
            node.precio_unitario_con_ci = round(float(pu_ci), 4) if isinstance(pu_ci, (int, float)) else 0.0
            node.coste_con_ci = round(float(c_ci), 2) if isinstance(c_ci, (int, float)) else 0.0

    # Agregación ascendente de totales e hijos en capítulos
    cap_by_code = {n.codigo: n for n in nodes_raw if n.naturaleza == "Capítulo"}
    partidas_by_cap: dict[str, list[BC3BudgetNode]] = {}
    for n in nodes_raw:
        if n.naturaleza == "Partida" and n.capitulo_padre:
            partidas_by_cap.setdefault(n.capitulo_padre, []).append(n)

    # Orden inverso por nivel WBS para acumular subcapítulos -> capítulos padre
    for cap in sorted(cap_by_code.values(), key=lambda c: -c.nivel_wbs):
        direct_parts = partidas_by_cap.get(cap.codigo, [])
        sub_caps = [
            cap_by_code[child_code]
            for kind, child_code in chap_children_map.get(cap.codigo, [])
            if kind == "cap" and child_code in cap_by_code
        ]
        if direct_parts or sub_caps:
            sum_pem = sum(p.coste_pem for p in direct_parts) + sum(sc.coste_pem for sc in sub_caps)
            sum_ci = sum(p.coste_con_ci for p in direct_parts) + sum(sc.coste_con_ci for sc in sub_caps)
            cap.coste_pem = round(sum_pem, 2)
            cap.coste_con_ci = round(sum_ci, 2)
        else:
            # Capítulo hoja a tanto alzado sin partidas ni subcapítulos
            raw_pu = float(concepts.get(cap.raw_code, {}).get("precio", 0.0) or 0.0)
            cap.precio_unitario_pem = round(raw_pu, 4)
            cap.coste_pem = round(raw_pu, 2)
            cap.precio_unitario_con_ci = round(raw_pu * coeffs.coef_costes_indirectos, 4)
            cap.coste_con_ci = round(cap.coste_pem * coeffs.coef_costes_indirectos, 2)
        cap.precio_unitario_pem = cap.coste_pem
        cap.precio_unitario_con_ci = cap.coste_con_ci
        cap.num_subcapitulos = len(sub_caps)
        cap.num_partidas = len(direct_parts) + sum(sc.num_partidas for sc in sub_caps)

    for idx, node in enumerate(nodes_raw, start=1):
        node.orden = idx

    top_caps = [n for n in nodes_raw if n.naturaleza == "Capítulo" and n.nivel_wbs == 1]
    if top_caps:
        total_pem = round(sum(c.coste_pem for c in top_caps), 2)
        total_con_ci = round(sum(c.coste_con_ci for c in top_caps), 2)
    else:
        total_pem = round(sum(nodes_raw[i].coste_pem for i in part_indices), 2)
        total_con_ci = round(sum(nodes_raw[i].coste_con_ci for i in part_indices), 2)

    total_caps = sum(1 for n in nodes_raw if n.naturaleza == "Capítulo")
    total_parts = len(part_indices)

    return BC3Document(
        source_name=source_name,
        encoding_used=encoding_used,
        header=header,
        coefficients=coeffs,
        root_code=root_code,
        root_title=root_title,
        total_pem=total_pem,
        total_con_ci=total_con_ci,
        total_capitulos=total_caps,
        total_partidas=total_parts,
        pliegos_count=pliegos_count,
        zonas_detectadas=zones_seen,
        nodes=nodes_raw,
    )


def parse_bc3_file(
    path: str | Path | None = None,
    *,
    coef_costes_indirectos_override: float | None = None,
    cantidades_override: dict[str, float] | None = None,
    precios_override: dict[str, float] | None = None,
) -> BC3Document:
    """Lee un fichero ``.bc3`` desde disco (o ``MSPROJECT_BC3_PATH``) y devuelve ``BC3Document``."""
    raw_path = path if path is not None else os.environ.get("MSPROJECT_BC3_PATH")
    if isinstance(raw_path, str):
        raw_path = raw_path.strip().strip('"').strip("'")
    if not raw_path:
        raise FileNotFoundError(
            "No se especificó ruta de archivo .bc3 ni está definida la variable MSPROJECT_BC3_PATH."
        )
    resolved = Path(raw_path).expanduser().resolve()
    if not resolved.exists():
        raise FileNotFoundError(f"No se encontró el archivo .bc3 en: {resolved}")
    return parse_bc3_content(
        resolved.read_bytes(),
        source_name=resolved.name,
        coef_costes_indirectos_override=coef_costes_indirectos_override,
        cantidades_override=cantidades_override,
        precios_override=precios_override,
    )


def buscar_en_documento_bc3(
    doc: BC3Document,
    *,
    texto: str | None = None,
    capitulo: str | None = None,
    naturaleza: Literal["resumen_estructura", "capitulos", "partidas", "todos"] = "resumen_estructura",
    incluir_mediciones_y_apu: bool = False,
    limite: int = 50,
) -> dict[str, Any]:
    """Sintetiza localmente un ``BC3Document`` devolviendo resumen compacto o ítems filtrados."""
    eff_limit = max(1, min(int(limite), 200))
    norm_query = _norm_text(texto or "")
    query_tokens = norm_query.split() if norm_query else []
    cap_clean = _clean_bc3_code(capitulo or "") if capitulo else ""
    cap_low = cap_clean.lower()

    parent_cap_by_code: dict[str, str | None] = {
        n.codigo.lower(): (n.capitulo_padre.lower() if n.capitulo_padre else None)
        for n in doc.nodes
        if n.naturaleza == "Capítulo"
    }

    def _is_in_chapter_scope(node: BC3BudgetNode, target_low: str) -> bool:
        if node.naturaleza == "Capítulo":
            cur: str | None = node.codigo.lower()
        else:
            cur = node.capitulo_padre.lower() if node.capitulo_padre else None
        visited_anc: set[str] = set()
        while cur is not None and cur not in visited_anc:
            if cur == target_low or cur.startswith(f"{target_low}."):
                return True
            visited_anc.add(cur)
            cur = parent_cap_by_code.get(cur)
        return False

    filtered: list[BC3BudgetNode] = []
    for node in doc.nodes:
        if naturaleza == "resumen_estructura":
            if node.naturaleza != "Capítulo" or node.nivel_wbs > 2:
                continue
        elif naturaleza == "capitulos":
            if node.naturaleza != "Capítulo":
                continue
        elif naturaleza == "partidas":
            if node.naturaleza != "Partida":
                continue

        if cap_low and not _is_in_chapter_scope(node, cap_low):
            continue

        if query_tokens:
            haystack = _norm_text(f"{node.codigo} {node.resumen} {node.unidad}")
            if not all(tok in haystack for tok in query_tokens):
                continue

        filtered.append(node)

    total_matches = len(filtered)
    sliced = filtered[:eff_limit]
    items_out: list[dict[str, Any]] = []
    for node in sliced:
        item: dict[str, Any] = {
            "orden": node.orden,
            "codigo": node.codigo,
            "naturaleza": node.naturaleza,
            "nivel_wbs": node.nivel_wbs,
            "capitulo_padre": node.capitulo_padre,
            "unidad": node.unidad,
            "resumen": node.resumen,
            "cantidad": node.cantidad,
            "precio_unitario_pem": node.precio_unitario_pem,
            "coste_pem": node.coste_pem,
            "precio_unitario_con_ci": node.precio_unitario_con_ci,
            "coste_con_ci": node.coste_con_ci,
            "num_subcapitulos": node.num_subcapitulos,
            "num_partidas": node.num_partidas,
            "recurso_critico_codigo": node.recurso_critico_codigo,
            "recurso_critico_horas_por_ud": node.recurso_critico_horas_por_ud,
        }
        if incluir_mediciones_y_apu and node.naturaleza == "Partida":
            item["mano_obra_horas_por_ud"] = node.mano_obra_horas_por_ud
            item["maquinaria_horas_por_ud"] = node.maquinaria_horas_por_ud
            item["componentes_apu"] = [c.model_dump(mode="json") for c in node.componentes_apu]
            item["lineas_medicion"] = [m.model_dump(mode="json") for m in node.lineas_medicion]
            if node.texto_descriptivo:
                item["texto_descriptivo"] = node.texto_descriptivo
        items_out.append(item)

    return {
        "status": "ok",
        "source_name": doc.source_name,
        "encoding_used": doc.encoding_used,
        "header": doc.header.model_dump(mode="json"),
        "coefficients": doc.coefficients.model_dump(mode="json"),
        "root_code": doc.root_code,
        "root_title": doc.root_title,
        "total_pem": doc.total_pem,
        "total_con_ci": doc.total_con_ci,
        "total_capitulos": doc.total_capitulos,
        "total_partidas": doc.total_partidas,
        "pliegos_count": doc.pliegos_count,
        "zonas_detectadas": list(doc.zonas_detectadas),
        "naturaleza_consultada": naturaleza,
        "total_coincidencias": total_matches,
        "devueltos": len(items_out),
        "truncado": total_matches > eff_limit,
        "items": items_out,
    }
