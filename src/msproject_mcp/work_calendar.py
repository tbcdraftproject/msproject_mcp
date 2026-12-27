"""Calendarios laborales reales de obra (España, 17 CCAA, Ceuta/Melilla, convenio y verano).

Módulo de biblioteca estándar pura (sin dependencias externas) que ofrece:
- Algoritmo de Pascua gregoriana (Meeus/Jones/Butcher) para Viernes/Jueves Santo, Lunes de Pascua y Corpus.
- Perfiles de festivos nacionales y autonómicos españoles + traslado opcional de domingos al lunes.
- Días de convenio construcción (24 y 31 de diciembre) y festivos locales editables (`MM-DD[:Nombre]` o `YYYY-MM-DD[:Nombre]`).
- Jornada intensiva de verano (`intensiva_7h` 15 jul–31 ago 08:00–15:00) o continua (`continua_8h` 1 jul–31 ago 08:00–16:00).
- Motor de avance minuto-exacto para el exportador MSPDI y generación de `<Exceptions>` nativas **disjuntas y ordenadas**
  (sin convertir nunca sábados ni domingos en laborables).
"""

from __future__ import annotations

from collections.abc import Iterable
from datetime import date, datetime, time, timedelta
import re
from typing import Any

MINUTES_PER_DAY = 480
STANDARD_INTERVALS: list[tuple[tuple[int, int], tuple[int, int]]] = [
    ((8, 0), (13, 0)),
    ((14, 0), (17, 0)),
]
SUMMER_CONTINUA_INTERVALS: list[tuple[tuple[int, int], tuple[int, int]]] = [
    ((8, 0), (16, 0)),
]
SUMMER_INTENSIVA_INTERVALS: list[tuple[tuple[int, int], tuple[int, int]]] = [
    ((8, 0), (15, 0)),
]

VALID_SUMMER_MODES = ("ninguna", "continua_8h", "intensiva_7h")

_NATIONAL_FIXED: list[tuple[int, int, str]] = [
    (1, 1, "Año Nuevo"),
    (1, 6, "Epifanía del Señor"),
    (5, 1, "Fiesta del Trabajo"),
    (8, 15, "Asunción de la Virgen"),
    (10, 12, "Fiesta Nacional de España"),
    (11, 1, "Todos los Santos"),
    (12, 6, "Día de la Constitución"),
    (12, 8, "Inmaculada Concepción"),
    (12, 25, "Natividad del Señor"),
]

_NATIONAL_EASTER_OFFSETS: list[tuple[int, str]] = [
    (-2, "Viernes Santo"),
]

CALENDAR_PROFILES: dict[str, dict[str, Any]] = {
    "estandar_sin_festivos": {
        "nombre": "Estándar L-V 8h (sin festivos)",
        "nombre_corto": "Estándar",
        "include_national": False,
        "fixed": [],
        "easter_offsets": [],
    },
    "es_nacional": {
        "nombre": "España — Festivos Nacionales",
        "nombre_corto": "España (Nac.)",
        "include_national": True,
        "fixed": [],
        "easter_offsets": [],
    },
    "es_andalucia": {
        "nombre": "Andalucía",
        "nombre_corto": "Andalucía",
        "include_national": True,
        "fixed": [(2, 28, "Día de Andalucía")],
        "easter_offsets": [(-3, "Jueves Santo")],
    },
    "es_aragon": {
        "nombre": "Aragón",
        "nombre_corto": "Aragón",
        "include_national": True,
        "fixed": [(4, 23, "San Jorge / Día de Aragón")],
        "easter_offsets": [(-3, "Jueves Santo")],
    },
    "es_asturias": {
        "nombre": "Principado de Asturias",
        "nombre_corto": "Asturias",
        "include_national": True,
        "fixed": [(9, 8, "Día de Asturias")],
        "easter_offsets": [(-3, "Jueves Santo")],
    },
    "es_baleares": {
        "nombre": "Illes Balears",
        "nombre_corto": "Baleares",
        "include_national": True,
        "fixed": [(3, 1, "Día de les Illes Balears"), (12, 26, "Sant Esteve")],
        "easter_offsets": [(-3, "Jueves Santo"), (1, "Lunes de Pascua")],
    },
    "es_canarias": {
        "nombre": "Canarias",
        "nombre_corto": "Canarias",
        "include_national": True,
        "fixed": [(5, 30, "Día de Canarias")],
        "easter_offsets": [(-3, "Jueves Santo")],
    },
    "es_cantabria": {
        "nombre": "Cantabria",
        "nombre_corto": "Cantabria",
        "include_national": True,
        "fixed": [(7, 28, "Día de las Instituciones"), (9, 15, "La Bien Aparecida")],
        "easter_offsets": [(-3, "Jueves Santo")],
    },
    "es_castilla_la_mancha": {
        "nombre": "Castilla-La Mancha",
        "nombre_corto": "Cast.-La Mancha",
        "include_national": True,
        "fixed": [(5, 31, "Día de Castilla-La Mancha")],
        "easter_offsets": [(-3, "Jueves Santo"), (60, "Corpus Christi")],
    },
    "es_castilla_leon": {
        "nombre": "Castilla y León",
        "nombre_corto": "Cast. y León",
        "include_national": True,
        "fixed": [(4, 23, "Día de Castilla y León")],
        "easter_offsets": [(-3, "Jueves Santo")],
    },
    "es_cataluna": {
        "nombre": "Cataluña",
        "nombre_corto": "Cataluña",
        "include_national": True,
        "fixed": [
            (6, 24, "Sant Joan"),
            (9, 11, "Diada Nacional de Catalunya"),
            (12, 26, "Sant Esteve"),
        ],
        "easter_offsets": [(1, "Lunes de Pascua")],
    },
    "es_extremadura": {
        "nombre": "Extremadura",
        "nombre_corto": "Extremadura",
        "include_national": True,
        "fixed": [(9, 8, "Día de Extremadura")],
        "easter_offsets": [(-3, "Jueves Santo")],
    },
    "es_galicia": {
        "nombre": "Galicia",
        "nombre_corto": "Galicia",
        "include_national": True,
        "fixed": [
            (5, 17, "Día das Letras Galegas"),
            (7, 25, "Día Nacional de Galicia / Santiago"),
        ],
        "easter_offsets": [(-3, "Jueves Santo")],
    },
    "es_madrid": {
        "nombre": "Comunidad de Madrid",
        "nombre_corto": "Madrid",
        "include_national": True,
        "fixed": [(5, 2, "Fiesta de la Comunidad de Madrid")],
        "easter_offsets": [(-3, "Jueves Santo")],
    },
    "es_murcia": {
        "nombre": "Región de Murcia",
        "nombre_corto": "Murcia",
        "include_national": True,
        "fixed": [(3, 19, "San José"), (6, 9, "Día de la Región de Murcia")],
        "easter_offsets": [(-3, "Jueves Santo")],
    },
    "es_navarra": {
        "nombre": "Comunidad Foral de Navarra",
        "nombre_corto": "Navarra",
        "include_national": True,
        "fixed": [(7, 25, "Santiago Apóstol"), (12, 3, "San Francisco Javier")],
        "easter_offsets": [(-3, "Jueves Santo"), (1, "Lunes de Pascua")],
    },
    "es_pais_vasco": {
        "nombre": "País Vasco / Euskadi",
        "nombre_corto": "País Vasco",
        "include_national": True,
        "fixed": [(7, 25, "Santiago Apóstol")],
        "easter_offsets": [(-3, "Jueves Santo"), (1, "Lunes de Pascua")],
    },
    "es_rioja": {
        "nombre": "La Rioja",
        "nombre_corto": "La Rioja",
        "include_national": True,
        "fixed": [(6, 9, "Día de La Rioja")],
        "easter_offsets": [(-3, "Jueves Santo"), (1, "Lunes de Pascua")],
    },
    "es_valencia": {
        "nombre": "Comunitat Valenciana",
        "nombre_corto": "Valencia",
        "include_national": True,
        "fixed": [
            (3, 19, "San José"),
            (6, 24, "Sant Joan"),
            (10, 9, "Día de la Comunitat Valenciana"),
        ],
        "easter_offsets": [(1, "Lunes de Pascua")],
    },
    "es_ceuta_melilla": {
        "nombre": "Ceuta y Melilla",
        "nombre_corto": "Ceuta/Melilla",
        "include_national": True,
        "fixed": [
            (8, 5, "Nuestra Señora de África"),
            (9, 2, "Día de Ceuta"),
            (9, 17, "Día de Melilla"),
        ],
        "easter_offsets": [(-3, "Jueves Santo")],
    },
}

_RE_EXTRA_FULL = re.compile(r"^(\d{4})-(\d{2})-(\d{2})(?:\s*[:;]\s*(.+))?$")
_RE_EXTRA_MD = re.compile(r"^(\d{2})-(\d{2})(?:\s*[:;]\s*(.+))?$")


def easter_sunday(year: int) -> date:
    """Calcula el Domingo de Pascua gregoriano (algoritmo de Meeus/Jones/Butcher)."""
    a = year % 19
    b = year // 100
    c = year % 100
    d = b // 4
    e = b % 4
    f = (b + 8) // 25
    g = (b - f + 1) // 3
    h = (19 * a + b - d - g + 15) % 30
    i = c // 4
    k = c % 4
    l_val = (32 + 2 * e + 2 * i - h - k) % 7
    m = (a + 11 * h + 22 * l_val) // 451
    month = (h + l_val - 7 * m + 114) // 31
    day = ((h + l_val - 7 * m + 114) % 31) + 1
    return date(year, month, day)


def default_calendario_config() -> dict[str, Any]:
    """Configuración por defecto compatible hacia atrás (L-V 8h sin festivos)."""
    return {
        "perfil": "estandar_sin_festivos",
        "jornada_verano": "ninguna",
        "incluir_puentes_convenio": False,
        "trasladar_domingos": True,
        "festivos_extra": [],
    }


def _parse_extra_entry(raw_entry: Any) -> tuple[str, int | None, int, int, str]:
    txt = str(raw_entry or "").strip()
    if not txt:
        raise ValueError("Entrada vacía en festivos_extra.")
    m_full = _RE_EXTRA_FULL.match(txt)
    if m_full:
        yr, mo, dy = int(m_full.group(1)), int(m_full.group(2)), int(m_full.group(3))
        label = (m_full.group(4) or "Festivo local").strip()[:80] or "Festivo local"
        _ = date(yr, mo, dy)
        canonical = f"{yr:04d}-{mo:02d}-{dy:02d}:{label}" if m_full.group(4) else f"{yr:04d}-{mo:02d}-{dy:02d}"
        return canonical, yr, mo, dy, label
    m_md = _RE_EXTRA_MD.match(txt)
    if m_md:
        mo, dy = int(m_md.group(1)), int(m_md.group(2))
        label = (m_md.group(3) or "Festivo local").strip()[:80] or "Festivo local"
        # Validar usando año bisiesto de referencia para permitir 02-29
        _ = date(2028, mo, dy)
        canonical = f"{mo:02d}-{dy:02d}:{label}" if m_md.group(3) else f"{mo:02d}-{dy:02d}"
        return canonical, None, mo, dy, label
    raise ValueError(
        f"Formato inválido de festivo local {txt!r}. Usa 'MM-DD[:Nombre]' o 'YYYY-MM-DD[:Nombre]'."
    )


def normalize_calendario_config(raw: dict[str, Any] | None) -> dict[str, Any]:
    """Normaliza y valida la configuración de calendario laboral de obra."""
    base = default_calendario_config()
    if raw is None:
        return base
    if not isinstance(raw, dict):
        raise ValueError("calendario_config debe ser un diccionario.")

    perfil_raw = str(raw.get("perfil") if raw.get("perfil") is not None else base["perfil"]).strip().lower()
    if not perfil_raw:
        perfil_raw = "estandar_sin_festivos"
    if perfil_raw not in CALENDAR_PROFILES:
        valid = ", ".join(CALENDAR_PROFILES.keys())
        raise ValueError(f"Perfil de calendario desconocido: {perfil_raw!r}. Perfiles válidos: {valid}.")

    verano_raw = str(
        raw.get("jornada_verano") if raw.get("jornada_verano") is not None else base["jornada_verano"]
    ).strip().lower()
    if not verano_raw:
        verano_raw = "ninguna"
    if verano_raw not in VALID_SUMMER_MODES:
        raise ValueError(
            f"jornada_verano inválida: {verano_raw!r}. Valores válidos: {', '.join(VALID_SUMMER_MODES)}."
        )

    extras_in = raw.get("festivos_extra")
    extras_clean: list[str] = []
    if extras_in is not None:
        if isinstance(extras_in, str):
            raw_items = [p.strip() for p in re.split(r"[\r\n,;]+", extras_in) if p.strip()]
        elif isinstance(extras_in, list):
            raw_items = [str(p).strip() for p in extras_in if str(p).strip()]
        else:
            raise ValueError("festivos_extra debe ser una lista de cadenas o texto separado por comas/líneas.")
        seen: set[str] = set()
        for item in raw_items:
            canonical, _, _, _, _ = _parse_extra_entry(item)
            if canonical not in seen:
                seen.add(canonical)
                extras_clean.append(canonical)

    return {
        "perfil": perfil_raw,
        "jornada_verano": verano_raw,
        "incluir_puentes_convenio": bool(raw.get("incluir_puentes_convenio", False)),
        "trasladar_domingos": bool(raw.get("trasladar_domingos", True)),
        "festivos_extra": extras_clean,
    }


def list_calendar_profiles() -> list[dict[str, Any]]:
    """Lista los perfiles de calendario disponibles para la interfaz y la API."""
    out: list[dict[str, Any]] = []
    for pid, meta in CALENDAR_PROFILES.items():
        n_approx = 0
        if meta["include_national"]:
            n_approx += len(_NATIONAL_FIXED) + len(_NATIONAL_EASTER_OFFSETS)
        n_approx += len(meta["fixed"]) + len(meta["easter_offsets"])
        out.append(
            {
                "id": pid,
                "nombre": meta["nombre"],
                "nombre_corto": meta["nombre_corto"],
                "festivos_base_aprox": n_approx,
            }
        )
    return out


def _add_holiday_with_optional_transfer(
    target: dict[date, str],
    d: date,
    label: str,
    *,
    trasladar_domingos: bool,
) -> None:
    target.setdefault(d, label)
    if trasladar_domingos and d.weekday() == 6:
        monday = d + timedelta(days=1)
        target.setdefault(monday, f"Traslado {label}")


def resolve_holidays_for_years(
    cfg: dict[str, Any] | None,
    years: Iterable[int],
) -> dict[date, str]:
    """Resuelve todos los festivos (fecha -> nombre) para los años indicados."""
    norm = normalize_calendario_config(cfg)
    perfil = CALENDAR_PROFILES[norm["perfil"]]
    transfer = bool(norm["trasladar_domingos"])
    raw_years = sorted({int(y) for y in years})
    if not raw_years:
        return {}

    holidays: dict[date, str] = {}
    parsed_extras = [_parse_extra_entry(e) for e in norm["festivos_extra"]]

    for yr in raw_years:
        if perfil["include_national"]:
            for mo, dy, label in _NATIONAL_FIXED:
                _add_holiday_with_optional_transfer(
                    holidays, date(yr, mo, dy), label, trasladar_domingos=transfer
                )
            eas = easter_sunday(yr)
            for offset, label in _NATIONAL_EASTER_OFFSETS:
                _add_holiday_with_optional_transfer(
                    holidays, eas + timedelta(days=offset), label, trasladar_domingos=transfer
                )
        if perfil["fixed"] or perfil["easter_offsets"]:
            for mo, dy, label in perfil["fixed"]:
                _add_holiday_with_optional_transfer(
                    holidays, date(yr, mo, dy), label, trasladar_domingos=transfer
                )
            eas = easter_sunday(yr)
            for offset, label in perfil["easter_offsets"]:
                _add_holiday_with_optional_transfer(
                    holidays, eas + timedelta(days=offset), label, trasladar_domingos=transfer
                )
        if norm["incluir_puentes_convenio"]:
            for mo, dy, label in (
                (12, 24, "Convenio Construcción (24 dic)"),
                (12, 31, "Convenio Construcción (31 dic)"),
            ):
                _add_holiday_with_optional_transfer(
                    holidays, date(yr, mo, dy), label, trasladar_domingos=transfer
                )

    year_set = set(raw_years)
    for _canonical, e_yr, e_mo, e_dy, e_label in parsed_extras:
        if e_yr is not None:
            if e_yr in year_set:
                _add_holiday_with_optional_transfer(
                    holidays, date(e_yr, e_mo, e_dy), e_label, trasladar_domingos=False
                )
        else:
            for yr in raw_years:
                try:
                    d = date(yr, e_mo, e_dy)
                except ValueError:
                    continue
                _add_holiday_with_optional_transfer(
                    holidays, d, e_label, trasladar_domingos=False
                )

    return dict(sorted(holidays.items(), key=lambda kv: kv[0]))


def _is_in_summer_window(d: date, jornada_verano: str) -> bool:
    if jornada_verano == "intensiva_7h":
        return (7, 15) <= (d.month, d.day) <= (8, 31)
    if jornada_verano == "continua_8h":
        return (7, 1) <= (d.month, d.day) <= (8, 31)
    return False


def _ensure_year_loaded(
    holidays_map: dict[date, str],
    loaded_years: set[int],
    norm_cfg: dict[str, Any],
    year: int,
) -> None:
    if year not in loaded_years:
        holidays_map.update(resolve_holidays_for_years(norm_cfg, (year,)))
        loaded_years.add(year)


def get_day_working_intervals(
    d: date,
    cfg: dict[str, Any] | None = None,
    holidays_map: dict[date, str] | None = None,
) -> list[tuple[tuple[int, int], tuple[int, int]]]:
    """Devuelve los tramos horarios laborables del día `d`."""
    if d.weekday() >= 5:
        return []
    norm = normalize_calendario_config(cfg)
    hmap = holidays_map if holidays_map is not None else resolve_holidays_for_years(norm, (d.year,))
    if d in hmap:
        return []
    mode = norm["jornada_verano"]
    if _is_in_summer_window(d, mode):
        if mode == "intensiva_7h":
            return SUMMER_INTENSIVA_INTERVALS
        if mode == "continua_8h":
            return SUMMER_CONTINUA_INTERVALS
    return STANDARD_INTERVALS


def next_workday_start(
    dt: datetime,
    cfg: dict[str, Any] | None = None,
    holidays_map: dict[date, str] | None = None,
) -> datetime:
    """Avanza `dt` al instante laborable más cercano >= `dt`."""
    norm = normalize_calendario_config(cfg)
    hmap = dict(holidays_map) if holidays_map is not None else {}
    loaded_years: set[int] = {d.year for d in hmap} if holidays_map is not None else set()

    cur = dt.replace(second=0, microsecond=0)
    for _ in range(3660):
        _ensure_year_loaded(hmap, loaded_years, norm, cur.year)
        intervals = get_day_working_intervals(cur.date(), norm, hmap)
        if not intervals:
            cur = datetime.combine(cur.date() + timedelta(days=1), time(0, 0))
            continue
        cur_hm = (cur.hour, cur.minute)
        for (sh, sm), (eh, em) in intervals:
            if cur_hm < (sh, sm):
                return datetime.combine(cur.date(), time(sh, sm))
            if (sh, sm) <= cur_hm < (eh, em):
                return cur
        cur = datetime.combine(cur.date() + timedelta(days=1), time(0, 0))
    return cur


def advance_work_minutes(
    start_dt: datetime,
    total_minutes: int,
    cfg: dict[str, Any] | None = None,
    holidays_map: dict[date, str] | None = None,
) -> datetime:
    """Avanza `total_minutes` laborables desde `start_dt` respetando festivos y jornada de verano."""
    norm = normalize_calendario_config(cfg)
    hmap = dict(holidays_map) if holidays_map is not None else {}
    loaded_years: set[int] = {d.year for d in hmap} if holidays_map is not None else set()

    remaining = max(0, int(total_minutes))
    if remaining == 0:
        return next_workday_start(start_dt, norm, hmap)

    cur = start_dt.replace(second=0, microsecond=0)
    for _ in range(20000):
        _ensure_year_loaded(hmap, loaded_years, norm, cur.year)
        intervals = get_day_working_intervals(cur.date(), norm, hmap)
        if not intervals:
            cur = datetime.combine(cur.date() + timedelta(days=1), time(0, 0))
            continue
        moved_day = False
        for (sh, sm), (eh, em) in intervals:
            iv_start = datetime.combine(cur.date(), time(sh, sm))
            iv_end = datetime.combine(cur.date(), time(eh, em))
            if cur >= iv_end:
                continue
            if cur < iv_start:
                cur = iv_start
            avail = int((iv_end - cur).total_seconds() // 60)
            if remaining <= avail:
                return cur + timedelta(minutes=remaining)
            remaining -= avail
            cur = iv_end
            moved_day = True
        if not moved_day or remaining > 0:
            cur = datetime.combine(cur.date() + timedelta(days=1), time(0, 0))
    return cur


def count_working_days_between(
    start_dt: datetime,
    finish_dt: datetime,
    cfg: dict[str, Any] | None = None,
    holidays_map: dict[date, str] | None = None,
) -> float:
    """Calcula la duración equivalente en días laborables (base 480 min/d) entre dos instantes."""
    if finish_dt <= start_dt:
        return 0.0
    norm = normalize_calendario_config(cfg)
    hmap = dict(holidays_map) if holidays_map is not None else {}
    loaded_years: set[int] = {d.year for d in hmap} if holidays_map is not None else set()

    total_mins = 0
    d = start_dt.date()
    end_d = finish_dt.date()
    while d <= end_d:
        _ensure_year_loaded(hmap, loaded_years, norm, d.year)
        for (sh, sm), (eh, em) in get_day_working_intervals(d, norm, hmap):
            iv_start = datetime.combine(d, time(sh, sm))
            iv_end = datetime.combine(d, time(eh, em))
            lo = max(start_dt, iv_start)
            hi = min(finish_dt, iv_end)
            if hi > lo:
                total_mins += int((hi - lo).total_seconds() // 60)
        d += timedelta(days=1)
    return round(total_mins / float(MINUTES_PER_DAY), 2)


def build_mspdi_exceptions(
    start_date: date,
    end_date: date,
    cfg: dict[str, Any] | None = None,
) -> list[dict[str, Any]]:
    """Genera `<Exception>` MSPDI estrictamente disjuntas, ordenadas y solo en L-V.

    Evita la trampa clásica de MS Project: una excepción `<Type>1</Type>` (Diaria)
    multiesemana con `<DayWorking>1</DayWorking>` para jornada de verano convertiría
    sábados y domingos en laborables y colisionaría con festivos (ej. 15 ago / 25 jul).
    """
    norm = normalize_calendario_config(cfg)
    scan_start = date(start_date.year, 1, 1)
    scan_end = max(end_date + timedelta(days=30), date(end_date.year, 12, 31))
    years = range(scan_start.year, scan_end.year + 1)
    hmap = resolve_holidays_for_years(norm, years)
    summer_mode = norm["jornada_verano"]

    if summer_mode == "intensiva_7h":
        summer_label = "Jornada intensiva verano (08:00-15:00)"
        summer_times = [("08:00:00", "15:00:00")]
    elif summer_mode == "continua_8h":
        summer_label = "Jornada continua verano (08:00-16:00)"
        summer_times = [("08:00:00", "16:00:00")]
    else:
        summer_label = ""
        summer_times = []

    exceptions: list[dict[str, Any]] = []
    run_start: date | None = None
    run_end: date | None = None

    def _flush_summer_run() -> None:
        nonlocal run_start, run_end
        if run_start is not None and run_end is not None:
            exceptions.append(
                {
                    "from_date": run_start.isoformat(),
                    "to_date": run_end.isoformat(),
                    "name": summer_label,
                    "day_working": 1,
                    "working_times": list(summer_times),
                }
            )
            run_start = None
            run_end = None

    cur = scan_start
    while cur <= scan_end:
        is_weekend = cur.weekday() >= 5
        if is_weekend:
            _flush_summer_run()
            cur += timedelta(days=1)
            continue

        if cur in hmap:
            _flush_summer_run()
            exceptions.append(
                {
                    "from_date": cur.isoformat(),
                    "to_date": cur.isoformat(),
                    "name": hmap[cur],
                    "day_working": 0,
                    "working_times": [],
                }
            )
        elif summer_times and _is_in_summer_window(cur, summer_mode):
            if run_start is None:
                run_start = cur
                run_end = cur
            else:
                run_end = cur
        else:
            _flush_summer_run()
        cur += timedelta(days=1)

    _flush_summer_run()
    exceptions.sort(key=lambda item: (item["from_date"], item["to_date"]))
    return exceptions


def calendar_display_name(cfg: dict[str, Any] | None) -> str:
    """Nombre descriptivo corto del calendario para `<Calendar><Name>` en MSPDI."""
    norm = normalize_calendario_config(cfg)
    if (
        norm["perfil"] == "estandar_sin_festivos"
        and norm["jornada_verano"] == "ninguna"
        and not norm["incluir_puentes_convenio"]
        and not norm["festivos_extra"]
    ):
        return "Estándar Obra 8h"
    base_name = CALENDAR_PROFILES[norm["perfil"]]["nombre"]
    return f"Obra - {base_name}"[:95]


def is_custom_calendar(cfg: dict[str, Any] | None) -> bool:
    """Indica si el calendario difiere del estándar sin festivos ni jornada de verano."""
    norm = normalize_calendario_config(cfg)
    return bool(
        norm["perfil"] != "estandar_sin_festivos"
        or norm["jornada_verano"] != "ninguna"
        or norm["incluir_puentes_convenio"]
        or norm["festivos_extra"]
    )


def summarize_calendar_window(
    cfg: dict[str, Any] | None,
    *,
    fecha_inicio: str = "2027-01-11",
    duracion_red_dias: float = 0.0,
) -> dict[str, Any]:
    """Resume el impacto real del calendario sobre el plazo desde `fecha_inicio`."""
    norm = normalize_calendario_config(cfg)
    try:
        d0 = date.fromisoformat(str(fecha_inicio)[:10])
    except ValueError:
        d0 = date(2027, 1, 11)

    est_years = max(4, int(max(0.0, float(duracion_red_dias)) / 180.0) + 4)
    hmap = resolve_holidays_for_years(norm, range(d0.year, d0.year + est_years))
    start_dt = next_workday_start(datetime.combine(d0, time(8, 0)), norm, hmap)
    total_mins = max(0, int(round(max(0.0, float(duracion_red_dias)) * MINUTES_PER_DAY)))
    finish_dt = advance_work_minutes(start_dt, total_mins, norm, hmap)

    if finish_dt.year + 1 not in {d.year for d in hmap}:
        hmap.update(resolve_holidays_for_years(norm, range(d0.year, finish_dt.year + 3)))

    festivos_en_plazo: list[dict[str, str]] = [
        {"fecha": d.isoformat(), "nombre": name}
        for d, name in sorted(hmap.items())
        if start_dt.date() <= d <= finish_dt.date() and d.weekday() < 5
    ]
    festivos_fechas: list[str] = [
        d.isoformat()
        for d in sorted(hmap.keys())
        if start_dt.year <= d.year <= finish_dt.year + 1 and d.weekday() < 5
    ]
    dias_naturales = max(0, (finish_dt.date() - start_dt.date()).days + (1 if total_mins > 0 else 0))
    prof_meta = CALENDAR_PROFILES[norm["perfil"]]

    return {
        "config": norm,
        "personalizado": is_custom_calendar(norm),
        "perfil_nombre": prof_meta["nombre"],
        "perfil_nombre_corto": prof_meta["nombre_corto"],
        "jornada_verano": norm["jornada_verano"],
        "fecha_inicio_laboral": start_dt.date().isoformat(),
        "fecha_fin_estimada": finish_dt.date().isoformat(),
        "dias_laborables_red": round(max(0.0, float(duracion_red_dias)), 2),
        "dias_naturales": dias_naturales,
        "festivos_en_plazo_count": len(festivos_en_plazo),
        "festivos_en_plazo": festivos_en_plazo,
        "festivos_fechas": festivos_fechas,
    }
