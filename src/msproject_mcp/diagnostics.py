"""Diagnóstico pasivo del entorno Windows, COM de MS Project, Gemini y motores presupuestarios.

No lanza instancias ocultas de Microsoft Project (evita ``Dispatch`` en modo pasivo)
ni modifica archivos del usuario ni variables globales.
"""

from __future__ import annotations

import importlib
import importlib.metadata
import os
import sys
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from msproject_mcp.excel_engine import ExcelCalculationEngine
from msproject_mcp.project_adapter import (
    DesktopCOMAdapter,
    MSProjectAdapterError,
    NoActiveProjectError,
    _extract_hresult,
    _safe_getattr,
)

_REPO_ROOT = Path(__file__).resolve().parents[2]
_PRIVILEGE_TOKENS = (
    "-2146959355",
    "0x80080005",
    "co_e_server_exec_failure",
    "-2147024891",
    "0x80070005",
    "e_accessdenied",
)
_PRIVILEGE_HRESULTS = frozenset({-2146959355, -2147024891})


def _utc_now_iso() -> str:
    return datetime.now(timezone.utc).replace(microsecond=0).isoformat()


def _mask_key(raw: str | None) -> str | None:
    if not raw:
        return None
    clean = raw.strip()
    if not clean:
        return None
    if len(clean) <= 4:
        return "****"
    return f"****{clean[-4:]}"


def _read_excel_sheet_names(path: Path) -> list[str]:
    """Lee nombres de hojas desde ``xl/workbook.xml`` sin cargar todo el libro."""
    try:
        with zipfile.ZipFile(path, "r") as zf:
            if "xl/workbook.xml" not in zf.namelist():
                return []
            xml_bytes = zf.read("xl/workbook.xml")
        root = ET.fromstring(xml_bytes)
        names: list[str] = []
        for elem in root.iter():
            if elem.tag.endswith("}sheet") or elem.tag == "sheet":
                name = elem.attrib.get("name")
                if name:
                    names.append(name)
        return names
    except Exception:
        return []


def _format_hresult_hex(hresult: int | None) -> str | None:
    if hresult is None:
        return None
    return f"0x{hresult & 0xFFFFFFFF:08X}"


def _is_privilege_mismatch(exc: BaseException, hresult: int | None) -> bool:
    if hresult in _PRIVILEGE_HRESULTS:
        return True
    text_parts = [str(exc)]
    if exc.__cause__ is not None:
        text_parts.append(str(exc.__cause__))
    details = getattr(exc, "details", None)
    if isinstance(details, dict):
        text_parts.append(str(details))
    combined = " ".join(text_parts).lower()
    return any(tok in combined for tok in _PRIVILEGE_TOKENS)


def _extract_error_hresult(exc: BaseException) -> int | None:
    details = getattr(exc, "details", None)
    if isinstance(details, dict) and isinstance(details.get("hresult"), int):
        return int(details["hresult"])
    if isinstance(exc, Exception):
        direct = _extract_hresult(exc)
        if direct is not None:
            return direct
    if exc.__cause__ is not None and isinstance(exc.__cause__, Exception):
        return _extract_hresult(exc.__cause__)
    return None


def _count_collection(obj: Any) -> int:
    if obj is None:
        return 0
    count_attr = _safe_getattr(obj, "Count", None)
    if isinstance(count_attr, int) and count_attr >= 0:
        return count_attr
    try:
        return sum(1 for item in obj if item is not None)
    except Exception:
        return 0


def _check_msproject_com(
    env: dict[str, str],
    project_adapter: Any | None,
) -> dict[str, Any]:
    allow_dispatch = env.get("MSPROJECT_ALLOW_DISPATCH_FALLBACK", "1").strip().lower() not in (
        "0",
        "false",
        "no",
    )
    disable_com = env.get("MSPROJECT_DISABLE_COM", "").strip().lower() in (
        "1",
        "true",
        "yes",
    )

    def _classify_error(exc: BaseException) -> dict[str, Any]:
        hresult = _extract_error_hresult(exc)
        hr_hex = _format_hresult_hex(hresult)
        if isinstance(exc, NoActiveProjectError):
            return {
                "id": "msproject_com",
                "titulo": "Microsoft Project Desktop (COM)",
                "estado": "warn",
                "codigo": "no_active_project",
                "detalle": "Microsoft Project está abierto, pero no tiene ningún archivo .mpp activo.",
                "solucion": "Abre o crea un proyecto (.mpp) en Microsoft Project Desktop (Archivo → Nuevo o Abrir).",
                "datos": {
                    "platform": sys.platform,
                    "allow_dispatch_fallback": allow_dispatch,
                },
            }
        if _is_privilege_mismatch(exc, hresult):
            return {
                "id": "msproject_com",
                "titulo": "Microsoft Project Desktop (COM)",
                "estado": "error",
                "codigo": "com_privilege_mismatch",
                "detalle": (
                    f"Fallo COM por conflicto de privilegios ({hr_hex or hresult or '0x80080005'}): {exc}"
                ),
                "solucion": (
                    "Conflicto de privilegios en Windows (0x80080005): MS Project y "
                    "Iniciar_Chat_MSProject.bat se ejecutan con distinto nivel de Administrador. "
                    "Cierra ambos y ábrelos con el mismo usuario normal (sin 'Ejecutar como administrador')."
                ),
                "datos": {
                    "platform": sys.platform,
                    "hresult": hresult,
                    "hresult_hex": hr_hex,
                    "allow_dispatch_fallback": allow_dispatch,
                },
            }
        return {
            "id": "msproject_com",
            "titulo": "Microsoft Project Desktop (COM)",
            "estado": "warn",
            "codigo": "msproject_not_open",
            "detalle": f"No se detectó una instancia abierta de Microsoft Project: {exc}",
            "solucion": "Abre Microsoft Project Desktop con tu archivo .mpp antes de consultar o volcar tareas.",
            "datos": {
                "platform": sys.platform,
                "hresult": hresult,
                "hresult_hex": hr_hex,
                "allow_dispatch_fallback": allow_dispatch,
            },
        }

    # Caso 1: adaptador inyectado explícitamente (ej. tests o adaptador no-COM)
    use_injected = project_adapter is not None and (
        not isinstance(project_adapter, DesktopCOMAdapter)
        or project_adapter._com_loader is not None
    )
    if use_injected:
        try:
            if isinstance(project_adapter, DesktopCOMAdapter):
                _app, project, _err_cls = project_adapter._get_app_and_active_project()
                proj_name = str(_safe_getattr(project, "Name", "") or "Proyecto activo")
                full_name = str(_safe_getattr(project, "FullName", "") or "")
                try:
                    total_tasks = len(project_adapter.list_tasks(include_summary=True))
                except Exception:
                    total_tasks = _count_collection(_safe_getattr(project, "Tasks", None))
                total_resources = _count_collection(_safe_getattr(project, "Resources", None))
                return {
                    "id": "msproject_com",
                    "titulo": "Microsoft Project Desktop (COM)",
                    "estado": "ok",
                    "codigo": "active_project_ready",
                    "detalle": (
                        f"Conectado a '{proj_name}' ({total_tasks} tarea(s), "
                        f"{total_resources} recurso(s))."
                    ),
                    "solucion": None,
                    "datos": {
                        "platform": sys.platform,
                        "project_name": proj_name,
                        "full_name": full_name or None,
                        "total_tasks": total_tasks,
                        "total_resources": total_resources,
                        "allow_dispatch_fallback": allow_dispatch,
                        "adapter_type": type(project_adapter).__name__,
                    },
                }
            status = project_adapter.get_project_status()
            proj_name = str(getattr(status, "project_name", "Proyecto activo"))
            total_tasks = int(getattr(status, "total_tasks", 0))
            return {
                "id": "msproject_com",
                "titulo": "Microsoft Project Desktop (COM)",
                "estado": "ok",
                "codigo": "active_project_ready",
                "detalle": f"Conectado a '{proj_name}' ({total_tasks} tarea(s) operativas).",
                "solucion": None,
                "datos": {
                    "platform": sys.platform,
                    "project_name": proj_name,
                    "total_tasks": total_tasks,
                    "adapter_type": type(project_adapter).__name__,
                },
            }
        except (MSProjectAdapterError, Exception) as exc:
            return _classify_error(exc)

    # Caso 2: sondeo pasivo del entorno real (sin Dispatch)
    if disable_com:
        return {
            "id": "msproject_com",
            "titulo": "Microsoft Project Desktop (COM)",
            "estado": "warn",
            "codigo": "com_disabled",
            "detalle": "La conexión COM está deshabilitada mediante MSPROJECT_DISABLE_COM=1.",
            "solucion": (
                "Para conectar con Microsoft Project Desktop en Windows, elimina "
                "MSPROJECT_DISABLE_COM o ponla a 0 en tu entorno/.env y reinicia la aplicación."
            ),
            "datos": {
                "platform": sys.platform,
                "disabled_by_env": True,
                "allow_dispatch_fallback": allow_dispatch,
            },
        }

    try:
        DesktopCOMAdapter._import_pywin32()
    except MSProjectAdapterError as exc:
        if sys.platform == "win32":
            return {
                "id": "msproject_com",
                "titulo": "Microsoft Project Desktop (COM)",
                "estado": "error",
                "codigo": "pywin32_missing",
                "detalle": f"pywin32 no está instalado en el entorno virtual de Windows: {exc.message}",
                "solucion": (
                    "Instala pywin32 en tu entorno virtual ejecutando en PowerShell: "
                    ".\\.venv\\Scripts\\python.exe -m pip install pywin32"
                ),
                "datos": {
                    "platform": sys.platform,
                    "pywin32_available": False,
                },
            }
        return {
            "id": "msproject_com",
            "titulo": "Microsoft Project Desktop (COM)",
            "estado": "warn",
            "codigo": "non_windows_platform",
            "detalle": (
                f"Entorno actual '{sys.platform}' sin pywin32: la automatización COM "
                "local requiere Windows y Microsoft Project Desktop."
            ),
            "solucion": (
                "Ejecuta Iniciar_Chat_MSProject.bat en tu PC Windows con Microsoft Project "
                "abierto. La importación .bc3, las propuestas y la auditoría DCMA-14 sí funcionan aquí."
            ),
            "datos": {
                "platform": sys.platform,
                "pywin32_available": False,
            },
        }

    # pywin32 está disponible: sondear únicamente GetActiveObject (allow_dispatch_fallback=False)
    passive_adapter = DesktopCOMAdapter(allow_dispatch_fallback=False)
    try:
        _app, project, _err_cls = passive_adapter._get_app_and_active_project()
        proj_name = str(_safe_getattr(project, "Name", "") or "Proyecto activo")
        full_name = str(_safe_getattr(project, "FullName", "") or "")
        try:
            total_tasks = len(passive_adapter.list_tasks(include_summary=True))
        except Exception:
            total_tasks = _count_collection(_safe_getattr(project, "Tasks", None))
        total_resources = _count_collection(_safe_getattr(project, "Resources", None))
        return {
            "id": "msproject_com",
            "titulo": "Microsoft Project Desktop (COM)",
            "estado": "ok",
            "codigo": "active_project_ready",
            "detalle": (
                f"Conectado a '{proj_name}' ({total_tasks} tarea(s), "
                f"{total_resources} recurso(s))."
            ),
            "solucion": None,
            "datos": {
                "platform": sys.platform,
                "project_name": proj_name,
                "full_name": full_name or None,
                "total_tasks": total_tasks,
                "total_resources": total_resources,
                "allow_dispatch_fallback": allow_dispatch,
                "pywin32_available": True,
            },
        }
    except (MSProjectAdapterError, Exception) as exc:
        return _classify_error(exc)


def _check_gemini_api(env: dict[str, str], dotenv_file: Path) -> dict[str, Any]:
    raw_gemini = env.get("GEMINI_API_KEY", "").strip()
    raw_openai = env.get("OPENAI_API_KEY", "").strip()
    raw_anthropic = env.get("ANTHROPIC_API_KEY", "").strip()
    ollama_url = env.get("OLLAMA_BASE_URL", "").strip() or "http://127.0.0.1:11434/v1"
    ollama_model = env.get("OLLAMA_MODEL", "").strip()
    masked_gemini = _mask_key(raw_gemini)
    masked_openai = _mask_key(raw_openai)
    masked_anthropic = _mask_key(raw_anthropic)
    dotenv_exists = dotenv_file.is_file()
    model = env.get("LLM_DEFAULT_MODEL", "").strip() or env.get("GEMINI_MODEL", "gemini-3.6-flash").strip() or "gemini-3.6-flash"
    thinking = env.get("GEMINI_THINKING_LEVEL", "low").strip() or "low"

    providers_summary = {
        "gemini": {"has_api_key": bool(raw_gemini), "masked_key": masked_gemini},
        "openai": {"has_api_key": bool(raw_openai), "masked_key": masked_openai},
        "anthropic": {"has_api_key": bool(raw_anthropic), "masked_key": masked_anthropic},
        "ollama": {
            "configured_model": ollama_model or None,
            "base_url": ollama_url,
        },
    }

    configured_labels: list[str] = []
    if raw_gemini:
        configured_labels.append(f"Gemini ({masked_gemini})")
    if raw_openai:
        configured_labels.append(f"OpenAI ({masked_openai})")
    if raw_anthropic:
        configured_labels.append(f"Claude ({masked_anthropic})")
    if ollama_model:
        configured_labels.append(f"Ollama ({ollama_model})")

    has_any_cloud = bool(raw_gemini or raw_openai or raw_anthropic)
    primary_masked = masked_gemini or masked_openai or masked_anthropic

    if configured_labels:
        return {
            "id": "gemini_api",
            "titulo": "Proveedores IA (Gemini / OpenAI / Claude / Ollama) y .env",
            "estado": "ok",
            "codigo": "api_key_configured",
            "detalle": (
                f"Configurado(s): {', '.join(configured_labels)} | modelo={model} | "
                f"thinking={thinking} | .env={'presente' if dotenv_exists else 'solo en entorno'}"
            ),
            "solucion": None,
            "datos": {
                "has_api_key": has_any_cloud,
                "masked_key": primary_masked,
                "dotenv_path": str(dotenv_file),
                "dotenv_exists": dotenv_exists,
                "default_model": model,
                "thinking_level": thinking,
                "providers": providers_summary,
            },
        }
    return {
        "id": "gemini_api",
        "titulo": "Proveedores IA (Gemini / OpenAI / Claude / Ollama) y .env",
        "estado": "warn",
        "codigo": "api_key_missing",
        "detalle": (
            f"No hay GEMINI_API_KEY configurada (ni OPENAI_API_KEY / ANTHROPIC_API_KEY) | "
            f"modelo={model} | .env={'presente' if dotenv_exists else 'no creado'}"
        ),
        "solucion": (
            "Pulsa '🔑 Clave API' arriba para guardar tu clave de Gemini, OpenAI (ChatGPT) "
            "o Anthropic (Claude) en .env (o usa Ollama en local). Las herramientas deterministas "
            "y la auditoría DCMA-14 siguen funcionando sin clave."
        ),
        "datos": {
            "has_api_key": False,
            "masked_key": None,
            "dotenv_path": str(dotenv_file),
            "dotenv_exists": dotenv_exists,
            "default_model": model,
            "thinking_level": thinking,
            "providers": providers_summary,
        },
    }


def _check_excel_formualizer(env: dict[str, str]) -> dict[str, Any]:
    fz_available = False
    fz_version: str | None = None
    try:
        importlib.import_module("formualizer")
        fz_available = True
        try:
            fz_version = importlib.metadata.version("formualizer")
        except Exception:
            fz_version = None
    except Exception:
        fz_available = False

    excel_override = env.get("MSPROJECT_EXCEL_PATH") or None
    wb_path = ExcelCalculationEngine._resolve_workbook_path(excel_override)
    exists = wb_path.is_file()
    size_kb = round(wb_path.stat().st_size / 1024.0, 1) if exists else 0.0
    sheets = _read_excel_sheet_names(wb_path) if exists else []

    if not fz_available:
        return {
            "id": "excel_formualizer",
            "titulo": "Motor Excel (formualizer) y plantilla presupuestaria",
            "estado": "error",
            "codigo": "formualizer_missing",
            "detalle": "La librería 'formualizer' no está instalada en este entorno Python.",
            "solucion": "Ejecuta: .\\.venv\\Scripts\\python.exe -m pip install -e .",
            "datos": {
                "formualizer_available": False,
                "workbook_path": str(wb_path),
                "workbook_exists": exists,
            },
        }

    if exists:
        fz_lbl = f"formualizer {fz_version}" if fz_version else "formualizer OK"
        sheets_lbl = f"{len(sheets)} hoja(s)" if sheets else "hojas sin inspeccionar"
        return {
            "id": "excel_formualizer",
            "titulo": "Motor Excel (formualizer) y plantilla presupuestaria",
            "estado": "ok",
            "codigo": "excel_ready",
            "detalle": f"{fz_lbl} | '{wb_path.name}' ({size_kb} KB, {sheets_lbl}).",
            "solucion": None,
            "datos": {
                "formualizer_available": True,
                "formualizer_version": fz_version,
                "workbook_path": str(wb_path),
                "workbook_exists": True,
                "workbook_size_kb": size_kb,
                "sheets": sheets,
            },
        }

    return {
        "id": "excel_formualizer",
        "titulo": "Motor Excel (formualizer) y plantilla presupuestaria",
        "estado": "warn",
        "codigo": "excel_workbook_missing",
        "detalle": (
            f"formualizer disponible, pero no se encontró la plantilla Excel en: {wb_path}"
        ),
        "solucion": (
            "Puedes subir presupuestos .bc3 directamente desde la pestaña 'Propuesta BC3 → EE', "
            "o definir MSPROJECT_EXCEL_PATH apuntando a tu archivo .xlsx/.xlsm."
        ),
        "datos": {
            "formualizer_available": True,
            "formualizer_version": fz_version,
            "workbook_path": str(wb_path),
            "workbook_exists": False,
            "sheets": [],
        },
    }


def _check_bc3_and_proposals(
    env: dict[str, str],
    bc3_dir: Path,
    proposals_dir: Path,
) -> dict[str, Any]:
    raw_bc3 = env.get("MSPROJECT_BC3_PATH", "").strip().strip('"').strip("'")
    bc3_env_exists: bool | None = None
    if raw_bc3:
        bc3_env_exists = Path(raw_bc3).expanduser().is_file()

    bc3_imports_count = (
        sum(1 for p in bc3_dir.glob("*.bc3") if p.is_file()) if bc3_dir.is_dir() else 0
    )
    proposals_count = (
        sum(1 for p in proposals_dir.glob("PROP-*.json") if p.is_file())
        if proposals_dir.is_dir()
        else 0
    )

    if raw_bc3 and not bc3_env_exists:
        return {
            "id": "bc3_and_proposals",
            "titulo": "Presupuestos FIEBDC-3 (.bc3) y almacén de propuestas",
            "estado": "warn",
            "codigo": "bc3_env_missing",
            "detalle": (
                f"MSPROJECT_BC3_PATH apunta a un archivo inexistente ({raw_bc3}). "
                f"Importados: {bc3_imports_count} .bc3 | Propuestas: {proposals_count}."
            ),
            "solucion": (
                "Corrige o elimina MSPROJECT_BC3_PATH en .env, o sube tu .bc3 usando el botón "
                "'📂 Subir .bc3 / .zip' en la pestaña 'Propuesta BC3 → EE'."
            ),
            "datos": {
                "msproject_bc3_path": raw_bc3,
                "msproject_bc3_exists": False,
                "bc3_imports_dir": str(bc3_dir),
                "bc3_imports_count": bc3_imports_count,
                "proposals_dir": str(proposals_dir),
                "proposals_count": proposals_count,
            },
        }

    extra = f" | MSPROJECT_BC3_PATH OK ({Path(raw_bc3).name})" if raw_bc3 else ""
    return {
        "id": "bc3_and_proposals",
        "titulo": "Presupuestos FIEBDC-3 (.bc3) y almacén de propuestas",
        "estado": "ok",
        "codigo": "bc3_store_ready",
        "detalle": (
            f"{bc3_imports_count} archivo(s) .bc3 importado(s) | "
            f"{proposals_count} propuesta(s) guardada(s){extra}."
        ),
        "solucion": None,
        "datos": {
            "msproject_bc3_path": raw_bc3 or None,
            "msproject_bc3_exists": bc3_env_exists,
            "bc3_imports_dir": str(bc3_dir),
            "bc3_imports_count": bc3_imports_count,
            "proposals_dir": str(proposals_dir),
            "proposals_count": proposals_count,
        },
    }


def _check_python_runtime() -> dict[str, Any]:
    deps: dict[str, bool] = {}
    for mod in ("mcp", "google.genai", "formualizer", "starlette", "uvicorn", "win32com.client"):
        try:
            importlib.import_module(mod)
            deps[mod] = True
        except Exception:
            deps[mod] = False
    py_ver = f"{sys.version_info.major}.{sys.version_info.minor}.{sys.version_info.micro}"
    ok_list = [k for k, v in deps.items() if v]
    return {
        "id": "python_runtime",
        "titulo": "Entorno Python y librerías clave",
        "estado": "ok",
        "codigo": "runtime_ready",
        "detalle": f"Python {py_ver} ({sys.platform}) | módulos OK: {', '.join(ok_list)}",
        "solucion": None,
        "datos": {
            "python_version": py_ver,
            "platform": sys.platform,
            "executable": sys.executable,
            "dependencies": deps,
        },
    }


def collect_environment_diagnostics(
    *,
    server_env: dict[str, str] | None = None,
    dotenv_path: Path | None = None,
    bc3_upload_dir: Path | None = None,
    proposals_dir: Path | None = None,
    project_adapter: Any | None = None,
) -> dict[str, Any]:
    """Ejecuta comprobaciones pasivas del entorno sin abrir instancias de MS Project."""
    eff_env = dict(os.environ)
    if server_env:
        for k, v in server_env.items():
            if v is not None:
                eff_env[str(k)] = str(v)

    target_dotenv = dotenv_path or (_REPO_ROOT / ".env")
    target_bc3_dir = bc3_upload_dir or (_REPO_ROOT / "data" / "bc3_imports")
    target_proposals_dir = proposals_dir or (_REPO_ROOT / "data" / "propuestas")

    checks = [
        _check_msproject_com(eff_env, project_adapter),
        _check_gemini_api(eff_env, target_dotenv),
        _check_excel_formualizer(eff_env),
        _check_bc3_and_proposals(eff_env, target_bc3_dir, target_proposals_dir),
        _check_python_runtime(),
    ]

    states = {c["estado"] for c in checks}
    if "error" in states:
        estado_global = "error"
    elif "warn" in states:
        estado_global = "warn"
    else:
        estado_global = "ok"

    n_ok = sum(1 for c in checks if c["estado"] == "ok")
    n_warn = sum(1 for c in checks if c["estado"] == "warn")
    n_err = sum(1 for c in checks if c["estado"] == "error")
    resumen = (
        f"{n_ok}/{len(checks)} comprobaciones OK"
        + (f", {n_warn} aviso(s)" if n_warn else "")
        + (f", {n_err} error(es)" if n_err else "")
        + "."
    )

    return {
        "status": "ok",
        "estado_global": estado_global,
        "timestamp": _utc_now_iso(),
        "resumen": resumen,
        "plataforma": sys.platform,
        "python_version": f"{sys.version_info.major}.{sys.version_info.minor}.{sys.version_info.micro}",
        "checks": checks,
    }
