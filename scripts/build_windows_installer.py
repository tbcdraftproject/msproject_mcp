"""Constructor multiplataforma del instalador ejecutable (.exe) y paquete portable (.zip) para Windows x64.

Descarga Python Embeddable oficial (win-amd64) y los wheels binarios exactos ya validados
por la suite de tests, configura ``python312._pth`` en ASCII sin BOM, copia los DLLs COM
de ``pywin32``, ejecuta verificaciones estrictas de cabeceras PE y privacidad, genera el
``.zip`` portable y compila el instalador grafico en espanol con NSIS (``makensis``).
"""

from __future__ import annotations

import argparse
import ast
import datetime as dt
import hashlib
import json
import re
import shutil
import struct
import subprocess
import sys
import urllib.request
import zipfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parents[1]

# Versiones validadas en la suite pytest para garantizar comportamiento determinista en Windows.
PINNED_RUNTIME_SPECS: tuple[str, ...] = (
    "mcp[cli]==1.30.0",
    "pywin32>=306",
    "formualizer==0.17.0",
    "google-genai==3.7.0",
    "pydantic==2.14.4",
    "starlette==1.10.0",
    "uvicorn==0.55.0",
)

ROOT_FILES: tuple[str, ...] = (
    "README.md",
    "pyproject.toml",
    ".env.example",
    "Iniciar_Chat_MSProject.bat",
    "Crear_Acceso_Directo_Escritorio.bat",
    "Instalar_Equipo.bat",
    "Actualizar_Equipo.bat",
)

SAMPLE_EXCEL_REL = Path("data") / "216_2023.CON_PRESUPUESTO_ConCostesIndirectos_v2.xlsm"

CRITICAL_RELATIVE_FILES: tuple[str, ...] = (
    "python_embed/python.exe",
    "python_embed/python312.dll",
    "python_embed/pywintypes312.dll",
    "python_embed/pythoncom312.dll",
    "python_embed/Lib/site-packages/win32com/client/__init__.py",
    "python_embed/Lib/site-packages/mcp/server/fastmcp/__init__.py",
    "python_embed/Lib/site-packages/google/genai/__init__.py",
    "python_embed/Lib/site-packages/starlette/__init__.py",
    "python_embed/Lib/site-packages/uvicorn/__init__.py",
    "python_embed/Lib/site-packages/dotenv/__init__.py",
    "src/msproject_mcp/server.py",
    "src/msproject_mcp/inspector.py",
    "src/msproject_mcp/mspdi_exporter.py",
    "src/msproject_mcp/mspdi_auditor.py",
    "src/msproject_mcp/work_calendar.py",
    "src/msproject_mcp/dashboard_exporter.py",
    "src/msproject_mcp/corporate_bank.py",
    "src/msproject_mcp/llm_providers.py",
    "src/msproject_mcp/risk_simulator.py",
    "docs/MANUAL_TECNICO_USUARIO.pdf",
)

CRITICAL_PACKAGES: tuple[str, ...] = (
    "formualizer",
    "pydantic_core",
    "cryptography",
)

ALLOWED_DATA_EXTENSIONS_NAME: str = SAMPLE_EXCEL_REL.name
DATA_SENSITIVE_EXTENSIONS: tuple[str, ...] = (".xlsx", ".xlsm", ".bc3", ".xml", ".mpp")


def _read_app_version() -> str:
    init_py = REPO_ROOT / "src" / "msproject_mcp" / "__init__.py"
    text = init_py.read_text(encoding="utf-8")
    match = re.search(r'^__version__\s*=\s*["\']([^"\']+)["\']', text, re.MULTILINE)
    return match.group(1) if match else "0.1.0"


def _read_git_commit() -> str:
    try:
        out = subprocess.check_output(
            ["git", "rev-parse", "--short", "HEAD"],
            cwd=REPO_ROOT,
            text=True,
            stderr=subprocess.DEVNULL,
        ).strip()
        return out or "local"
    except Exception:
        return "local"


def _is_valid_pe(path: Path, *, require_x64: bool) -> bool:
    """Valida cabecera PE de Windows (MZ + PE\\0\\0) y opcionalmente Machine == AMD64 (0x8664)."""
    try:
        data = path.read_bytes()
    except OSError:
        return False
    if len(data) < 0x44 or data[:2] != b"MZ":
        return False
    pe_offset = struct.unpack_from("<I", data, 0x3C)[0]
    if pe_offset + 6 > len(data):
        return False
    if data[pe_offset : pe_offset + 4] != b"PE\x00\x00":
        return False
    machine = struct.unpack_from("<H", data, pe_offset + 4)[0]
    if require_x64:
        return machine == 0x8664
    return machine in (0x014C, 0x8664, 0xAA64)


def _sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _download_file(url: str, dest: Path) -> None:
    dest.parent.mkdir(parents=True, exist_ok=True)
    req = urllib.request.Request(url, headers={"User-Agent": "msproject-mcp-builder/1.0"})
    with urllib.request.urlopen(req, timeout=120) as resp, dest.open("wb") as fh:
        shutil.copyfileobj(resp, fh)


def _build_readme_txt(version: str, commit: str, python_version: str) -> str:
    lines = [
        "======================================================================",
        f"  MSProject Gemini Bridge v{version} (commit {commit}) - Guia Rapida",
        "======================================================================",
        "",
        "QUE INCLUYE ESTE PAQUETE",
        f"  - Python {python_version} embebido (Windows x64), sin instalar nada en el sistema.",
        "  - pywin32 (COM) con DLLs locales para controlar Microsoft Project Desktop.",
        "  - Motor Excel/formualizer (BC3 y Presto 'Presupuesto y Mediciones').",
        "  - Exportador nativo XML MSPDI (.xml), Mini-Gantt CPM y Curva S.",
        "  - Cliente multi-LLM (Gemini, OpenAI/ChatGPT, Claude, Ollama) + 26 herramientas MCP + Manual PDF.",
        "",
        "PRIMER ARRANQUE",
        "  1. Si usaste el instalador (.exe), abre 'MSProject Gemini Bridge' desde",
        "     el Escritorio o el Menu Inicio.",
        "     Si usaste el .zip portable, descomprimelo en C:\\Herramientas\\ y haz",
        "     doble clic en Iniciar_Chat_MSProject.bat.",
        "  2. La primera vez, pulsa el boton 'Clave API' en la cabecera y configura",
        "     tu proveedor (Gemini, OpenAI/ChatGPT, Anthropic/Claude u Ollama local).",
        "  3. Pulsa 'Diagnostico' para comprobar MS Project COM, IA y Excel.",
        "  4. Si usas Microsoft Project Desktop, abrelo antes de volcar tareas.",
        "     (Tambien puedes descargar archivos .xml MSPDI sin abrir MS Project.)",
        "",
        "AVISO DE WINDOWS SMARTSCREEN",
        "  Este instalador interno no tiene firma digital comercial. Si Windows",
        "  muestra 'Windows protegio su PC', pulsa 'Mas informacion' y luego",
        "  'Ejecutar de todas formas'.",
        "",
        "ACTUALIZACION SIN PERDER TUS DATOS",
        "  - Con el instalador (.exe): ejecutalo sobre la misma carpeta.",
        "    Se actualizan python_embed\\ y src\\msproject_mcp\\ sin tocar tu archivo",
        "    .env ni las carpetas data\\propuestas\\ y data\\bc3_imports\\.",
        "  - Con el .zip portable: descomprime encima conservando .env y data\\.",
        "",
        "INTEGRACION OPCIONAL CON CLAUDE DESKTOP (claude_desktop_config.json)",
        "  {",
        '    "mcpServers": {',
        '      "msproject-bridge": {',
        '        "command": "RUTA_INSTALACION\\\\python_embed\\\\python.exe",',
        '        "args": ["-m", "msproject_mcp.server"]',
        "      }",
        "    }",
        "  }",
        "",
        "DOCUMENTACION",
        "  - Manual Tecnico PDF: docs\\MANUAL_TECNICO_USUARIO.pdf",
        "  - Guia README:        README.md",
        "",
    ]
    return "\r\n".join(lines)


def _copy_clean_sources(stage_root: Path) -> None:
    src_origin = REPO_ROOT / "src" / "msproject_mcp"
    src_dest = stage_root / "src" / "msproject_mcp"
    src_dest.mkdir(parents=True, exist_ok=True)
    for item in src_origin.rglob("*"):
        if "__pycache__" in item.parts or item.suffix == ".pyc":
            continue
        rel = item.relative_to(src_origin)
        target = src_dest / rel
        if item.is_dir():
            target.mkdir(parents=True, exist_ok=True)
        elif item.is_file():
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(item, target)

    docs_origin = REPO_ROOT / "docs"
    if docs_origin.is_dir():
        shutil.copytree(docs_origin, stage_root / "docs", dirs_exist_ok=True)

    for rel_name in ROOT_FILES:
        origin = REPO_ROOT / rel_name
        if origin.is_file():
            shutil.copy2(origin, stage_root / rel_name)

    data_root = stage_root / "data"
    (data_root / "bc3_imports").mkdir(parents=True, exist_ok=True)
    (data_root / "excel_imports").mkdir(parents=True, exist_ok=True)
    (data_root / "propuestas").mkdir(parents=True, exist_ok=True)
    (data_root / "bancos_empresa").mkdir(parents=True, exist_ok=True)
    sample_xlsm = REPO_ROOT / SAMPLE_EXCEL_REL
    if sample_xlsm.is_file():
        shutil.copy2(sample_xlsm, data_root / sample_xlsm.name)


def _setup_embedded_python(
    stage_root: Path,
    cache_dir: Path,
    python_version: str,
) -> list[str]:
    embed_zip_name = f"python-{python_version}-embed-amd64.zip"
    embed_zip = cache_dir / embed_zip_name
    if not embed_zip.is_file():
        url = f"https://www.python.org/ftp/python/{python_version}/{embed_zip_name}"
        print(f"  Descargando {url} ...")
        _download_file(url, embed_zip)
    else:
        print(f"  Usando cache local: {embed_zip}")

    embed_dir = stage_root / "python_embed"
    embed_dir.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(embed_zip, "r") as zf:
        zf.extractall(embed_dir)

    pth_files = sorted(embed_dir.glob("python*._pth"))
    stdlib_zips = sorted(embed_dir.glob("python*.zip"))
    if not pth_files or not stdlib_zips:
        raise RuntimeError("No se encontro python*._pth o stdlib python*.zip tras extraer Python Embeddable.")

    pth_path = pth_files[0]
    stdlib_name = stdlib_zips[0].name
    pth_lines = [
        stdlib_name,
        ".",
        r"Lib\site-packages",
        r"Lib\site-packages\win32",
        r"Lib\site-packages\win32\lib",
        r"Lib\site-packages\Pythonwin",
        r"..\src",
        "..",
        "import site",
    ]
    pth_path.write_bytes(("\r\n".join(pth_lines) + "\r\n").encode("ascii"))
    print(f"  Configurado {pth_path.name} en ASCII sin BOM (CRLF).")

    site_packages = embed_dir / "Lib" / "site-packages"
    site_packages.mkdir(parents=True, exist_ok=True)

    pip_cmd = [
        sys.executable,
        "-m",
        "pip",
        "install",
        "--disable-pip-version-check",
        "--no-cache-dir",
        "--no-compile",
        "--target",
        str(site_packages),
        "--platform",
        "win_amd64",
        "--python-version",
        "3.12",
        "--implementation",
        "cp",
        "--abi",
        "cp312",
        "--only-binary=:all:",
        "--upgrade",
        *PINNED_RUNTIME_SPECS,
    ]
    print("  Instalando wheels win_amd64 (cp312) en python_embed/Lib/site-packages ...")
    subprocess.run(pip_cmd, check=True)

    # Copiar DLLs COM de pywin32 junto a python.exe y en site-packages/win32
    pywin32_sys = site_packages / "pywin32_system32"
    copied_dlls: list[str] = []
    if pywin32_sys.is_dir():
        win32_dir = site_packages / "win32"
        win32_dir.mkdir(parents=True, exist_ok=True)
        for dll in sorted(pywin32_sys.glob("*.dll")):
            shutil.copy2(dll, embed_dir / dll.name)
            shutil.copy2(dll, win32_dir / dll.name)
            copied_dlls.append(dll.name)
        print(f"  DLLs COM copiadas: {', '.join(copied_dlls)}")

    # Limpiar scripts con shebang Unix y caches Python
    for bad_dir in (site_packages / "bin", site_packages / "Scripts"):
        if bad_dir.is_dir():
            shutil.rmtree(bad_dir)
    for pycache in list(stage_root.rglob("__pycache__")):
        if pycache.is_dir():
            shutil.rmtree(pycache)
    for pyc in list(stage_root.rglob("*.pyc")):
        pyc.unlink(missing_ok=True)

    installed_dists: list[str] = []
    for dist_info in sorted(site_packages.glob("*.dist-info")):
        meta = dist_info / "METADATA"
        if meta.is_file():
            name = ""
            ver = ""
            for line in meta.read_text(encoding="utf-8", errors="ignore").splitlines():
                if line.startswith("Name: ") and not name:
                    name = line[6:].strip()
                elif line.startswith("Version: ") and not ver:
                    ver = line[9:].strip()
                if name and ver:
                    break
            if name and ver:
                installed_dists.append(f"{name}=={ver}")
    return installed_dists


def _verify_stage_bundle(stage_root: Path) -> None:
    print("  Verificando privacidad, binarios PE win_amd64, .pth y AST ...")
    errors: list[str] = []

    for item in stage_root.rglob("*"):
        low_name = item.name.lower()
        if item.is_file() and low_name == ".env":
            errors.append(f"Archivo prohibido .env detectado: {item}")
        if item.is_file() and low_name.startswith("prop-") and low_name.endswith(".json"):
            errors.append(f"Propuesta privada detectada: {item}")
        if (
            item.is_file()
            and "python_embed" not in item.parts
            and item.suffix.lower() in DATA_SENSITIVE_EXTENSIONS
            and item.name != ALLOWED_DATA_EXTENSIONS_NAME
        ):
            errors.append(f"Archivo de proyecto no autorizado detectado: {item.relative_to(stage_root)}")

    embed_dir = stage_root / "python_embed"
    so_files = list(embed_dir.rglob("*.so")) + list(embed_dir.rglob("*.so.*"))
    if so_files:
        errors.append(f"Se encontraron binarios Linux (.so) en python_embed: {so_files[:5]}")

    for rel in CRITICAL_RELATIVE_FILES:
        if not (stage_root / rel).is_file():
            errors.append(f"Falta archivo critico: {rel}")

    site_packages = embed_dir / "Lib" / "site-packages"
    for pkg in CRITICAL_PACKAGES:
        if not (site_packages / pkg).exists():
            errors.append(f"Falta paquete critico en site-packages: {pkg}")

    # Validar PE 64-bit en ejecutables/DLLs clave y en todos los .pyd
    pe_targets = [
        embed_dir / "python.exe",
        embed_dir / "python312.dll",
        embed_dir / "pywintypes312.dll",
        embed_dir / "pythoncom312.dll",
    ] + sorted(site_packages.rglob("*.pyd"))
    for bin_path in pe_targets:
        if bin_path.is_file() and not _is_valid_pe(bin_path, require_x64=True):
            errors.append(f"Binario PE x64 invalido: {bin_path.relative_to(stage_root)}")

    pth_files = sorted(embed_dir.glob("python*._pth"))
    if not pth_files:
        errors.append("Falta python*._pth en python_embed.")
    else:
        raw_pth = pth_files[0].read_bytes()
        if raw_pth.startswith(b"\xef\xbb\xbf"):
            errors.append(f"{pth_files[0].name} contiene BOM UTF-8.")
        try:
            pth_text = raw_pth.decode("ascii")
        except UnicodeDecodeError as exc:
            errors.append(f"{pth_files[0].name} no es ASCII puro: {exc}")
        else:
            for req in (r"..\src", "import site", r"Lib\site-packages"):
                if req not in pth_text:
                    errors.append(f"Falta '{req}' en {pth_files[0].name}.")

    src_dir = stage_root / "src" / "msproject_mcp"
    for py_file in sorted(src_dir.rglob("*.py")):
        try:
            ast.parse(py_file.read_text(encoding="utf-8"), filename=str(py_file), feature_version=(3, 12))
        except SyntaxError as exc:
            errors.append(f"Error de sintaxis en {py_file.relative_to(stage_root)}: {exc}")

    if errors:
        detail = "\n  - ".join(errors)
        raise RuntimeError(f"La verificacion del bundle fallo:\n  - {detail}")

    print(
        f"  OK: 0 archivos privados, 0 .so, {len(pe_targets)} binarios PE x64 verificados, "
        f".pth ASCII sin BOM, AST 3.12 OK."
    )


def _create_portable_zip(stage_root: Path, zip_path: Path) -> None:
    if zip_path.exists():
        zip_path.unlink()
    zip_path.parent.mkdir(parents=True, exist_ok=True)
    parent = stage_root.parent
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
        for file_path in sorted(stage_root.rglob("*")):
            if file_path.is_file():
                arcname = file_path.relative_to(parent).as_posix()
                zf.write(file_path, arcname=arcname)
    with zipfile.ZipFile(zip_path, "r") as zf:
        bad = zf.testzip()
        if bad is not None:
            raise RuntimeError(f"ZIP corrupto detectado en entrada: {bad}")


def _compile_nsis_installer(
    stage_root: Path,
    exe_path: Path,
    version: str,
    commit: str,
) -> None:
    nsi_script = REPO_ROOT / "scripts" / "installer_windows.nsi"
    if not nsi_script.is_file():
        raise FileNotFoundError(f"No existe el script NSIS: {nsi_script}")
    makensis = shutil.which("makensis")
    if not makensis:
        raise RuntimeError("No se encontro 'makensis' en el PATH. Instala NSIS o usa --skip-exe.")
    if exe_path.exists():
        exe_path.unlink()
    exe_path.parent.mkdir(parents=True, exist_ok=True)

    cmd = [
        makensis,
        "-V2",
        f"-DAPP_VERSION={version}",
        f"-DGIT_COMMIT={commit}",
        f"-DSTAGE_DIR={stage_root}",
        f"-DOUTPUT_EXE={exe_path}",
        str(nsi_script),
    ]
    print(f"  Compilando instalador NSIS: {exe_path.name} ...")
    subprocess.run(cmd, check=True)
    if not exe_path.is_file() or not _is_valid_pe(exe_path, require_x64=False):
        raise RuntimeError(f"El instalador generado no tiene cabecera PE valida: {exe_path}")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Genera instalador .exe y .zip portable Windows x64.")
    parser.add_argument("--python-version", default="3.12.8", help="Version de Python Embeddable win-amd64.")
    parser.add_argument("--dist-dir", default="dist", help="Directorio de salida (relativo al repo o absoluto).")
    parser.add_argument("--copy-to", default="", help="Directorio adicional donde copiar .exe, .zip y SHA256SUMS.txt.")
    parser.add_argument("--skip-exe", action="store_true", help="Genera solo el .zip portable sin invocar makensis.")
    args = parser.parse_args(argv)

    version = _read_app_version()
    commit = _read_git_commit()
    dist_dir = Path(args.dist_dir)
    if not dist_dir.is_absolute():
        dist_dir = REPO_ROOT / dist_dir
    cache_dir = dist_dir / ".cache"
    stage_root = dist_dir / "staging" / "MSProject_Gemini_Bridge"

    print("================================================================")
    print(f"  MSProject_Gemini_Bridge v{version} (commit {commit})")
    print(f"  Constructor Windows x64 (Python {args.python_version} embeddable)")
    print("================================================================")

    print("[1/6] Preparando staging limpio...")
    if stage_root.exists():
        shutil.rmtree(stage_root)
    stage_root.mkdir(parents=True, exist_ok=True)
    cache_dir.mkdir(parents=True, exist_ok=True)
    _copy_clean_sources(stage_root)

    print("[2/6] Descargando Python Embeddable e instalando wheels win_amd64...")
    installed_dists = _setup_embedded_python(stage_root, cache_dir, args.python_version)

    print("[3/6] Escribiendo LEEME_INSTALACION.txt y BUILD_INFO.json...")
    (stage_root / "LEEME_INSTALACION.txt").write_bytes(
        _build_readme_txt(version, commit, args.python_version).encode("utf-8")
    )
    build_info = {
        "app_name": "MSProject Gemini Bridge",
        "version": version,
        "git_commit": commit,
        "built_at_utc": dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "python_embed_version": args.python_version,
        "platform": "win_amd64",
        "installed_packages": installed_dists,
    }
    (stage_root / "BUILD_INFO.json").write_text(
        json.dumps(build_info, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )

    print("[4/6] Verificando integridad del staging...")
    _verify_stage_bundle(stage_root)

    zip_path = dist_dir / f"MSProject_Gemini_Bridge_v{version}_Portable_Windows.zip"
    exe_path = dist_dir / f"Instalar_MSProject_Gemini_Bridge_v{version}_Setup.exe"

    print(f"[5/6] Empaquetando ZIP portable: {zip_path.name} ...")
    _create_portable_zip(stage_root, zip_path)
    artifacts: list[Path] = [zip_path]

    if not args.skip_exe:
        _compile_nsis_installer(stage_root, exe_path, version, commit)
        artifacts.insert(0, exe_path)
    else:
        print("  (--skip-exe activo: omitiendo compilacion .exe)")

    print("[6/6] Calculando SHA256SUMS.txt...")
    sums_lines: list[str] = []
    for art in artifacts:
        sha = _sha256_file(art)
        size_mb = art.stat().st_size / (1024 * 1024)
        sums_lines.append(f"{sha}  {art.name}")
        print(f"  {art.name}  ({size_mb:.1f} MB)  sha256={sha}")
    sums_path = dist_dir / "SHA256SUMS.txt"
    sums_path.write_text("\n".join(sums_lines) + "\n", encoding="utf-8")

    if args.copy_to:
        dest_dir = Path(args.copy_to)
        dest_dir.mkdir(parents=True, exist_ok=True)
        for art in (*artifacts, sums_path):
            shutil.copy2(art, dest_dir / art.name)
        print(f"  Copiados {len(artifacts) + 1} archivo(s) a {dest_dir}")

    print("LISTO.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
