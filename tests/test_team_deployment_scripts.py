"""Pruebas de integridad del kit de despliegue para equipo en Windows (.bat, .env.example y empaquetador portable)."""

from __future__ import annotations

from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parents[1]

DEPLOYMENT_FILES = [
    ".env.example",
    "Iniciar_Chat_MSProject.bat",
    "Instalar_Equipo.bat",
    "Actualizar_Equipo.bat",
    "Crear_Acceso_Directo_Escritorio.bat",
    "Generar_Paquete_Portable.bat",
    "scripts/empaquetar_portable_windows.ps1",
    "scripts/installer_windows.nsi",
    "scripts/build_windows_installer.py",
]


def test_deployment_files_exist_without_utf8_bom() -> None:
    for rel in DEPLOYMENT_FILES:
        path = REPO_ROOT / rel
        assert path.is_file(), f"Falta archivo de despliegue: {rel}"
        raw = path.read_bytes()
        assert not raw.startswith(b"\xef\xbb\xbf"), f"BOM UTF-8 no permitido en {rel}"
        if rel.endswith(".bat"):
            first_line = raw.decode("ascii").splitlines()[0]
            assert first_line == "@echo off", f"Primera línea inválida en {rel}: {first_line!r}"
            assert b"chcp 65001" in raw, f"Falta chcp 65001 en {rel}"


def test_env_example_documents_variables_without_secrets() -> None:
    text = (REPO_ROOT / ".env.example").read_text(encoding="utf-8")
    assert "GEMINI_API_KEY=" in text
    assert "GEMINI_MODEL=gemini-3.6-flash" in text
    assert "GEMINI_THINKING_LEVEL=low" in text
    assert "MSPROJECT_ALLOW_DISPATCH_FALLBACK=1" in text
    assert "AIza" not in text


def test_launcher_supports_portable_embed_and_venv() -> None:
    text = (REPO_ROOT / "Iniciar_Chat_MSProject.bat").read_text(encoding="ascii")
    assert r"python_embed\python.exe" in text
    assert r".venv\Scripts\python.exe" in text
    assert "Instalar_Equipo.bat" in text


def test_installer_and_updater_safety_checks() -> None:
    installer = (REPO_ROOT / "Instalar_Equipo.bat").read_text(encoding="ascii")
    assert "sys.version_info >= (3, 10)" in installer
    assert "Crear_Acceso_Directo_Escritorio.bat" in installer
    assert "python_embed" in installer

    updater = (REPO_ROOT / "Actualizar_Equipo.bat").read_text(encoding="ascii")
    assert "git pull --ff-only origin main" in updater
    assert "pip.exe" in updater

    shortcut = (REPO_ROOT / "Crear_Acceso_Directo_Escritorio.bat").read_text(encoding="ascii")
    assert "GetFolderPath('Desktop')" in shortcut


def test_portable_packager_script_guarantees_relocation_and_security() -> None:
    ps1 = (REPO_ROOT / "scripts" / "empaquetar_portable_windows.ps1").read_text(encoding="ascii")
    assert "[System.Text.Encoding]::ASCII" in ps1
    assert "python*._pth" in ps1
    assert "import site" in ps1
    assert "pywin32_system32" in ps1
    assert "PORTABLE_BUNDLE_OK" in ps1
    assert ".env" in ps1
    assert "Compress-Archive" in ps1

    gitignore = (REPO_ROOT / ".gitignore").read_text(encoding="utf-8")
    assert "python_embed/" in gitignore
    assert "!.env.example" in gitignore


def test_nsis_installer_and_builder_guarantees() -> None:
    nsi = (REPO_ROOT / "scripts" / "installer_windows.nsi").read_text(encoding="utf-8")
    assert "Unicode True" in nsi
    assert "RequestExecutionLevel user" in nsi
    assert '!insertmacro MUI_LANGUAGE "Spanish"' in nsi
    assert "MUI_FINISHPAGE_RUN_FUNCTION LaunchApp" in nsi
    assert "Desinstalar.exe" in nsi
    # Verifica que no borra recursivamente data\ (preserva .env y data\propuestas\)
    assert 'RMDir /r "$INSTDIR\\data"' not in nsi
    assert 'RMDir "$INSTDIR\\data"' in nsi

    builder = (REPO_ROOT / "scripts" / "build_windows_installer.py").read_text(encoding="utf-8")
    assert "_is_valid_pe" in builder
    assert "0x8664" in builder
    assert 'encode("ascii")' in builder
    assert "pywin32_system32" in builder
    assert "makensis" in builder
    assert "SHA256SUMS.txt" in builder
