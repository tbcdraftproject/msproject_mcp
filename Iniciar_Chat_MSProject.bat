@echo off
setlocal
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
    echo [ERROR] No se encontro el entorno virtual .venv\Scripts\python.exe
    echo Ejecuta primero en PowerShell:
    echo   python -m venv .venv
    echo   .\.venv\Scripts\pip.exe install -e .
    pause
    exit /b 1
)

echo Iniciando ventana de Chat e Inspector MSProject_Gemini_Bridge...
".venv\Scripts\python.exe" -m msproject_mcp.inspector
if errorlevel 1 (
    echo.
    echo [ERROR] La aplicacion termino con codigo de error %errorlevel%.
    pause
)
