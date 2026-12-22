@echo off
setlocal
cd /d "%~dp0"
chcp 65001 >nul

set "PY_EXE="
if exist "python_embed\python.exe" (
    set "PY_EXE=python_embed\python.exe"
) else if exist ".venv\Scripts\python.exe" (
    set "PY_EXE=.venv\Scripts\python.exe"
)

if "%PY_EXE%"=="" (
    echo [ERROR] No se encontro ni python_embed\python.exe ni .venv\Scripts\python.exe
    echo Haz doble clic en "Instalar_Equipo.bat" para configurar este puesto automaticamente.
    echo.
    pause
    exit /b 1
)

echo Iniciando ventana de Chat e Inspector MSProject_Gemini_Bridge...
echo Interprete: %PY_EXE%
"%PY_EXE%" -m msproject_mcp.inspector
if errorlevel 1 (
    echo.
    echo [ERROR] La aplicacion termino con codigo de error %errorlevel%.
    pause
    exit /b %errorlevel%
)
