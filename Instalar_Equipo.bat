@echo off
setlocal
cd /d "%~dp0"
chcp 65001 >nul

echo ================================================================
echo   MSProject_Gemini_Bridge - Instalador para Equipo (Windows)
echo ================================================================
echo.

if exist "python_embed\python.exe" (
    echo [INFO] Paquete portable detectado (python_embed\python.exe).
    echo No es necesario instalar Python ni dependencias.
    call "%~dp0Crear_Acceso_Directo_Escritorio.bat" --silent
    echo.
    echo Iniciando la aplicacion...
    call "%~dp0Iniciar_Chat_MSProject.bat"
    exit /b %errorlevel%
)

set "PY_CMD="
for %%C in ("py -3.12" "py -3.11" "py -3.10" "py -3" "python") do (
    if not defined PY_CMD (
        %%~C -c "import sys; sys.exit(0 if sys.version_info >= (3, 10) else 1)" >nul 2>&1
        if not errorlevel 1 (
            set "PY_CMD=%%~C"
        )
    )
)

if not defined PY_CMD (
    echo [ERROR] No se encontro Python 3.10 o superior en este PC.
    echo.
    echo Opciones:
    echo   1. Instala Python 3.12 desde https://www.python.org/downloads/windows/
    echo      (marca la casilla "Add python.exe to PATH" durante la instalacion)
    echo      y vuelve a hacer doble clic en Instalar_Equipo.bat.
    echo   2. Si TI no permite instalar Python, solicita al responsable el paquete
    echo      portable generado con Generar_Paquete_Portable.bat.
    echo.
    pause
    exit /b 1
)

echo [OK] Python valido detectado: %PY_CMD%

if not exist ".venv\Scripts\python.exe" (
    echo [1/4] Creando entorno virtual local (.venv)...
    %PY_CMD% -m venv .venv
    if errorlevel 1 (
        echo [ERROR] No se pudo crear el entorno virtual .venv.
        pause
        exit /b 1
    )
) else (
    echo [1/4] Entorno virtual .venv existente reutilizado.
)

echo [2/4] Actualizando pip e instalando dependencias (puede tardar 1-2 minutos)...
".venv\Scripts\python.exe" -m pip install --upgrade pip >nul
".venv\Scripts\pip.exe" install -e .
if errorlevel 1 (
    echo [ERROR] Fallo la instalacion de dependencias. Revisa tu conexion o proxy corporativo.
    pause
    exit /b 1
)

echo [3/4] Verificando modulos principales...
".venv\Scripts\python.exe" -c "import msproject_mcp.inspector, msproject_mcp.server"
if errorlevel 1 (
    echo [ERROR] La verificacion de importacion fallo.
    pause
    exit /b 1
)

echo [4/4] Creando acceso directo en el Escritorio...
call "%~dp0Crear_Acceso_Directo_Escritorio.bat" --silent

echo.
echo [LISTO] Instalacion completada correctamente.
echo Recuerda configurar tu GEMINI_API_KEY la primera vez pulsando "Clave API" en la cabecera.
echo.
set "LAUNCH_NOW=S"
set /p "LAUNCH_NOW=Deseas abrir MSProject_Gemini_Bridge ahora? [S/n]: "
if /I not "%LAUNCH_NOW%"=="N" (
    call "%~dp0Iniciar_Chat_MSProject.bat"
)
exit /b 0
