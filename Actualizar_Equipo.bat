@echo off
setlocal
cd /d "%~dp0"
chcp 65001 >nul

echo ================================================================
echo   MSProject_Gemini_Bridge - Actualizador para Equipo (Windows)
echo ================================================================
echo.

if exist "python_embed\python.exe" (
    echo [INFO] Esta instalacion usa el paquete portable (python_embed\).
    echo Para actualizar, descomprime la nueva version del .zip encima de esta carpeta
    echo conservando tu archivo .env y la carpeta data\propuestas\.
    echo.
    pause
    exit /b 0
)

if exist ".git" (
    where git >nul 2>&1
    if not errorlevel 1 (
        echo [1/2] Descargando ultimos cambios desde origin/main...
        git pull --ff-only origin main
        if errorlevel 1 (
            echo.
            echo [AVISO] git pull no pudo completarse automaticamente.
            echo Puede haber cambios locales pendientes o falta de conexion.
            pause
            exit /b 1
        )
    ) else (
        echo [AVISO] Carpeta .git detectada, pero git no esta en el PATH.
    )
) else (
    echo [INFO] No se detecto repositorio .git (instalacion desde .zip).
    echo Para actualizar el codigo fuente, descomprime la nueva version conservando .env y data\propuestas\.
)

if exist ".venv\Scripts\pip.exe" (
    echo [2/2] Sincronizando dependencias y comandos en .venv...
    ".venv\Scripts\pip.exe" install -e .
    if errorlevel 1 (
        echo [ERROR] Fallo la sincronizacion de dependencias.
        pause
        exit /b 1
    )
) else (
    echo [AVISO] No existe .venv\Scripts\pip.exe. Ejecuta Instalar_Equipo.bat primero.
    pause
    exit /b 1
)

echo.
echo [OK] Actualizacion completada. Ya puedes abrir MSProject_Gemini_Bridge.
echo.
pause
exit /b 0
