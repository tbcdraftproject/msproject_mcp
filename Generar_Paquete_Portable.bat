@echo off
setlocal
cd /d "%~dp0"
chcp 65001 >nul

echo ================================================================
echo   Generando paquete portable .zip para Windows (sin Python/Git)
echo ================================================================
echo.

powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\empaquetar_portable_windows.ps1" %*
if errorlevel 1 (
    echo.
    echo [ERROR] No se pudo generar el paquete portable (codigo %errorlevel%).
    pause
    exit /b %errorlevel%
)

echo.
pause
exit /b 0
