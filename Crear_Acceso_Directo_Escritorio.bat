@echo off
setlocal
cd /d "%~dp0"
chcp 65001 >nul

set "APP_DIR=%~dp0"
if "%APP_DIR:~-1%"=="\" set "APP_DIR=%APP_DIR:~0,-1%"
set "TARGET=%APP_DIR%\Iniciar_Chat_MSProject.bat"

if not exist "%TARGET%" (
    echo [ERROR] No se encontro "%TARGET%".
    if /I not "%~1"=="--silent" pause
    exit /b 1
)

powershell -NoProfile -ExecutionPolicy Bypass -Command "$ws = New-Object -ComObject WScript.Shell; $desk = [Environment]::GetFolderPath('Desktop'); $lnkPath = Join-Path $desk 'MSProject Gemini Bridge.lnk'; $s = $ws.CreateShortcut($lnkPath); $s.TargetPath = '%TARGET%'; $s.WorkingDirectory = '%APP_DIR%'; $s.IconLocation = 'shell32.dll,21'; $s.Description = 'MSProject_Gemini_Bridge - Planificacion y Control BC3 / MS Project'; $s.Save(); Write-Host ('[OK] Acceso directo creado en: ' + $lnkPath)"

if errorlevel 1 (
    echo [AVISO] No se pudo crear el acceso directo en el Escritorio.
    if /I not "%~1"=="--silent" pause
    exit /b 1
)

if /I not "%~1"=="--silent" pause
exit /b 0
