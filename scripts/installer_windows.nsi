; Instalador grafico NSIS en espanol para MSProject_Gemini_Bridge (Windows x64)
; Instalacion por usuario en %LOCALAPPDATA%\MSProject_Gemini_Bridge (sin permisos de Administrador)

Unicode True

!ifndef APP_VERSION
  !define APP_VERSION "0.1.0"
!endif
!ifndef GIT_COMMIT
  !define GIT_COMMIT "local"
!endif
!ifndef STAGE_DIR
  !define STAGE_DIR "..\dist\staging\MSProject_Gemini_Bridge"
!endif
!ifndef OUTPUT_EXE
  !define OUTPUT_EXE "..\dist\Instalar_MSProject_Gemini_Bridge_v${APP_VERSION}_Setup.exe"
!endif

!define APP_NAME "MSProject Gemini Bridge"
!define APP_FOLDER "MSProject_Gemini_Bridge"
!define APP_PUBLISHER "TBC Draft Project"
!define APP_REG_KEY "Software\MSProject_Gemini_Bridge"
!define APP_UNINST_KEY "Software\Microsoft\Windows\CurrentVersion\Uninstall\MSProject_Gemini_Bridge"
!define APP_LAUNCHER "Iniciar_Chat_MSProject.bat"

Name "${APP_NAME} v${APP_VERSION}"
OutFile "${OUTPUT_EXE}"
InstallDir "$LOCALAPPDATA\${APP_FOLDER}"
InstallDirRegKey HKCU "${APP_REG_KEY}" "InstallDir"
RequestExecutionLevel user
SetCompressor /SOLID lzma
ShowInstDetails show
ShowUnInstDetails show
BrandingText "${APP_NAME} v${APP_VERSION} (${GIT_COMMIT})"

!include "MUI2.nsh"
!include "FileFunc.nsh"

!define MUI_ABORTWARNING
!define MUI_WELCOMEPAGE_TITLE "Bienvenido al instalador de ${APP_NAME}"
!define MUI_WELCOMEPAGE_TEXT "Este asistente instalara ${APP_NAME} v${APP_VERSION} (commit ${GIT_COMMIT}) en tu equipo Windows.$\r$\n$\r$\nIncluye todo lo necesario sin requerir Python, Git ni permisos de Administrador:$\r$\n  - Python 3.12 embebido (x64) con pywin32 COM para Microsoft Project$\r$\n  - Motor presupuestario Excel/formualizer (BC3 y Presto Mediciones)$\r$\n  - Exportador nativo XML MSPDI (.xml), Mini-Gantt CPM y Curva S$\r$\n  - Chat multi-LLM (Gemini, OpenAI/ChatGPT, Claude y Ollama) y 26 herramientas MCP$\r$\n$\r$\nSi ya tienes una version previa, se conservaran tu archivo .env y las carpetas data\propuestas\ y data\bancos_empresa\.$\r$\n$\r$\nHaz clic en Siguiente para continuar."

!define MUI_FINISHPAGE_RUN
!define MUI_FINISHPAGE_RUN_TEXT "Abrir ${APP_NAME} ahora"
!define MUI_FINISHPAGE_RUN_FUNCTION LaunchApp
!define MUI_FINISHPAGE_SHOWREADME "$INSTDIR\LEEME_INSTALACION.txt"
!define MUI_FINISHPAGE_SHOWREADME_TEXT "Ver guia rapida (LEEME_INSTALACION.txt)"
!define MUI_FINISHPAGE_NOREBOOTSUPPORT

!insertmacro MUI_PAGE_WELCOME
!insertmacro MUI_PAGE_DIRECTORY
!insertmacro MUI_PAGE_INSTFILES
!insertmacro MUI_PAGE_FINISH

!insertmacro MUI_UNPAGE_CONFIRM
!insertmacro MUI_UNPAGE_INSTFILES

!insertmacro MUI_LANGUAGE "Spanish"

Function LaunchApp
  SetOutPath "$INSTDIR"
  ExecShell "open" "$INSTDIR\${APP_LAUNCHER}"
FunctionEnd

Section "Instalacion principal" SecMain
  SectionIn RO

  ; Limpiar solo runtime y codigo fuente previos para actualizar sin tocar .env ni data\propuestas
  IfFileExists "$INSTDIR\python_embed\*.*" 0 +2
    RMDir /r "$INSTDIR\python_embed"
  IfFileExists "$INSTDIR\src\msproject_mcp\*.*" 0 +2
    RMDir /r "$INSTDIR\src\msproject_mcp"

  SetOutPath "$INSTDIR"
  File /r "${STAGE_DIR}\*.*"

  CreateDirectory "$INSTDIR\data\bc3_imports"
  CreateDirectory "$INSTDIR\data\excel_imports"
  CreateDirectory "$INSTDIR\data\propuestas"
  CreateDirectory "$INSTDIR\data\bancos_empresa"

  ; Accesos directos en Escritorio y Menu Inicio
  SetOutPath "$INSTDIR"
  CreateShortcut "$DESKTOP\${APP_NAME}.lnk" "$INSTDIR\${APP_LAUNCHER}" "" "$SYSDIR\shell32.dll" 21

  CreateDirectory "$SMPROGRAMS\${APP_NAME}"
  CreateShortcut "$SMPROGRAMS\${APP_NAME}\${APP_NAME}.lnk" "$INSTDIR\${APP_LAUNCHER}" "" "$SYSDIR\shell32.dll" 21
  IfFileExists "$INSTDIR\docs\MANUAL_TECNICO_USUARIO.pdf" 0 +2
    CreateShortcut "$SMPROGRAMS\${APP_NAME}\Manual Tecnico (PDF).lnk" "$INSTDIR\docs\MANUAL_TECNICO_USUARIO.pdf"
  CreateShortcut "$SMPROGRAMS\${APP_NAME}\Desinstalar.lnk" "$INSTDIR\Desinstalar.exe"

  ; Desinstalador y registro HKCU (Aplicaciones y caracteristicas)
  WriteUninstaller "$INSTDIR\Desinstalar.exe"
  WriteRegStr HKCU "${APP_REG_KEY}" "InstallDir" "$INSTDIR"
  WriteRegStr HKCU "${APP_REG_KEY}" "Version" "${APP_VERSION}"
  WriteRegStr HKCU "${APP_REG_KEY}" "Commit" "${GIT_COMMIT}"

  WriteRegStr HKCU "${APP_UNINST_KEY}" "DisplayName" "${APP_NAME}"
  WriteRegStr HKCU "${APP_UNINST_KEY}" "DisplayVersion" "${APP_VERSION}"
  WriteRegStr HKCU "${APP_UNINST_KEY}" "Publisher" "${APP_PUBLISHER}"
  WriteRegStr HKCU "${APP_UNINST_KEY}" "InstallLocation" "$INSTDIR"
  WriteRegStr HKCU "${APP_UNINST_KEY}" "UninstallString" '"$INSTDIR\Desinstalar.exe"'
  WriteRegStr HKCU "${APP_UNINST_KEY}" "DisplayIcon" "$SYSDIR\shell32.dll,21"
  WriteRegDWORD HKCU "${APP_UNINST_KEY}" "NoModify" 1
  WriteRegDWORD HKCU "${APP_UNINST_KEY}" "NoRepair" 1

  ${GetSize} "$INSTDIR" "/S=0K" $0 $1 $2
  IntFmt $0 "0x%08X" $0
  WriteRegDWORD HKCU "${APP_UNINST_KEY}" "EstimatedSize" "$0"
SectionEnd

Section "Uninstall"
  Delete "$DESKTOP\${APP_NAME}.lnk"
  RMDir /r "$SMPROGRAMS\${APP_NAME}"

  RMDir /r "$INSTDIR\python_embed"
  RMDir /r "$INSTDIR\src"
  RMDir /r "$INSTDIR\docs"
  Delete "$INSTDIR\data\216_2023.CON_PRESUPUESTO_ConCostesIndirectos_v2.xlsm"

  Delete "$INSTDIR\Iniciar_Chat_MSProject.bat"
  Delete "$INSTDIR\Crear_Acceso_Directo_Escritorio.bat"
  Delete "$INSTDIR\Instalar_Equipo.bat"
  Delete "$INSTDIR\Actualizar_Equipo.bat"
  Delete "$INSTDIR\README.md"
  Delete "$INSTDIR\pyproject.toml"
  Delete "$INSTDIR\.env.example"
  Delete "$INSTDIR\LEEME_INSTALACION.txt"
  Delete "$INSTDIR\BUILD_INFO.json"
  Delete "$INSTDIR\Desinstalar.exe"

  ; Preservar .env, data\propuestas, data\bancos_empresa, data\bc3_imports y data\excel_imports si contienen datos del usuario
  RMDir "$INSTDIR\data\bc3_imports"
  RMDir "$INSTDIR\data\excel_imports"
  RMDir "$INSTDIR\data\propuestas"
  RMDir "$INSTDIR\data\bancos_empresa"
  RMDir "$INSTDIR\data"
  RMDir "$INSTDIR"

  DeleteRegKey HKCU "${APP_UNINST_KEY}"
  DeleteRegKey HKCU "${APP_REG_KEY}"
SectionEnd
