param(
    [string]$PythonVersion = "3.12.8",
    [string]$OutputZip = "dist\MSProject_Gemini_Bridge_Portable.zip",
    [switch]$IncludeSampleExcel = $true
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

# Garantizar TLS 1.2 en Windows PowerShell 5.1
try {
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
} catch {
}

$RepoRoot = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
$DistDir = Join-Path $RepoRoot "dist"
$CacheDir = Join-Path $DistDir ".cache"
$StagingParent = Join-Path $DistDir "staging"
$StageRoot = Join-Path $StagingParent "MSProject_Gemini_Bridge"
$ResolvedZip = if ([System.IO.Path]::IsPathRooted($OutputZip)) {
    $OutputZip
} else {
    Join-Path $RepoRoot $OutputZip
}

Write-Host "================================================================" -ForegroundColor Cyan
Write-Host "  Empaquetador Portable Windows - MSProject_Gemini_Bridge" -ForegroundColor Cyan
Write-Host "  Python Embeddable: $PythonVersion" -ForegroundColor Cyan
Write-Host "================================================================" -ForegroundColor Cyan

New-Item -ItemType Directory -Force -Path $CacheDir | Out-Null
$ZipParent = Split-Path -Parent $ResolvedZip
if ($ZipParent) {
    New-Item -ItemType Directory -Force -Path $ZipParent | Out-Null
}

if (Test-Path $StageRoot) {
    Write-Host "[1/6] Limpiando carpeta temporal de staging..."
    Remove-Item -Path $StageRoot -Recurse -Force
}
New-Item -ItemType Directory -Force -Path $StageRoot | Out-Null

Write-Host "[2/6] Copiando codigo fuente, documentacion y lanzadores (sin .env ni .venv)..."
$SrcDest = Join-Path $StageRoot "src\msproject_mcp"
New-Item -ItemType Directory -Force -Path $SrcDest | Out-Null
Get-ChildItem -Path (Join-Path $RepoRoot "src\msproject_mcp") -Recurse -File | Where-Object {
    $_.FullName -notmatch "\\__pycache__\\" -and $_.Extension -ne ".pyc"
} | ForEach-Object {
    $Rel = $_.FullName.Substring((Join-Path $RepoRoot "src\msproject_mcp").Length).TrimStart("\")
    $DestFile = Join-Path $SrcDest $Rel
    $DestDir = Split-Path -Parent $DestFile
    if (-not (Test-Path $DestDir)) {
        New-Item -ItemType Directory -Force -Path $DestDir | Out-Null
    }
    Copy-Item -Path $_.FullName -Destination $DestFile -Force
}

$DocsSrc = Join-Path $RepoRoot "docs"
if (Test-Path $DocsSrc) {
    Copy-Item -Path $DocsSrc -Destination (Join-Path $StageRoot "docs") -Recurse -Force
}

$RootFiles = @(
    "README.md",
    "pyproject.toml",
    ".env.example",
    "Iniciar_Chat_MSProject.bat",
    "Crear_Acceso_Directo_Escritorio.bat",
    "Instalar_Equipo.bat",
    "Actualizar_Equipo.bat"
)
foreach ($FileName in $RootFiles) {
    $SrcPath = Join-Path $RepoRoot $FileName
    if (Test-Path $SrcPath) {
        Copy-Item -Path $SrcPath -Destination (Join-Path $StageRoot $FileName) -Force
    }
}

# Crear estructura de datos limpia (nunca copiar .bc3 ni PROP-*.json privados)
$DataRoot = Join-Path $StageRoot "data"
New-Item -ItemType Directory -Force -Path (Join-Path $DataRoot "bc3_imports") | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $DataRoot "excel_imports") | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $DataRoot "propuestas") | Out-Null
if ($IncludeSampleExcel) {
    $SampleXlsm = Join-Path $RepoRoot "data\216_2023.CON_PRESUPUESTO_ConCostesIndirectos_v2.xlsm"
    if (Test-Path $SampleXlsm) {
        Copy-Item -Path $SampleXlsm -Destination (Join-Path $DataRoot "216_2023.CON_PRESUPUESTO_ConCostesIndirectos_v2.xlsm") -Force
    }
}

Write-Host "[3/6] Descargando y extrayendo Python Embeddable $PythonVersion (win-amd64)..."
$EmbedZipName = "python-$PythonVersion-embed-amd64.zip"
$EmbedZipPath = Join-Path $CacheDir $EmbedZipName
if (-not (Test-Path $EmbedZipPath)) {
    $EmbedUrl = "https://www.python.org/ftp/python/$PythonVersion/$EmbedZipName"
    Write-Host "  Descargando $EmbedUrl ..."
    Invoke-WebRequest -Uri $EmbedUrl -OutFile $EmbedZipPath -UseBasicParsing
} else {
    Write-Host "  Usando cache local: $EmbedZipPath"
}

$EmbedDir = Join-Path $StageRoot "python_embed"
New-Item -ItemType Directory -Force -Path $EmbedDir | Out-Null
Expand-Archive -Path $EmbedZipPath -DestinationPath $EmbedDir -Force

# Configurar python*._pth en ASCII sin BOM (critico para Python embeddable)
$PthFile = Get-ChildItem -Path $EmbedDir -Filter "python*._pth" | Select-Object -First 1
if (-not $PthFile) {
    throw "No se encontro el archivo python*._pth dentro de $EmbedDir"
}
$StdlibZip = Get-ChildItem -Path $EmbedDir -Filter "python*.zip" | Select-Object -First 1
if (-not $StdlibZip) {
    throw "No se encontro el archivo stdlib python*.zip dentro de $EmbedDir"
}
$PthLines = @(
    $StdlibZip.Name,
    ".",
    "Lib\site-packages",
    "Lib\site-packages\win32",
    "Lib\site-packages\win32\lib",
    "Lib\site-packages\Pythonwin",
    "..\src",
    "..",
    "import site"
)
[System.IO.File]::WriteAllLines($PthFile.FullName, $PthLines, [System.Text.Encoding]::ASCII)
Write-Host "  Configurado $($PthFile.Name) en ASCII sin BOM."

Write-Host "[4/6] Instalando dependencias en python_embed (sin modificar el sistema)..."
$GetPipPath = Join-Path $CacheDir "get-pip.py"
if (-not (Test-Path $GetPipPath)) {
    Invoke-WebRequest -Uri "https://bootstrap.pypa.io/get-pip.py" -OutFile $GetPipPath -UseBasicParsing
}
$EmbedPython = Join-Path $EmbedDir "python.exe"
& $EmbedPython $GetPipPath --no-warn-script-location
if ($LASTEXITCODE -ne 0) {
    throw "Fallo ejecutando get-pip.py (codigo $LASTEXITCODE)."
}

$RuntimePackages = @(
    "mcp[cli]>=1.8.0,<2.0.0",
    "pywin32>=306",
    "formualizer>=0.1.0",
    "google-genai>=1.0.0",
    "pydantic>=2.7.0"
)
& $EmbedPython -m pip install --no-cache-dir --no-warn-script-location @RuntimePackages
if ($LASTEXITCODE -ne 0) {
    throw "Fallo instalando dependencias con pip (codigo $LASTEXITCODE)."
}

# Compatibilidad COM pywin32 sin registro de Administrador: copiar DLLs junto a python.exe
$Pywin32SysDir = Join-Path $EmbedDir "Lib\site-packages\pywin32_system32"
if (Test-Path $Pywin32SysDir) {
    Get-ChildItem -Path $Pywin32SysDir -Filter "*.dll" | ForEach-Object {
        Copy-Item -Path $_.FullName -Destination (Join-Path $EmbedDir $_.Name) -Force
    }
    Write-Host "  DLLs COM de pywin32 copiadas junto a python.exe."
}

# Limpiar residuos de instalacion y rutas absolutas no relocalizables
$SitePackages = Join-Path $EmbedDir "Lib\site-packages"
foreach ($Pattern in @("pip", "pip-*.dist-info", "setuptools", "setuptools-*.dist-info", "wheel", "wheel-*.dist-info", "_distutils_hack")) {
    Get-ChildItem -Path $SitePackages -Filter $Pattern -Force -ErrorAction SilentlyContinue | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue
}
$ScriptsDir = Join-Path $EmbedDir "Scripts"
if (Test-Path $ScriptsDir) {
    Remove-Item -Path $ScriptsDir -Recurse -Force -ErrorAction SilentlyContinue
}
Get-ChildItem -Path $StageRoot -Recurse -Directory -Filter "__pycache__" -ErrorAction SilentlyContinue | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue

Write-Host "[5/6] Ejecutando smoke test de relocalizacion y seguridad..."
if (Test-Path (Join-Path $StageRoot ".env")) {
    throw "ERROR DE SEGURIDAD: se detecto un archivo .env dentro del paquete portable."
}
$SmokeOut = & $EmbedPython -c "import msproject_mcp.server, msproject_mcp.inspector, win32com.client, pythoncom, pywintypes, formualizer, google.genai; print('PORTABLE_BUNDLE_OK')"
if ($LASTEXITCODE -ne 0 -or ($SmokeOut -notmatch "PORTABLE_BUNDLE_OK")) {
    throw "El smoke test del paquete portable fallo: $SmokeOut"
}
Write-Host "  Smoke test OK: PORTABLE_BUNDLE_OK" -ForegroundColor Green

Write-Host "[6/6] Comprimiendo paquete final en $ResolvedZip ..."
if (Test-Path $ResolvedZip) {
    Remove-Item -Path $ResolvedZip -Force
}
Compress-Archive -Path $StageRoot -DestinationPath $ResolvedZip -Force
$SizeMb = [Math]::Round(((Get-Item $ResolvedZip).Length / 1MB), 1)

Write-Host ""
Write-Host "================================================================" -ForegroundColor Green
Write-Host "  [LISTO] Paquete portable generado correctamente:" -ForegroundColor Green
Write-Host "  Archivo: $ResolvedZip" -ForegroundColor Green
Write-Host "  Tamano:  $SizeMb MB" -ForegroundColor Green
Write-Host "================================================================" -ForegroundColor Green
Write-Host "Instrucciones para tu equipo: descomprimir en C:\Herramientas\ y abrir Iniciar_Chat_MSProject.bat"
