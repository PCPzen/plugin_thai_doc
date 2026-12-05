# Thai Doc Studio v2.2 — One-Click Installer for Windows (Antigravity)
$ErrorActionPreference = "Stop"

$SourceDir = (Resolve-Path (Split-Path -Parent $MyInvocation.MyCommand.Path)).Path
$TargetRoot = Join-Path $env:USERPROFILE ".gemini\config\plugins"
$TargetDir = Join-Path $TargetRoot "thai-doc-studio"

Write-Host "=== Installing Thai Doc Studio v2.2 ===" -ForegroundColor Cyan
New-Item -ItemType Directory -Force -Path $TargetRoot | Out-Null

$SameDir = (Test-Path $TargetDir) -and ((Resolve-Path $TargetDir).Path.TrimEnd('\') -ieq $SourceDir.TrimEnd('\'))
if (-not $SameDir) {
    if (Test-Path $TargetDir) {
        Write-Host "Updating existing installation at $TargetDir ..." -ForegroundColor Yellow
        Remove-Item -Recurse -Force $TargetDir
    }
    Copy-Item -Path $SourceDir -Destination $TargetDir -Recurse -Force
    Get-ChildItem -Path $TargetDir -Include "__pycache__", ".venv" -Recurse -Directory -ErrorAction SilentlyContinue | Remove-Item -Recurse -Force
} else {
    Write-Host "Running directly inside target directory ($TargetDir) — skipping file copy." -ForegroundColor Yellow
}

# Locate real Python (avoid Microsoft Store WindowsApps stub)
$PythonExe = $null
$Candidates = @(
    (Join-Path $env:LOCALAPPDATA "Python\bin\python.exe"),
    (Get-Command python -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Source -ErrorAction SilentlyContinue),
    (Get-Command py -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Source -ErrorAction SilentlyContinue)
)
foreach ($c in $Candidates) {
    if ($c -and (Test-Path $c) -and ($c -notmatch "WindowsApps\\python")) {
        $PythonExe = $c
        break
    }
}
if (-not $PythonExe) {
    throw "Python 3.10+ not found. Please install Python from https://www.python.org/downloads/ and re-run."
}
Write-Host "Using Python: $PythonExe" -ForegroundColor Gray

# Install Python dependencies into plugin-local .venv for isolation & reliability
$VenvDir = Join-Path $TargetDir ".venv"
$VenvPython = Join-Path $VenvDir "Scripts\python.exe"
if (-not (Test-Path $VenvPython)) {
    Write-Host "`nCreating isolated virtual environment at $VenvDir ..." -ForegroundColor Cyan
    & $PythonExe -m venv $VenvDir
}

$ReqFile = Join-Path $TargetDir "requirements.txt"
Write-Host "`nInstalling Python dependencies..." -ForegroundColor Cyan
& $VenvPython -m pip install --upgrade -r $ReqFile

# Verify installation with thaikit doctor
Write-Host "`nRunning environment check (thaikit doctor)..." -ForegroundColor Cyan
$env:PYTHONPATH = Join-Path $TargetDir "skills\thai-doc-studio\scripts"
& $VenvPython -m thaikit doctor

Write-Host "`n[OK] Installed successfully at: $TargetDir" -ForegroundColor Green
Write-Host "Venv Python: $VenvPython" -ForegroundColor Green
Write-Host "Open Antigravity (or start a new turn) — 'Thai Doc Studio v2' will load automatically!" -ForegroundColor Green
