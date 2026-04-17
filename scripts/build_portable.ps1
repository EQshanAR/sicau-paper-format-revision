$ErrorActionPreference = "Stop"

$root = Split-Path -Parent $PSScriptRoot
Set-Location $root
$spec = Join-Path $root "ThesisFormatter.spec"

if (-not (Test-Path ".venv")) {
  python -m venv .venv
}

. .\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -e .
python -m pip install pyinstaller

python -m PyInstaller `
  --noconfirm `
  --clean `
  $spec

Write-Host "Portable build is available under dist\ThesisFormatter"
