$ErrorActionPreference = "Stop"

$root = Split-Path -Parent $PSScriptRoot
Set-Location $root

$portableDist = Join-Path $root "dist\ThesisFormatter"
$portableExe = Join-Path $portableDist "ThesisFormatter.exe"
$issPath = Join-Path $root "installer\ThesisFormatter.iss"
$innoCandidates = @(
  "C:\Program Files (x86)\Inno Setup 6\ISCC.exe",
  "C:\Program Files\Inno Setup 6\ISCC.exe"
)

if (-not (Test-Path $portableExe)) {
  throw "Portable build is missing. Run scripts\build_portable.ps1 first so dist\ThesisFormatter\ThesisFormatter.exe exists."
}

if (-not (Test-Path $issPath)) {
  throw "Installer script is missing: $issPath"
}

$iscc = $innoCandidates | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $iscc) {
  throw "Inno Setup 6 is not installed. Install ISCC.exe under Program Files and rerun this script."
}

& $iscc $issPath

Write-Host "Installer build is available under output\installer"
