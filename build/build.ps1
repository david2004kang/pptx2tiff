# Build pptx2tiff.exe (PyInstaller) and MSI installer (cx_Freeze)
# Usage: .\build\build.ps1

$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $PSScriptRoot
Set-Location $Root

Write-Host "==> Embed icon into Python" -ForegroundColor Cyan
uv run python build/embed_icon.py

Write-Host "==> Install build dependencies" -ForegroundColor Cyan
uv sync --extra build

Write-Host "==> PyInstaller (onedir, portable)" -ForegroundColor Cyan
if (Test-Path dist\pptx2tiff) { Remove-Item -Recurse -Force dist\pptx2tiff }
if (Test-Path build\pyinstaller) { Remove-Item -Recurse -Force build\pyinstaller }
uv run pyinstaller build/pptx2tiff.spec --noconfirm --distpath dist --workpath build/pyinstaller

$AppDir = Join-Path $Root "dist\pptx2tiff"
if (-not (Test-Path (Join-Path $AppDir "pptx2tiff.exe"))) {
    throw "PyInstaller output not found: $AppDir\pptx2tiff.exe"
}
Write-Host "Built portable: $AppDir\pptx2tiff.exe" -ForegroundColor Green

Write-Host "==> cx_Freeze MSI installer" -ForegroundColor Cyan
if (Test-Path build\exe.win-amd64-3.12) { Remove-Item -Recurse -Force build\exe.win-amd64-3.12 }
if (Test-Path build\bdist.win-amd64) { Remove-Item -Recurse -Force build\bdist.win-amd64 }
if (Test-Path dist\pptx2tiff-0.1.0-win64.msi) { Remove-Item -Force dist\pptx2tiff-0.1.0-win64.msi }
uv run python build/cx_setup.py bdist_msi 2>&1 | Select-Object -Last 5

$Msi = Join-Path $Root "dist\pptx2tiff-0.1.0-win64.msi"
if (-not (Test-Path $Msi)) {
    throw "MSI not found: $Msi"
}
Write-Host "Built MSI: $Msi" -ForegroundColor Green

Write-Host "`nDone." -ForegroundColor Cyan
Write-Host "  Portable: dist\pptx2tiff\pptx2tiff.exe"
Write-Host "  Installer: dist\pptx2tiff-0.1.0-win64.msi"
