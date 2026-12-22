# Build standalone DWG+PDFRenamer.exe (requires Python, pip install -r requirements-build.txt)
# Builds into Portable\_staging first, then copies to Portable\ — avoids failure when the old exe is running.
$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $PSScriptRoot
Set-Location $Root

Write-Host "Generating icon..."
python (Join-Path $Root "scripts\create_icon.py")
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

$portableDir = Join-Path $Root "Portable"
$stagingDir = Join-Path $portableDir "_staging"
if (Test-Path $stagingDir) {
    Remove-Item $stagingDir -Recurse -Force
}
New-Item -ItemType Directory -Path $stagingDir -Force | Out-Null

Write-Host "Running PyInstaller (output -> Portable\_staging)..."
python -m PyInstaller `
  --noconfirm `
  --clean `
  --onefile `
  --windowed `
  --distpath $stagingDir `
  --name "DWG+PDFRenamer" `
  --icon (Join-Path $Root "assets\app_icon.ico") `
  --add-data "assets;assets" `
  --hidden-import "xlrd" `
  --version-file (Join-Path $Root "assets\file_version_info.txt") `
  (Join-Path $Root "rename_drawings.py")

if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

$built = Join-Path $stagingDir "DWG+PDFRenamer.exe"
$target = Join-Path $portableDir "DWG+PDFRenamer.exe"
if (-not (Test-Path $built)) {
    Write-Error "Expected exe not found: $built"
    exit 1
}

try {
    Copy-Item -LiteralPath $built -Destination $target -Force
}
catch {
    Write-Warning "Could not replace $target (close DWG+PDFRenamer if it is running)."
    Write-Host "Fresh exe left at: $built"
    Write-Host "After closing the app, copy that file over $target or run this script again."
    exit 1
}

Remove-Item $stagingDir -Recurse -Force

Write-Host "Built: $target"
Copy-Item (Join-Path $Root "DWG+PDFRenamer.bat") (Join-Path $portableDir "DWG+PDFRenamer.bat") -Force
Write-Host "Launcher copied to Portable\DWG+PDFRenamer.bat"
