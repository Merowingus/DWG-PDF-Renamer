# Installs DWG+PDFRenamer without Python: copies Portable\DWG+PDFRenamer.exe and adds Start Menu shortcut.
# Run after: scripts\build_exe.ps1
# Usage: powershell -ExecutionPolicy Bypass -File installer\install_local.ps1

$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $PSScriptRoot
$ExeSrc = Join-Path $Root "Portable\DWG+PDFRenamer.exe"
if (-not (Test-Path $ExeSrc)) {
    Write-Error "Not found: $ExeSrc — run scripts\build_exe.ps1 first."
}

$InstallDir = Join-Path $env:LOCALAPPDATA "Programs\DWG+PDFRenamer"
New-Item -ItemType Directory -Force -Path $InstallDir | Out-Null
$ExeDst = Join-Path $InstallDir "DWG+PDFRenamer.exe"
Copy-Item $ExeSrc $ExeDst -Force

$Wsh = New-Object -ComObject WScript.Shell
$Programs = [Environment]::GetFolderPath("Programs")
$StartMenu = Join-Path $Programs "DWG + PDF Renamer.lnk"
$Sc = $Wsh.CreateShortcut($StartMenu)
$Sc.TargetPath = $ExeDst
$Sc.WorkingDirectory = $InstallDir
$Sc.IconLocation = "$ExeDst,0"
$Sc.Description = "DWG + PDF Renamer"
$Sc.Save()

Write-Host "Installed to: $InstallDir"
Write-Host "Start Menu: $StartMenu"
