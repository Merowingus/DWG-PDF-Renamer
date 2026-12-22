@echo off
cd /d "%~dp0"
if not exist "Portable\DWG+PDFRenamer.exe" (
  echo First build the app: powershell -ExecutionPolicy Bypass -File scripts\build_exe.ps1
  pause
  exit /b 1
)
set "ISCC="
if exist "%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe" set "ISCC=%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe"
if exist "%ProgramFiles%\Inno Setup 6\ISCC.exe" set "ISCC=%ProgramFiles%\Inno Setup 6\ISCC.exe"
if "%ISCC%"=="" (
  echo Inno Setup 6 not found. Install from: https://jrsoftware.org/isdl.php
  echo Then open installer\DWG+PDFRenamer.iss and press F9 to compile.
  pause
  exit /b 1
)
echo Compiling installer with: %ISCC%
"%ISCC%" "%~dp0installer\DWG+PDFRenamer.iss"
if errorlevel 1 (
  echo Compile failed.
  pause
  exit /b 1
)
echo.
echo Done. Installer: %~dp0Output\DWG+PDFRenamer-Setup.exe
explorer /select,"%~dp0Output\DWG+PDFRenamer-Setup.exe"
pause
