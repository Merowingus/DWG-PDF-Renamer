@echo off
cd /d "%~dp0"
if exist "DWG+PDFRenamer.exe" (
  start "" "%~dp0DWG+PDFRenamer.exe"
  exit /b 0
)
echo Installing dependencies...
pip install -r "%~dp0requirements.txt" >nul 2>&1
echo Starting DWG + PDF Renamer...
python "%~dp0rename_drawings.py"
pause
