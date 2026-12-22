DWG + PDF Renamer: installer (optional)
=======================================

Most people do not need an installer: the portable zip in the latest release
runs without one. These steps are for building an installer yourself.

First build the app, from the project root:
  pip install -r requirements-build.txt
  powershell -ExecutionPolicy Bypass -File scripts\build_exe.ps1
Result: Portable\DWG+PDFRenamer.exe


Option A: installer in one .exe file
------------------------------------
1. Install Inno Setup 6 (free): https://jrsoftware.org/isdl.php
2. Open installer\DWG+PDFRenamer.iss in Inno Setup and press F9 (Compile),
   or run compile_installer.bat from the project root.
3. Result: Output\DWG+PDFRenamer-Setup.exe


Option B: Start menu shortcut, without Inno Setup
-------------------------------------------------
  powershell -ExecutionPolicy Bypass -File installer\install_local.ps1
This copies the app to %LOCALAPPDATA%\Programs\DWG+PDFRenamer and adds a
Start menu shortcut.


Note: the publisher name in the file properties is not a digital signature.
Signing needs a code-signing certificate and SignTool.
