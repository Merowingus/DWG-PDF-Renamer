DWG + PDF Renamer — установщик
================================

1) Соберите exe из корня репозитория:
   pip install -r requirements-build.txt
   powershell -ExecutionPolicy Bypass -File scripts\build_exe.ps1

2) Установщик Windows — один файл для пользователя:
   Откройте DWG+PDFRenamer.iss в Inno Setup и скомпилируйте.
   Результат: только Output\DWG+PDFRenamer-Setup.exe (самодостаточный установщик).

3) Без Inno Setup — только ярлык в меню «Пуск»:
   powershell -ExecutionPolicy Bypass -File installer\install_local.ps1

Publisher: Merowingus (installer / exe properties). Extra info: ℹ in the app header.

Icon designed by juicy_fish

Note: "Version info" in Explorer (Details) is not a cryptographic signature.
Authenticode signing requires a purchased certificate and SignTool (optional Inno [Setup] SignTool).
