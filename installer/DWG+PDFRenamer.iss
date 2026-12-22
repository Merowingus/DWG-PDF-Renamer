; Inno Setup 6 — compile after: scripts\build_exe.ps1 (produces Portable\DWG+PDFRenamer.exe)
; Result: ONE self-contained installer — Output\DWG+PDFRenamer-Setup.exe
; "Version info" below = Properties -> Details in Explorer (not cryptographic Authenticode).
; Real digital signature needs a code-signing certificate + SignTool (optional [Setup] SignTool).
; Download: https://jrsoftware.org/isdl.php

#define MyAppName "DWG + PDF Renamer"
#define MyAppVersion "1.0.0"
#define MyAppPublisher "Merowingus"
#define MyAppExeName "DWG+PDFRenamer.exe"

[Setup]
AppId={{A7E2F9B1-4C3D-5E6F-8091-2B3C4D5E6F70}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
AppCopyright=Copyright (C) Merowingus. Icon designed by juicy_fish.
VersionInfoVersion=1.0.0.0
VersionInfoCompany={#MyAppPublisher}
VersionInfoDescription=DWG + PDF Renamer — installer
VersionInfoCopyright=Copyright (C) Merowingus. Icon designed by juicy_fish.
VersionInfoProductName={#MyAppName}
VersionInfoProductVersion=1.0.0.0
VersionInfoOriginalFileName=DWG+PDFRenamer-Setup.exe
DefaultDirName={autopf}\{#MyAppName}
DefaultGroupName={#MyAppName}
OutputDir=..\Output
OutputBaseFilename=DWG+PDFRenamer-Setup
SetupIconFile=..\assets\app_icon.ico
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
PrivilegesRequired=lowest
UninstallDisplayIcon={app}\{#MyAppExeName}
ArchitecturesInstallIn64BitMode=x64
InfoBeforeFile=InfoBeforeInstall.txt

[Languages]
Name: "en"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"; Flags: unchecked

[Files]
Source: "..\Portable\{#MyAppExeName}"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\README.md"; DestDir: "{app}"; Flags: ignoreversion isreadme skipifsourcedoesntexist

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; IconFilename: "{app}\{#MyAppExeName}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon; IconFilename: "{app}\{#MyAppExeName}"

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "{cm:LaunchProgram,{#StringChange(MyAppName, '&', '&&')}}"; Flags: nowait postinstall skipifsilent
