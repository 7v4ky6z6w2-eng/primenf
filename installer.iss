; ============================================================
;  Installeur Windows de Prime Import (Inno Setup 6)
;  Genere automatiquement par build_exe.ps1 (ne pas lancer seul
;  avant d'avoir construit dist\PrimeImport).
;  Inno Setup (gratuit) : https://jrsoftware.org/isdl.php
; ============================================================

#ifndef MyAppVersion
  #define MyAppVersion "2.2.1"
#endif
#define MyAppName "Prime Import"
#define MyAppPublisher "Prime Office"
#define MyAppExeName "PrimeImport.exe"

[Setup]
; Identifiant unique de l'application : NE PAS CHANGER (sert aux mises a jour).
AppId={{8F3C2B1E-5D4A-4B7E-9C21-6A0F3E2D1B47}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppVerName={#MyAppName} {#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={autopf}\{#MyAppName}
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
DisableDirPage=auto
OutputDir=installeur
OutputBaseFilename=PrimeImport-Setup-{#MyAppVersion}
SetupIconFile=assets\app.ico
UninstallDisplayIcon={app}\{#MyAppExeName}
UninstallDisplayName={#MyAppName}
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
PrivilegesRequired=admin
CloseApplications=yes

[Languages]
Name: "french"; MessagesFile: "compiler:Languages\French.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"

[Files]
Source: "dist\PrimeImport\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"
Name: "{group}\Desinstaller {#MyAppName}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "{cm:LaunchProgram,{#MyAppName}}"; Flags: nowait postinstall skipifsilent
