; ===========================================================
;  Script pentru Inno Setup -- creeaza un instalator real
;  (Setup.exe cu iconita, shortcut in Start Menu, dezinstalare).
;
;  ACESTA E PASUL OPTIONAL, "mai misto". Nu e obligatoriu --
;  BUILD_EXE.bat singur e suficient ca sa ai un program portabil.
;
;  Cum il folosesti:
;  1. Ruleaza mai intai BUILD_EXE.bat (creeaza COMPLETEAZA_AR.exe).
;  2. Descarca si instaleaza Inno Setup (gratuit):
;     https://jrsoftware.org/isdl.php
;  3. Deschide acest fisier (instalator.iss) cu Inno Setup
;     (dublu-click, sau "Open" din Inno Setup).
;  4. Apasa Build > Compile (sau F9).
;  5. Rezultatul apare in folderul "Output": un fisier
;     "Instalare_COMPLETEAZA_AR.exe" -- acela e instalatorul,
;     pe care il poti trimite/copia pe orice calculator Windows.
; ===========================================================

#define MyAppName "Completare AR Posta Romana"
#define MyAppVersion "1.0"
#define MyAppPublisher "Bionut"
#define MyAppExeName "COMPLETEAZA_AR.exe"

[Setup]
AppId={{8F3C2E1A-4B5D-4A6E-9C7F-2D1E5A6B7C8D}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={autopf}\{#MyAppName}
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
OutputDir=Output
OutputBaseFilename=Instalare_COMPLETEAZA_AR
Compression=lzma
SolidCompression=yes
ArchitecturesInstallIn64BitMode=x64compatible

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"

[Files]
Source: "dist\COMPLETEAZA_AR.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "date_AR.xlsx"; DestDir: "{app}"; Flags: onlyifdoesntexist

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"
Name: "{group}\Editeaza date_AR.xlsx"; Filename: "{app}\date_AR.xlsx"
Name: "{group}\{cm:UninstallProgram,{#MyAppName}}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "{cm:LaunchProgram,{#StringChange(MyAppName, '&', '&&')}}"; Flags: nowait postinstall skipifsilent
