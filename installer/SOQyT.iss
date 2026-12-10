; SOQyT Windows installer (Inno Setup), modelled on FluxLab/VariLab.
;
; Per-user install (no admin/UAC) into {localappdata}\SOQyT. SOQyT keeps its settings
; (config.json) and logs inside its own program folder, so they stay with the install and
; are kept on upgrade.
;
; AppId is a fixed GUID so future versions upgrade in place - never change it.
;
; Build: requires dist\Stellar Object Query Tool\ (python -m PyInstaller --noconfirm
; "Stellar Object Query Tool.spec"), then from this installer\ folder:
;   "%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe" SOQyT.iss
;
; Bump MyAppVersion by hand alongside VERSION in star_query_tool.py.

#define MyAppName "SOQyT"
#define MyAppLongName "SOQyT - Stellar Object Query Tool"
#define MyAppVersion "1.4.0"
#define MyAppPublisher "Art Trail"
#define MyAppURL "https://github.com/ArtTrail/SOQyT"
#define MyAppExeName "Stellar Object Query Tool.exe"

[Setup]
AppId={{2A8CC968-3EAD-4A6B-9E0D-67AD64848852}
AppName={#MyAppLongName}
AppVersion={#MyAppVersion}
AppVerName={#MyAppLongName} {#MyAppVersion}
AppPublisher={#MyAppPublisher}
AppPublisherURL={#MyAppURL}
AppSupportURL={#MyAppURL}
AppUpdatesURL={#MyAppURL}
DefaultDirName={localappdata}\{#MyAppName}
DefaultGroupName={#MyAppName}
PrivilegesRequired=lowest
DisableProgramGroupPage=yes
LicenseFile=..\..\LICENSE
OutputDir=..\release
OutputBaseFilename=SOQyT-Setup-v{#MyAppVersion}
SetupIconFile=..\SOQyT.ico
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
UninstallDisplayIcon={app}\{#MyAppExeName}
CloseApplications=yes

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "Create a &desktop shortcut"; GroupDescription: "Additional shortcuts:"; Flags: unchecked

[Files]
Source: "..\dist\Stellar Object Query Tool\*"; DestDir: "{app}"; Excludes: "LICENSE"; Flags: ignoreversion recursesubdirs createallsubdirs
; The app's own license always ships with the program (standing order for all releases).
Source: "..\..\LICENSE"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"
Name: "{group}\Uninstall {#MyAppName}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "Launch {#MyAppName}"; Flags: nowait postinstall skipifsilent
