; ---------------------------------------------------------------------------
;  Inno Setup script for the TLS Inventory Manager.
;
;  The script lives in packaging/, so all relative paths refer to the project
;  root with a ".." prefix; Inno Setup resolves relative paths against the
;  folder that contains this .iss file.
;
;  Build order:
;    1) py -m PyInstaller --noconfirm --clean packaging\TLSInventoryManager.spec
;    2) ISCC.exe packaging\TLSInventoryManager.iss
;
;  The resulting installer (installer\TLSInventoryManager_Setup.exe) bundles the
;  whole Python runtime and every dependency, so the target PC needs nothing else.
; ---------------------------------------------------------------------------

#define MyAppName "TLS Inventory Manager"
#define MyAppVersion "1.0.0"
#define MyAppPublisher "TLS"
#define MyAppExeName "TLSInventoryManager.exe"
#define MyPayloadDir "..\dist\TLSInventoryManager"
#define MyIcon "..\resources\product-management.ico"

[Setup]
; AppId must not change between versions or upgrades install side by side.
AppId={{B38F5A52-1D44-4A63-9D11-1F1D1F47A321}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={autopf}\{#MyAppName}
DefaultGroupName={#MyAppName}
; Show the "Select Destination Location" wizard page so the user can accept the
; suggested default or browse to a custom folder.
DisableDirPage=no
DisableProgramGroupPage=yes
AllowNoIcons=yes
OutputDir=..\installer
OutputBaseFilename=TLSInventoryManager_Setup
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
; Per-user install: no administrator rights required and {autopf} resolves to
; {localappdata}\Programs, which is always writable.
PrivilegesRequired=lowest
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
; Icon shown in Add/Remove Programs and on the setup program itself.
SetupIconFile={#MyIcon}
UninstallDisplayIcon={app}\{#MyAppExeName}

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"
Name: "french"; MessagesFile: "compiler:Languages\French.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"; Flags: unchecked

[Files]
; --- Application payload: Python runtime + dependencies + translations.json ----
Source: "{#MyPayloadDir}\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
; --- Application icon, placed next to the executable so shortcuts and the
;     taskbar/Explorer always show the custom TLS icon. ------------------------
Source: "{#MyIcon}"; DestDir: "{app}"; Flags: ignoreversion
; NOTE: the Excel workbooks are NOT shipped with the installer. The user selects
; them on first launch and the app copies them into {app}\data itself.

[Dirs]
; Create the required folder structure up-front:
;  * {app}\data                                  -> working copies + config.json
;  * {userappdata}\TLSInventoryManager           -> dispatch history
;  * {userappdata}\TLSInventoryManager\Backups   -> timestamped workbook backups
Name: "{app}\data"
Name: "{userappdata}\TLSInventoryManager"
Name: "{userappdata}\TLSInventoryManager\Backups"

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; IconFilename: "{app}\product-management.ico"
Name: "{group}\{cm:UninstallProgram,{#MyAppName}}"; Filename: "{uninstallexe}"; IconFilename: "{app}\product-management.ico"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; IconFilename: "{app}\product-management.ico"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "{cm:LaunchProgram,{#StringChange(MyAppName, '&', '&&')}}"; Flags: postinstall nowait skipifsilent
