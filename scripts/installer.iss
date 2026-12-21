; Inno Setup script: makes dist\Excel-Agent-Setup.exe from dist\ExcelAgent\
#define AppName "Excel Agent"
#define AppVersion "1.4.5"

[Setup]
AppId={{6E1C7A62-3F0B-4C61-9C55-4E5A0F6A1D21}
AppName={#AppName}
AppVersion={#AppVersion}
AppPublisher=Excel Agent
DefaultDirName={autopf}\{#AppName}
DefaultGroupName={#AppName}
OutputDir=..\dist
OutputBaseFilename=Excel-Agent-Setup
SetupIconFile=..\assets\icon.ico
UninstallDisplayIcon={app}\ExcelAgent.exe
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog

[Files]
Source: "..\dist\ExcelAgent\*"; DestDir: "{app}"; Flags: recursesubdirs ignoreversion

[Icons]
Name: "{group}\{#AppName}"; Filename: "{app}\ExcelAgent.exe"
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\ExcelAgent.exe"; Tasks: desktopicon

[Tasks]
Name: "desktopicon"; Description: "Create a desktop shortcut"; Flags: unchecked

[Run]
Filename: "{app}\ExcelAgent.exe"; Description: "Start {#AppName}"; Flags: nowait postinstall skipifsilent
