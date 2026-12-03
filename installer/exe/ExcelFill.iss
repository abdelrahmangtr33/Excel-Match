#define AppVersion "1.10.6"

[Setup]
AppId=ExcelFillIndependentSetup
AppName=Excel Fill
AppVersion={#AppVersion}
DefaultDirName={localappdata}\Programs\Excel Fill
PrivilegesRequired=lowest
ArchitecturesAllowed=x64compatible
OutputDir=..\..\dist
OutputBaseFilename=ExcelFill-Setup-v{#AppVersion}
Compression=lzma2
SolidCompression=yes
WizardStyle=modern

[Files]
Source: "..\..\build\excel-fill\ExcelFill.exe"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{autoprograms}\Excel Fill"; Filename: "{app}\ExcelFill.exe"
Name: "{autodesktop}\Excel Fill"; Filename: "{app}\ExcelFill.exe"; Tasks: desktopicon

[Tasks]
Name: "desktopicon"; Description: "Create a desktop shortcut"; Flags: unchecked

[Run]
Filename: "{app}\ExcelFill.exe"; Description: "Launch Excel Fill"; Flags: nowait postinstall skipifsilent
