; Inno Setup script - QOW Sizing Automation Pro 2026.2
[Setup]
AppName=QOW Sizing Automation Pro
AppVerName=QOW Sizing Automation Pro 2026.2
AppVersion=2026.2
VersionInfoVersion=2026.2.0.0
AppPublisher=QOW
DefaultDirName={autopf}\QOW Sizing Automation Pro
DefaultGroupName=QOW Sizing Automation Pro
OutputDir=Output
OutputBaseFilename=QOWSizingAutomationPro_2026_Setup
Compression=lzma2
SolidCompression=yes
ArchitecturesInstallIn64BitMode=x64compatible
MinVersion=10.0
PrivilegesRequiredOverridesAllowed=dialog
CloseApplications=yes
UninstallDisplayName=QOW Sizing Automation Pro 2026.2
UninstallDisplayIcon={app}\QOWSizingAutomationPro.exe
WizardStyle=modern

[Tasks]
Name: "desktopicon"; Description: "Create a &desktop shortcut"; GroupDescription: "Additional icons:"

[Files]
Source: "dist\QOWSizingAutomationPro.exe"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\QOW Sizing Automation Pro"; Filename: "{app}\QOWSizingAutomationPro.exe"
Name: "{group}\Uninstall QOW Sizing Automation Pro"; Filename: "{uninstallexe}"
Name: "{autodesktop}\QOW Sizing Automation Pro"; Filename: "{app}\QOWSizingAutomationPro.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\QOWSizingAutomationPro.exe"; Description: "Launch QOW Sizing Automation Pro"; Flags: nowait postinstall skipifsilent
