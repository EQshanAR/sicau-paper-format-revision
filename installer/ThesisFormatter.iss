#define MyAppName "Thesis Formatter"
#define MyAppVersion "0.1.0"
#define MyAppPublisher "Codex"
#define MyAppExeName "ThesisFormatter.exe"

[Setup]
AppId={{7A64B616-7DCE-4A2A-BE90-5E271F21A0B8}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={autopf}\Thesis Formatter
DefaultGroupName=Thesis Formatter
DisableProgramGroupPage=yes
PrivilegesRequired=admin
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
OutputDir=..\output\installer
OutputBaseFilename=ThesisFormatter-Setup
Compression=lzma
SolidCompression=yes
WizardStyle=modern
UninstallDisplayIcon={app}\{#MyAppExeName}

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "Create a desktop shortcut"; GroupDescription: "Additional shortcuts:"; Flags: unchecked

[Files]
Source: "..\dist\ThesisFormatter\*"; DestDir: "{app}"; Flags: recursesubdirs createallsubdirs ignoreversion

[Icons]
Name: "{autoprograms}\Thesis Formatter\Thesis Formatter"; Filename: "{app}\{#MyAppExeName}"
Name: "{autoprograms}\Thesis Formatter\README"; Filename: "{app}\README.md"
Name: "{autoprograms}\Thesis Formatter\Uninstall Thesis Formatter"; Filename: "{uninstallexe}"
Name: "{autodesktop}\Thesis Formatter"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "Launch Thesis Formatter"; Flags: nowait postinstall skipifsilent
