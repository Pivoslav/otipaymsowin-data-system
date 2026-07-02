; Builds Install Otipaymsowin.exe in the project root (parent folder).
; Run BUILD.bat or: .\build_app.ps1 -Installer

#define MyAppName "Otipaymsowin Data System"
#define MyAppVersion "1.0.0"
#define MyAppPublisher "Native Counselling Services of Alberta"
#define MyAppExeName "Otipaymsowin.exe"

[Setup]
AppId={{A7B3C9D1-4E2F-4A8B-9C0D-1E2F3A4B5C6D}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={autopf}\NCSA\Otipaymsowin
DefaultGroupName=Otipaymsowin
DisableProgramGroupPage=yes
OutputDir=..
OutputBaseFilename=Install Otipaymsowin
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
PrivilegesRequired=lowest

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"; Flags: unchecked

[Files]
Source: "..\Run Otipaymsowin.exe"; DestDir: "{app}"; DestName: "{#MyAppExeName}"; Flags: ignoreversion

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"
Name: "{group}\{cm:UninstallProgram,{#MyAppName}}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "Launch {#MyAppName}"; Flags: nowait postinstall skipifsilent

[Messages]
WelcomeLabel2=This will install the Otipaymsowin Reintegration Centre data system on your computer.%n%nParticipant data is stored under your Windows user profile (%LOCALAPPDATA%\Otipaymsowin).%n%nPDF export requires Microsoft Word.
