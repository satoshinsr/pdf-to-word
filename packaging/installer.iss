; Inno Setup 6 script for the Windows 11 build of pdf-to-word.
; Normally compiled by build_win11.ps1 -Installer, which passes the defines below:
;   iscc /DAppVersion=1.3.0 /DSourceDir="..\dist\PDF to Word" /DOutputDir="..\dist" installer.iss
;
; Installs per-machine into Program Files by default. Many WDAC policies trust only
; admin-writable folders (Program Files, Windows), so a per-user install under
; %LOCALAPPDATA% can be blocked even when the same files run fine from Program Files.

#ifndef AppVersion
  #define AppVersion "0.0.0"
#endif
#ifndef SourceDir
  #define SourceDir "..\dist\PDF to Word"
#endif
#ifndef OutputDir
  #define OutputDir "..\dist"
#endif
#define AppName "PDF to Word"
#define AppExe "PDF to Word.exe"

[Setup]
AppId={{9FF62ED1-B31C-4842-8C3F-EA59C4EAFD01}
AppName={#AppName}
AppVersion={#AppVersion}
AppVerName={#AppName} {#AppVersion}
DefaultDirName={autopf}\{#AppName}
DefaultGroupName={#AppName}
DisableProgramGroupPage=yes
PrivilegesRequired=admin
PrivilegesRequiredOverridesAllowed=dialog
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
MinVersion=10.0.17763
OutputDir={#OutputDir}
OutputBaseFilename=PDF-to-Word-{#AppVersion}-setup
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
UninstallDisplayIcon={app}\{#AppExe}
; Sign the installer too when build_win11.ps1 is given a certificate (SignTool defined via /S).
#ifdef SignToolName
SignTool={#SignToolName}
SignedUninstaller=yes
#endif

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"

[Files]
Source: "{#SourceDir}\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{autoprograms}\{#AppName}"; Filename: "{app}\{#AppExe}"
Name: "{autoprograms}\{#AppName} - check setup"; Filename: "{cmd}"; Parameters: "/k ""{app}\pdf-to-word.exe"" doctor"
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\{#AppExe}"; Tasks: desktopicon

[Registry]
; "Open with > PDF to Word" for .pdf files (does not change the default PDF app).
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\shell\open\command"; ValueType: string; ValueData: """{app}\{#AppExe}"" ""%1"""; Flags: uninsdeletekey
Root: HKA; Subkey: "Software\Classes\.pdf\OpenWithList\{#AppExe}"; Flags: uninsdeletekey

[Run]
Filename: "{app}\{#AppExe}"; Description: "{cm:LaunchProgram,{#AppName}}"; Flags: nowait postinstall skipifsilent
