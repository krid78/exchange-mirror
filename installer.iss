; build.bat passes the version from version.py; defaults allow a direct ISCC run.
#ifndef AppVersion
  #define AppVersion "0.0.0-dev"
#endif
#ifndef AppVersionNumeric
  #define AppVersionNumeric "0.0.0"
#endif

[Setup]
AppName=Exchange Mirror
; Keep the historical identity (previously defaulted to AppName) for updates.
AppId=Exchange Mirror
AppVersion={#AppVersion}
VersionInfoVersion={#AppVersionNumeric}
AppPublisher=Exchange Mirror
DefaultDirName={autopf}\Exchange Mirror
DefaultGroupName=Exchange Mirror
UninstallDisplayIcon={app}\mirror.exe
OutputDir=dist
OutputBaseFilename=Exchange_Mirror_Setup
Compression=lzma2
SolidCompression=yes
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
UsePreviousPrivileges=yes

[Files]
; Main executable and runtime
Source: "dist\mirror\mirror.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "dist\mirror\_internal\*"; DestDir: "{app}\_internal"; Flags: ignoreversion recursesubdirs createallsubdirs

; Config file - never overwrite user edits on upgrade
Source: "dist\mirror\config.py"; DestDir: "{app}"; Flags: onlyifdoesntexist

[Icons]
Name: "{group}\Exchange Mirror"; Filename: "{app}\mirror.exe"
; Opens the live per-user config (%APPDATA%\Exchange Mirror\config.py), not the template in {app}.
Name: "{group}\Edit Configuration"; Filename: "{app}\mirror.exe"; Parameters: "--edit-config"
Name: "{group}\Uninstall Exchange Mirror"; Filename: "{uninstallexe}"
Name: "{autodesktop}\Exchange Mirror"; Filename: "{app}\mirror.exe"; Tasks: desktopicon

[Tasks]
Name: "desktopicon"; Description: "Create a &desktop shortcut"; GroupDescription: "Additional shortcuts:"
; Global installs leave per-user startup preferences to the application.
Name: "startup"; Description: "Start Exchange Mirror on Windows &login"; GroupDescription: "Windows startup:"; Check: not IsAdminInstallMode

[Registry]
; Never write to the elevated installer's user profile in global install mode.
Root: HKCU; Subkey: "Software\Microsoft\Windows\CurrentVersion\Run"; ValueType: string; ValueName: "ExchangeMirror"; ValueData: """{app}\mirror.exe"""; Flags: uninsdeletevalue; Tasks: startup; Check: not IsAdminInstallMode

[Run]
Filename: "{app}\mirror.exe"; Description: "Launch Exchange Mirror now"; Flags: nowait postinstall skipifsilent

[Code]
const
  RunKey = 'Software\Microsoft\Windows\CurrentVersion\Run';
  RunValue = 'ExchangeMirror';

// The [Registry] entry only removes the Run value when the setup task created
// it. Autostart enabled later in Settings writes the same value, so remove it
// here too - but only for this per-user installation, and only if it still
// points to this copy (an elevated uninstaller must not touch the admin's HKCU).
procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
var
  Data: String;
begin
  if (CurUninstallStep = usUninstall) and not IsAdminInstallMode then
    if RegQueryStringValue(HKCU, RunKey, RunValue, Data) then
      if Pos(Lowercase(ExpandConstant('{app}\mirror.exe')), Lowercase(Data)) > 0 then
        RegDeleteValue(HKCU, RunKey, RunValue);
end;
