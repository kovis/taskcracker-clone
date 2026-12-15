; Inno Setup 6 — per-user COM add-in for Classic Outlook (any Windows PC).
; Paths (resolved on the TARGET machine, never hardcode H:\...):
;   Files:     {localappdata}\TaskCrackerClone
;              → C:\Users\<USER>\AppData\Local\TaskCrackerClone
;   Registry:  HKCU\Software\Classes\CLSID\{...}\CodeBase = file:///.../TaskCracker.Addin.dll
;              HKCU\Software\Microsoft\Office\Outlook\Addins\TaskCrackerClone.Connect
;              HKCU\Software\Microsoft\Office\16.0\Outlook\Resiliency\DoNotDisableAddinList
; Do NOT use {pf} / Program Files — needs admin and breaks per-user Outlook load.
;
; Build:
;   cd packaging
;   .\Build-Release.ps1 -Version 2.4.0
;   & "C:\Program Files (x86)\Inno Setup 6\ISCC.exe" TaskCrackerClone.iss
; Download Inno: https://jrsoftware.org/isinfo.php

#define MyAppName "TaskCracker Clone"
; Original TaskCracker for Outlook ended at 2.3 — clone continues as 2.4.x
#define MyAppVersion "2.4.0"
#define MyAppPublisher "Kovis"
; ISPP concat — nested {#MyAppVersion} inside a string define is not expanded on Inno 7
#define StageDir "..\dist\TaskCrackerClone-" + MyAppVersion

[Setup]
AppId={{C9E5A13B-2D6F-4C8E-9A0B-1F2E3D4C5B6A}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
; Per-user folder — works on any PC without admin
DefaultDirName={localappdata}\TaskCrackerClone
DisableDirPage=yes
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
OutputDir=..\dist
OutputBaseFilename=TaskCrackerClone-Setup-{#MyAppVersion}
Compression=lzma2
SolidCompression=yes
PrivilegesRequired=lowest
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
WizardStyle=modern
UninstallDisplayName={#MyAppName}
InfoBeforeFile=info-before.txt
SetupIconFile=..\TaskCracker.Addin\TaskCracker.ico
UninstallDisplayIcon={app}\TaskCracker.ico
CloseApplications=force
CloseApplicationsFilter=OUTLOOK.EXE

[Languages]
Name: "russian"; MessagesFile: "compiler:Languages\Russian.isl"
Name: "english"; MessagesFile: "compiler:Default.isl"

[Files]
Source: "{#StageDir}\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\Uninstall {#MyAppName}"; Filename: "{uninstallexe}"

[Run]
Filename: "powershell.exe"; \
  Parameters: "-NoProfile -ExecutionPolicy Bypass -File ""{app}\Install-TaskCrackerClone.ps1"""; \
  StatusMsg: "Registering Outlook COM add-in..."; Flags: runhidden waituntilterminated

[UninstallRun]
Filename: "powershell.exe"; \
  Parameters: "-NoProfile -ExecutionPolicy Bypass -File ""{app}\Uninstall-TaskCrackerClone.ps1"""; \
  RunOnceId: "UnregisterTC"; Flags: runhidden waituntilterminated

[Code]
function InitializeSetup(): Boolean;
begin
  if CheckForMutexes('Local\Outlook.*') then
  begin
    MsgBox('Закройте Outlook полностью, затем запустите установку снова.', mbError, MB_OK);
    Result := False;
  end
  else
    Result := True;
end;
