; Inno Setup 6/7 — per-user COM add-in for Classic Outlook (any Windows PC).
; Paths (resolved on the TARGET machine, never hardcode H:\...):
;   Files:     {localappdata}\TaskCrackerClone
;   Registry:  via Install-TaskCrackerClone.ps1 (HKCU + verify)
; Do NOT use {pf} / Program Files — needs admin and breaks per-user Outlook load.
;
; Build:
;   cd packaging
;   .\Build-Release.ps1 -Version 2.4.4
;   & "C:\Program Files (x86)\Inno Setup 6\ISCC.exe" TaskCrackerClone.iss

#define MyAppName "TaskCracker Clone"
; Original TaskCracker for Outlook ended at 2.3 — clone continues as 2.4.x
#define MyAppVersion "2.4.4"
#define MyAppPublisher "Kovis"
#define StageDir "..\dist\TaskCrackerClone-" + MyAppVersion

[Setup]
AppId={{C9E5A13B-2D6F-4C8E-9A0B-1F2E3D4C5B6A}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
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
CloseApplicationsFilter=OUTLOOK.EXE,olk.exe

[Languages]
Name: "russian"; MessagesFile: "compiler:Languages\Russian.isl"
Name: "english"; MessagesFile: "compiler:Default.isl"

[Files]
Source: "{#StageDir}\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\Uninstall {#MyAppName}"; Filename: "{uninstallexe}"

; Registration runs from [Code] so a non-zero exit aborts Setup (unlike [Run]).

[UninstallRun]
Filename: "powershell.exe"; \
  Parameters: "-NoProfile -ExecutionPolicy Bypass -File ""{app}\Uninstall-TaskCrackerClone.ps1"""; \
  RunOnceId: "UnregisterTC"; Flags: runhidden waituntilterminated

[Code]
function InitializeSetup(): Boolean;
begin
  if CheckForMutexes('Local\Outlook.*') then
  begin
    MsgBox(
      'Закройте Outlook полностью (включая значок в трее), затем запустите установку снова.' + #13#10 + #13#10 +
      'Close Outlook completely (tray icon too), then run Setup again.',
      mbError, MB_OK);
    Result := False;
  end
  else
    Result := True;
end;

function RegisterAddin(): Boolean;
var
  ResultCode: Integer;
  Params: String;
  LogHint: String;
begin
  LogHint := ExpandConstant('{localappdata}\TaskCrackerClone\install-log.txt');
  Params := '-NoProfile -ExecutionPolicy Bypass -File "' + ExpandConstant('{app}\Install-TaskCrackerClone.ps1') + '"';
  if not Exec('powershell.exe', Params, '', SW_HIDE, ewWaitUntilTerminated, ResultCode) then
  begin
    MsgBox(
      'Не удалось запустить регистрацию (PowerShell).' + #13#10 + #13#10 +
      'Could not start registration (PowerShell).',
      mbError, MB_OK);
    Result := False;
    exit;
  end;
  if ResultCode <> 0 then
  begin
    MsgBox(
      'Регистрация аддона не прошла (код ' + IntToStr(ResultCode) + ').' + #13#10 + #13#10 +
      'Частые причины:' + #13#10 +
      '- Outlook не закрыт' + #13#10 +
      '- Нет Classic Outlook (только New Outlook)' + #13#10 +
      '- Outlook 32-bit (нужен 64-bit)' + #13#10 +
      '- Нет .NET Framework 4.8 x64' + #13#10 + #13#10 +
      'Лог: ' + LogHint + #13#10 + #13#10 +
      'Add-in registration failed (exit ' + IntToStr(ResultCode) + ').' + #13#10 +
      'Log: ' + LogHint,
      mbError, MB_OK);
    Result := False;
    exit;
  end;
  Result := True;
end;

procedure CurStepChanged(CurStep: TSetupStep);
begin
  if CurStep = ssPostInstall then
  begin
    if not RegisterAddin() then
      RaiseException('Registration / verification failed. Setup will roll back.');
  end;
end;
