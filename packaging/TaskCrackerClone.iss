; Inno Setup 6/7 — per-user COM add-in for Classic Outlook (any Windows PC).
; Paths (resolved on the TARGET machine, never hardcode H:\...):
;   Files:     {localappdata}\TaskCrackerClone
;   Registry:  via Install-TaskCrackerClone.ps1 (HKCU + verify)
; Do NOT use {pf} / Program Files — needs admin and breaks per-user Outlook load.
;
; If .NET Framework 4.8 is missing: Setup downloads Microsoft’s offline redist
; (or uses {src}\redist\ndp48-x86-x64-allos-enu.exe) and runs it elevated.
;
; Build:
;   cd packaging
;   .\Build-Release.ps1 -Version 2.4.19
;   & "C:\Program Files (x86)\Inno Setup 6\ISCC.exe" TaskCrackerClone.iss

#define MyAppName "TaskCracker"
; Original TaskCracker for Outlook ended at 2.3 — clone continues as 2.4.x
#define MyAppVersion "2.4.19"
#define MyAppPublisher "Kovis"
#define StageDir "..\dist\TaskCrackerClone-" + MyAppVersion
#define DotNet48Url "https://download.microsoft.com/download/2/9/3/293C9E01-C255-41A6-BB7A-A1F824EDA37C/ndp48-x86-x64-allos-enu.exe"
#define DotNet48File "ndp48-x86-x64-allos-enu.exe"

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
OutputBaseFilename=TaskCracker-Setup-{#MyAppVersion}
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
; 64-bit PowerShell when available (see GetPowerShell64 in [Code] for install path)
Filename: "{sys}\WindowsPowerShell\v1.0\powershell.exe"; \
  Parameters: "-NoProfile -ExecutionPolicy Bypass -File ""{app}\Uninstall-TaskCrackerClone.ps1"""; \
  RunOnceId: "UnregisterTC"; Flags: runhidden waituntilterminated

[Code]
function IsDotNet48Installed(): Boolean;
var
  Release: Cardinal;
begin
  { .NET 4.8 Release DWORD >= 528040 }
  Result := False;
  if RegQueryDWordValue(HKLM, 'SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full', 'Release', Release) then
    Result := Release >= 528040;
end;

function OnDotNetDownloadProgress(const Url, FileName: String; const Progress, ProgressMax: Int64): Boolean;
begin
  if ProgressMax > 0 then
    WizardForm.StatusLabel.Caption :=
      'Загрузка .NET Framework 4.8... ' + IntToStr((Progress * 100) div ProgressMax) + '%'
  else
    WizardForm.StatusLabel.Caption := 'Загрузка .NET Framework 4.8...';
  Result := True;
end;

function EnsureDotNet48(): Boolean;
var
  LocalRedist: String;
  SetupExe: String;
  ErrorCode: Integer;
begin
  Result := True;
  if IsDotNet48Installed() then
  begin
    Log('.NET Framework 4.8 already installed');
    exit;
  end;

  if MsgBox(
      'Для TaskCracker нужен .NET Framework 4.8 (сейчас не найден).' + #13#10 + #13#10 +
      'Установщик скачает официальный пакет Microsoft (~70 МБ) и запустит его.' + #13#10 +
      'Потребуются права администратора (UAC).' + #13#10 + #13#10 +
      '.NET Framework 4.8 is required but not found.' + #13#10 +
      'Setup will download Microsoft’s installer and run it (admin/UAC).' + #13#10 + #13#10 +
      'Продолжить / Continue?',
      mbConfirmation, MB_YESNO) <> IDYES then
  begin
    Result := False;
    exit;
  end;

  LocalRedist := ExpandConstant('{src}\redist\{#DotNet48File}');
  SetupExe := ExpandConstant('{tmp}\{#DotNet48File}');

  if FileExists(LocalRedist) then
  begin
    WizardForm.StatusLabel.Caption := 'Используется локальный redist .NET 4.8...';
    if not CopyFile(LocalRedist, SetupExe, False) then
    begin
      MsgBox('Не удалось скопировать локальный redist:' + #13#10 + LocalRedist, mbError, MB_OK);
      Result := False;
      exit;
    end;
  end
  else
  begin
    WizardForm.StatusLabel.Caption := 'Загрузка .NET Framework 4.8 с microsoft.com...';
    try
      DownloadTemporaryFile('{#DotNet48Url}', '{#DotNet48File}', '', @OnDotNetDownloadProgress);
    except
      MsgBox(
        'Не удалось скачать .NET Framework 4.8.' + #13#10 +
        'Проверьте интернет или положите файл рядом с Setup:' + #13#10 +
        'redist\{#DotNet48File}' + #13#10 + #13#10 +
        GetExceptionMessage,
        mbError, MB_OK);
      Result := False;
      exit;
    end;
    SetupExe := ExpandConstant('{tmp}\{#DotNet48File}');
  end;

  WizardForm.StatusLabel.Caption := 'Установка .NET Framework 4.8 (UAC)...';
  { runas — аддон ставится без админа, runtime — только с elevation }
  if not ShellExec('runas', SetupExe, '/passive /norestart', '', SW_SHOW, ewWaitUntilTerminated, ErrorCode) then
  begin
    MsgBox(
      'Не удалось запустить установщик .NET 4.8 (UAC отменён?).' + #13#10 +
      'Could not start .NET 4.8 setup (UAC cancelled?).',
      mbError, MB_OK);
    Result := False;
    exit;
  end;

  { 0 = OK, 3010 = OK reboot required }
  if (ErrorCode <> 0) and (ErrorCode <> 3010) then
  begin
    MsgBox(
      'Установка .NET Framework 4.8 завершилась с кодом ' + IntToStr(ErrorCode) + '.',
      mbError, MB_OK);
    Result := False;
    exit;
  end;

  if not IsDotNet48Installed() then
  begin
    if ErrorCode = 3010 then
      MsgBox(
        '.NET Framework 4.8 установлен, но нужна перезагрузка Windows.' + #13#10 +
        'Перезагрузите ПК и снова запустите Setup TaskCracker.' + #13#10 + #13#10 +
        'Reboot required, then re-run TaskCracker Setup.',
        mbInformation, MB_OK)
    else
      MsgBox(
        '.NET Framework 4.8 всё ещё не определяется в реестре.' + #13#10 +
        'Перезагрузите ПК и повторите установку.',
        mbError, MB_OK);
    Result := False;
    exit;
  end;

  if ErrorCode = 3010 then
    MsgBox(
      '.NET 4.8 установлен (рекомендуется перезагрузка позже).' + #13#10 +
      'Продолжаем регистрацию аддона.',
      mbInformation, MB_OK);
end;

{ /UPDATE comes from the add-in's «Обновить»: Setup was started while Outlook still runs
  and holds the DLL, so wait for Outlook to exit instead of failing. }
function IsUpdateMode(): Boolean;
begin
  Result := Pos('/UPDATE', Uppercase(GetCmdTail)) > 0;
end;

function OutlookRunning(): Boolean;
var
  ResultCode: Integer;
begin
  Result := Exec(ExpandConstant('{cmd}'),
    '/C tasklist /FI "IMAGENAME eq OUTLOOK.EXE" /NH | find /I "OUTLOOK.EXE" >NUL',
    '', SW_HIDE, ewWaitUntilTerminated, ResultCode) and (ResultCode = 0);
end;

function InitializeSetup(): Boolean;
begin
  if IsUpdateMode() then
  begin
    { /SILENT hides the wizard, and this wait runs before any window exists.
      Without the message the update looks stuck, and a second «Обновить» hits the locked Setup.exe. }
    if OutlookRunning() then
      MsgBox(
        'TaskCracker ждёт, пока закроется Outlook.' + #13#10 +
        'Закройте Outlook через Файл → Выход. Установка продолжится сама.' + #13#10 + #13#10 +
        'TaskCracker is waiting for Outlook to close.' + #13#10 +
        'Exit Outlook with File → Exit. Setup will continue by itself.',
        mbInformation, MB_OK);
    while OutlookRunning() do
      Sleep(3000);
    { Outlook may need a moment to release the DLL after its process is gone }
    Sleep(2000);
    Result := True;
    exit;
  end;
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

function KillOutlookProcesses(): Boolean;
var
  ResultCode: Integer;
begin
  { Best-effort before registration — tray OUTLOOK.EXE often survives CloseApplications }
  Exec('taskkill.exe', '/IM OUTLOOK.EXE /F', '', SW_HIDE, ewWaitUntilTerminated, ResultCode);
  Exec('taskkill.exe', '/IM olk.exe /F', '', SW_HIDE, ewWaitUntilTerminated, ResultCode);
  Sleep(1500);
  Result := True;
end;

function GetPowerShell64(): String;
var
  P: String;
begin
  { Inno itself is 32-bit; bare powershell.exe often resolves to SysWOW64 and then
    LoadFrom of our x64 DLL fails with BadImageFormatException. Prefer real x64 PS. }
  P := ExpandConstant('{sysnative}\WindowsPowerShell\v1.0\powershell.exe');
  if FileExists(P) then
  begin
    Result := P;
    exit;
  end;
  P := ExpandConstant('{sys}\WindowsPowerShell\v1.0\powershell.exe');
  if FileExists(P) then
  begin
    Result := P;
    exit;
  end;
  Result := 'powershell.exe';
end;

function RegisterAddin(): Boolean;
var
  ResultCode: Integer;
  Params: String;
  LogHint: String;
  PsExe: String;
begin
  KillOutlookProcesses();
  LogHint := ExpandConstant('{localappdata}\TaskCrackerClone\install-log.txt');
  PsExe := GetPowerShell64();
  Params := '-NoProfile -ExecutionPolicy Bypass -File "' + ExpandConstant('{app}\Install-TaskCrackerClone.ps1') + '"';
  if not Exec(PsExe, Params, '', SW_HIDE, ewWaitUntilTerminated, ResultCode) then
  begin
    MsgBox(
      'Не удалось запустить регистрацию (PowerShell).' + #13#10 + #13#10 +
      'Could not start registration (PowerShell).' + #13#10 +
      PsExe,
      mbError, MB_OK);
    Result := False;
    exit;
  end;
  if ResultCode <> 0 then
  begin
    MsgBox(
      'Регистрация аддона не прошла (код ' + IntToStr(ResultCode) + ').' + #13#10 + #13#10 +
      'Частые причины:' + #13#10 +
      '- Outlook не закрыт (значок в трее)' + #13#10 +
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
var
  ResultCode: Integer;
begin
  if CurStep = ssPostInstall then
  begin
    { MsgBox already shown inside Ensure*/Register* — Abort avoids cryptic
      "Runtime error (at line:col)" dialog from RaiseException. }
    if not EnsureDotNet48() then
      Abort;
    if not RegisterAddin() then
      Abort;
  end;
  if (CurStep = ssDone) and IsUpdateMode() then
  begin
    if MsgBox(
        'TaskCracker обновлён до версии {#MyAppVersion}. Открыть Outlook?' + #13#10 + #13#10 +
        'TaskCracker was updated to {#MyAppVersion}. Open Outlook?',
        mbConfirmation, MB_YESNO) = IDYES then
      ShellExec('', 'outlook.exe', '', '', SW_SHOWNORMAL, ewNoWait, ResultCode);
  end;
end;
