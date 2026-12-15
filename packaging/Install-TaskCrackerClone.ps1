#Requires -Version 5.1
<#
.SYNOPSIS
  Install TaskCracker Clone COM add-in for Classic Outlook (per-user, no admin).
.NOTES
  Works with Classic Windows Outlook only — not the new Outlook (Store / moniker "olk").
  Close Outlook completely before running.
#>
$ErrorActionPreference = "Stop"

$src = Split-Path -Parent $MyInvocation.MyCommand.Path
$deploy = Join-Path $env:LOCALAPPDATA "TaskCrackerClone"
$dllName = "TaskCracker.Addin.dll"
$srcDll = Join-Path $src $dllName
if (-not (Test-Path $srcDll)) { throw "Missing $dllName next to this script. Unpack the full release zip." }

$outlookProcs = @("OUTLOOK", "olk") | ForEach-Object { Get-Process $_ -ErrorAction SilentlyContinue }
if ($outlookProcs) {
  throw "Outlook is running. Fully quit Outlook (tray icon too), then run Install again."
}

$regasm = Join-Path $env:WINDIR "Microsoft.NET\Framework64\v4.0.30319\regasm.exe"
if (-not (Test-Path $regasm)) {
  throw ".NET Framework 4.x (64-bit) not found. Install .NET Framework 4.8 and retry."
}

New-Item -ItemType Directory -Force -Path $deploy, (Join-Path $deploy "bitmaps") | Out-Null

# Core binaries
Copy-Item $srcDll (Join-Path $deploy $dllName) -Force
$ext = Join-Path $src "Extensibility.dll"
if (Test-Path $ext) { Copy-Item $ext (Join-Path $deploy "Extensibility.dll") -Force }

# Chrome bitmaps (root + bitmaps\)
$bmpSrc = Join-Path $src "bitmaps"
Get-ChildItem $src -File -Filter *.png -ErrorAction SilentlyContinue | ForEach-Object {
  Copy-Item $_.FullName (Join-Path $deploy $_.Name) -Force
}
if (Test-Path $bmpSrc) {
  Get-ChildItem $bmpSrc -File -Filter *.png | ForEach-Object {
    Copy-Item $_.FullName (Join-Path $deploy $_.Name) -Force
    Copy-Item $_.FullName (Join-Path $deploy "bitmaps\$($_.Name)") -Force
  }
}

$dll = Join-Path $deploy $dllName
$regfile = Join-Path $deploy "TaskCracker.Addin.reg"
$hkcuReg = Join-Path $deploy "TaskCracker.Addin.HKCU.reg"

& $regasm $dll /codebase /regfile:$regfile | Out-Null
if (-not (Test-Path $regfile)) { throw "regasm failed to write registration file." }

$hkcu = (Get-Content $regfile -Raw) -replace 'HKEY_CLASSES_ROOT', 'HKEY_CURRENT_USER\Software\Classes'
Set-Content -Path $hkcuReg -Value $hkcu -Encoding Unicode
reg import $hkcuReg | Out-Null

$codeBase = ([Uri]$dll).AbsoluteUri
foreach ($clsid in @(
  '{C9E5A13B-2D6F-4C8E-9A0B-1F2E3D4C5B6A}',
  '{B8D4F02A-1C5E-4A9B-8F3D-7E6C5B4A3921}'
)) {
  foreach ($sub in @("InprocServer32", "InprocServer32\1.0.0.0")) {
    $p = "HKCU:\Software\Classes\CLSID\$clsid\$sub"
    if (Test-Path $p) { Set-ItemProperty -Path $p -Name "CodeBase" -Value $codeBase }
  }
}

$progId = "TaskCrackerClone.Connect"
$key = "HKCU:\Software\Microsoft\Office\Outlook\Addins\$progId"
New-Item -Path $key -Force | Out-Null
Set-ItemProperty -Path $key -Name "FriendlyName" -Value "TaskCracker Clone"
Set-ItemProperty -Path $key -Name "Description" -Value "Urgency / importance matrix for Outlook tasks"
Set-ItemProperty -Path $key -Name "LoadBehavior" -Type DWord -Value 3
Set-ItemProperty -Path $key -Name "CommandLineSafe" -Type DWord -Value 0

$doNotDisable = "HKCU:\Software\Microsoft\Office\16.0\Outlook\Resiliency\DoNotDisableAddinList"
New-Item -Path $doNotDisable -Force | Out-Null
New-ItemProperty -Path $doNotDisable -Name $progId -PropertyType DWord -Value 1 -Force | Out-Null

# Avoid clashing with commercial TaskCracker if present
$orig = "HKCU:\Software\Microsoft\Office\Outlook\Addins\ADXTaskCracker.AddinModule"
if (Test-Path $orig) {
  Set-ItemProperty -Path $orig -Name "LoadBehavior" -Type DWord -Value 0
}

Copy-Item (Join-Path $src "Uninstall-TaskCrackerClone.ps1") (Join-Path $deploy "Uninstall-TaskCrackerClone.ps1") -Force -ErrorAction SilentlyContinue

Write-Host ""
Write-Host "Installed TaskCracker Clone"
Write-Host "  Folder: $deploy"
Write-Host "  CodeBase: $codeBase"
Write-Host ""
Write-Host "Next: start Classic Outlook → tab TASKCRACKER."
Write-Host "If missing: File → Options → Add-ins → COM Add-ins → enable TaskCracker Clone."
Write-Host "Uninstall: $deploy\Uninstall-TaskCrackerClone.ps1"
