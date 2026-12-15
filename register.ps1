#Requires -Version 5.1
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$deploy = Join-Path $env:LOCALAPPDATA "TaskCrackerClone"
$dll = Join-Path $deploy "TaskCracker.Addin.dll"
if (-not (Test-Path $dll)) {
  $dll = Join-Path $root "bin\TaskCracker.Addin.dll"
}
if (-not (Test-Path $dll)) { throw "Build first: .\build.ps1" }

$regasm = Join-Path $env:WINDIR "Microsoft.NET\Framework64\v4.0.30319\regasm.exe"
$regfile = Join-Path $deploy "TaskCracker.Addin.reg"
$hkcuReg = Join-Path $deploy "TaskCracker.Addin.HKCU.reg"

& $regasm $dll /codebase /regfile:$regfile
$text = Get-Content $regfile -Raw
$hkcu = $text -replace 'HKEY_CLASSES_ROOT', 'HKEY_CURRENT_USER\Software\Classes'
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

$orig = "HKCU:\Software\Microsoft\Office\Outlook\Addins\ADXTaskCracker.AddinModule"
if (Test-Path $orig) {
  Set-ItemProperty -Path $orig -Name "LoadBehavior" -Type DWord -Value 0
}

Write-Host "Registered from: $dll"
Write-Host "CodeBase: $codeBase"
Write-Host "Log: $env:LOCALAPPDATA\TaskCrackerClone\addin.log"
Write-Host "Fully quit Outlook, start again, enable TaskCracker Clone in COM Add-ins if needed."
