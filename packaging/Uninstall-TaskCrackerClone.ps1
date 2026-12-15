#Requires -Version 5.1
<#
.SYNOPSIS
  Unregister and remove TaskCracker Clone (per-user).
#>
$ErrorActionPreference = "Continue"

$outlookProcs = @("OUTLOOK", "olk") | ForEach-Object { Get-Process $_ -ErrorAction SilentlyContinue }
if ($outlookProcs) {
  Write-Warning "Outlook is running — close it for a clean uninstall (files may stay locked)."
}

$deploy = Join-Path $env:LOCALAPPDATA "TaskCrackerClone"
$dll = Join-Path $deploy "TaskCracker.Addin.dll"
$regasm = Join-Path $env:WINDIR "Microsoft.NET\Framework64\v4.0.30319\regasm.exe"

if ((Test-Path $dll) -and (Test-Path $regasm)) {
  $unreg = Join-Path $deploy "TaskCracker.Addin.unreg.reg"
  & $regasm $dll /unregister /regfile:$unreg 2>$null
  if (Test-Path $unreg) {
    $t = (Get-Content $unreg -Raw) -replace 'HKEY_CLASSES_ROOT', 'HKEY_CURRENT_USER\Software\Classes'
    $p = Join-Path $deploy "TaskCracker.Addin.unreg.HKCU.reg"
    Set-Content $p $t -Encoding Unicode
    reg import $p | Out-Null
  }
}

Remove-Item "HKCU:\Software\Microsoft\Office\Outlook\Addins\TaskCrackerClone.Connect" -Recurse -Force -ErrorAction SilentlyContinue
Remove-Item "HKCU:\Software\Classes\TaskCrackerClone.Connect" -Recurse -Force -ErrorAction SilentlyContinue
Remove-Item "HKCU:\Software\Classes\TaskCrackerClone.MatrixPane" -Recurse -Force -ErrorAction SilentlyContinue
Remove-Item "HKCU:\Software\Classes\CLSID\{C9E5A13B-2D6F-4C8E-9A0B-1F2E3D4C5B6A}" -Recurse -Force -ErrorAction SilentlyContinue
Remove-Item "HKCU:\Software\Classes\CLSID\{B8D4F02A-1C5E-4A9B-8F3D-7E6C5B4A3921}" -Recurse -Force -ErrorAction SilentlyContinue

$resiliency = "HKCU:\Software\Microsoft\Office\16.0\Outlook\Resiliency\DoNotDisableAddinList"
if (Test-Path $resiliency) {
  Remove-ItemProperty -Path $resiliency -Name "TaskCrackerClone.Connect" -ErrorAction SilentlyContinue
}

# Keep settings.json / log by default; remove binaries + chrome
if (Test-Path $deploy) {
  Get-ChildItem $deploy -File | Where-Object {
    $_.Name -match '\.(dll|exe|png|reg|ps1)$' -or $_.Name -eq 'Apply-NewDll.ps1'
  } | Remove-Item -Force -ErrorAction SilentlyContinue
  Remove-Item (Join-Path $deploy "bitmaps") -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Host "Uninstalled TaskCracker Clone registry entries."
Write-Host "Optional: delete folder $deploy to remove settings/log too."
