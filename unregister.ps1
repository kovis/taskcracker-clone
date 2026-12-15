#Requires -Version 5.1
$ErrorActionPreference = "Continue"
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$dll = Join-Path $root "bin\TaskCracker.Addin.dll"
$regasm = Join-Path $env:WINDIR "Microsoft.NET\Framework64\v4.0.30319\regasm.exe"
$unreg = Join-Path $root "bin\TaskCracker.Addin.unreg.reg"
if (Test-Path $dll) {
  & $regasm $dll /unregister /regfile:$unreg 2>$null
  if (Test-Path $unreg) {
    $t = (Get-Content $unreg -Raw) -replace 'HKEY_CLASSES_ROOT','HKEY_CURRENT_USER\Software\Classes'
    $p = Join-Path $root "bin\TaskCracker.Addin.unreg.HKCU.reg"
    Set-Content $p $t -Encoding Unicode
    reg import $p | Out-Null
  }
}
Remove-Item "HKCU:\Software\Microsoft\Office\Outlook\Addins\TaskCrackerClone.Connect" -Recurse -Force -ErrorAction SilentlyContinue
Remove-Item "HKCU:\Software\Classes\TaskCrackerClone.Connect" -Recurse -Force -ErrorAction SilentlyContinue
Remove-Item "HKCU:\Software\Classes\TaskCrackerClone.MatrixPane" -Recurse -Force -ErrorAction SilentlyContinue
Write-Host "Unregistered TaskCracker Clone"
