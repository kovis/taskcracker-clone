#Requires -Version 5.1
# Smoke-test LoadFrom under the CURRENT PowerShell bitness.
# Prefer launching via Repair-Install.cmd or:
#   %SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe -File Test-DllLoad.ps1
$ErrorActionPreference = "Continue"
Write-Host ("Is64BitOS={0} Is64BitProcess={1}" -f [Environment]::Is64BitOperatingSystem, [Environment]::Is64BitProcess)
if (-not [Environment]::Is64BitProcess) {
  $sysnative = Join-Path $env:WINDIR "Sysnative\WindowsPowerShell\v1.0\powershell.exe"
  if (Test-Path $sysnative) {
    Write-Host "Re-launching 64-bit PowerShell..."
    & $sysnative -NoProfile -ExecutionPolicy Bypass -File $MyInvocation.MyCommand.Path
    exit $LASTEXITCODE
  }
  Write-Host "FAIL: 32-bit PowerShell cannot LoadFrom x64 TaskCracker.Addin.dll"
  pause
  exit 1
}

$dll = Join-Path $env:LOCALAPPDATA "TaskCrackerClone\TaskCracker.Addin.dll"
$ext = Join-Path $env:LOCALAPPDATA "TaskCrackerClone\Extensibility.dll"
Write-Host "DLL=$dll exists=$([bool](Test-Path $dll))"
Write-Host "EXT=$ext exists=$([bool](Test-Path $ext))"
if (Test-Path $dll) {
  Get-Item $dll | ForEach-Object {
    $zone = Get-Item $_.FullName -Stream Zone.Identifier -ErrorAction SilentlyContinue
    Write-Host ("ZoneStream=" + [bool]$zone + " Length=" + $_.Length)
  }
  try {
    Unblock-File -LiteralPath $dll -ErrorAction SilentlyContinue
    $a = [Reflection.Assembly]::LoadFrom($dll)
    Write-Host ("LoadFrom OK " + $a.FullName)
    $t = $a.GetType("TaskCracker.Addin.Connect", $true)
    Write-Host ("Connect type OK " + $t.FullName)
  } catch {
    Write-Host "LoadFrom FAIL"
    Write-Host $_.Exception.ToString()
  }
}
pause
