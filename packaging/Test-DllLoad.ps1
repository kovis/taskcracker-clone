#Requires -Version 5.1
$ErrorActionPreference = "Continue"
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
