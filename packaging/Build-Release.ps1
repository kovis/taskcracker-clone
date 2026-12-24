#Requires -Version 5.1
<#
.SYNOPSIS
  Build add-in and produce a shareable zip: TaskCrackerClone-vX.Y.Z.zip
.EXAMPLE
  .\Build-Release.ps1
  .\Build-Release.ps1 -Version 1.0.0
#>
param(
  [string]$Version = ""
)
$ErrorActionPreference = "Stop"
$pack = Split-Path -Parent $MyInvocation.MyCommand.Path
$root = Split-Path -Parent $pack
$deploy = Join-Path $env:LOCALAPPDATA "TaskCrackerClone"
$outRoot = Join-Path $root "dist"

if (-not $Version) {
  $Version = (Get-Date -Format "yyyy.M.d")
}

& (Join-Path $pack "Test-RegistryProviderBroken.ps1")
if ($LASTEXITCODE -ne 0) { throw "Install scripts use the HKCU: provider (breaks on DLP PCs) — see Test-RegistryProviderBroken.ps1" }

Write-Host "Building..."
& (Join-Path $root "build.ps1")
if ($LASTEXITCODE -ne 0) { throw "build.ps1 failed" }

# Prefer bin (fresh build); deploy may be locked/stale while Outlook runs
$binDll = Join-Path $root "bin\TaskCracker.Addin.dll"
$deployDll = Join-Path $deploy "TaskCracker.Addin.dll"
$deployNew = $deployDll + ".new"
$dll = $null
if (Test-Path $binDll) { $dll = $binDll }
elseif (Test-Path $deployNew) { $dll = $deployNew }
elseif (Test-Path $deployDll) { $dll = $deployDll }
if (-not $dll) { throw "DLL not found after build" }
Write-Host "Packaging DLL: $dll"

$stageName = "TaskCrackerClone-$Version"
$stage = Join-Path $outRoot $stageName
if (Test-Path $stage) { Remove-Item $stage -Recurse -Force }
New-Item -ItemType Directory -Force -Path $stage, (Join-Path $stage "bitmaps") | Out-Null

Copy-Item $dll (Join-Path $stage "TaskCracker.Addin.dll") -Force
$extCandidates = @(
  (Join-Path $deploy "Extensibility.dll"),
  (Join-Path $root "lib\Extensibility.dll"),
  (Join-Path $root "bin\Extensibility.dll")
)
foreach ($e in $extCandidates) {
  if (Test-Path $e) { Copy-Item $e (Join-Path $stage "Extensibility.dll") -Force; break }
}

# Bitmaps from deploy folder
Get-ChildItem $deploy -File -Filter *.png -ErrorAction SilentlyContinue | ForEach-Object {
  Copy-Item $_.FullName (Join-Path $stage $_.Name) -Force
  Copy-Item $_.FullName (Join-Path $stage "bitmaps\$($_.Name)") -Force
}
$bmpDeploy = Join-Path $deploy "bitmaps"
if (Test-Path $bmpDeploy) {
  Get-ChildItem $bmpDeploy -File -Filter *.png | ForEach-Object {
    Copy-Item $_.FullName (Join-Path $stage $_.Name) -Force
    Copy-Item $_.FullName (Join-Path $stage "bitmaps\$($_.Name)") -Force
  }
}

Copy-Item (Join-Path $pack "Install-TaskCrackerClone.ps1") $stage -Force
Copy-Item (Join-Path $pack "Uninstall-TaskCrackerClone.ps1") $stage -Force
Copy-Item (Join-Path $pack "Repair-Install.cmd") $stage -Force -ErrorAction SilentlyContinue
Copy-Item (Join-Path $pack "Test-DllLoad.ps1") $stage -Force -ErrorAction SilentlyContinue

# Optional desktop host + icon (if present after build)
foreach ($extra in @("TaskCracker.exe", "TaskCracker.ico")) {
  foreach ($c in @((Join-Path $root "bin\$extra"), (Join-Path $deploy $extra), (Join-Path $root "TaskCracker.Addin\$extra"))) {
    if (Test-Path -LiteralPath $c) {
      Copy-Item -LiteralPath $c -Destination (Join-Path $stage $extra) -Force
      break
    }
  }
}

$readme = @"
TaskCracker Clone $Version — Classic Outlook COM add-in
=====================================================

Requirements
- Windows 10/11 x64
- Classic Outlook (desktop Win32) — NOT the new Outlook app
- .NET Framework 4.8 (usually already installed)

Install paths (same on every PC — never hardcode a drive letter)
  Files:    %LOCALAPPDATA%\TaskCrackerClone
            e.g. C:\Users\<you>\AppData\Local\TaskCrackerClone
  Settings: %LOCALAPPDATA%\TaskCrackerClone\settings.json
  Registry (current user only):
    HKCU\Software\Microsoft\Office\Outlook\Addins\TaskCrackerClone.Connect
    HKCU\Software\Classes\CLSID\{C9E5A13B-...}  CodeBase → file:///.../TaskCracker.Addin.dll

Install (per user, no admin)
1. Fully quit Outlook (check tray).
2. Right-click Install-TaskCrackerClone.ps1 → Run with PowerShell
   or in PowerShell:
     Set-ExecutionPolicy -Scope Process Bypass
     .\Install-TaskCrackerClone.ps1
3. Start Outlook → ribbon tab TASKCRACKER.

Or build Setup.exe (Inno Setup 6):
  ISCC.exe packaging\TaskCrackerClone.iss
  → dist\TaskCrackerClone-Setup-$Version.exe

If the tab is missing: File → Options → Add-ins → COM Add-ins →
enable "TaskCracker Clone".

Uninstall
  .\Uninstall-TaskCrackerClone.ps1
"@
Set-Content -Path (Join-Path $stage "README.txt") -Value $readme -Encoding UTF8

$zip = Join-Path $outRoot "$stageName.zip"
if (Test-Path $zip) { Remove-Item $zip -Force }
Add-Type -AssemblyName System.IO.Compression.FileSystem
[System.IO.Compression.ZipFile]::CreateFromDirectory($stage, $zip)

$iscc = @(
  "$env:LOCALAPPDATA\Programs\Inno Setup 7\ISCC.exe",
  "$env:ProgramFiles\Inno Setup 7\ISCC.exe",
  "${env:ProgramFiles(x86)}\Inno Setup 7\ISCC.exe",
  "${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe",
  "$env:ProgramFiles\Inno Setup 6\ISCC.exe",
  "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe"
) | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1

Write-Host ""
Write-Host "Release ready:"
Write-Host "  Folder: $stage"
Write-Host "  Zip:    $zip"
if ($iscc) {
  Write-Host "Compiling Setup.exe with Inno Setup..."
  & $iscc (Join-Path $pack "TaskCrackerClone.iss")
  if ($LASTEXITCODE -eq 0) {
    Write-Host "  Setup:  $(Join-Path $outRoot "TaskCrackerClone-Setup-$Version.exe")"
  }
} else {
  Write-Host ""
  Write-Host "Share the zip, or install Inno Setup 6 and compile Setup.exe:"
  Write-Host "  https://jrsoftware.org/isinfo.php"
  Write-Host "  & `"${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe`" packaging\TaskCrackerClone.iss"
}
