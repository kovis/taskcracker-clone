#Requires -Version 5.1
<#
.SYNOPSIS
  Regression test: install must reach VERIFY OK when the PowerShell HKCU: provider is broken.
.DESCRIPTION
  Reproduces corp PCs (InfoWatch DLP) where enumerating HKCU\Software throws
  IOException ERROR_MORE_DATA (0x800700EA), so New-Item cannot create new HKCU keys.

  Always: static check that Install/Uninstall scripts do not use the HKCU: provider.
  -RunInstall: removes the add-in key, then runs Install-TaskCrackerClone.ps1 from
  -PackageDir in x64 PowerShell with registry cmdlets shadowed to throw 0x800700EA
  on any HKCU path. Real install into %LOCALAPPDATA%\TaskCrackerClone — closes Outlook.
.EXAMPLE
  .\Test-RegistryProviderBroken.ps1
  .\Test-RegistryProviderBroken.ps1 -RunInstall -PackageDir ..\dist\TaskCrackerClone-2.4.15
#>
param(
  [switch]$RunInstall,
  [string]$PackageDir = ""
)
$ErrorActionPreference = "Stop"
$pack = Split-Path -Parent $MyInvocation.MyCommand.Path
$failures = @()

# --- static check ---
$providerPattern = 'HKCU:|Registry::HKEY_CURRENT_USER'
foreach ($name in @("Install-TaskCrackerClone.ps1", "Uninstall-TaskCrackerClone.ps1", "Repair-Install.cmd")) {
  $path = Join-Path $pack $name
  $n = 0
  foreach ($line in Get-Content -LiteralPath $path) {
    $n++
    if ($line -match '^\s*(#|::|rem\s)') { continue }
    if ($line -match $providerPattern) { $failures += "${name}:${n}: HKCU provider use: $($line.Trim())" }
  }
}
if ($failures.Count -eq 0) { Write-Host "STATIC OK: no HKCU: provider use in install/uninstall/repair scripts" }

if (-not $RunInstall) {
  if ($failures.Count -gt 0) { $failures | ForEach-Object { Write-Host "FAIL $_" }; exit 1 }
  exit 0
}

# --- runtime check ---
if (-not $PackageDir) { throw "-PackageDir is required with -RunInstall (folder with TaskCracker.Addin.dll + scripts)" }
$PackageDir = (Resolve-Path -LiteralPath $PackageDir).Path
$install = Join-Path $PackageDir "Install-TaskCrackerClone.ps1"
if (-not (Test-Path -LiteralPath $install)) { throw "Not found: $install" }

$progId = "TaskCrackerClone.Connect"
$addinRel = "Software\Microsoft\Office\Outlook\Addins\$progId"
$hkcu = [Microsoft.Win32.Registry]::CurrentUser

# Start from scratch: install must create these keys itself.
$hkcu.DeleteSubKeyTree($addinRel, $false)
foreach ($ver in @("16.0", "15.0")) {
  $rel = "Software\Microsoft\Office\$ver\Outlook\Resiliency\DoNotDisableAddinList"
  $key = $hkcu.OpenSubKey($rel, $true)
  if ($null -eq $key) { continue }
  try {
    $key.DeleteValue($progId, $false)
    $empty = ($key.ValueCount -eq 0 -and $key.SubKeyCount -eq 0)
  } finally { $key.Close() }
  if ($empty) { $hkcu.DeleteSubKeyTree($rel, $false) }
}

$shim = @'
function global:Test-HkcuArg($argList) {
  foreach ($a in $argList) {
    foreach ($s in @($a)) {
      if ("$s" -match '^(HKCU:|(Microsoft\.PowerShell\.Core\\)?Registry::HKEY_CURRENT_USER)') { return $true }
    }
  }
  return $false
}
function global:Throw-MoreData([string]$cmd) {
  $ex = New-Object System.IO.IOException("Simulated ERROR_MORE_DATA in $cmd (HKCU provider broken)", -2147024662)
  throw $ex
}
foreach ($cmd in @("New-Item", "Get-ChildItem", "Set-ItemProperty", "New-ItemProperty", "Get-ItemProperty",
                   "Remove-Item", "Remove-ItemProperty", "Test-Path", "Get-Item")) {
  $body = @"
if (Test-HkcuArg `$args) { Throw-MoreData '$cmd' }
if (`$MyInvocation.ExpectingInput) { `$input | Microsoft.PowerShell.Management\$cmd @args }
else { Microsoft.PowerShell.Management\$cmd @args }
"@
  Set-Item -Path "function:global:$cmd" -Value ([scriptblock]::Create($body))
}
'@

$boot = Join-Path ([System.IO.Path]::GetTempPath()) "tc-broken-hkcu-test.ps1"
Set-Content -LiteralPath $boot -Encoding UTF8 -Value @"
$shim
try { Get-ChildItem HKCU:\Software | Out-Null; Write-Host 'SHIM NOT ACTIVE'; exit 99 } catch { Write-Host "Shim active: `$(`$_.Exception.Message)" }
& '$install' -Quiet
exit `$LASTEXITCODE
"@

$ps64 = Join-Path $env:WINDIR "Sysnative\WindowsPowerShell\v1.0\powershell.exe"
if (-not (Test-Path -LiteralPath $ps64)) { $ps64 = Join-Path $env:WINDIR "System32\WindowsPowerShell\v1.0\powershell.exe" }

$logPath = Join-Path $env:LOCALAPPDATA "TaskCrackerClone\install-log.txt"
$logLinesBefore = 0
if (Test-Path -LiteralPath $logPath) { $logLinesBefore = @(Get-Content -LiteralPath $logPath).Count }

# Native stderr (child PS, reg.exe) must not become a terminating error under redirection
$ErrorActionPreference = "Continue"
& $ps64 -NoProfile -ExecutionPolicy Bypass -File $boot
$code = $LASTEXITCODE
Remove-Item -LiteralPath $boot -Force -ErrorAction SilentlyContinue
Write-Host "Install exit code: $code"
if ($code -ne 0) { $failures += "Install exit code $code" }

$newLog = @()
if (Test-Path -LiteralPath $logPath) { $newLog = @(Get-Content -LiteralPath $logPath | Select-Object -Skip $logLinesBefore) }
if (-not ($newLog -match 'VERIFY OK')) { $failures += "No VERIFY OK in this run's install-log.txt" }

# Independent of PowerShell/.NET: reg.exe
$q = & reg.exe query "HKCU\$addinRel" /v LoadBehavior 2>&1
if ($LASTEXITCODE -ne 0 -or -not ($q -match 'REG_DWORD\s+0x3')) { $failures += "LoadBehavior!=3 under HKCU\$addinRel : $q" }
foreach ($ver in @("16.0", "15.0")) {
  $q = & reg.exe query "HKCU\Software\Microsoft\Office\$ver\Outlook\Resiliency\DoNotDisableAddinList" /v $progId 2>&1
  if ($LASTEXITCODE -ne 0) { $failures += "DoNotDisableAddinList\$progId missing for $ver" }
}

if ($failures.Count -gt 0) {
  $failures | ForEach-Object { Write-Host "FAIL $_" }
  exit 1
}
Write-Host "RUNTIME OK: install reached VERIFY OK with broken HKCU provider; LoadBehavior=3"
exit 0
