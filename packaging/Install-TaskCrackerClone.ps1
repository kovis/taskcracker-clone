#Requires -Version 5.1
<#
.SYNOPSIS
  Install TaskCracker Clone COM add-in for Classic Outlook (per-user, no admin).
.DESCRIPTION
  Preflight + register + verify. Exit codes:
    0  OK
    1  generic failure
    2  Outlook still running
    3  missing DLL / package incomplete
    4  .NET Framework 4.8 (x64) missing
    5  Classic Outlook 32-bit (add-in is x64-only)
    6  Classic Outlook not found (New Outlook only / no desktop Outlook)
    7  registration or post-verify failed
.NOTES
  Classic Win32 Outlook only — not the new Outlook Store app (olk).
  Does NOT call regasm (hangs on some Office Click-to-Run PCs). Writes HKCU COM keys directly.
#>
[CmdletBinding()]
param(
  [switch]$Quiet
)

$ErrorActionPreference = "Stop"
$ProgressPreference = "SilentlyContinue"

$src = Split-Path -Parent $MyInvocation.MyCommand.Path
$deploy = Join-Path $env:LOCALAPPDATA "TaskCrackerClone"
$dllName = "TaskCracker.Addin.dll"
$srcDll = Join-Path $src $dllName
$logPath = Join-Path $deploy "install-log.txt"
$progId = "TaskCrackerClone.Connect"
# HKCU is written only via Microsoft.Win32.Registry, never the HKCU: provider.
# On some corp PCs (e.g. InfoWatch DLP) enumerating HKCU\Software fails with
# ERROR_MORE_DATA (0x800700EA), and New-Item for a new HKCU key depends on it.
$addinRel = "Software\Microsoft\Office\Outlook\Addins\$progId"
$addinKeyDisplay = "HKCU\$addinRel"

function Write-Log([string]$msg) {
  $line = "[{0:yyyy-MM-dd HH:mm:ss}] {1}" -f (Get-Date), $msg
  try {
    $dir = Split-Path -Parent $logPath
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Force -Path $dir | Out-Null }
    Add-Content -Path $logPath -Value $line -Encoding UTF8
  } catch { }
  if (-not $Quiet) { Write-Host $line }
}

function Fail([int]$code, [string]$msg) {
  Write-Log "FAIL ($code): $msg"
  if (-not $Quiet) {
    try {
      Add-Type -AssemblyName System.Windows.Forms -ErrorAction SilentlyContinue
      [System.Windows.Forms.MessageBox]::Show(
        $msg + "`n`nLog: $logPath",
        "TaskCracker Clone — installation failed",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
    } catch { }
  }
  exit $code
}

# Last resort: unhandled errors must still end the log with FAIL, not stop silently.
trap {
  $detail = $_.Exception.ToString()
  if ($_.InvocationInfo) { $detail += "`nAt: " + $_.InvocationInfo.PositionMessage }
  Fail 1 "Unexpected installer error:`n$detail"
}

function Get-PeMachine([string]$path) {
  # 0x14c = i386, 0x8664 = AMD64
  $fs = [System.IO.File]::OpenRead($path)
  try {
    $br = New-Object System.IO.BinaryReader($fs)
    $fs.Seek(0x3C, 'Begin') | Out-Null
    $pe = $br.ReadUInt32()
    $fs.Seek($pe + 4, 'Begin') | Out-Null
    return $br.ReadUInt16()
  } finally { $fs.Dispose() }
}

function Find-ClassicOutlookExe {
  $candidates = @()
  foreach ($hive in @("HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE",
                     "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE")) {
    try {
      $p = (Get-ItemProperty -Path $hive -ErrorAction Stop).'(default)'
      if ($p -and (Test-Path -LiteralPath $p)) { $candidates += $p }
    } catch { }
  }
  foreach ($root in @(
      "${env:ProgramFiles}\Microsoft Office",
      "${env:ProgramFiles(x86)}\Microsoft Office",
      "${env:ProgramFiles}\Microsoft Office\root\Office16",
      "${env:ProgramFiles(x86)}\Microsoft Office\root\Office16"
    )) {
    if (-not (Test-Path $root)) { continue }
    Get-ChildItem -Path $root -Filter OUTLOOK.EXE -Recurse -ErrorAction SilentlyContinue |
      Select-Object -First 3 -ExpandProperty FullName |
      ForEach-Object { $candidates += $_ }
  }
  $candidates | Select-Object -Unique
}

function Test-NewOutlookPresent {
  try {
    if (@(Get-Process "olk" -ErrorAction SilentlyContinue).Count -gt 0) { return $true }
    if (Test-Path "$env:LOCALAPPDATA\Microsoft\Olk") { return $true }
  } catch { }
  # Get-AppxPackage can hang under some policies — skip
  return $false
}

function Set-RegDefault([string]$RelativePath, [string]$Value) {
  # PS "(default)" is unreliable — write unnamed value via .NET
  $key = [Microsoft.Win32.Registry]::CurrentUser.CreateSubKey($RelativePath)
  try { $key.SetValue($null, $Value) }
  finally { $key.Close() }
}

function Set-RegString([string]$RelativePath, [string]$Name, [string]$Value) {
  $key = [Microsoft.Win32.Registry]::CurrentUser.CreateSubKey($RelativePath)
  try { $key.SetValue($Name, $Value, [Microsoft.Win32.RegistryValueKind]::String) }
  finally { $key.Close() }
}

function Set-RegDword([string]$RelativePath, [string]$Name, [int]$Value) {
  $key = [Microsoft.Win32.Registry]::CurrentUser.CreateSubKey($RelativePath)
  try { $key.SetValue($Name, $Value, [Microsoft.Win32.RegistryValueKind]::DWord) }
  finally { $key.Close() }
}

function Test-RegKey([string]$RelativePath) {
  $key = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($RelativePath)
  if ($null -eq $key) { return $false }
  $key.Close()
  return $true
}

function Get-RegValue([string]$RelativePath, [string]$Name) {
  $key = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($RelativePath)
  if ($null -eq $key) { return $null }
  try { return $key.GetValue($Name) }
  finally { $key.Close() }
}

function Register-DotNetComClass {
  param(
    [Parameter(Mandatory)][string]$ProgId,
    [Parameter(Mandatory)][string]$Clsid,
    [Parameter(Mandatory)][string]$ClassName,
    [Parameter(Mandatory)][string]$AssemblyFullName,
    [Parameter(Mandatory)][string]$CodeBase,
    [string]$VersionLeaf
  )
  $clsid = $Clsid.Trim('{}')
  $progRel = "Software\Classes\$ProgId"
  $clsidRel = "Software\Classes\CLSID\{$clsid}"
  $inprocRel = "$clsidRel\InprocServer32"
  $inprocVerRel = "$inprocRel\$VersionLeaf"
  $netCatRel = "$clsidRel\Implemented Categories\{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}"

  Set-RegDefault $progRel $ClassName
  Set-RegDefault "$progRel\CLSID" "{$clsid}"

  Set-RegDefault $clsidRel $ClassName
  Set-RegDefault $inprocRel "mscoree.dll"
  Set-RegString $inprocRel "ThreadingModel" "Both"
  Set-RegString $inprocRel "Class" $ClassName
  Set-RegString $inprocRel "Assembly" $AssemblyFullName
  Set-RegString $inprocRel "RuntimeVersion" "v4.0.30319"
  Set-RegString $inprocRel "CodeBase" $CodeBase

  Set-RegString $inprocVerRel "Class" $ClassName
  Set-RegString $inprocVerRel "Assembly" $AssemblyFullName
  Set-RegString $inprocVerRel "RuntimeVersion" "v4.0.30319"
  Set-RegString $inprocVerRel "CodeBase" $CodeBase

  Set-RegDefault "$clsidRel\ProgId" $ProgId
  [void][Microsoft.Win32.Registry]::CurrentUser.CreateSubKey($netCatRel).Close()
}

function Clear-OutlookResiliency([string]$AddinProgId) {
  foreach ($officeVer in @("16.0", "15.0")) {
    $base = "Software\Microsoft\Office\$officeVer\Outlook\Resiliency"
    foreach ($list in @("DisabledItems", "CrashingAddinList", "NotificationReminderAddinData")) {
      $rel = "$base\$list"
      if (-not (Test-RegKey $rel)) { continue }
      try {
        # Binary blobs — wipe list so Outlook retries our add-in
        [Microsoft.Win32.Registry]::CurrentUser.DeleteSubKeyTree($rel, $false)
        Write-Log "Cleared resiliency $officeVer\$list"
      } catch {
        Write-Log "WARN: cannot clear resiliency $officeVer\$list : $($_.Exception.Message)"
      }
    }
    Set-RegDword "$base\DoNotDisableAddinList" $AddinProgId 1
  }
}

function Get-PowerShell64Path {
  # 32-bit hosts (Inno Setup, SysWOW64) must use Sysnative → real System32 x64 PowerShell.
  # Loading our /platform:x64 DLL in 32-bit PS throws BadImageFormatException.
  $sysnative = Join-Path $env:WINDIR "Sysnative\WindowsPowerShell\v1.0\powershell.exe"
  if (Test-Path -LiteralPath $sysnative) { return $sysnative }
  $system32 = Join-Path $env:WINDIR "System32\WindowsPowerShell\v1.0\powershell.exe"
  if (Test-Path -LiteralPath $system32) { return $system32 }
  return $null
}

# --- preflight ---
New-Item -ItemType Directory -Force -Path $deploy, (Join-Path $deploy "bitmaps") | Out-Null
Write-Log "=== TaskCracker Clone install start ==="
Write-Log "User=$env:USERNAME Computer=$env:COMPUTERNAME"
Write-Log "Source=$src"
Write-Log ("Is64BitOS={0} Is64BitProcess={1} PSEdition={2}" -f `
  [Environment]::Is64BitOperatingSystem, [Environment]::Is64BitProcess, $PSVersionTable.PSEdition)

# Add-in DLL is x64-only — never run registration under WOW64 PowerShell
if (-not [Environment]::Is64BitProcess) {
  if (-not [Environment]::Is64BitOperatingSystem) {
    Fail 5 "64-bit Windows is required. TaskCracker Clone is an x64 Outlook add-in."
  }
  $ps64 = Get-PowerShell64Path
  if (-not $ps64) {
    Fail 7 "Could not find 64-bit PowerShell (System32). Open an x64 PowerShell and run Install-TaskCrackerClone.ps1 again."
  }
  Write-Log "Re-launching under 64-bit PowerShell: $ps64"
  $argList = @(
    "-NoProfile",
    "-ExecutionPolicy", "Bypass",
    "-File", $MyInvocation.MyCommand.Path
  )
  if ($Quiet) { $argList += "-Quiet" }
  $p = Start-Process -FilePath $ps64 -ArgumentList $argList -Wait -PassThru -NoNewWindow
  exit $p.ExitCode
}

if (-not (Test-Path -LiteralPath $srcDll)) {
  Fail 3 "Missing $dllName next to the installer package. Re-download the full Setup / zip."
}

function Get-OutlookProcesses {
  @("OUTLOOK", "olk") | ForEach-Object { Get-Process $_ -ErrorAction SilentlyContinue }
}

function Stop-OutlookForInstall {
  $procs = @(Get-OutlookProcesses)
  if ($procs.Count -eq 0) { return $true }
  Write-Log ("Outlook still running: " + (($procs | ForEach-Object { $_.ProcessName + "#" + $_.Id }) -join ", "))
  Write-Log "Trying to close Outlook automatically..."
  foreach ($p in $procs) {
    try {
      # Soft close first (saves profiles)
      $p.CloseMainWindow() | Out-Null
    } catch { }
  }
  $deadline = (Get-Date).AddSeconds(12)
  while ((Get-Date) -lt $deadline) {
    Start-Sleep -Milliseconds 500
    if (@(Get-OutlookProcesses).Count -eq 0) {
      Write-Log "Outlook closed gracefully"
      return $true
    }
  }
  # Force kill leftovers (tray / hung)
  foreach ($p in @(Get-OutlookProcesses)) {
    try {
      Write-Log ("Force stop " + $p.ProcessName + " pid=" + $p.Id)
      Stop-Process -Id $p.Id -Force -ErrorAction Stop
    } catch {
      Write-Log ("Force stop failed: " + $_.Exception.Message)
    }
  }
  Start-Sleep -Seconds 2
  $left = @(Get-OutlookProcesses)
  if ($left.Count -eq 0) {
    Write-Log "Outlook stopped"
    return $true
  }
  Write-Log ("Still running: " + (($left | ForEach-Object { $_.ProcessName + "#" + $_.Id }) -join ", "))
  return $false
}

if (-not (Stop-OutlookForInstall)) {
  Fail 2 "Outlook is still running. Fully quit Classic Outlook (and tray icon), then run Setup again."
}

# Prefer Release DWORD (4.8 = 528040+); folder v4.0.30319 alone can be an older 4.x
$netRelease = 0
try {
  $netRelease = [int](Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full" -Name Release -ErrorAction Stop).Release
} catch { }
Write-Log "DotNetRelease=$netRelease"
if ($netRelease -lt 528040) {
  Fail 4 ".NET Framework 4.8 not found (Release=$netRelease). Run TaskCrackerClone-Setup — it can download and install .NET 4.8 (admin/UAC), or install manually:`nhttps://dotnet.microsoft.com/download/dotnet-framework/net48"
}

$outlookExes = @(Find-ClassicOutlookExe)
if ($outlookExes.Count -eq 0) {
  $hint = ""
  if (Test-NewOutlookPresent) {
    $hint = "`nDetected signs of the new Outlook (Store). This add-in works only with Classic Outlook (Win32)."
  }
  Fail 6 ("Classic Outlook (OUTLOOK.EXE) was not found.$hint`nInstall Classic Microsoft 365 / Office Outlook, turn off 'New Outlook', then retry.")
}

$outlookExe = $outlookExes[0]
Write-Log "ClassicOutlook=$outlookExe"
try {
  $machine = Get-PeMachine $outlookExe
} catch {
  Write-Log "WARN: cannot read PE header: $($_.Exception.Message)"
  $machine = 0x8664
}
Write-Log ("OutlookPE=0x{0:X}" -f $machine)
if ($machine -eq 0x14C) {
  Fail 5 "Your Classic Outlook is 32-bit. TaskCracker Clone is 64-bit only.`nInstall 64-bit Microsoft 365 / Office Outlook, then retry."
}

# --- copy files (skip when Setup already extracted into %LOCALAPPDATA%\TaskCrackerClone) ---
$srcFull = [System.IO.Path]::GetFullPath($src).TrimEnd('\')
$deployFull = [System.IO.Path]::GetFullPath($deploy).TrimEnd('\')
$sameDir = [string]::Equals($srcFull, $deployFull, [StringComparison]::OrdinalIgnoreCase)
Write-Log "Deploy=$deployFull sameDir=$sameDir"

if (-not $sameDir) {
  try {
    Copy-Item $srcDll (Join-Path $deploy $dllName) -Force
    $ext = Join-Path $src "Extensibility.dll"
    if (Test-Path $ext) { Copy-Item $ext (Join-Path $deploy "Extensibility.dll") -Force }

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
  } catch {
    Fail 7 "Failed to copy files into $deployFull : $($_.Exception.Message)"
  }
} else {
  Write-Log "Skip copy — package already in deploy folder (Inno Setup)."
  # Ensure bitmaps\ mirror exists for runtime LoadIcon paths
  $bmpDir = Join-Path $deploy "bitmaps"
  if (-not (Test-Path $bmpDir)) { New-Item -ItemType Directory -Force -Path $bmpDir | Out-Null }
  Get-ChildItem $deploy -File -Filter *.png -ErrorAction SilentlyContinue | ForEach-Object {
    $dest = Join-Path $bmpDir $_.Name
    if (-not (Test-Path $dest)) {
      Copy-Item $_.FullName $dest -Force -ErrorAction SilentlyContinue
    }
  }
}

if (-not (Test-Path -LiteralPath (Join-Path $deploy $dllName))) {
  Fail 3 "DLL missing after copy step: $(Join-Path $deploy $dllName)"
}

$dll = Join-Path $deploy $dllName
$extDll = Join-Path $deploy "Extensibility.dll"
if (-not (Test-Path -LiteralPath $extDll)) {
  Fail 3 "Missing Extensibility.dll next to the add-in (required dependency)."
}

# Downloaded Setup/zip often marks files as from Internet → Outlook fails with
# «runtime error while loading the add-in». Always unblock the deploy folder.
try {
  Get-ChildItem -LiteralPath $deploy -Recurse -File -ErrorAction SilentlyContinue |
    ForEach-Object { Unblock-File -LiteralPath $_.FullName -ErrorAction SilentlyContinue }
  Write-Log "Unblocked files under deploy folder"
} catch {
  Write-Log "Unblock-File warn: $($_.Exception.Message)"
}

# Metadata only — does not need Outlook PIAs
try {
  $asmName = [System.Reflection.AssemblyName]::GetAssemblyName($dll)
} catch {
  Fail 7 "Cannot read assembly name from DLL: $($_.Exception.Message)"
}

# Prove the CLR can actually load Connect (catches missing deps / bad image)
Write-Log "LoadFrom smoke test (x64 process)..."
try {
  $peDll = Get-PeMachine $dll
  Write-Log ("AddinPE=0x{0:X}" -f $peDll)
  if ($peDll -eq 0x14C) {
    Fail 7 "TaskCracker.Addin.dll is 32-bit but this build must be x64. Re-download Setup."
  }
  $loaded = [System.Reflection.Assembly]::LoadFrom($dll)
  $connectType = $loaded.GetType("TaskCracker.Addin.Connect", $true)
  if ($null -eq $connectType) { throw "Type TaskCracker.Addin.Connect not found in assembly" }
  Write-Log ("LoadFrom OK: " + $loaded.FullName)
} catch {
  $detail = $_.Exception.ToString()
  if ($_.Exception.InnerException) { $detail += "`nInner: " + $_.Exception.InnerException.ToString() }
  Write-Log "LoadFrom FAIL: $detail"
  $hint = ""
  if ($detail -match "BadImageFormat") {
    $hint = "`n`nBadImageFormat = wrong CPU architecture (32-bit host vs x64 DLL, or 32-bit Outlook).`n" +
      "Use 64-bit Classic Outlook and Repair-Install.cmd from Setup 2.4.11+."
  }
  Fail 7 "Outlook cannot load the add-in DLL (same error as COM «runtime error while loading»).$hint`n$detail"
}
$ver = $asmName.Version.ToString()
$assemblyFull = "{0}, Version={1}, Culture=neutral, PublicKeyToken=null" -f $asmName.Name, $ver
$codeBase = ([Uri]$dll).AbsoluteUri
Write-Log "Assembly=$assemblyFull"
Write-Log "CodeBase=$codeBase"
Write-Log "Registering COM (HKCU, no regasm)..."

try {
  Register-DotNetComClass -ProgId "TaskCrackerClone.Connect" `
    -Clsid "C9E5A13B-2D6F-4C8E-9A0B-1F2E3D4C5B6A" `
    -ClassName "TaskCracker.Addin.Connect" `
    -AssemblyFullName $assemblyFull -CodeBase $codeBase -VersionLeaf $ver

  Register-DotNetComClass -ProgId "TaskCrackerClone.MatrixPane" `
    -Clsid "B8D4F02A-1C5E-4A9B-8F3D-7E6C5B4A3921" `
    -ClassName "TaskCracker.Addin.UI.MatrixPaneControl" `
    -AssemblyFullName $assemblyFull -CodeBase $codeBase -VersionLeaf $ver
} catch {
  Fail 7 "HKCU COM registration failed:`n$($_.Exception.ToString())"
}
Write-Log "COM keys written"

try {
  Set-RegString $addinRel "FriendlyName" "TaskCracker Clone"
  Set-RegString $addinRel "Description" "Urgency / importance matrix for Outlook tasks"
  Set-RegDword $addinRel "LoadBehavior" 3
  Set-RegDword $addinRel "CommandLineSafe" 0
  Write-Log "Outlook add-in key written: $addinKeyDisplay"
} catch {
  Fail 7 "Writing Outlook add-in key $addinKeyDisplay failed:`n$($_.Exception.ToString())"
}

try {
  Clear-OutlookResiliency $progId
  # Ensure LoadBehavior stays 3 after resiliency wipe
  Set-RegDword $addinRel "LoadBehavior" 3
  Write-Log "Resiliency DoNotDisableAddinList set (16.0, 15.0)"
} catch {
  Fail 7 "Outlook resiliency registry update failed:`n$($_.Exception.ToString())"
}

$origRel = "Software\Microsoft\Office\Outlook\Addins\ADXTaskCracker.AddinModule"
try {
  if (Test-RegKey $origRel) {
    Set-RegDword $origRel "LoadBehavior" 0
    Write-Log "Disabled commercial ADXTaskCracker add-in (LoadBehavior=0)"
  }
} catch {
  Write-Log "WARN: cannot disable ADXTaskCracker add-in: $($_.Exception.Message)"
}

Copy-Item (Join-Path $src "Uninstall-TaskCrackerClone.ps1") (Join-Path $deploy "Uninstall-TaskCrackerClone.ps1") -Force -ErrorAction SilentlyContinue
Copy-Item (Join-Path $src "Install-TaskCrackerClone.ps1") (Join-Path $deploy "Install-TaskCrackerClone.ps1") -Force -ErrorAction SilentlyContinue
Copy-Item (Join-Path $src "Repair-Install.cmd") (Join-Path $deploy "Repair-Install.cmd") -Force -ErrorAction SilentlyContinue
Copy-Item (Join-Path $src "Test-DllLoad.ps1") (Join-Path $deploy "Test-DllLoad.ps1") -Force -ErrorAction SilentlyContinue

# --- verify ---
$errors = @()
if (-not (Test-Path -LiteralPath $dll)) { $errors += "DLL missing at $dll" }
if (-not (Test-RegKey $addinRel)) { $errors += "Add-in registry key missing: $addinKeyDisplay" }
else {
  $lb = Get-RegValue $addinRel "LoadBehavior"
  if ($null -eq $lb -or [int]$lb -ne 3) { $errors += "LoadBehavior=$lb (expected 3)" }
  else { Write-Log "LoadBehavior=3 OK" }
}
$clsidRel = "Software\Classes\CLSID\{C9E5A13B-2D6F-4C8E-9A0B-1F2E3D4C5B6A}\InprocServer32"
$clsidKey = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($clsidRel)
if ($null -eq $clsidKey) { $errors += "CLSID Connect not registered under HKCU\Software\Classes" }
else {
  try {
    $cb = [string]$clsidKey.GetValue("CodeBase")
    $server = [string]$clsidKey.GetValue($null)
    if ([string]::IsNullOrWhiteSpace($cb)) { $errors += "CodeBase empty on Connect CLSID" }
    else { Write-Log "CodeBase=$cb" }
    if ($server -ne "mscoree.dll") { $errors += "InprocServer32 default='$server' (expected mscoree.dll)" }
    else { Write-Log "InprocServer32=mscoree.dll OK" }
  } finally { $clsidKey.Close() }
}

if ($errors.Count -gt 0) {
  Fail 7 ("Post-install verification failed:`n - " + ($errors -join "`n - "))
}

$verifyPath = Join-Path $deploy "install-ok.txt"
@"
OK $(Get-Date -Format o)
Outlook=$outlookExe
PE=0x$('{0:X}' -f $machine)
DLL=$dll
LoadBehavior=3
"@ | Set-Content -Path $verifyPath -Encoding UTF8

Write-Log "VERIFY OK"
Write-Log "Next: start Classic Outlook → tab TASKCRACKER"
if (-not $Quiet) {
  Write-Host ""
  Write-Host "Installed TaskCracker Clone"
  Write-Host "  Folder: $deploy"
  Write-Host "  Log:    $logPath"
  Write-Host ""
  Write-Host "Open Classic Outlook → TASKCRACKER tab."
  Write-Host "If missing: File → Options → Add-ins → COM Add-ins → enable TaskCracker Clone."
}
exit 0
