#Requires -Version 5.1
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$proj = Join-Path $root "TaskCracker.Addin"
$outDir = Join-Path $root "bin"
$lib = Join-Path $root "lib"
$deploy = Join-Path $env:LOCALAPPDATA "TaskCrackerClone"
$extractBitmaps = Join-Path (Split-Path -Parent $root) "_extract\ui-dump\bitmaps"
New-Item -ItemType Directory -Force -Path $outDir, $deploy, $lib, (Join-Path $deploy "bitmaps") | Out-Null

$csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
$fx = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319"
$outlook = (Get-ChildItem "C:\Windows\assembly\GAC_MSIL\Microsoft.Office.Interop.Outlook" -Recurse -Filter "*.dll" | Select-Object -First 1).FullName
$office = (Get-ChildItem "C:\Windows\assembly\GAC_MSIL\Office" -Recurse -Filter "OFFICE.DLL" | Select-Object -First 1).FullName
# Prefer GAC Extensibility
$extGac = "C:\Windows\assembly\GAC\Extensibility\7.0.3300.0__b03f5f7f11d50a3a\extensibility.dll"
$ext = if (Test-Path $extGac) { $extGac } else { Join-Path $lib "Extensibility.dll" }

$ribbon = Join-Path $proj "Ribbon.xml"
$dll = Join-Path $outDir "TaskCracker.Addin.dll"
$rsp = Join-Path $outDir "build.rsp"

$sources = @(
    "Properties\AssemblyInfo.cs",
    "Connect.cs",
    "SmokeTest.cs",
    "Services\I18n.cs",
    "Services\AppSettings.cs",
    "Services\AppIcon.cs",
    "Services\AddinLog.cs",
    "Services\MatrixModel.cs",
    "Services\OutlookTaskService.cs",
    "Services\OutlookStoreWatch.cs",
    "Services\UpdateCheck.cs",
    "UI\MatrixColors.cs",
    "UI\UiDpi.cs",
    "UI\MatrixGrid.cs",
    "UI\ItemMoveForm.cs",
    "UI\TaskHoverForm.cs",
    "UI\FilterPanel.cs",
    "UI\FilterForm.cs",
    "UI\SettingsForm.cs",
    "UI\UpdateForm.cs",
    "UI\MatrixPaneControl.cs"
)

$lines = New-Object System.Collections.Generic.List[string]
$lines.Add("/target:library")
$lines.Add("/platform:x64")
$lines.Add("/optimize+")
$lines.Add("/define:TRACE")
$lines.Add('/out:"' + $dll + '"')
$lines.Add('/resource:"' + $ribbon + '",TaskCracker.Addin.Ribbon.xml')
$appIco = Join-Path $proj "TaskCracker.ico"
if (-not (Test-Path -LiteralPath $appIco)) {
  & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $root "tools\Make-AppIcon.ps1")
}
if (Test-Path -LiteralPath $appIco) {
  $lines.Add('/resource:"' + $appIco + '",TaskCracker.Addin.TaskCracker.ico')
}
# Framework refs
foreach ($r in @("$fx\System.dll","$fx\System.Core.dll","$fx\System.Drawing.dll","$fx\System.Windows.Forms.dll","$fx\System.Xml.dll","$fx\System.Web.Extensions.dll")) {
  $lines.Add('/reference:"' + $r + '"')
}
# Embed Office interop (/link) so machines without PIAs in GAC still load the add-in.
# Do NOT copy interop DLLs next to the add-in — conflicts inside Outlook.
$lines.Add('/link:"' + $outlook + '"')
$lines.Add('/link:"' + $office + '"')
$lines.Add('/reference:"' + $ext + '"')
$lines.Add('/reference:"' + $fx + '\Microsoft.CSharp.dll"')
foreach ($s in $sources) {
  $lines.Add('"' + (Join-Path $proj $s) + '"')
}
[IO.File]::WriteAllLines($rsp, $lines)

Push-Location $outDir
try {
  & $csc /noconfig /nologo "@build.rsp"
  if ($LASTEXITCODE -ne 0) { throw "csc failed: $LASTEXITCODE" }
}
finally { Pop-Location }

# Deploy only our DLL + Extensibility (no Office interop copies)
$deployDll = Join-Path $deploy "TaskCracker.Addin.dll"
try {
  Copy-Item $dll $deployDll -Force
  Copy-Item $ext (Join-Path $deploy "Extensibility.dll") -Force
} catch {
  Copy-Item $dll ($deployDll + ".new") -Force
  $swapPs1 = Join-Path $deploy "Apply-NewDll.ps1"
  @'
$deploy = Join-Path $env:LOCALAPPDATA "TaskCrackerClone"
$dll = Join-Path $deploy "TaskCracker.Addin.dll"
$new = $dll + ".new"
if (-not (Test-Path $new)) { Write-Host "No .new pending"; exit 0 }
for ($i=0; $i -lt 40; $i++) {
  try {
    if (Test-Path $dll) { Copy-Item $dll ($dll + ".old") -Force -ErrorAction SilentlyContinue }
    Copy-Item $new $dll -Force
    Remove-Item $new -Force
    Write-Host "Swapped TaskCracker.Addin.dll from .new — start Outlook."
    exit 0
  } catch { Start-Sleep -Seconds 1 }
}
Write-Host "Still locked — close Outlook completely and re-run Apply-NewDll.ps1"
exit 1
'@ | Set-Content -LiteralPath $swapPs1 -Encoding UTF8
  Write-Warning "Deploy DLL locked (Outlook running?). Wrote TaskCracker.Addin.dll.new — close Outlook, then run: $swapPs1"
}
# Remove stale conflicting interops from deploy/bin if present
Remove-Item (Join-Path $deploy "Office.dll") -Force -ErrorAction SilentlyContinue
Remove-Item (Join-Path $deploy "Microsoft.Office.Interop.Outlook.dll") -Force -ErrorAction SilentlyContinue
Remove-Item (Join-Path $outDir "Office.dll") -Force -ErrorAction SilentlyContinue
Remove-Item (Join-Path $outDir "Microsoft.Office.Interop.Outlook.dll") -Force -ErrorAction SilentlyContinue

# Copy original chrome bitmaps next to DLL (filter funnel + task icons)
$bitmapNames = @(
  "filter.png", "filter_gr.png",
  "icon_task_16.png", "icon_task_20.png", "task_16.png", "task_20.png",
  "mail_16.png", "mail_20.png", "event_16.png",
  "delegated_16.png", "user_16.png", "icon_alarm_16.png",
  "notstarted_16.png", "inprogress_16.png", "waiting_16.png", "paused_16.png",
  "taskcracker_icon_recurrence.png", "taskcracker_icon_Complete.png",
  "taskcracker_icon_Delete.png", "taskcracker_icon_Rename.png", "taskcracker_icon_open.png",
  "categories.png", "later_16.png", "next.png", "icon_task_16.png",
  "icon_progress_blue_1.png", "icon_progress_blue_2.png", "icon_progress_blue_3.png", "icon_progress_blue_4.png",
  "icon_progress_green_1.png", "icon_progress_green_2.png", "icon_progress_green_3.png", "icon_progress_green_4.png",
  "icon_progress_red_1.png", "icon_progress_red_2.png", "icon_progress_red_3.png", "icon_progress_red_4.png"
)
$bmpDeploy = Join-Path $deploy "bitmaps"
foreach ($name in $bitmapNames) {
  $src = Join-Path $extractBitmaps $name
  if (Test-Path -LiteralPath $src) {
    foreach ($dest in @(
      (Join-Path $deploy $name),
      (Join-Path $bmpDeploy $name),
      (Join-Path $outDir $name)
    )) {
      try { Copy-Item -LiteralPath $src -Destination $dest -Force -ErrorAction Stop }
      catch { Write-Warning "Skip locked bitmap: $dest" }
    }
  }
}

# Also build desktop host EXE (Outlook automation — no in-proc add-in load)
$exe = Join-Path $outDir "TaskCracker.exe"
$rspExe = Join-Path $outDir "build-host.rsp"
$exeLines = New-Object System.Collections.Generic.List[string]
$exeLines.Add("/target:winexe")
$exeLines.Add("/platform:x64")
$exeLines.Add("/optimize+")
$exeLines.Add('/out:"' + $exe + '"')
$exeLines.Add('/main:TaskCracker.Addin.HostProgram')
if (Test-Path -LiteralPath $appIco) {
  $exeLines.Add('/win32icon:"' + $appIco + '"')
  $exeLines.Add('/resource:"' + $appIco + '",TaskCracker.Addin.TaskCracker.ico')
}
foreach ($r in @("$fx\System.dll","$fx\System.Core.dll","$fx\System.Drawing.dll","$fx\System.Windows.Forms.dll","$fx\System.Xml.dll","$fx\System.Web.Extensions.dll",$ext,"$fx\Microsoft.CSharp.dll")) {
  $exeLines.Add('/reference:"' + $r + '"')
}
$exeLines.Add('/link:"' + $outlook + '"')
$exeLines.Add('/link:"' + $office + '"')
foreach ($s in (@("HostProgram.cs") + $sources)) {
  if ($s -eq "Connect.cs") { continue }
  $exeLines.Add('"' + (Join-Path $proj $s) + '"')
}
[IO.File]::WriteAllLines($rspExe, $exeLines)
Push-Location $outDir
try {
  & $csc /noconfig /nologo "@build-host.rsp"
  if ($LASTEXITCODE -ne 0) { throw "host csc failed: $LASTEXITCODE" }
}
finally { Pop-Location }
Copy-Item $exe (Join-Path $deploy "TaskCracker.exe") -Force
if (Test-Path -LiteralPath $appIco) {
  try { Copy-Item -LiteralPath $appIco -Destination (Join-Path $deploy "TaskCracker.ico") -Force }
  catch { Write-Warning "Skip locked TaskCracker.ico" }
  try { Copy-Item -LiteralPath $appIco -Destination (Join-Path $outDir "TaskCracker.ico") -Force }
  catch { }
}

Write-Host "Built $dll"
Write-Host "Built $exe"
Write-Host "Deployed to $deploy"
Get-ChildItem $deploy | Format-Table Name, Length, LastWriteTime
