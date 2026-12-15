#Requires -Version 5.1
$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Drawing

$bitmaps = Join-Path (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) "_extract\ui-dump\bitmaps"
$out = Join-Path (Split-Path -Parent $PSScriptRoot) "TaskCracker.Addin\TaskCracker.ico"

$sources = @(
    (Join-Path $bitmaps "taskcracker_icon_16_96dpi.png"),
    (Join-Path $bitmaps "taskcracker_icon_32_96dpi.png"),
    (Join-Path $bitmaps "taskcracker_icon_48.png")
)

$images = New-Object System.Collections.Generic.List[object]
foreach ($p in $sources) {
    if (-not (Test-Path -LiteralPath $p)) { throw "Missing $p" }
    $bmp = [System.Drawing.Bitmap]::FromFile($p)
    try {
        $ms = New-Object System.IO.MemoryStream
        $bmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
        $images.Add([pscustomobject]@{ W = $bmp.Width; H = $bmp.Height; Data = $ms.ToArray() })
        $ms.Dispose()
    }
    finally { $bmp.Dispose() }
}

$msOut = New-Object System.IO.MemoryStream
$bw = New-Object System.IO.BinaryWriter $msOut
$bw.Write([uint16]0)
$bw.Write([uint16]1)
$bw.Write([uint16]$images.Count)
$offset = 6 + (16 * $images.Count)
$dataChunks = New-Object System.Collections.Generic.List[byte[]]
foreach ($img in $images) {
    $wByte = if ($img.W -ge 256) { [byte]0 } else { [byte]$img.W }
    $hByte = if ($img.H -ge 256) { [byte]0 } else { [byte]$img.H }
    $bw.Write($wByte)
    $bw.Write($hByte)
    $bw.Write([byte]0)
    $bw.Write([byte]0)
    $bw.Write([uint16]1)
    $bw.Write([uint16]32)
    $bw.Write([uint32]$img.Data.Length)
    $bw.Write([uint32]$offset)
    $offset += $img.Data.Length
    $dataChunks.Add($img.Data)
}
foreach ($d in $dataChunks) { $bw.Write($d) }
$bw.Flush()
[System.IO.File]::WriteAllBytes($out, $msOut.ToArray())
$bw.Dispose()
$msOut.Dispose()
Write-Host "Wrote $out ($((Get-Item -LiteralPath $out).Length) bytes)"
