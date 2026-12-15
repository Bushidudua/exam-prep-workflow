param(
    [Parameter(Mandatory=$true)][string]$ManifestPath,
    [Parameter(Mandatory=$true)][string]$OutDir,
    [double]$Padding = 0.03
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Drawing

if (-not (Test-Path $ManifestPath)) { throw "Manifest file not found: $ManifestPath" }
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null

$jsonText = [System.IO.File]::ReadAllText($ManifestPath, [System.Text.Encoding]::UTF8)
$items = ConvertFrom-Json $jsonText
if ($items -isnot [System.Array]) { $items = @($items) }

$okCount = 0
foreach ($item in $items) {
    $srcPath = [string]$item.source
    $outName = [string]$item.outName
    if (-not (Test-Path $srcPath)) {
        Write-Warning "Source image missing, skipped: $srcPath"
        continue
    }

    $x1 = [math]::Max(0.0, [double]$item.x1 - $Padding)
    $y1 = [math]::Max(0.0, [double]$item.y1 - $Padding)
    $x2 = [math]::Min(1.0, [double]$item.x2 + $Padding)
    $y2 = [math]::Min(1.0, [double]$item.y2 + $Padding)

    if ($x2 -le $x1 -or $y2 -le $y1) {
        Write-Warning "Invalid crop box for $outName, skipped."
        continue
    }

    $bmp = [System.Drawing.Bitmap]::FromFile($srcPath)
    try {
        $px = [int][math]::Floor($x1 * $bmp.Width)
        $py = [int][math]::Floor($y1 * $bmp.Height)
        $pw = [int][math]::Ceiling(($x2 - $x1) * $bmp.Width)
        $ph = [int][math]::Ceiling(($y2 - $y1) * $bmp.Height)
        if ($px + $pw -gt $bmp.Width)  { $pw = $bmp.Width - $px }
        if ($py + $ph -gt $bmp.Height) { $ph = $bmp.Height - $py }

        $rect = New-Object System.Drawing.Rectangle($px, $py, $pw, $ph)
        $cropped = $bmp.Clone($rect, $bmp.PixelFormat)
        try {
            $outPath = Join-Path $OutDir $outName
            $cropped.Save($outPath, [System.Drawing.Imaging.ImageFormat]::Png)
            $okCount++
            Write-Output ("CROPPED: {0} ({1}x{2} px)" -f $outName, $pw, $ph)
        } finally {
            $cropped.Dispose()
        }
    } finally {
        $bmp.Dispose()
    }
}
Write-Output ("Finished cropping {0} / {1} figure(s) to {2}" -f $okCount, $items.Count, $OutDir)
