param(
    [Parameter(Mandatory=$true)][string]$PdfPath,
    [Parameter(Mandatory=$true)][string]$ImgOutDir,
    [string]$OcrOutPath = "",
    [string]$Ranges = "all",
    [int]$DestWidth = 1250,
    [string]$Language = "zh-Hans-CN",
    [switch]$SkipRender
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Runtime.WindowsRuntime

$null = [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType=WindowsRuntime]
$null = [Windows.Data.Pdf.PdfPageRenderOptions, Windows.Data.Pdf, ContentType=WindowsRuntime]
$null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics, ContentType=WindowsRuntime]
$null = [Windows.Graphics.Imaging.SoftwareBitmap, Windows.Graphics, ContentType=WindowsRuntime]
$null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType=WindowsRuntime]
$null = [Windows.Media.Ocr.OcrResult, Windows.Foundation, ContentType=WindowsRuntime]
$null = [Windows.Globalization.Language, Windows.Foundation, ContentType=WindowsRuntime]

$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
})[0]

$asTaskAction = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction'
})[0]

function Await-Op($WinRtTask, $ResultType) {
    $netTask = $asTaskGeneric.MakeGenericMethod($ResultType).Invoke($null, @($WinRtTask))
    $netTask.Wait() | Out-Null
    return $netTask.Result
}

function Await-Action($WinRtAction) {
    $netTask = $asTaskAction.Invoke($null, @($WinRtAction))
    $netTask.Wait() | Out-Null
}

function Parse-PageRanges([string]$RangeSpec, [int]$MaxPage) {
    $list = New-Object System.Collections.Generic.List[int]
    if ($RangeSpec -eq "all" -or [string]::IsNullOrWhiteSpace($RangeSpec)) {
        for ($i = 1; $i -le $MaxPage; $i++) { $list.Add($i) }
        return $list
    }
    foreach ($part in ($RangeSpec -split ",")) {
        $t = $part.Trim()
        if ($t -match '^(\d+)-(\d+)$') {
            $s = [math]::Max(1, [int]$Matches[1])
            $e = [math]::Min($MaxPage, [int]$Matches[2])
            for ($i = $s; $i -le $e; $i++) { if (-not $list.Contains($i)) { $list.Add($i) } }
        } elseif ($t -match '^(\d+)$') {
            $p = [int]$Matches[1]
            if ($p -ge 1 -and $p -le $MaxPage -and -not $list.Contains($p)) { $list.Add($p) }
        }
    }
    return $list
}

if (-not (Test-Path $PdfPath)) { throw "PDF not found: $PdfPath" }
New-Item -ItemType Directory -Force -Path $ImgOutDir | Out-Null

# Open PDF via in-process .NET FileStream (works 100% inside sandbox for workspace files!)
$pdfFs = [System.IO.File]::OpenRead($PdfPath)
$pdfStream = [System.IO.WindowsRuntimeStreamExtensions]::AsRandomAccessStream($pdfFs)
try {
    $pdfDoc = Await-Op ([Windows.Data.Pdf.PdfDocument]::LoadFromStreamAsync($pdfStream)) ([Windows.Data.Pdf.PdfDocument])
    $totalPages = [int]$pdfDoc.PageCount
    $pages = Parse-PageRanges $Ranges $totalPages
    Write-Output ("Loaded {0} ({1} pages), target pages: {2}" -f (Split-Path $PdfPath -Leaf), $totalPages, $pages.Count)

    if (-not $SkipRender) {
        foreach ($p in $pages) {
            $outFile = Join-Path $ImgOutDir ("page_{0:D3}.png" -f $p)
            $page = $pdfDoc.GetPage([uint32]($p - 1))
            try {
                $opts = New-Object Windows.Data.Pdf.PdfPageRenderOptions
                $opts.DestinationWidth = [uint32]$DestWidth
                $fs = [System.IO.File]::Create($outFile)
                try {
                    $ra = [System.IO.WindowsRuntimeStreamExtensions]::AsRandomAccessStream($fs)
                    Await-Action ($page.RenderToStreamAsync($ra, $opts))
                    $fs.Flush()
                } finally {
                    $fs.Dispose()
                }
            } finally {
                $page.Dispose()
            }
        }
        Write-Output ("Rendered {0} PNG pages to {1}" -f $pages.Count, $ImgOutDir)
    }
} finally {
    $pdfStream.Dispose()
    $pdfFs.Dispose()
}

if (-not [string]::IsNullOrWhiteSpace($OcrOutPath)) {
    $langObj = New-Object Windows.Globalization.Language($Language)
    $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($langObj)
    if ($null -eq $engine) { throw "Failed to initialize OcrEngine for language: $Language" }

    $outParent = Split-Path $OcrOutPath -Parent
    if ($outParent) { New-Item -ItemType Directory -Force -Path $outParent | Out-Null }

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine("# $(Split-Path $PdfPath -Leaf) 本地 OCR 提取（页码范围：$Ranges）")
    [void]$sb.AppendLine("")

    foreach ($p in $pages) {
        $imgPath = Join-Path $ImgOutDir ("page_{0:D3}.png" -f $p)
        if (-not (Test-Path $imgPath)) { continue }
        $fs = [System.IO.File]::OpenRead($imgPath)
        $stream = [System.IO.WindowsRuntimeStreamExtensions]::AsRandomAccessStream($fs)
        try {
            $decoder = Await-Op ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
            $bmp = Await-Op ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
            try {
                $res = Await-Op ($engine.RecognizeAsync($bmp)) ([Windows.Media.Ocr.OcrResult])
                [void]$sb.AppendLine("## Page $p (`page_$("{0:D3}" -f $p).png`)")
                foreach ($line in $res.Lines) {
                    $clean = ($line.Text -replace "(?<=[\u4e00-\u9fa5])\s+(?=[\u4e00-\u9fa5])", "").Trim()
                    if ($clean.Length -gt 0) { [void]$sb.AppendLine($clean) }
                }
                [void]$sb.AppendLine("")
            } finally {
                $bmp.Dispose()
            }
        } finally {
            $stream.Dispose()
            $fs.Dispose()
        }
    }
    $txt = $sb.ToString()
    [System.IO.File]::WriteAllText($OcrOutPath, $txt, [System.Text.Encoding]::UTF8)
    Write-Output ("OCR Saved: {0} ({1} pages, {2} chars)" -f $OcrOutPath, $pages.Count, $txt.Length)
}
