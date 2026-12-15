param(
    [Parameter(Mandatory=$true)][string]$SourceDir,
    [Parameter(Mandatory=$true)][string]$OutDir
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression.FileSystem

if (-not (Test-Path $SourceDir)) {
    throw "Source directory not found: $SourceDir"
}
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null

Write-Output "=== PDF INVENTORY ==="
Get-ChildItem -Path $SourceDir -Filter "*.pdf" -Recurse | Sort-Object FullName | ForEach-Object {
    $bytes = [System.IO.File]::ReadAllBytes($_.FullName)
    $str = [System.Text.Encoding]::ASCII.GetString($bytes)
    $pages = ([regex]::Matches($str, "/Type\s*/Page\b")).Count
    $sizeMB = [math]::Round($_.Length / 1MB, 2)
    $ocrHint = if ($sizeMB -gt 15 -or $pages -gt 120) { " [RECOMMEND_LOCAL_OCR]" } else { "" }
    Write-Output ("PDF: {0} | {1} MB | ~{2} pages{3}" -f $_.Name, $sizeMB, $pages, $ocrHint)
}

Write-Output "`n=== PPTX EXTRACTION ==="
Get-ChildItem -Path $SourceDir -Filter "*.pptx" -Recurse | Sort-Object FullName | ForEach-Object {
    $pptxPath = $_.FullName
    $baseName = $_.BaseName.Trim()
    $mdPath = Join-Path $OutDir ($baseName + ".md")
    $zip = [System.IO.Compression.ZipFile]::OpenRead($pptxPath)
    try {
        $slideEntries = $zip.Entries | Where-Object { $_.FullName -match "^ppt/slides/slide(\d+)\.xml$" } |
            Sort-Object { [int]([regex]::Match($_.FullName, "slide(\d+)\.xml$").Groups[1].Value) }

        $sb = New-Object System.Text.StringBuilder
        [void]$sb.AppendLine("# $baseName")
        [void]$sb.AppendLine("")

        $slideCount = 0
        foreach ($entry in $slideEntries) {
            $slideCount++
            $slideNum = [regex]::Match($entry.FullName, "slide(\d+)\.xml$").Groups[1].Value
            $stream = $entry.Open()
            $reader = New-Object System.IO.StreamReader($stream, [System.Text.Encoding]::UTF8)
            $xmlText = $reader.ReadToEnd()
            $reader.Close()
            $stream.Close()

            $xml = New-Object System.Xml.XmlDocument
            $xml.LoadXml($xmlText)
            $ns = New-Object System.Xml.XmlNamespaceManager($xml.NameTable)
            $ns.AddNamespace("a", "http://schemas.openxmlformats.org/drawingml/2006/main")
            $ns.AddNamespace("p", "http://schemas.openxmlformats.org/presentationml/2006/main")

            [void]$sb.AppendLine("## Slide $slideNum")
            $paragraphs = $xml.SelectNodes("//a:p", $ns)
            foreach ($p in $paragraphs) {
                $tNodes = $p.SelectNodes(".//a:t", $ns)
                if ($tNodes.Count -gt 0) {
                    $lineParts = @()
                    foreach ($t in $tNodes) { $lineParts += $t.InnerText }
                    $line = ($lineParts -join "").Trim()
                    if ($line.Length -gt 0) { [void]$sb.AppendLine("- $line") }
                }
            }
            [void]$sb.AppendLine("")
        }
        $content = $sb.ToString()
        [System.IO.File]::WriteAllText($mdPath, $content, [System.Text.Encoding]::UTF8)
        Write-Output ("PPTX: {0} -> {1} slides, {2} chars" -f $_.Name, $slideCount, $content.Length)
    } finally {
        $zip.Dispose()
    }
}

Write-Output "`n=== LEGACY PPT EXTRACTION ==="
$pptFiles = Get-ChildItem -Path $SourceDir -Filter "*.ppt" -Recurse | Where-Object { $_.Extension -eq ".ppt" } | Sort-Object FullName
if ($pptFiles.Count -gt 0) {
    $app = $null
    try {
        $app = New-Object -ComObject PowerPoint.Application
        foreach ($pptFile in $pptFiles) {
            $baseName = $pptFile.BaseName.Trim()
            $mdPath = Join-Path $OutDir ($baseName + ".md")
            $pres = $app.Presentations.Open($pptFile.FullName, -1, 0, 0)
            try {
                $sb = New-Object System.Text.StringBuilder
                [void]$sb.AppendLine("# $baseName")
                [void]$sb.AppendLine("")
                $sIdx = 0
                foreach ($slide in $pres.Slides) {
                    $sIdx++
                    [void]$sb.AppendLine("## Slide $sIdx")
                    foreach ($shape in $slide.Shapes) {
                        if ($shape.HasTextFrame -eq -1 -and $shape.TextFrame.HasText -eq -1) {
                            $txt = $shape.TextFrame.TextRange.Text -replace "`r`n|`r|`n|`v", "`n"
                            foreach ($l in ($txt -split "`n")) {
                                $lt = $l.Trim()
                                if ($lt.Length -gt 0) { [void]$sb.AppendLine("- $lt") }
                            }
                        }
                        if ($shape.HasTable -eq -1) {
                            $tbl = $shape.Table
                            for ($r = 1; $r -le $tbl.Rows.Count; $r++) {
                                $rowCells = @()
                                for ($c = 1; $c -le $tbl.Columns.Count; $c++) {
                                    $ct = ($tbl.Cell($r, $c).Shape.TextFrame.TextRange.Text -replace "`r|`n|`v", " ").Trim()
                                    $rowCells += $ct
                                }
                                [void]$sb.AppendLine("| " + ($rowCells -join " | ") + " |")
                            }
                        }
                    }
                    [void]$sb.AppendLine("")
                }
                $content = $sb.ToString()
                [System.IO.File]::WriteAllText($mdPath, $content, [System.Text.Encoding]::UTF8)
                Write-Output ("PPT (COM): {0} -> {1} slides, {2} chars" -f $pptFile.Name, $sIdx, $content.Length)
            } finally {
                $pres.Close()
            }
        }
    } catch {
        Write-Output ("PPT COM error: {0}" -f $_.Exception.Message)
    } finally {
        if ($null -ne $app) { try { $app.Quit() } catch {} }
    }
}
