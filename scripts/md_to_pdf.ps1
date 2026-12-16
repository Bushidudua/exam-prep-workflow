param(
    [Parameter(Mandatory=$true)][string]$InputDir,
    [string]$OutputDir = "",
    [string]$TempHtmlDir = "",
    [string]$Filter = "*.md",
    [switch]$Spacious
)

$ErrorActionPreference = "Stop"

if (-not (Test-Path $InputDir)) { throw "Input directory not found: $InputDir" }
if ([string]::IsNullOrWhiteSpace($OutputDir)) { $OutputDir = $InputDir }
if ([string]::IsNullOrWhiteSpace($TempHtmlDir)) {
    $TempHtmlDir = Join-Path ([System.IO.Path]::GetTempPath()) ("exam_prep_html_" + [guid]::NewGuid().ToString("N").Substring(0,8))
}
New-Item -ItemType Directory -Force -Path $OutputDir | Out-Null
New-Item -ItemType Directory -Force -Path $TempHtmlDir | Out-Null

$browser = @(
    "C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    "C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    "C:\Program Files\Google\Chrome\Application\chrome.exe",
    "C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"
) | Where-Object { Test-Path $_ } | Select-Object -First 1

if (-not $browser) { throw "Neither Microsoft Edge nor Google Chrome found for headless PDF export." }

function Escape-Html([string]$s) {
    if ($null -eq $s) { return "" }
    return $s.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;")
}

function Convert-LatexToHtml([string]$tex) {
    $s = $tex.Trim()
    $s = $s -replace "\\begin\{[^}]+\}", ""
    $s = $s -replace "\\end\{[^}]+\}", ""
    $s = $s -replace "\\\\", "<br/>"
    $s = [regex]::Replace($s, "\\xrightarrow\{([^}]+)\}", { param($m) " &mdash;<sup>" + $m.Groups[1].Value + "</sup>&rarr; " })

    $s = $s -replace "\^\{\\circ\}\s*\\text\{C\}", "&deg;C"
    $s = $s -replace "\^\{\\circ\}\s*C", "&deg;C"
    $s = $s -replace "\^\\circ\s*\\text\{C\}", "&deg;C"
    $s = $s -replace "\^\\circ\s*C", "&deg;C"
    $s = $s -replace "\^\{\\circ\}", "&deg;"
    $s = $s -replace "\^\\circ(?![A-Za-z])", "&deg;"

    # Replace Greek letters & math operators BEFORE stripping \text{} so \mu\text{m} -> &mu;\text{m} -> &mu;m (never \mum!)
    $pairs = @(
        @("\\implies(?![A-Za-z])", "&rArr;"),
        @("\\rightarrow(?![A-Za-z])", "&rarr;"),
        @("\\to(?![A-Za-z])", "&rarr;"),
        @("\\approx(?![A-Za-z])", "&approx;"),
        @("\\ge(?![A-Za-z])", "&ge;"),
        @("\\le(?![A-Za-z])", "&le;"),
        @("\\pm(?![A-Za-z])", "&plusmn;"),
        @("\\times(?![A-Za-z])", "&times;"),
        @("\\cdot(?![A-Za-z])", "&middot;"),
        @("\\sim(?![A-Za-z])", "~"),
        @("\\circ(?![A-Za-z])", "&deg;"),
        @("\\Delta(?![A-Za-z])", "&Delta;"),
        @("\\Phi(?![A-Za-z])", "&Phi;"),
        @("\\Omega(?![A-Za-z])", "&Omega;"),
        @("\\alpha(?![A-Za-z])", "&alpha;"),
        @("\\beta(?![A-Za-z])", "&beta;"),
        @("\\gamma(?![A-Za-z])", "&gamma;"),
        @("\\delta(?![A-Za-z])", "&delta;"),
        @("\\varepsilon(?![A-Za-z])", "&epsilon;"),
        @("\\epsilon(?![A-Za-z])", "&epsilon;"),
        @("\\eta(?![A-Za-z])", "&eta;"),
        @("\\theta(?![A-Za-z])", "&theta;"),
        @("\\kappa(?![A-Za-z])", "&kappa;"),
        @("\\lambda(?![A-Za-z])", "&lambda;"),
        @("\\mu(?![A-Za-z])", "&mu;"),
        @("\\pi(?![A-Za-z])", "&pi;"),
        @("\\rho(?![A-Za-z])", "&rho;"),
        @("\\sigma(?![A-Za-z])", "&sigma;"),
        @("\\tau(?![A-Za-z])", "&tau;"),
        @("\\varphi(?![A-Za-z])", "&phi;"),
        @("\\phi(?![A-Za-z])", "&phi;"),
        @("\\psi(?![A-Za-z])", "&psi;"),
        @("\\omega(?![A-Za-z])", "&omega;"),
        @("\\infty(?![A-Za-z])", "&infin;"),
        @("\\partial(?![A-Za-z])", "&part;"),
        @("\\langle(?![A-Za-z])", "&lang;"),
        @("\\rangle(?![A-Za-z])", "&rang;"),
        @("\\exp(?![A-Za-z])", "exp"),
        @("\\min(?![A-Za-z])", "min"),
        @("\\max(?![A-Za-z])", "max")
    )
    foreach ($p in $pairs) {
        $s = [regex]::Replace($s, $p[0], $p[1])
    }

    for ($i = 0; $i -lt 3; $i++) {
        $s = [regex]::Replace($s, "\\mathbf\{([^{}]*)\}", { param($m) "<b>" + $m.Groups[1].Value + "</b>" })
        $s = [regex]::Replace($s, "\\(?:text|mathrm)\{([^{}]*)\}", { param($m) $m.Groups[1].Value })
    }

    $s = [regex]::Replace($s, "_\{([^{}]+)\}", { param($m) "<sub>" + $m.Groups[1].Value + "</sub>" })
    $s = [regex]::Replace($s, "\^\{([^{}]+)\}", { param($m) "<sup>" + $m.Groups[1].Value + "</sup>" })
    $s = [regex]::Replace($s, "_([A-Za-z0-9\u4e00-\u9fa5])", { param($m) "<sub>" + $m.Groups[1].Value + "</sub>" })
    $s = [regex]::Replace($s, "\^([A-Za-z0-9\+\-\*])", { param($m) "<sup>" + $m.Groups[1].Value + "</sup>" })

    for ($i = 0; $i -lt 2; $i++) {
        $s = [regex]::Replace($s, "\\d?frac\{([^{}]+)\}\{([^{}]+)\}", {
            param($m)
            '<span class="frac"><span class="num">' + $m.Groups[1].Value + '</span><span class="den">' + $m.Groups[2].Value + '</span></span>'
        })
    }
    $s = [regex]::Replace($s, "\\sqrt\{([^{}]+)\}", { param($m) '&radic;<span class="sqrt">' + $m.Groups[1].Value + '</span>' })
    $s = [regex]::Replace($s, "\\bar\{([^{}]+)\}", { param($m) '<span class="overline">' + $m.Groups[1].Value + '</span>' })
    $s = $s -replace "\\left(?![A-Za-z])", ""
    $s = $s -replace "\\right(?![A-Za-z])", ""
    $s = $s -replace "\\qquad(?![A-Za-z])", "&emsp;"
    $s = $s -replace "\\quad(?![A-Za-z])", "&ensp;"
    $s = $s -replace "\\[,;:! ]", " "
    $s = $s -replace "\\%", "%"
    $s = $s.Replace("{", "").Replace("}", "")
    return $s
}

function Resolve-ImageUri([string]$imgRef, [string]$baseDir) {
    $ref = $imgRef.Trim()
    if ($ref -match '^https?://' -or $ref -match '^file:///') { return $ref }
    $abs = if ([System.IO.Path]::IsPathRooted($ref)) { $ref } else { [System.IO.Path]::GetFullPath((Join-Path $baseDir $ref)) }
    return ([System.Uri]$abs).AbsoluteUri
}

function Render-Inline([string]$line, [string]$baseDir) {
    $codeSlots = New-Object System.Collections.Generic.List[string]
    $s = [regex]::Replace($line, '`([^`]+)`', {
        param($m)
        $inner = $m.Groups[1].Value
        $idx = $codeSlots.Count
        if ($inner -match '\\(to|rightarrow|ge|le|alpha|beta|gamma|delta|sigma|lambda|mu|pi|times|circ|frac|text)') {
            $codeSlots.Add('<code>' + (Convert-LatexToHtml ($inner -replace '\$', '')) + '</code>')
        } else {
            $codeSlots.Add('<code>' + (Escape-Html $inner) + '</code>')
        }
        return "@@CODESLOT_${idx}@@"
    })

    $imgSlots = New-Object System.Collections.Generic.List[string]
    $s = [regex]::Replace($s, '!\[([^\]]*)\]\(([^\)]+)\)', {
        param($m)
        $alt = Escape-Html $m.Groups[1].Value
        $uri = Resolve-ImageUri $m.Groups[2].Value $baseDir
        $idx = $imgSlots.Count
        $imgSlots.Add('<img class="inline-img" src="' + $uri + '" alt="' + $alt + '"/>')
        return "@@IMGSLOT_${idx}@@"
    })

    $mathSlots = New-Object System.Collections.Generic.List[string]
    $s = [regex]::Replace($s, '(?<!\$)\$(?!\$)([^\$\r\n]+?)(?<!\$)\$(?!\$)', {
        param($m)
        $idx = $mathSlots.Count
        $mathSlots.Add('<span class="math">' + (Convert-LatexToHtml $m.Groups[1].Value) + '</span>')
        return "@@MATHSLOT_${idx}@@"
    })

    $s = Escape-Html $s
    $s = [regex]::Replace($s, '\*\*([^\*]+?)\*\*', '<strong>$1</strong>')
    $s = [regex]::Replace($s, '(?<!\*)\*([^\*\s][^\*]*?)\*(?!\*)', '<em>$1</em>')

    for ($i = 0; $i -lt $mathSlots.Count; $i++) { $s = $s.Replace("@@MATHSLOT_${i}@@", $mathSlots[$i]) }
    for ($i = 0; $i -lt $imgSlots.Count; $i++)  { $s = $s.Replace("@@IMGSLOT_${i}@@", $imgSlots[$i]) }
    for ($i = 0; $i -lt $codeSlots.Count; $i++) { $s = $s.Replace("@@CODESLOT_${i}@@", $codeSlots[$i]) }
    return $s
}

function Convert-MarkdownToHtml([string]$mdText, [string]$docTitle, [string]$baseDir) {
    $lines = $mdText -split "`r?`n"
    $body = New-Object System.Text.StringBuilder
    $toc = New-Object System.Collections.Generic.List[string]

    $inCode = $false
    $codeBuf = New-Object System.Text.StringBuilder
    $inMathBlock = $false
    $mathBuf = New-Object System.Text.StringBuilder
    $script:inUl = $false; $script:inOl = $false; $script:inBq = $false; $script:inTable = $false
    $headingId = 0

    function Close-Lists {
        if ($script:inUl) { [void]$body.AppendLine("</ul>"); $script:inUl = $false }
        if ($script:inOl) { [void]$body.AppendLine("</ol>"); $script:inOl = $false }
    }
    function Close-Bq { if ($script:inBq) { [void]$body.AppendLine("</blockquote>"); $script:inBq = $false } }
    function Close-Table { if ($script:inTable) { [void]$body.AppendLine("</tbody></table></div>"); $script:inTable = $false } }

    for ($idx = 0; $idx -lt $lines.Count; $idx++) {
        $raw = $lines[$idx]
        $trimmed = $raw.Trim()

        if ($trimmed -match '^```') {
            if (-not $inCode) { Close-Lists; Close-Bq; Close-Table; $inCode = $true; $codeBuf.Clear() | Out-Null }
            else { $inCode = $false; [void]$body.AppendLine('<pre class="diagram">' + (Escape-Html ($codeBuf.ToString().TrimEnd("`r", "`n"))) + '</pre>') }
            continue
        }
        if ($inCode) { [void]$codeBuf.AppendLine($raw); continue }

        if ($trimmed -match '^\$\$(.+)\$\$$') {
            Close-Lists; Close-Bq; Close-Table
            [void]$body.AppendLine('<div class="math-block">' + (Convert-LatexToHtml $Matches[1]) + '</div>')
            continue
        }
        if ($trimmed -eq '$$') {
            if (-not $inMathBlock) { Close-Lists; Close-Bq; Close-Table; $inMathBlock = $true; $mathBuf.Clear() | Out-Null }
            else { $inMathBlock = $false; [void]$body.AppendLine('<div class="math-block">' + (Convert-LatexToHtml $mathBuf.ToString()) + '</div>') }
            continue
        }
        if ($inMathBlock) { [void]$mathBuf.AppendLine($raw); continue }

        if ($trimmed.Length -eq 0) { Close-Lists; Close-Bq; Close-Table; continue }
        if ($trimmed -match '^(-{3,}|\*{3,})$') { Close-Lists; Close-Bq; Close-Table; [void]$body.AppendLine('<hr/>'); continue }

        # Standalone Figure Image ![caption](path)
        if ($trimmed -match '^!\[([^\]]*)\]\(([^\)]+)\)$') {
            Close-Lists; Close-Bq; Close-Table
            $cap = Escape-Html $Matches[1]
            $uri = Resolve-ImageUri $Matches[2] $baseDir
            $capHtml = if ($cap.Length -gt 0) { "<figcaption>$cap</figcaption>" } else { "" }
            [void]$body.AppendLine('<figure class="fig-box"><img src="' + $uri + '" alt="' + $cap + '"/>' + $capHtml + '</figure>')
            continue
        }

        if ($trimmed.StartsWith("|") -and $trimmed.EndsWith("|")) {
            Close-Lists; Close-Bq
            $cells = ($trimmed.Substring(1, $trimmed.Length - 2)) -split '\|'
            if (-not $script:inTable) {
                $isSepNext = ($idx + 1 -lt $lines.Count) -and ($lines[$idx + 1].Trim() -match '^\|[\s:\-\|]+\|$')
                [void]$body.AppendLine('<div class="tbl-wrap"><table>')
                $script:inTable = $true
                if ($isSepNext) {
                    [void]$body.Append('<thead><tr>')
                    foreach ($c in $cells) { [void]$body.Append('<th>' + (Render-Inline $c.Trim() $baseDir) + '</th>') }
                    [void]$body.AppendLine('</tr></thead><tbody>')
                    $idx++
                } else {
                    [void]$body.Append('<tbody><tr>')
                    foreach ($c in $cells) { [void]$body.Append('<td>' + (Render-Inline $c.Trim() $baseDir) + '</td>') }
                    [void]$body.AppendLine('</tr>')
                }
            } else {
                if ($trimmed -match '^\|[\s:\-\|]+\|$') { continue }
                [void]$body.Append('<tr>')
                foreach ($c in $cells) { [void]$body.Append('<td>' + (Render-Inline $c.Trim() $baseDir) + '</td>') }
                [void]$body.AppendLine('</tr>')
            }
            continue
        } else { Close-Table }

        if ($trimmed -match '^(#{1,5})\s+(.+)$') {
            Close-Lists; Close-Bq
            $lvl = $Matches[1].Length
            $hText = $Matches[2].Trim()
            $headingId++
            $idAttr = "h$headingId"
            $extraClass = ""
            $pageBreakPat = if ($Spacious) { '【下卷】|第一篇|第二篇|第三篇|第四篇|第五篇' } else { '【下卷】' }
            if ($hText -match $pageBreakPat -and $headingId -gt 3) {
                $extraClass = ' class="page-break"'
            }
            if ($lvl -le 2 -and $headingId -gt 1) {
                $tocCls = if ($lvl -eq 1) { "toc-l1" } else { "toc-l2" }
                $toc.Add('<li class="' + $tocCls + '"><a href="#' + $idAttr + '">' + (Render-Inline $hText $baseDir) + '</a></li>')
            }
            [void]$body.AppendLine("<h$lvl id=`"$idAttr`"$extraClass>" + (Render-Inline $hText $baseDir) + "</h$lvl>")
            continue
        }

        if ($trimmed.StartsWith(">")) {
            Close-Lists
            if (-not $script:inBq) { [void]$body.AppendLine('<blockquote>'); $script:inBq = $true }
            $bqLine = $trimmed.Substring(1).Trim()
            if ($bqLine.Length -gt 0) { [void]$body.AppendLine('<p>' + (Render-Inline $bqLine $baseDir) + '</p>') }
            continue
        } else { Close-Bq }

        if ($raw -match '^(\s*)[-\*\+]\s+(.+)$') {
            if ($script:inOl) { [void]$body.AppendLine("</ol>"); $script:inOl = $false }
            $indent = $Matches[1].Length
            if (-not $script:inUl) { [void]$body.AppendLine('<ul>'); $script:inUl = $true }
            $liCls = if ($indent -ge 2) { ' class="sub-li"' } else { '' }
            [void]$body.AppendLine("<li$liCls>$(Render-Inline $Matches[2] $baseDir)</li>")
            continue
        }

        if ($raw -match '^(\s*)(\d+)\.\s+(.+)$') {
            if ($script:inUl) { [void]$body.AppendLine("</ul>"); $script:inUl = $false }
            if (-not $script:inOl) { [void]$body.AppendLine('<ol>'); $script:inOl = $true }
            [void]$body.AppendLine("<li value=`"$($Matches[2])`">$(Render-Inline $Matches[3] $baseDir)</li>")
            continue
        }

        Close-Lists
        if ($raw -match '^\s+[A-D][\.、]\s+') {
            [void]$body.AppendLine('<p class="opt">' + (Render-Inline $trimmed $baseDir) + '</p>')
        } else {
            [void]$body.AppendLine('<p>' + (Render-Inline $trimmed $baseDir) + '</p>')
        }
    }

    Close-Lists; Close-Bq; Close-Table

    $tocHtml = ""
    if ($toc.Count -ge 4) {
        $tocHtml = '<div class="toc-box"><div class="toc-title">目 录 导 航</div><ul class="toc-list">' + ($toc -join "`n") + '</ul></div>'
    }

    if ($Spacious) {
        $css = @"
@page { size: A4; margin: 16mm 14mm 17mm 14mm; }
* { box-sizing: border-box; }
body { font-family: "Microsoft YaHei", "PingFang SC", "SimHei", sans-serif; font-size: 9.8pt; line-height: 1.62; color: #1e293b; margin: 0; padding: 0; }
h1 { font-size: 17pt; color: #0f172a; border-bottom: 2.5px solid #1d4ed8; padding-bottom: 6px; margin: 18px 0 12px 0; page-break-after: avoid; break-after: avoid; }
h1.page-break, h2.page-break { page-break-before: always; break-before: page; }
h2 { font-size: 13pt; color: #1e3a8a; background: #eff6ff; border-left: 4.5px solid #2563eb; padding: 5px 10px; margin: 16px 0 9px 0; border-radius: 0 4px 4px 0; page-break-after: avoid; break-after: avoid; }
h3 { font-size: 11pt; color: #0f766e; border-bottom: 1px dashed #99f6e4; padding-bottom: 3px; margin: 13px 0 6px 0; page-break-after: avoid; break-after: avoid; }
h4 { font-size: 10.2pt; color: #334155; margin: 10px 0 4px 0; page-break-after: avoid; break-after: avoid; }
h5 { font-size: 9.8pt; color: #475569; margin: 8px 0 3px 0; }
p { margin: 4px 0 6px 0; text-align: justify; }
p.opt { margin: 2px 0 2px 22px; text-align: left; }
ul, ol { margin: 4px 0 8px 0; padding-left: 22px; }
li { margin: 2.5px 0; }
li.sub-li { margin-left: 16px; list-style-type: circle; color: #334155; }
strong { color: #0f172a; }
code { font-family: "Consolas", "Microsoft YaHei", monospace; background: #f1f5f9; color: #b91c1c; padding: 1px 4px; border-radius: 3px; font-size: 9pt; }
blockquote { margin: 8px 0; padding: 7px 12px; background: #f8fafc; border-left: 4px solid #3b82f6; border-radius: 0 5px 5px 0; color: #334155; font-size: 9.3pt; break-inside: avoid; }
blockquote p { margin: 2px 0; }
hr { border: none; border-top: 1px solid #cbd5e1; margin: 12px 0; }
.tbl-wrap { margin: 8px 0 12px 0; }
table { width: 100%; border-collapse: collapse; font-size: 8.8pt; line-height: 1.45; }
thead { display: table-header-group; }
tr { break-inside: avoid; page-break-inside: avoid; }
th { background: #1e3a8a; color: #ffffff; font-weight: 600; text-align: left; padding: 6px 7px; border: 1px solid #1e40af; }
td { padding: 5px 7px; border: 1px solid #cbd5e1; vertical-align: top; }
tbody tr:nth-child(even) { background: #f8fafc; }
pre.diagram { font-family: "Consolas", "NSimSun", "SimSun", monospace; font-size: 8.5pt; line-height: 1.28; background: #fafafa; border: 1px solid #94a3b8; border-radius: 5px; padding: 8px 10px; margin: 7px 0 10px 0; white-space: pre; overflow-x: hidden; break-inside: avoid; page-break-inside: avoid; color: #0f172a; }
figure.fig-box { margin: 10px auto; padding: 8px; background: #ffffff; border: 1px solid #cbd5e1; border-radius: 6px; text-align: center; break-inside: avoid; page-break-inside: avoid; }
figure.fig-box img { max-width: 96%; max-height: 205mm; height: auto; display: block; margin: 0 auto; }
figure.fig-box figcaption { margin-top: 6px; font-size: 8.8pt; color: #475569; font-weight: 600; }
img.inline-img { max-width: 92%; height: auto; vertical-align: middle; margin: 4px 0; }
.math { font-family: "Cambria Math", "Times New Roman", "Microsoft YaHei", serif; color: #0f172a; }
.math-block { font-family: "Cambria Math", "Times New Roman", "Microsoft YaHei", serif; text-align: center; background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 4px; padding: 6px 10px; margin: 7px 0; font-size: 10.5pt; break-inside: avoid; }
.frac { display: inline-flex; flex-direction: column; vertical-align: middle; text-align: center; font-size: 0.85em; margin: 0 2px; }
.frac .num { border-bottom: 1px solid #0f172a; padding: 0 2px; line-height: 1.15; }
.frac .den { padding: 0 2px; line-height: 1.15; }
.sqrt { border-top: 1px solid #0f172a; padding: 0 2px; }
.overline { text-decoration: overline; }
.toc-box { background: #f8fafc; border: 1px solid #cbd5e1; border-top: 3px solid #1d4ed8; border-radius: 5px; padding: 10px 14px; margin: 10px 0 16px 0; page-break-after: always; break-after: page; }
.toc-title { font-size: 12pt; font-weight: 700; color: #1e3a8a; margin-bottom: 6px; text-align: center; letter-spacing: 3px; }
.toc-list { list-style: none; padding-left: 0; margin: 0; }
.toc-list li { margin: 3px 0; font-size: 9.2pt; }
.toc-list li.toc-l1 { font-weight: 700; color: #0f172a; margin-top: 6px; }
.toc-list li.toc-l2 { padding-left: 16px; color: #334155; }
.toc-list a { color: inherit; text-decoration: none; }
"@
    } else {
        $css = @"
@page { size: A4; margin: 11mm 11mm 12mm 11mm; }
* { box-sizing: border-box; }
body { font-family: "Microsoft YaHei", "PingFang SC", "SimHei", sans-serif; font-size: 8.8pt; line-height: 1.42; color: #1e293b; margin: 0; padding: 0; }
h1 { font-size: 14pt; color: #0f172a; border-bottom: 2px solid #1d4ed8; padding-bottom: 3px; margin: 10px 0 6px 0; page-break-after: avoid; break-after: avoid; }
h1.page-break, h2.page-break { page-break-before: always; break-before: page; }
h2 { font-size: 11pt; color: #1e3a8a; background: #eff6ff; border-left: 4px solid #2563eb; padding: 3px 8px; margin: 10px 0 5px 0; border-radius: 0 3px 3px 0; page-break-after: avoid; break-after: avoid; }
h3 { font-size: 9.8pt; color: #0f766e; border-bottom: 1px dashed #99f6e4; padding-bottom: 2px; margin: 7px 0 3px 0; page-break-after: avoid; break-after: avoid; }
h4 { font-size: 9.2pt; color: #334155; margin: 5px 0 2px 0; page-break-after: avoid; break-after: avoid; }
h5 { font-size: 8.8pt; color: #475569; margin: 4px 0 2px 0; }
p { margin: 2px 0 3.5px 0; text-align: justify; }
p.opt { margin: 1px 0 1px 16px; text-align: left; }
ul, ol { margin: 2px 0 4px 0; padding-left: 18px; }
li { margin: 1.5px 0; }
li.sub-li { margin-left: 14px; list-style-type: circle; color: #334155; }
strong { color: #0f172a; }
code { font-family: "Consolas", "Microsoft YaHei", monospace; background: #f1f5f9; color: #b91c1c; padding: 0.5px 3px; border-radius: 2px; font-size: 8.2pt; }
blockquote { margin: 4px 0; padding: 4px 9px; background: #f8fafc; border-left: 3.5px solid #3b82f6; border-radius: 0 4px 4px 0; color: #334155; font-size: 8.4pt; break-inside: avoid; }
blockquote p { margin: 1.5px 0; }
hr { border: none; border-top: 1px solid #cbd5e1; margin: 6px 0; }
.tbl-wrap { margin: 4px 0 6px 0; }
table { width: 100%; border-collapse: collapse; font-size: 8pt; line-height: 1.32; }
thead { display: table-header-group; }
tr { break-inside: avoid; page-break-inside: avoid; }
th { background: #1e3a8a; color: #ffffff; font-weight: 600; text-align: left; padding: 3.5px 5px; border: 1px solid #1e40af; }
td { padding: 3px 5px; border: 1px solid #cbd5e1; vertical-align: top; }
tbody tr:nth-child(even) { background: #f8fafc; }
pre.diagram { font-family: "Consolas", "NSimSun", "SimSun", monospace; font-size: 7.8pt; line-height: 1.22; background: #fafafa; border: 1px solid #94a3b8; border-radius: 4px; padding: 5px 7px; margin: 4px 0 6px 0; white-space: pre; overflow-x: hidden; break-inside: avoid; page-break-inside: avoid; color: #0f172a; }
figure.fig-box { margin: 5px auto; padding: 4px 6px; background: #ffffff; border: 1px solid #cbd5e1; border-radius: 4px; text-align: center; break-inside: avoid; page-break-inside: avoid; }
figure.fig-box img { max-width: 68%; max-height: 68mm; height: auto; display: block; margin: 0 auto; }
figure.fig-box figcaption { margin-top: 3px; font-size: 7.8pt; color: #475569; font-weight: 600; }
img.inline-img { max-width: 66%; max-height: 65mm; height: auto; vertical-align: middle; margin: 3px 0; }
.math { font-family: "Cambria Math", "Times New Roman", "Microsoft YaHei", serif; color: #0f172a; }
.math-block { font-family: "Cambria Math", "Times New Roman", "Microsoft YaHei", serif; text-align: center; background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 3px; padding: 3.5px 8px; margin: 4px 0; font-size: 9.4pt; break-inside: avoid; }
.frac { display: inline-flex; flex-direction: column; vertical-align: middle; text-align: center; font-size: 0.85em; margin: 0 2px; }
.frac .num { border-bottom: 1px solid #0f172a; padding: 0 2px; line-height: 1.12; }
.frac .den { padding: 0 2px; line-height: 1.12; }
.sqrt { border-top: 1px solid #0f172a; padding: 0 2px; }
.overline { text-decoration: overline; }
.toc-box { background: #f8fafc; border: 1px solid #cbd5e1; border-top: 2.5px solid #1d4ed8; border-radius: 4px; padding: 6px 10px; margin: 6px 0 8px 0; }
.toc-title { font-size: 10pt; font-weight: 700; color: #1e3a8a; margin-bottom: 4px; text-align: center; letter-spacing: 2px; }
.toc-list { list-style: none; padding-left: 0; margin: 0; columns: 2; column-gap: 14px; }
.toc-list li { margin: 1.5px 0; font-size: 8.1pt; break-inside: avoid; }
.toc-list li.toc-l1 { font-weight: 700; color: #0f172a; margin-top: 3px; }
.toc-list li.toc-l2 { padding-left: 10px; color: #334155; }
.toc-list a { color: inherit; text-decoration: none; }
"@
    }

    $bodyStr = $body.ToString()
    if ($tocHtml.Length -gt 0) {
        $bodyStr = [regex]::Replace($bodyStr, '(<h1[^>]*>.*?</h1>)', ('$1' + "`n" + $tocHtml), 1)
    }

    return @"
<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<title>$(Escape-Html $docTitle)</title>
<style>
$css
</style>
</head>
<body>
$bodyStr
</body>
</html>
"@
}

Get-ChildItem -Path $InputDir -Filter $Filter | Sort-Object Name | ForEach-Object {
    $mdPath = $_.FullName
    $base = $_.BaseName
    $htmlPath = Join-Path $TempHtmlDir ($base + ".html")
    $pdfPath = Join-Path $OutputDir ($base + ".pdf")

    $mdText = [System.IO.File]::ReadAllText($mdPath, [System.Text.Encoding]::UTF8)
    $html = Convert-MarkdownToHtml $mdText $base $_.DirectoryName
    [System.IO.File]::WriteAllText($htmlPath, $html, [System.Text.Encoding]::UTF8)

    $leftLatex = ([regex]::Matches($html, '\\(frac|text|ge|le|alpha|beta|sigma|delta|to|rightarrow|times|circ)')).Count
    $fileUri = ([System.Uri]$htmlPath).AbsoluteUri
    $args = @(
        "--headless=new",
        "--disable-gpu",
        "--no-sandbox",
        "--no-pdf-header-footer",
        "--run-all-compositor-stages-before-draw",
        "--print-to-pdf=$pdfPath",
        $fileUri
    )
    $proc = Start-Process -FilePath $browser -ArgumentList $args -Wait -PassThru -WindowStyle Hidden
    if (Test-Path $pdfPath) {
        $bytes = [System.IO.File]::ReadAllBytes($pdfPath)
        $pages = ([regex]::Matches([System.Text.Encoding]::ASCII.GetString($bytes), "/Type\s*/Page\b")).Count
        $sizeKB = [math]::Round((Get-Item $pdfPath).Length / 1KB, 1)
        Write-Output ("PDF OK: {0}.pdf | {1} pages | {2} KB | leftover_latex={3} | exit={4}" -f $base, $pages, $sizeKB, $leftLatex, $proc.ExitCode)
    } else {
        Write-Output ("PDF FAILED: {0} (exit={1})" -f $base, $proc.ExitCode)
    }
}
