# Issue Fixer - reads the pre-check / tester issue sheet (.xlsx) and the PowerPoint deck it was made for, fixes what can be fixed
# safely (reading order, language tags, colour contrast), says which findings look like false positives, and fills the sheet's
# Status / Owner / Comment columns. The text and objects of the deck are NEVER changed or added to.
# Quick entry: instead of an issue sheet, the slide numbers and issue types can be typed in the hub page (env IF_LINES = a json file), and a new report is written.
# S4C ISSUE FIXER SCRIPT
$IF_VERSION = '3.4'   # shown at the start of the window; the updater compares this number with GitHub
# ---- zip repair: .NET Framework "Update" mode keeps the "data descriptor" flag of entries it copies but drops the descriptor itself,
#      so PowerPoint/Word say the file is damaged and offer to repair it. This clears that flag again (header bytes only; no data is touched).
function Repair-ZipFlags([string]$Path) {
    try {
        $fs = [IO.File]::Open($Path, [IO.FileMode]::Open, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
        try {
            $len = $fs.Length; if ($len -lt 22) { return }
            $tail = [Math]::Min([long]65557, $len); $buf = New-Object byte[] $tail
            [void]$fs.Seek($len - $tail, [IO.SeekOrigin]::Begin); [void]$fs.Read($buf, 0, [int]$tail)
            $eo = -1; for ($i = $tail - 22; $i -ge 0; $i--) { if ($buf[$i] -eq 0x50 -and $buf[$i + 1] -eq 0x4B -and $buf[$i + 2] -eq 5 -and $buf[$i + 3] -eq 6) { $eo = $i; break } }
            if ($eo -lt 0) { return }
            $count = [BitConverter]::ToUInt16($buf, $eo + 10); $cdOff = [long][BitConverter]::ToUInt32($buf, $eo + 16); $cdSize = [long][BitConverter]::ToUInt32($buf, $eo + 12)
            if ($cdOff + $cdSize -gt $len -or $cdSize -le 0) { return }
            $cd = New-Object byte[] $cdSize; [void]$fs.Seek($cdOff, [IO.SeekOrigin]::Begin); [void]$fs.Read($cd, 0, [int]$cdSize)
            $p = 0; $fixed = 0; $four = New-Object byte[] 4; $lh = New-Object byte[] 30
            for ($k = 0; $k -lt $count; $k++) {
                if ($p + 46 -gt $cdSize -or [BitConverter]::ToUInt32($cd, $p) -ne 0x02014B50) { break }
                $flag = [BitConverter]::ToUInt16($cd, $p + 8); $csz = [long][BitConverter]::ToUInt32($cd, $p + 20)
                $nl = [BitConverter]::ToUInt16($cd, $p + 28); $el = [BitConverter]::ToUInt16($cd, $p + 30); $cl = [BitConverter]::ToUInt16($cd, $p + 32)
                $lo = [long][BitConverter]::ToUInt32($cd, $p + 42)
                if (($flag -band 8) -ne 0 -and $lo + 30 -le $len) {
                    [void]$fs.Seek($lo, [IO.SeekOrigin]::Begin); [void]$fs.Read($lh, 0, 30)
                    if ([BitConverter]::ToUInt32($lh, 0) -eq 0x04034B50) {
                        $lflag = [BitConverter]::ToUInt16($lh, 6); $lcsz = [long][BitConverter]::ToUInt32($lh, 18)
                        $dend = $lo + 30 + [BitConverter]::ToUInt16($lh, 26) + [BitConverter]::ToUInt16($lh, 28) + $csz
                        $hasDesc = $false
                        if ($dend + 4 -le $len) { [void]$fs.Seek($dend, [IO.SeekOrigin]::Begin); [void]$fs.Read($four, 0, 4); if ([BitConverter]::ToUInt32($four, 0) -eq 0x08074B50) { $hasDesc = $true } }
                        if (-not $hasDesc -and $lcsz -eq $csz -and $csz -gt 0 -and ($lflag -band 8) -ne 0) {
                            $nf = [uint16](([int]$lflag) -band 0xFFF7); $b = [BitConverter]::GetBytes($nf)
                            [void]$fs.Seek($lo + 6, [IO.SeekOrigin]::Begin); $fs.Write($b, 0, 2)
                            $nc = [uint16](([int]$flag) -band 0xFFF7); $b2 = [BitConverter]::GetBytes($nc)
                            [void]$fs.Seek($cdOff + $p + 8, [IO.SeekOrigin]::Begin); $fs.Write($b2, 0, 2)
                            $fixed++
                        }
                    }
                }
                $p += 46 + $nl + $el + $cl
            }
            if ($fixed -gt 0) { Write-Host ('Zip repair: cleared a stale flag on ' + $fixed + ' part(s) so Office opens the file without a repair prompt') }
        } finally { $fs.Dispose() }
    } catch { }
}

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$ci = [Globalization.CultureInfo]::InvariantCulture
$utf8 = New-Object Text.UTF8Encoding($false)

# notes the saved file in today's work, but with no slide or page count (running Issue Fixer must not add to the slides / pages goal)
function Add-WorkLog([string]$tool, [string]$inPath, [string]$outPath) {
    try {
        $base = if ($env:LOCALAPPDATA) { $env:LOCALAPPDATA } else { [IO.Path]::GetTempPath() }
        $dir = Join-Path (Join-Path $base 'S4C_Tools') 'WorkLog'
        if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
        $now = Get-Date
        $line = @($now.ToString('yyyy-MM-dd', $ci), $now.ToString('HH:mm', $ci), $env:USERNAME, $tool, [IO.Path]::GetFullPath($inPath), [IO.Path]::GetFullPath($outPath), '', '') -join "`t"
        [IO.File]::AppendAllText((Join-Path $dir 'worklog.tsv'), $line + "`r`n", $utf8)
    } catch { }
}

# ------------------------------------------------------------------ small zip / xml helpers
function Read-Entry($zip, [string]$name) {
    $e = $zip.GetEntry($name); if (-not $e) { return $null }
    $sr = New-Object IO.StreamReader($e.Open(), $utf8); try { return $sr.ReadToEnd() } finally { $sr.Close() }
}
function Write-Entry($zip, [string]$name, [string]$text) {
    $e = $zip.GetEntry($name); if ($e) { $e.Delete() }
    $ne = $zip.CreateEntry($name, [IO.Compression.CompressionLevel]::Optimal)
    $st = $ne.Open(); try { $b = $utf8.GetBytes($text); $st.Write($b, 0, $b.Length) } finally { $st.Dispose() }
}
function New-Xml([string]$text) { $x = New-Object Xml.XmlDocument; $x.PreserveWhitespace = $true; $x.LoadXml($text); return $x }
function Save-Xml($x) {
    # written without the declaration, then the standard UTF-8 declaration is put in front (the default writer would say utf-16)
    $ms = New-Object IO.MemoryStream
    $set = New-Object Xml.XmlWriterSettings; $set.Encoding = $utf8; $set.OmitXmlDeclaration = $true; $set.Indent = $false
    $w = [Xml.XmlWriter]::Create($ms, $set); $x.Save($w); $w.Close()
    $body = $utf8.GetString($ms.ToArray()).TrimStart([char]0xFEFF)
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`r`n" + $body)
}
function Col-Index([string]$letters) { $n = 0; foreach ($ch in $letters.ToCharArray()) { $n = $n * 26 + ([int][char]$ch - 64) }; return $n }

# ------------------------------------------------------------------ colour maths (contrast)
function Get-Lum([double]$r, [double]$g, [double]$b) {
    $out = @()
    foreach ($v in @($r, $g, $b)) { $x = $v / 255.0; if ($x -le 0.03928) { $out += ($x / 12.92) } else { $out += [math]::Pow(($x + 0.055) / 1.055, 2.4) } }
    return 0.2126 * $out[0] + 0.7152 * $out[1] + 0.0722 * $out[2]
}
function Hex-Rgb([string]$h) { return @([Convert]::ToInt32($h.Substring(0, 2), 16), [Convert]::ToInt32($h.Substring(2, 2), 16), [Convert]::ToInt32($h.Substring(4, 2), 16)) }
function Get-Ratio([string]$h1, [string]$h2) {
    $a = Hex-Rgb $h1; $b = Hex-Rgb $h2
    $l1 = Get-Lum $a[0] $a[1] $a[2]; $l2 = Get-Lum $b[0] $b[1] $b[2]
    if ($l1 -lt $l2) { $t = $l1; $l1 = $l2; $l2 = $t }
    return ($l1 + 0.05) / ($l2 + 0.05)
}
function Rgb-Hsl([double]$r, [double]$g, [double]$b) {
    $r /= 255; $g /= 255; $b /= 255
    $mx = [math]::Max($r, [math]::Max($g, $b)); $mn = [math]::Min($r, [math]::Min($g, $b)); $l = ($mx + $mn) / 2; $h = 0; $s = 0
    if ($mx -ne $mn) {
        $d = $mx - $mn
        if ($l -gt 0.5) { $s = $d / (2 - $mx - $mn) } else { $s = $d / ($mx + $mn) }
        if ($mx -eq $r) { $h = ($g - $b) / $d; if ($g -lt $b) { $h += 6 } } elseif ($mx -eq $g) { $h = ($b - $r) / $d + 2 } else { $h = ($r - $g) / $d + 4 }
        $h /= 6
    }
    return @($h, $s, $l)
}
function Hue-Rgb([double]$p, [double]$q, [double]$t) {
    if ($t -lt 0) { $t += 1 }; if ($t -gt 1) { $t -= 1 }
    if ($t -lt 1 / 6) { return $p + ($q - $p) * 6 * $t }
    if ($t -lt 1 / 2) { return $q }
    if ($t -lt 2 / 3) { return $p + ($q - $p) * (2 / 3 - $t) * 6 }
    return $p
}
function Hsl-Hex([double]$h, [double]$s, [double]$l) {
    if ($s -eq 0) { $r = $l; $g = $l; $b = $l } else {
        if ($l -lt 0.5) { $q = $l * (1 + $s) } else { $q = $l + $s - $l * $s }
        $p = 2 * $l - $q
        $r = Hue-Rgb $p $q ($h + 1 / 3); $g = Hue-Rgb $p $q $h; $b = Hue-Rgb $p $q ($h - 1 / 3)
    }
    return ('{0:X2}{1:X2}{2:X2}' -f [int][math]::Round($r * 255), [int][math]::Round($g * 255), [int][math]::Round($b * 255))
}
# the same colour, only darker, until it reaches the ratio on that background
function Get-Darker([string]$hex, [string]$bg, [double]$target) {
    $c = Hex-Rgb $hex; $hsl = Rgb-Hsl $c[0] $c[1] $c[2]; $l = $hsl[2]; $cur = $hex
    while ((Get-Ratio $cur $bg) -lt $target -and $l -gt 0.02) { $l -= 0.005; $cur = Hsl-Hex $hsl[0] $hsl[1] $l }
    return $cur
}

function Write-QuickReport($findings, $res, [string]$src, [string]$outFile, [string]$outXlsx, [string]$locHead) {
    # typed issues: there is no sheet to copy, so a small new report is written (one row per slide)
    function X([string]$t) { return [Security.SecurityElement]::Escape($t) }
    function Cl([string]$ref, [string]$t, [int]$st) { return '<c r="' + $ref + '" t="inlineStr"' + $(if ($st) { ' s="1"' } else { '' }) + '><is><t xml:space="preserve">' + (X $t) + '</t></is></c>' }
    $rows = New-Object System.Text.StringBuilder
    $heads = @($locHead, 'Issue', 'Note', 'Status', 'Owner', 'Comment'); $cols = @('A', 'B', 'C', 'D', 'E', 'F')
    [void]$rows.Append('<row r="1">'); for ($i = 0; $i -lt 6; $i++) { [void]$rows.Append((Cl ($cols[$i] + '1') $heads[$i] 1)) }; [void]$rows.Append('</row>')
    $rn2 = 2
    foreach ($f in $findings) {
        $vals = @(($f.Loc -replace '(?i)^slide\s+', ''), $f.Cond, $f.Note, $res[$f.Row].Status, 'S4C Issue Fixer', $res[$f.Row].Why)
        [void]$rows.Append('<row r="' + $rn2 + '">'); for ($i = 0; $i -lt 6; $i++) { [void]$rows.Append((Cl ($cols[$i] + $rn2) ([string]$vals[$i]) 0)) }; [void]$rows.Append('</row>'); $rn2++
    }
    $cnt = @{}; foreach ($f in $findings) { $s0 = $res[$f.Row].Status; if ($cnt.ContainsKey($s0)) { $cnt[$s0]++ } else { $cnt[$s0] = 1 } }
    $rows2 = New-Object System.Text.StringBuilder; $r3 = 1
    $sum = @(@('Issue Fixer (S4C)', ('Version ' + $IF_VERSION + ', ' + (Get-Date).ToString('yyyy-MM-dd HH:mm', $ci))), @('File', [IO.Path]::GetFileName($src)), @('Entered by', 'typed in the S4C Tools page'), @('Findings checked', [string]$findings.Count))
    foreach ($k in ($cnt.Keys | Sort-Object)) { $sum += , @($k, [string]$cnt[$k]) }
    $sum += , @('Fixed copy', [IO.Path]::GetFileName($outFile))
    foreach ($ln in $sum) { [void]$rows2.Append('<row r="' + $r3 + '">' + (Cl ('A' + $r3) $ln[0] 1) + (Cl ('B' + $r3) $ln[1] 0) + '</row>'); $r3++ }
    $ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
    $hd = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`r`n"
    $sh1 = $hd + '<worksheet ' + $ns + '><cols><col min="1" max="1" width="9" customWidth="1"/><col min="2" max="2" width="34" customWidth="1"/><col min="3" max="3" width="28" customWidth="1"/><col min="4" max="4" width="30" customWidth="1"/><col min="5" max="5" width="18" customWidth="1"/><col min="6" max="6" width="90" customWidth="1"/></cols><sheetData>' + $rows.ToString() + '</sheetData></worksheet>'
    $sh2 = $hd + '<worksheet ' + $ns + '><cols><col min="1" max="1" width="30" customWidth="1"/><col min="2" max="2" width="60" customWidth="1"/></cols><sheetData>' + $rows2.ToString() + '</sheetData></worksheet>'
    if (Test-Path -LiteralPath $outXlsx) { Remove-Item -LiteralPath $outXlsx -Force }
    $oz = [IO.Compression.ZipFile]::Open($outXlsx, 'Create')
    try {
        function Write-Entry($zip, [string]$name, [string]$text) { $e = $zip.CreateEntry($name); $st = $e.Open(); try { $bytes = $utf8.GetBytes($text); $st.Write($bytes, 0, $bytes.Length) } finally { $st.Close() } }
        Write-Entry $oz '[Content_Types].xml' ($hd + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>')
        Write-Entry $oz '_rels/.rels' ($hd + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        Write-Entry $oz 'xl/workbook.xml' ($hd + '<workbook ' + $ns + ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Findings" sheetId="1" r:id="rId1"/><sheet name="Notice" sheetId="2" r:id="rId2"/></sheets></workbook>')
        Write-Entry $oz 'xl/_rels/workbook.xml.rels' ($hd + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>')
        Write-Entry $oz 'xl/styles.xml' ($hd + '<styleSheet ' + $ns + '><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs></styleSheet>')
        Write-Entry $oz 'xl/worksheets/sheet1.xml' $sh1
        Write-Entry $oz 'xl/worksheets/sheet2.xml' $sh2
    } finally { $oz.Dispose() }
}

function Fix-Issues {
param([string]$PptxPath, [string]$XlsxPath, [string]$LinesPath)

$src = (Resolve-Path -LiteralPath $PptxPath).Path
$xin = if ($XlsxPath) { (Resolve-Path -LiteralPath $XlsxPath).Path } else { $null }
$dir = Split-Path -Parent $src
$base = [IO.Path]::GetFileNameWithoutExtension($src)
$outPptx = Join-Path $dir ($base + ' Fixed.pptx')
$outXlsx = Join-Path $dir ($base + ' Issue Report.xlsx')
Write-Host ('Fixing: ' + [IO.Path]::GetFileName($src))

# ---------------------------------------------------------------- 1. the issue sheet (or the typed lines)
$findings = New-Object System.Collections.Generic.List[object]
if ($xin) {
$xz = [IO.Compression.ZipFile]::OpenRead($xin)
try {
    $wb = Read-Entry $xz 'xl/workbook.xml'; $wbr = Read-Entry $xz 'xl/_rels/workbook.xml.rels'
    $ssText = Read-Entry $xz 'xl/sharedStrings.xml'
    $sheets = @{}
    foreach ($m in [regex]::Matches($wb, '<sheet\s[^>]*?>')) { $n1 = [regex]::Match($m.Value, '\sname="([^"]+)"').Groups[1].Value; $r1 = [regex]::Match($m.Value, 'r:id="([^"]+)"').Groups[1].Value; if ($n1) { $sheets[$n1] = $r1 } }
    $targetOf = @{}
    foreach ($m in [regex]::Matches($wbr, '<Relationship\s[^>]*?>')) { $i1 = [regex]::Match($m.Value, '\sId="([^"]+)"').Groups[1].Value; $t1 = [regex]::Match($m.Value, 'Target="([^"]+)"').Groups[1].Value; if ($i1) { $targetOf[$i1] = $t1 } }
    $findName = $null
    foreach ($k in $sheets.Keys) { if ($k -match '(?i)find') { $findName = $k } }
    if (-not $findName) { throw 'The issue sheet has no "Findings" sheet.' }
    $findPath = 'xl/' + ($targetOf[$sheets[$findName]] -replace '^/?(xl/)?', '')
    $findXml = Read-Entry $xz $findPath
} finally { $xz.Dispose() }

$shared = @()
if ($ssText) { foreach ($si in ([xml]$ssText).GetElementsByTagName('si')) { $shared += $si.InnerText } }
$fx = New-Xml $findXml
$nsm = New-Object Xml.XmlNamespaceManager($fx.NameTable); $nsm.AddNamespace('m', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
$rowsEl = @($fx.SelectNodes('//m:sheetData/m:row', $nsm))
function Cell-Text($c) {
    if ($c.GetAttribute('t') -eq 's') { $v = $c.SelectSingleNode('m:v', $nsm); if ($v) { return $shared[[int]$v.InnerText] } }
    $is = $c.SelectSingleNode('m:is', $nsm); if ($is) { return $is.InnerText }
    $v = $c.SelectSingleNode('m:v', $nsm); if ($v) { return $v.InnerText }
    return ''
}
$hdr = @{}
foreach ($c in $rowsEl[0].SelectNodes('m:c', $nsm)) { $col = ($c.GetAttribute('r') -replace '\d', ''); $hdr[(Cell-Text $c).Trim().ToLowerInvariant()] = $col }
function HCol([string]$like) { foreach ($k in $hdr.Keys) { if ($k -like $like) { return $hdr[$k] } }; return $null }
$cLoc = HCol 'location*'; $cRule = HCol 'rule*'; $cCond = HCol 'condition*'; $cMean = HCol 'what it means*'; $cStat = HCol 'status*'; $cOwn = HCol 'owner*'; $cCom = HCol 'comment*'; $cId = HCol 'id'
if (-not $cLoc -or -not $cCond -or -not $cStat -or -not $cCom) { throw 'The issue sheet does not have the columns Location, Condition, Status and Comment.' }
foreach ($r in ($rowsEl | Select-Object -Skip 1)) {
    $vals = @{}
    foreach ($c in $r.SelectNodes('m:c', $nsm)) { $vals[($c.GetAttribute('r') -replace '\d', '')] = Cell-Text $c }
    if (-not $vals[$cLoc] -and -not $vals[$cCond]) { continue }
    $findings.Add(@{ Row = [int]$r.GetAttribute('r'); Loc = [string]$vals[$cLoc]; Rule = [string]$vals[$cRule]; Cond = [string]$vals[$cCond]; Mean = [string]$vals[$cMean]; Id = [string]$vals[$cId] })
}
} else {
    if (-not $LinesPath -or -not (Test-Path -LiteralPath $LinesPath)) { throw 'No issue sheet and no typed issues were given.' }
    $lj = @(([IO.File]::ReadAllText($LinesPath, $utf8) | ConvertFrom-Json) | ForEach-Object { $_ })
    $rowNo = 2
    foreach ($ln in $lj) {
        $cond = ([string]$ln.cond).Trim(); if (-not $cond) { continue }
        $seen = @{}
        foreach ($part0 in ([string]$ln.slides -split '[,;]')) {
            $tk = $part0.Trim(); if (-not $tk) { continue }
            $mr = [regex]::Match($tk, '^(\d+)\s*[-\u2013]\s*(\d+)$')
            if ($mr.Success) { $a1 = [int]$mr.Groups[1].Value; $b1 = [int]$mr.Groups[2].Value; if ($b1 -lt $a1) { $t0 = $a1; $a1 = $b1; $b1 = $t0 }; if ($b1 - $a1 -gt 400) { $b1 = $a1 + 400 }; $nums = @($a1..$b1) }
            elseif ($tk -match '^\d+$') { $nums = @([int]$tk) } else { continue }
            foreach ($nn in $nums) {
                if ($seen.ContainsKey($nn)) { continue }; $seen[$nn] = $true
                $findings.Add(@{ Row = $rowNo; Loc = ('slide ' + $nn); Rule = ''; Cond = $cond; Mean = ''; Id = ''; Quick = $true; Note = [string]$ln.note }); $rowNo++
            }
        }
    }
    if ($findings.Count -eq 0) { throw 'No slide numbers were found in the typed issues.' }
}
Write-Host ('Looking up ' + $findings.Count + ' of ' + $findings.Count + ' findings')

# ---------------------------------------------------------------- 2. the deck
try { Copy-Item -LiteralPath $src -Destination $outPptx -Force; Set-ItemProperty -LiteralPath $outPptx -Name IsReadOnly -Value $false; $zip = [IO.Compression.ZipFile]::Open($outPptx, 'Update') }
catch { Remove-Item -LiteralPath $outPptx -Force -ErrorAction SilentlyContinue; throw ('The file could not be opened. Close it in PowerPoint and check that it is a normal .pptx file. (' + $_.Exception.Message + ')') }
$docs = @{}; $dirty = @{}; $origText = @{}
$nsP = 'http://schemas.openxmlformats.org/presentationml/2006/main'; $nsA = 'http://schemas.openxmlformats.org/drawingml/2006/main'
try {
    function Get-Doc([string]$name) {
        if ($docs.ContainsKey($name)) { return $docs[$name] }
        $t = Read-Entry $zip $name; if (-not $t) { return $null }
        $d = New-Xml $t; $docs[$name] = $d; return $d
    }
    function Get-Nsm($d) { $n = New-Object Xml.XmlNamespaceManager($d.NameTable); $n.AddNamespace('p', $nsP); $n.AddNamespace('a', $nsA); $n.AddNamespace('r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'); return ,$n }
    $pres = Read-Entry $zip 'ppt/presentation.xml'; $prel = Read-Entry $zip 'ppt/_rels/presentation.xml.rels'
    $relT = @{}
    foreach ($m in [regex]::Matches($prel, '<Relationship\s[^>]*?>')) {
        $id = [regex]::Match($m.Value, 'Id="([^"]+)"').Groups[1].Value; $tg = [regex]::Match($m.Value, 'Target="([^"]+)"').Groups[1].Value
        if ($id) { $relT[$id] = $tg }
    }
    $slideParts = New-Object System.Collections.Generic.List[string]
    foreach ($m in [regex]::Matches($pres, '<p:sldId\s[^>]*?r:id="([^"]+)"')) { $slideParts.Add('ppt/' + ($relT[$m.Groups[1].Value] -replace '^/?(ppt/)?', '')) }
    Write-Host ('Slides in the deck: ' + $slideParts.Count)

    function Slide-Part([int]$n) { if ($n -ge 1 -and $n -le $slideParts.Count) { return $slideParts[$n - 1] }; return $null }
    function Rel-Target([string]$part, [string]$type) {
        $rp = ($part -replace '[^/]+$', '_rels/') + ([IO.Path]::GetFileName($part)) + '.rels'
        $t = Read-Entry $zip $rp; if (-not $t) { return $null }
        foreach ($m in [regex]::Matches($t, '<Relationship\s[^>]*?>')) {
            if ($m.Value -match ('Type="[^"]*/' + $type + '"')) {
                $tg = [regex]::Match($m.Value, 'Target="([^"]+)"').Groups[1].Value
                $parts = New-Object System.Collections.Generic.List[string]
                foreach ($s in (($part -replace '[^/]+$', '') + $tg).Split('/')) { if ($s -eq '..') { if ($parts.Count) { $parts.RemoveAt($parts.Count - 1) } } elseif ($s -and $s -ne '.') { $parts.Add($s) } }
                return ($parts -join '/')
            }
        }
        return $null
    }
    function Shape-Children($tree) {
        $l = New-Object System.Collections.Generic.List[object]
        foreach ($c in $tree.ChildNodes) { if ($c.NodeType -eq 'Element' -and @('sp', 'pic', 'graphicFrame', 'grpSp', 'cxnSp', 'contentPart') -contains $c.LocalName) { $l.Add($c) } }
        return ,$l
    }
    function Is-Title($sh) {
        if ($sh.LocalName -ne 'sp') { return $false }
        $ph = $sh.SelectSingleNode('p:nvSpPr/p:nvPr/p:ph', (Get-Nsm $sh.OwnerDocument))
        return ($ph -and @('title', 'ctrTitle') -contains $ph.GetAttribute('type'))
    }
    function Shape-Text($sh) { $n = Get-Nsm $sh.OwnerDocument; return ((@($sh.SelectNodes('.//a:t', $n)) | ForEach-Object { $_.InnerText }) -join '') }
    function Slide-Title([int]$n) {
        $d = Get-Doc (Slide-Part $n); if (-not $d) { return $null }
        $tree = $d.SelectSingleNode('//p:cSld/p:spTree', (Get-Nsm $d))
        foreach ($sh in (Shape-Children $tree)) { if (Is-Title $sh) { return (Shape-Text $sh).Trim() } }
        return $null
    }
    function Get-Bounds($sh, [string]$slidePart) {
        $n = Get-Nsm $sh.OwnerDocument
        $x = $sh.SelectSingleNode('p:spPr/a:xfrm', $n)
        if (-not $x) { $x = $sh.SelectSingleNode('p:xfrm', $n) }
        if (-not $x) { $x = $sh.SelectSingleNode('p:grpSpPr/a:xfrm', $n) }
        $fromLayout = $false
        if (-not $x) {
            $fromLayout = $true
            $ph = $sh.SelectSingleNode('p:nvSpPr/p:nvPr/p:ph', $n)
            if ($ph) {
                $lay = Rel-Target $slidePart 'slideLayout'
                foreach ($part in @($lay, $(if ($lay) { Rel-Target $lay 'slideMaster' }))) {
                    if (-not $part) { continue }
                    $ld = Get-Doc $part; if (-not $ld) { continue }
                    $ln = Get-Nsm $ld; $idx = $ph.GetAttribute('idx'); $ty = $ph.GetAttribute('type')
                    foreach ($ps in $ld.SelectNodes('//p:cSld/p:spTree/p:sp', $ln)) {
                        $lp = $ps.SelectSingleNode('p:nvSpPr/p:nvPr/p:ph', $ln); if (-not $lp) { continue }
                        $match = $false
                        if ($idx -and $lp.GetAttribute('idx') -eq $idx) { $match = $true } elseif (-not $idx -and $ty -and $lp.GetAttribute('type') -eq $ty) { $match = $true } elseif (-not $idx -and -not $ty -and -not $lp.GetAttribute('type')) { $match = $true }
                        if ($match) { $x = $ps.SelectSingleNode('p:spPr/a:xfrm', $ln); if ($x) { break } }
                    }
                    if ($x) { break }
                }
            }
        }
        if (-not $x) { return $null }
        $o = $x.SelectSingleNode('a:off', $n); $e = $x.SelectSingleNode('a:ext', $n); if (-not $o -or -not $e) { return $null }
        if ($fromLayout) { return @([long]$o.GetAttribute('x'), [long]$o.GetAttribute('y'), [long]$e.GetAttribute('cx'), [long]$e.GetAttribute('cy'), 'L') }
        return @([long]$o.GetAttribute('x'), [long]$o.GetAttribute('y'), [long]$e.GetAttribute('cx'), [long]$e.GetAttribute('cy'))
    }
    # gives a top-level shape (sp or pic) an explicit position and size of its own, creating the <a:xfrm> on
    # p:spPr if the shape had none (its geometry was coming from the layout). Not used on grpSp: a group's
    # children sit in a local chOff/chExt coordinate space, so resizing the group alone would distort them.
    function Set-ShapeXfrm($sh, [long]$x, [long]$y, [long]$cx, [long]$cy) {
        $n = Get-Nsm $sh.OwnerDocument; $d0 = $sh.OwnerDocument
        $spPr = $sh.SelectSingleNode('p:spPr', $n); if (-not $spPr) { return $false }
        $xf = $spPr.SelectSingleNode('a:xfrm', $n)
        if (-not $xf) { $xf = $d0.CreateElement('a', 'xfrm', $nsA); [void]$spPr.PrependChild($xf) }
        $o = $xf.SelectSingleNode('a:off', $n); if (-not $o) { $o = $d0.CreateElement('a', 'off', $nsA); [void]$xf.PrependChild($o) }
        $e = $xf.SelectSingleNode('a:ext', $n); if (-not $e) { $e = $d0.CreateElement('a', 'ext', $nsA); [void]$xf.AppendChild($e) }
        $o.SetAttribute('x', [string]$x); $o.SetAttribute('y', [string]$y)
        $e.SetAttribute('cx', [string]$cx); $e.SetAttribute('cy', [string]$cy)
        return $true
    }
    # ---- the reading order and shape names SLID Macro uses: title first, then column by column (or row by row) as the slide is laid out;
    # a shape that sits mostly behind a picture stays behind it. Shapes are named Title / Picture / TextBox (TextBox 1, TextBox 2 ... when there are several).
    $sldW = 12192000.0; $mW = [regex]::Match($pres, '<p:sldSz\s[^>]*?cx="(\d+)"'); if ($mW.Success) { $sldW = [double]$mW.Groups[1].Value }
    $slideWpt = $sldW / 12700
    function Get-SlideOrder([string]$part, [int]$slideIdx) {
        $d = Get-Doc $part; $m = Get-Nsm $d
        $tree = $d.SelectSingleNode('//p:cSld/p:spTree', $m)
        $items = New-Object System.Collections.Generic.List[object]; $order = 0
        foreach ($c in $tree.ChildNodes) {
            if ($c.NodeType -ne 'Element') { continue }
            $order++
            if (@('sp', 'pic', 'grpSp', 'graphicFrame', 'cxnSp') -notcontains $c.LocalName) { continue }
            $kind = ''; $nv = $null
            switch ($c.LocalName) {
                'sp' {
                    $nv = $c.SelectSingleNode('p:nvSpPr/p:cNvPr', $m)
                    $ph = $c.SelectSingleNode('p:nvSpPr/p:nvPr/p:ph', $m)
                    $pt = if ($ph) { $ph.GetAttribute('type') } else { '' }
                    $txt = Shape-Text $c
                    if ($pt -eq 'title' -or $pt -eq 'ctrTitle') { $kind = 'Title' }
                    elseif ($pt -eq 'pic') { $kind = 'Picture' }
                    elseif ($txt.Length -gt 0) { if ($pt -eq 'subTitle') { $kind = 'Subtitle' } else { $kind = 'TextBox' } }
                }
                'pic' { $nv = $c.SelectSingleNode('p:nvPicPr/p:cNvPr', $m); $kind = 'Picture' }
                'grpSp' { $nv = $c.SelectSingleNode('p:nvGrpSpPr/p:cNvPr', $m); if ($c.SelectSingleNode('.//p:pic', $m)) { $kind = 'Picture' } }
            }
            $rk = 1; if ($kind -eq 'Title') { $rk = 0 }
            $b = Get-Bounds $c $part
            if ($b) { $x = [double]$b[0]; $y = [double]$b[1]; $w = [double]$b[2]; $h = [double]$b[3]; if ($b.Count -gt 4) { $h = 0.0 } } else { $x = 0.0; $y = 1e12; $w = 0.0; $h = 0.0 }
            $items.Add([pscustomobject]@{ Kind = $kind; Nv = $nv; Node = $c; RK = $rk; Y = [Math]::Round($y / 12700); X = $x; CX = (($x + $w / 2) / 12700); Order = $order; L = $x; T = $y; W = $w; H = $h })
        }
        if ($slideIdx -eq 0 -and -not @($items | Where-Object { $_.Kind -eq 'Subtitle' }).Count) {
            $tbs = @($items | Where-Object { $_.Kind -eq 'TextBox' }); if ($tbs.Count -eq 1) { $tbs[0].Kind = 'Subtitle' }
        }
        $sorted = New-Object System.Collections.Generic.List[object]
        foreach ($it in @($items | Where-Object { $_.RK -eq 0 } | Sort-Object Y, X, Order)) { $sorted.Add($it) }
        $rest = @($items | Where-Object { $_.RK -ne 0 })
        $placed = @($rest | Where-Object { $_.Y -lt 1e9 } | Sort-Object CX, Y, Order)
        $unplaced = @($rest | Where-Object { $_.Y -ge 1e9 } | Sort-Object Order)
        $clusters = New-Object System.Collections.Generic.List[object]; $cur = $null
        foreach ($it in $placed) {
            if ($null -eq $cur -or ($it.CX - $cur.Last) -gt ($slideWpt * 0.15)) { $cur = [pscustomobject]@{ Last = $it.CX; Items = (New-Object System.Collections.Generic.List[object]) }; $clusters.Add($cur) }
            $cur.Items.Add($it); $cur.Last = $it.CX
        }
        $multi = @($clusters | Where-Object { $_.Items.Count -ge 2 }).Count
        if ($clusters.Count -ge 2 -and $multi -ge 2) {
            foreach ($cl in $clusters) { foreach ($it in @($cl.Items | Sort-Object Y, X, Order)) { $sorted.Add($it) } }
        } else {
            $rowList = New-Object System.Collections.Generic.List[object]; $rowItems = $null; $rowStart = 0
            foreach ($it in @($placed | Sort-Object Y, X, Order)) {
                if ($null -eq $rowItems -or ($it.Y - $rowStart) -gt 18) { $rowItems = New-Object System.Collections.Generic.List[object]; $rowStart = $it.Y; $rowList.Add($rowItems) }
                $rowItems.Add($it)
            }
            foreach ($r in $rowList) { foreach ($it in @($r | Sort-Object X, Order)) { $sorted.Add($it) } }
        }
        foreach ($it in $unplaced) { $sorted.Add($it) }
        $guard = 0; $moved = $true
        while ($moved -and $guard -lt 50) {
            $moved = $false; $guard++
            for ($i = 0; $i -lt $sorted.Count -and -not $moved; $i++) {
                $s1 = $sorted[$i]
                if ($s1.RK -eq 0 -or $s1.Kind -eq 'Picture' -or $s1.W -le 0 -or $s1.H -le 0 -or $s1.T -ge 1e11) { continue }
                for ($j = 0; $j -lt $i; $j++) {
                    $pc = $sorted[$j]
                    if ($pc.Kind -ne 'Picture' -or $pc.Order -le $s1.Order -or $pc.W -le 0 -or $pc.H -le 0 -or $pc.T -ge 1e11) { continue }
                    $ow = [Math]::Min($s1.L + $s1.W, $pc.L + $pc.W) - [Math]::Max($s1.L, $pc.L)
                    $oh = [Math]::Min($s1.T + $s1.H, $pc.T + $pc.H) - [Math]::Max($s1.T, $pc.T)
                    if ($ow -le 0 -or $oh -le 0) { continue }
                    if (($ow * $oh) / ($s1.W * $s1.H) -gt 0.5) { $sorted.RemoveAt($i); $sorted.Insert($j, $s1); $moved = $true; break }
                }
            }
        }
        return [pscustomobject]@{ Tree = $tree; Items = $items; Sorted = @($sorted.ToArray()) }
    }
    # puts the shapes of a slide in that reading order; -Rename also gives the text shapes their TextBox names. Returns what changed.
    function Apply-SlideOrder([string]$part, [int]$slideIdx, [bool]$rename) {
        $o = Get-SlideOrder $part $slideIdx
        $orderChanged = $false
        for ($i = 0; $i -lt $o.Sorted.Count; $i++) { if ($o.Sorted[$i].Order -ne $o.Items[$i].Order) { $orderChanged = $true; break } }
        if ($orderChanged) {
            $anchor = $o.Tree.SelectSingleNode('p:extLst', (Get-Nsm $o.Tree.OwnerDocument))
            foreach ($it in $o.Sorted) {
                [void]$o.Tree.RemoveChild($it.Node)
                if ($anchor) { [void]$o.Tree.InsertBefore($it.Node, $anchor) } else { [void]$o.Tree.AppendChild($it.Node) }
            }
        }
        $renamed = 0
        if ($rename) {
            # a placeholder that was already on the slide is never renamed or replaced; only plain text boxes and the placeholders this tool just gave them
            $tot = @($o.Sorted | Where-Object { $_.Nv -and ($_.Kind -eq 'TextBox' -or $_.Kind -eq 'Subtitle') -and ((-not $_.Node.SelectSingleNode('p:nvSpPr/p:nvPr/p:ph', (Get-Nsm $_.Node.OwnerDocument))) -or ($script:convNodes -contains $_.Node)) })
            $byKind = @{}; foreach ($it in $tot) { if ($byKind.ContainsKey($it.Kind)) { $byKind[$it.Kind]++ } else { $byKind[$it.Kind] = 1 } }
            $run = @{}
            foreach ($it in $tot) {
                if ($run.ContainsKey($it.Kind)) { $run[$it.Kind]++ } else { $run[$it.Kind] = 1 }
                $nm = if ($byKind[$it.Kind] -eq 1) { $it.Kind } else { $it.Kind + ' ' + $run[$it.Kind] }
                if ($it.Nv.GetAttribute('name') -ne $nm) { $it.Nv.SetAttribute('name', $nm); $renamed++ }
            }
        }
        return [pscustomobject]@{ OrderChanged = $orderChanged; Renamed = $renamed; Count = $o.Sorted.Count }
    }
    # ---- loose text boxes get the placeholder their role needs: a credit line / other text gets a text (body) placeholder, a title gets the title placeholder,
    # the only text on the first slide gets the subtitle placeholder. Position, size, text and look stay as they are (the box keeps its own xfrm; bullets and spacing the
    # master would add to a body placeholder are switched off, and a missing font size is set to the 18 pt a text box has).
    $script:convNodes = New-Object System.Collections.Generic.List[object]
    $script:relEdits = @{}
    function Convert-Loose([string]$part, [int]$slideIdx) {
        $out = [pscustomobject]@{ Credit = 0; Title = 0; Subtitle = 0; Body = 0 }
        $d = Get-Doc $part; $n = Get-Nsm $d
        $tree = $d.SelectSingleNode('//p:cSld/p:spTree', $n)
        $hasTitle = $false; $hasSub = $false; $used = New-Object System.Collections.Generic.List[long]; $loose = New-Object System.Collections.Generic.List[object]
        foreach ($sh in (Shape-Children $tree)) {
            if ($sh.LocalName -ne 'sp') { continue }
            $ph = $sh.SelectSingleNode('p:nvSpPr/p:nvPr/p:ph', $n)
            if ($ph) {
                if (@('title', 'ctrTitle') -contains $ph.GetAttribute('type')) { $hasTitle = $true }
                if ($ph.GetAttribute('type') -eq 'subTitle') { $hasSub = $true }
                $ix = $ph.GetAttribute('idx'); if ($ix -match '^\d{1,9}$') { $used.Add([long]$ix) }
            } elseif ((Shape-Text $sh).Trim()) { $loose.Add($sh) }
        }
        if ($loose.Count -eq 0) { return $out }
        $layout = Rel-Target $part 'slideLayout'; $layHasSub = $false
        if ($layout) {
            $ld = Get-Doc $layout; if ($ld) {
                $ln = Get-Nsm $ld
                foreach ($p2 in @($ld.SelectNodes('//p:sp/p:nvSpPr/p:nvPr/p:ph', $ln))) {
                    $ix = $p2.GetAttribute('idx'); if ($ix -match '^\d{1,9}$') { $used.Add([long]$ix) }
                    if ($p2.GetAttribute('type') -eq 'subTitle') { $layHasSub = $true }
                }
            }
        }
        $next = 10; foreach ($u in $used) { if ($u -ge $next) { $next = $u + 1 } }
        # the topmost loose box is the title when the slide has none and it sits in the top fifth of the slide
        $sldH = 6858000.0; $mH = [regex]::Match($pres, '<p:sldSz\s[^>]*?cy="(\d+)"'); if ($mH.Success) { $sldH = [double]$mH.Groups[1].Value }
        $order = @($loose | Sort-Object { $b = Get-Bounds $_ $part; if ($b) { [double]$b[1] } else { 1e12 } })
        $subDone = $false
        foreach ($sh in $order) {
            $text = (Shape-Text $sh).Trim()
            $b = Get-Bounds $sh $part
            $role = 'body'
            if ($text -match '^(\u00A9|\(c\)|credit|source\s*:|photo|image\s+credit)' -or $text -match '^\s*.?\s*\u00A9') { $role = 'credit' }
            elseif (-not $hasTitle -and $b -and ([double]$b[1] -lt ($sldH * 0.2))) { $role = 'title' }
            elseif ($slideIdx -eq 0 -and $layHasSub -and -not $subDone -and -not $hasSub -and $loose.Count -eq 1) { $role = 'subtitle' }
            $nvPr = $sh.SelectSingleNode('p:nvSpPr/p:nvPr', $n); $ph = $d.CreateElement('p', 'ph', $nsP)
            if ($role -eq 'title') { $ph.SetAttribute('type', 'title'); $hasTitle = $true }
            elseif ($role -eq 'subtitle') { $ph.SetAttribute('type', 'subTitle'); $ph.SetAttribute('idx', '1'); $subDone = $true }
            else { $ph.SetAttribute('type', 'body'); $ph.SetAttribute('sz', 'quarter'); $ph.SetAttribute('idx', [string]$next); $next++ }
            [void]$nvPr.PrependChild($ph); $script:convNodes.Add($sh)
            $cnv = $sh.SelectSingleNode('p:nvSpPr/p:cNvSpPr', $n)
            if ($cnv) {
                if ($cnv.GetAttribute('txBox')) { [void]$cnv.Attributes.RemoveNamedItem('txBox') }
                if (-not $cnv.SelectSingleNode('a:spLocks', $n)) { $lk = $d.CreateElement('a', 'spLocks', $nsA); $lk.SetAttribute('noGrp', '1'); [void]$cnv.AppendChild($lk) }
            }
            if ($role -eq 'title') {
                $nv = $sh.SelectSingleNode('p:nvSpPr/p:cNvPr', $n); if ($nv -and $nv.GetAttribute('name') -notmatch '^Title') { $nv.SetAttribute('name', 'Title 1') }
            }
            if ($role -ne 'title') {
                foreach ($para in @($sh.SelectNodes('p:txBody/a:p', $n))) {
                    $pPr = $para.SelectSingleNode('a:pPr', $n)
                    if (-not $pPr) { $pPr = $d.CreateElement('a', 'pPr', $nsA); [void]$para.PrependChild($pPr) }
                    if (-not $pPr.HasAttribute('marL')) { $pPr.SetAttribute('marL', '0') }
                    if (-not $pPr.HasAttribute('indent')) { $pPr.SetAttribute('indent', '0') }
                    if (-not $pPr.SelectSingleNode('a:spcBef', $n)) {
                        $sb = $d.CreateElement('a', 'spcBef', $nsA); $sp = $d.CreateElement('a', 'spcPts', $nsA); $sp.SetAttribute('val', '0'); [void]$sb.AppendChild($sp)
                        $after = $pPr.SelectSingleNode('a:lnSpc', $n)
                        if ($after) { [void]$pPr.InsertAfter($sb, $after) } else { [void]$pPr.PrependChild($sb) }
                    }
                    if (-not ($pPr.SelectSingleNode('a:buNone', $n) -or $pPr.SelectSingleNode('a:buChar', $n) -or $pPr.SelectSingleNode('a:buAutoNum', $n))) {
                        $bu = $d.CreateElement('a', 'buNone', $nsA)
                        $anchor = $null; foreach ($nm in @('buFont', 'buClr', 'buSzPct', 'buSzPts', 'buSzTx', 'spcAft', 'spcBef', 'lnSpc')) { $anchor = $pPr.SelectSingleNode('a:' + $nm, $n); if ($anchor) { break } }
                        if ($anchor) { [void]$pPr.InsertAfter($bu, $anchor) } else { [void]$pPr.PrependChild($bu) }
                    }
                    foreach ($rp in @($para.SelectNodes('a:r/a:rPr', $n))) { if (-not $rp.HasAttribute('sz')) { $rp.SetAttribute('sz', '1800') } }
                }
            }
            if ($role -eq 'credit') { $out.Credit++ } elseif ($role -eq 'title') { $out.Title++ } elseif ($role -eq 'subtitle') { $out.Subtitle++ } else { $out.Body++ }
        }
        return $out
    }
    function Mark-Dirty([string]$part) { $dirty[$part] = $true }
    function Text-Bag($d) { $n = Get-Nsm $d; return ((@($d.SelectNodes('//a:t', $n)) | ForEach-Object { $_.InnerText } | Sort-Object) -join "`n") }

    # titles of every slide (for the repeated-title check)
    $titles = @{}
    for ($i = 1; $i -le $slideParts.Count; $i++) { $titles[$i] = Slide-Title $i }
    $quizWords = @('review', 'review questions', 'chapter review', 'quiz', 'check your understanding', 'test your knowledge', 'knowledge check')


    # ---- the real background of a slide (slide, then layout, then master) and whether a colour is really behind text
    $themeCache = @{}
    function Get-ThemeClr([string]$name, [string]$masterPart) {
        $md = Get-Doc $masterPart; if (-not $md) { return $null }
        $map = $md.SelectSingleNode('//p:clrMap', (Get-Nsm $md)); $k = $name
        if ($map -and $map.HasAttribute($name)) { $k = $map.GetAttribute($name) }
        $th = Rel-Target $masterPart 'theme'; if (-not $th) { return $null }
        if (-not $themeCache.ContainsKey($th)) { $themeCache[$th] = (Read-Entry $zip $th) }
        $mt = [regex]::Match([string]$themeCache[$th], '<a:' + $k + '>\s*<a:(?:srgbClr val|sysClr val="[^"]*" lastClr)="([0-9A-Fa-f]{6})"')
        if ($mt.Success) { return $mt.Groups[1].Value.ToUpperInvariant() }
        return $null
    }
    function Clr-Hex($clr, [string]$masterPart) {
        if (-not $clr) { return $null }
        $hx = $null
        if ($clr.LocalName -eq 'srgbClr') { $hx = $clr.GetAttribute('val').ToUpperInvariant() }
        elseif ($clr.LocalName -eq 'schemeClr') { $hx = Get-ThemeClr $clr.GetAttribute('val') $masterPart }
        if (-not $hx) { return $null }
        $lm = 1.0; $lo = 0.0; $tn = $null; $sd = $null
        foreach ($ch in $clr.ChildNodes) {
            if ($ch.NodeType -ne 'Element') { continue }
            if ($ch.LocalName -eq 'lumMod') { $lm = [double]$ch.GetAttribute('val') / 100000.0 }
            elseif ($ch.LocalName -eq 'lumOff') { $lo = [double]$ch.GetAttribute('val') / 100000.0 }
            elseif ($ch.LocalName -eq 'tint') { $tn = [double]$ch.GetAttribute('val') / 100000.0 }
            elseif ($ch.LocalName -eq 'shade') { $sd = [double]$ch.GetAttribute('val') / 100000.0 }
            else { return $null }
        }
        if ($null -ne $tn) { $c4 = Hex-Rgb $hx; $hx = ('{0:X2}{1:X2}{2:X2}' -f [int][math]::Round($c4[0] * $tn + 255 * (1 - $tn)), [int][math]::Round($c4[1] * $tn + 255 * (1 - $tn)), [int][math]::Round($c4[2] * $tn + 255 * (1 - $tn))) }
        if ($null -ne $sd) { $c4 = Hex-Rgb $hx; $hx = ('{0:X2}{1:X2}{2:X2}' -f [int][math]::Round($c4[0] * $sd), [int][math]::Round($c4[1] * $sd), [int][math]::Round($c4[2] * $sd)) }
        if ($lm -ne 1.0 -or $lo -ne 0.0) {
            $c3 = Hex-Rgb $hx; $hs = Rgb-Hsl $c3[0] $c3[1] $c3[2]
            $l2 = [math]::Min(1.0, [math]::Max(0.0, $hs[2] * $lm + $lo)); $hx = Hsl-Hex $hs[0] $hs[1] $l2
        }
        return $hx
    }
    function Get-RealBg([string]$part, $d) {
        $lay = Rel-Target $part 'slideLayout'; $mas = if ($lay) { Rel-Target $lay 'slideMaster' } else { $null }
        if (-not $mas) { return $null }
        foreach ($pt in @($part, $lay, $mas)) {
            $dd = Get-Doc $pt; if (-not $dd) { continue }; $n = Get-Nsm $dd
            $bg = $dd.SelectSingleNode('//p:cSld/p:bg', $n); if (-not $bg) { continue }
            $sf = $bg.SelectSingleNode('p:bgPr/a:solidFill/*', $n)
            if ($sf) { return (Clr-Hex $sf $mas) }
            $br = $bg.SelectSingleNode('p:bgRef', $n)
            if ($br -and $br.GetAttribute('idx') -eq '1001') { return (Clr-Hex $br.SelectSingleNode('a:schemeClr|a:srgbClr', $n) $mas) }
            return $null
        }
        return $null
    }
    # every filled shape or picture behind the text, in drawing order (master, layout, then the slide); '?' = a picture or gradient, colour unknown
    function Get-FillList([string]$part, $d) {
        $lay = Rel-Target $part 'slideLayout'; $mas = if ($lay) { Rel-Target $lay 'slideMaster' } else { $null }
        $out = New-Object System.Collections.Generic.List[object]
        foreach ($pt in @($mas, $lay, $part)) {
            if (-not $pt) { continue }
            $dd = Get-Doc $pt; if (-not $dd) { continue }; $dn = Get-Nsm $dd
            $tr = $dd.SelectSingleNode('//p:cSld/p:spTree', $dn); if (-not $tr) { continue }
            foreach ($sh in (Shape-Children $tr)) {
                if ($pt -ne $part -and $sh.SelectSingleNode('p:nvSpPr/p:nvPr/p:ph', $dn)) { continue }
                $hx = $null
                if ($sh.LocalName -eq 'pic') { $hx = '?' }
                elseif ($sh.LocalName -eq 'sp') {
                    $c = $sh.SelectSingleNode('p:spPr/a:solidFill/*', $dn)
                    if ($c) { $hx = Clr-Hex $c $mas; if (-not $hx) { $hx = '?' } }
                    elseif ($sh.SelectSingleNode('p:spPr/a:gradFill|p:spPr/a:blipFill|p:spPr/a:pattFill', $dn)) { $hx = '?' }
                } elseif ($sh.LocalName -eq 'grpSp') { $hx = '?' }
                if (-not $hx) { continue }
                $bd = Get-Bounds $sh $pt; if (-not $bd) { continue }
                $out.Add(@{ Sh = $sh; B = $bd; Hex = $hx; Part = $pt })
            }
        }
        return ,$out
    }
    # the colour right behind a top-level text shape: the topmost filled shape under its centre, otherwise the slide background
    function Get-BehindHex([string]$part, $d, $sh, $fills) {
        $tb = Get-Bounds $sh $part; if (-not $tb) { return '?' }
        $cx = $tb[0] + $tb[2] / 2.0; $cy = $tb[1] + $tb[3] / 2.0
        $res = Get-RealBg $part $d; if (-not $res) { $res = '?' }
        foreach ($fl in $fills) {
            if ($fl.Sh -eq $sh) { if ($fl.B[0] -le $cx -and $cx -le $fl.B[0] + $fl.B[2] -and $fl.B[1] -le $cy -and $cy -le $fl.B[1] + $fl.B[3]) { $res = $fl.Hex }; break }
            if ($fl.B[0] -le $cx -and $cx -le $fl.B[0] + $fl.B[2] -and $fl.B[1] -le $cy -and $cy -le $fl.B[1] + $fl.B[3]) { $res = $fl.Hex }
        }
        return $res
    }
    $script:lastBehind = ''
    function Test-BgBehindText([string]$part, $d, [string]$bgHex) {
        $n = Get-Nsm $d; $script:lastBehind = ''
        $tree = $d.SelectSingleNode('//p:cSld/p:spTree', $n); $fills = Get-FillList $part $d; $any = $false
        foreach ($sh in (Shape-Children $tree)) {
            if (-not (Shape-Text $sh).Trim() -and $sh.LocalName -ne 'graphicFrame') { continue }
            $any = $true; $h = Get-BehindHex $part $d $sh $fills
            if ($h -eq '?' -or $h -eq $bgHex) { return $true }
            if (-not $script:lastBehind) { $script:lastBehind = $h }
        }
        if (-not $any) { return $true }
        return $false
    }
    # quick entry only: the sheet's "what it means" text is not there, so colours and languages are read from the slide itself
    $script:deckLang = $null
    function Get-DeckLang {
        if ($script:deckLang) { return $script:deckLang }
        $cnt = @{}
        foreach ($sp in $slideParts) { $dd = Get-Doc $sp; if (-not $dd) { continue }; foreach ($nd in @($dd.SelectNodes('//a:rPr[@lang]', (Get-Nsm $dd)))) { $lg = $nd.GetAttribute('lang'); if ($cnt.ContainsKey($lg)) { $cnt[$lg]++ } else { $cnt[$lg] = 1 } } }
        $best = $null; foreach ($k in $cnt.Keys) { if (-not $best -or $cnt[$k] -gt $cnt[$best]) { $best = $k } }
        $script:deckLang = $best; return $best
    }
    function Quick-Lang($d, [string]$part) {
        $def = Get-DeckLang
        if (-not $def) { return @{ Status = 'Not fixed - needs a person'; Why = 'No language tag was found in the deck to compare with.' } }
        $n = Get-Nsm $d; $cnt = 0; $other = 0; $pre = ($def -split '-')[0]
        foreach ($nd in @($d.SelectNodes('//a:rPr[@lang]|//a:endParaRPr[@lang]|//a:defRPr[@lang]', $n))) {
            $lg = $nd.GetAttribute('lang'); if ($lg -eq $def) { continue }
            if (($lg -split '-')[0] -eq $pre) { $nd.SetAttribute('lang', $def); $cnt++ } else { $other++ }
        }
        if ($cnt) { Mark-Dirty $part; $w = 'Set ' + $cnt + ' text run(s) to ' + $def + ' (the language most of the deck uses). Only the language tag changed, no text.'; if ($other) { $w += ' ' + $other + ' run(s) in a different language were left alone.' }; return @{ Status = 'Fixed'; Why = $w } }
        if ($other) { return @{ Status = 'Not fixed - needs a person'; Why = 'The slide has text tagged in a different language (not a regional variant of ' + $def + '). It was left alone because it may be intended.' } }
        return @{ Status = 'False positive (likely)'; Why = 'Every text run on this slide already uses ' + $def + ', the language most of the deck uses.' }
    }
    # the fill of a table cell: its own fill, otherwise the table style (first row, last row, banded rows, whole table); '?' when it cannot be told
    $script:tblStyles = $null
    function Get-CellBg($tc, [string]$part, $d, $fills) {
        $n = Get-Nsm $d; $lay = Rel-Target $part 'slideLayout'; $mas = if ($lay) { Rel-Target $lay 'slideMaster' } else { $null }
        $pr = $tc.SelectSingleNode('a:tcPr', $n)
        if ($pr) {
            if ($pr.SelectSingleNode('a:gradFill|a:blipFill|a:pattFill', $n)) { return '?' }
            $c = $pr.SelectSingleNode('a:solidFill/*', $n); if ($c) { $h = Clr-Hex $c $mas; if ($h) { return $h } else { return '?' } }
            if ($pr.SelectSingleNode('a:noFill', $n)) { $gf = $tc.SelectSingleNode('ancestor::p:graphicFrame[1]', $n); return (Get-BehindHex $part $d $gf $fills) }
        }
        $tr = $tc.ParentNode; $tbl = $tr.ParentNode; $tp = $tbl.SelectSingleNode('a:tblPr', $n); $gf = $tc.SelectSingleNode('ancestor::p:graphicFrame[1]', $n)
        $sid = $null; if ($tp) { $si = $tp.SelectSingleNode('a:tableStyleId', $n); if ($si) { $sid = $si.InnerText.Trim() } }
        if (-not $sid) { return (Get-BehindHex $part $d $gf $fills) }
        if (-not $script:tblStyles) { $tt = Read-Entry $zip 'ppt/tableStyles.xml'; if ($tt) { $script:tblStyles = New-Xml $tt } }
        if (-not $script:tblStyles) { return '?' }
        $sn = Get-Nsm $script:tblStyles
        $st = $script:tblStyles.SelectSingleNode("//a:tblStyle[@styleId='" + $sid + "']", $sn); if (-not $st) { return '?' }
        $rows = @($tbl.SelectNodes('a:tr', $n)); $ri = [array]::IndexOf($rows, $tr); $first = ($tp -and $tp.GetAttribute('firstRow') -eq '1'); $last = ($tp -and $tp.GetAttribute('lastRow') -eq '1'); $band = ($tp -and $tp.GetAttribute('bandRow') -eq '1')
        $cols = @($tr.SelectNodes('a:tc', $n)); $ci0 = [array]::IndexOf($cols, $tc)
        if (($tp -and $tp.GetAttribute('firstCol') -eq '1' -and $ci0 -eq 0 -and $st.SelectSingleNode('a:firstCol/a:tcStyle/a:fill', $sn)) -or ($tp -and $tp.GetAttribute('lastCol') -eq '1' -and $ci0 -eq $cols.Count - 1 -and $st.SelectSingleNode('a:lastCol/a:tcStyle/a:fill', $sn)) -or ($tp -and $tp.GetAttribute('bandCol') -eq '1' -and $st.SelectSingleNode('a:band1V/a:tcStyle/a:fill', $sn))) { return '?' }
        $part2 = 'wholeTbl'
        if ($first -and $ri -eq 0) { $part2 = 'firstRow' }
        elseif ($last -and $ri -eq $rows.Count - 1) { $part2 = 'lastRow' }
        elseif ($band) { $j = $ri - $(if ($first) { 1 } else { 0 }); if ($j % 2 -eq 0) { $part2 = 'band1H' } else { $part2 = 'band2H' } }
        foreach ($pn in @($part2, 'wholeTbl')) {
            $fe = $st.SelectSingleNode('a:' + $pn + '/a:tcStyle/a:fill', $sn)
            if (-not $fe) { continue }
            if ($fe.SelectSingleNode('a:noFill', $sn)) { return (Get-BehindHex $part $d $gf $fills) }
            $c = $fe.SelectSingleNode('a:solidFill/*', $sn); if ($c) { $h = Clr-Hex $c $mas; if ($h) { return $h } else { return '?' } }
            return '?'
        }
        return (Get-BehindHex $part $d $gf $fills)
    }
    # ---- text on a picture: the colour behind the text is worked out from the picture itself (a small grid of its pixels under the text box)
    $script:imgCache = @{}
    function Get-ImgGrid([string]$imgPart) {
        if ($script:imgCache.ContainsKey($imgPart)) { return $script:imgCache[$imgPart] }
        $grid = $null
        try {
            $e = $zip.GetEntry($imgPart)
            if ($e -and $imgPart -match '(?i)\.(png|jpe?g|bmp|gif|tiff?)$') {
                $gn = 48; $gR = New-Object 'int[]' ($gn * $gn); $gG = New-Object 'int[]' ($gn * $gn); $gB = New-Object 'int[]' ($gn * $gn)
                $ms = New-Object IO.MemoryStream; $st = $e.Open(); $st.CopyTo($ms); $st.Close(); [void]$ms.Seek(0, 'Begin')
                if ($env:IF_PYGRID) {
                    # test hook only: decode with an outside tool that prints N*N lines of "r g b"
                    $tmp = [IO.Path]::GetTempFileName(); [IO.File]::WriteAllBytes($tmp, $ms.ToArray())
                    $lines = @(& $env:IF_PYGRID $tmp $gn); Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue
                    for ($k = 0; $k -lt $gn * $gn; $k++) { $t = $lines[$k].Split(' '); $gR[$k] = [int]$t[0]; $gG[$k] = [int]$t[1]; $gB[$k] = [int]$t[2] }
                } else {
                    Add-Type -AssemblyName System.Drawing
                    $img = [System.Drawing.Image]::FromStream($ms); $bm = New-Object System.Drawing.Bitmap($img, $gn, $gn)
                    for ($yy = 0; $yy -lt $gn; $yy++) { for ($xx = 0; $xx -lt $gn; $xx++) {
                        $c = $bm.GetPixel($xx, $yy); $a = $c.A / 255.0; $k = $yy * $gn + $xx
                        $gR[$k] = [int]($c.R * $a + 255 * (1 - $a)); $gG[$k] = [int]($c.G * $a + 255 * (1 - $a)); $gB[$k] = [int]($c.B * $a + 255 * (1 - $a))
                    } }
                    $bm.Dispose(); $img.Dispose()
                }
                $grid = @{ N = $gn; R = $gR; G = $gG; B = $gB }
            }
        } catch { $grid = $null }
        $script:imgCache[$imgPart] = $grid; return $grid
    }
    function Rel-ById([string]$part, [string]$rid) {
        $rp = ($part -replace '[^/]+$', '_rels/') + ([IO.Path]::GetFileName($part)) + '.rels'
        $t = Read-Entry $zip $rp; if (-not $t) { return $null }
        foreach ($m in [regex]::Matches($t, '<Relationship\s[^>]*?>')) {
            if ([regex]::Match($m.Value, '\sId="([^"]+)"').Groups[1].Value -eq $rid) {
                $tg = [regex]::Match($m.Value, 'Target="([^"]+)"').Groups[1].Value
                $parts = New-Object System.Collections.Generic.List[string]
                foreach ($s1 in (($part -replace '[^/]+$', '') + $tg).Split('/')) { if ($s1 -eq '..') { if ($parts.Count) { $parts.RemoveAt($parts.Count - 1) } } elseif ($s1 -and $s1 -ne '.') { $parts.Add($s1) } }
                return ($parts -join '/')
            }
        }
        return $null
    }
    # the colour of the part of a picture that sits under a text box: the pixel at the 10th percentile of contrast against the text (the worse end, but not a single stray pixel)
    function Get-PicRegionHex([string]$ownerPart, $blipFill, $n, $pb, $tb, [string]$fgHex) {
        $blip = $blipFill.SelectSingleNode('a:blip', $n); if (-not $blip) { return '?' }
        $rid = $blip.GetAttribute('embed', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'); if (-not $rid) { return '?' }
        $img = Rel-ById $ownerPart $rid; if (-not $img) { return '?' }
        $g = Get-ImgGrid $img; if (-not $g) { return '?' }
        $gn = $g.N; $l = 0.0; $t = 0.0; $r = 0.0; $b = 0.0
        $sr = $blipFill.SelectSingleNode('a:srcRect', $n)
        if ($sr) { foreach ($pair in @(@('l', 'l'), @('t', 't'), @('r', 'r'), @('b', 'b'))) { $v = $sr.GetAttribute($pair[0]); if ($v) { Set-Variable -Name $pair[1] -Value ([double]$v / 100000.0) } } }
        $whole = [bool]$blipFill.SelectSingleNode('a:tile', $n)
        $x0 = [math]::Max($pb[0], $tb[0]); $y0 = [math]::Max($pb[1], $tb[1]); $x1 = [math]::Min($pb[0] + $pb[2], $tb[0] + $tb[2]); $y1 = [math]::Min($pb[1] + $pb[3], $tb[1] + $tb[3])
        if ($x1 -le $x0 -or $y1 -le $y0 -or $pb[2] -le 0 -or $pb[3] -le 0) { return '?' }
        if ($whole) { $fx0 = 0.0; $fx1 = 1.0; $fy0 = 0.0; $fy1 = 1.0 }
        else {
            $fx0 = $l + (($x0 - $pb[0]) / $pb[2]) * (1 - $l - $r); $fx1 = $l + (($x1 - $pb[0]) / $pb[2]) * (1 - $l - $r)
            $fy0 = $t + (($y0 - $pb[1]) / $pb[3]) * (1 - $t - $b); $fy1 = $t + (($y1 - $pb[1]) / $pb[3]) * (1 - $t - $b)
        }
        $i0 = [math]::Max(0, [math]::Min($gn - 1, [int][math]::Floor($fx0 * $gn))); $i1 = [math]::Max($i0, [math]::Min($gn - 1, [int][math]::Ceiling($fx1 * $gn) - 1))
        $j0 = [math]::Max(0, [math]::Min($gn - 1, [int][math]::Floor($fy0 * $gn))); $j1 = [math]::Max($j0, [math]::Min($gn - 1, [int][math]::Ceiling($fy1 * $gn) - 1))
        $fg = Hex-Rgb $fgHex; $fl = Get-Lum $fg[0] $fg[1] $fg[2]; $list = New-Object System.Collections.Generic.List[object]
        for ($jj = $j0; $jj -le $j1; $jj++) { for ($ii = $i0; $ii -le $i1; $ii++) {
            $k = $jj * $gn + $ii; $pl = Get-Lum $g.R[$k] $g.G[$k] $g.B[$k]
            $hi = [math]::Max($fl, $pl); $lo = [math]::Min($fl, $pl)
            $list.Add(@{ Q = ($hi + 0.05) / ($lo + 0.05); Hex = ('{0:X2}{1:X2}{2:X2}' -f $g.R[$k], $g.G[$k], $g.B[$k]) })
        } }
        if ($list.Count -eq 0) { return '?' }
        $sorted = @($list | Sort-Object { $_.Q }); return $sorted[[int][math]::Floor(($sorted.Count - 1) * 0.1)].Hex
    }
    # the colour behind a top-level text shape when what is behind it is a picture (a picture on the slide, the layout or the master, or a picture used as the slide background)
    function Get-ImageBehind([string]$part, $d, $sh, $fills, [string]$fgHex) {
        $tb = Get-Bounds $sh $part; if (-not $tb) { return '?' }
        $cx = $tb[0] + $tb[2] / 2.0; $cy = $tb[1] + $tb[3] / 2.0
        for ($k = $fills.Count - 1; $k -ge 0; $k--) {
            $fl = $fills[$k]; if ($fl.Sh -eq $sh) { continue }
            if ($fl.B[0] -le $cx -and $cx -le $fl.B[0] + $fl.B[2] -and $fl.B[1] -le $cy -and $cy -le $fl.B[1] + $fl.B[3]) {
                if ($fl.Hex -ne '?') { return $fl.Hex }
                $dd = $fl.Sh.OwnerDocument; $dn = Get-Nsm $dd; $bf = $null
                if ($fl.Sh.LocalName -eq 'pic') { $bf = $fl.Sh.SelectSingleNode('p:blipFill', $dn) } elseif ($fl.Sh.LocalName -eq 'sp') { $bf = $fl.Sh.SelectSingleNode('p:spPr/a:blipFill', $dn) }
                if (-not $bf) { return '?' }
                return (Get-PicRegionHex $fl.Part $bf $dn $fl.B $tb $fgHex)
            }
        }
        # no shape covers it: a picture used as the background of the slide, its layout or its master
        $lay = Rel-Target $part 'slideLayout'; $mas = if ($lay) { Rel-Target $lay 'slideMaster' } else { $null }
        foreach ($pt in @($part, $lay, $mas)) {
            if (-not $pt) { continue }
            $dd = Get-Doc $pt; if (-not $dd) { continue }; $dn = Get-Nsm $dd
            $bg = $dd.SelectSingleNode('//p:cSld/p:bg', $dn); if (-not $bg) { continue }
            $bf = $bg.SelectSingleNode('p:bgPr/a:blipFill', $dn); if (-not $bf) { return '?' }
            $sw = 9144000; $sh2 = 6858000; $mm = [regex]::Match($pres, '<p:sldSz\s[^>]*?cx="(\d+)"[^>]*?cy="(\d+)"'); if ($mm.Success) { $sw = [long]$mm.Groups[1].Value; $sh2 = [long]$mm.Groups[2].Value }
            return (Get-PicRegionHex $pt $bf $dn @(0, 0, $sw, $sh2) $tb $fgHex)
        }
        return '?'
    }
    # every coloured text run is checked against the colour right behind it (table cell fill, shape fill or the slide background)
    function Quick-Contrast($d, [string]$part) {
        $n = Get-Nsm $d; $lay = Rel-Target $part 'slideLayout'; $mas = if ($lay) { Rel-Target $lay 'slideMaster' } else { $null }
        $fills = Get-FillList $part $d
        $fixed = 0; $unk = 0; $low = 0; $okN = 0; $minAll = 99.0; $minAfter = 99.0
        foreach ($rp in @($d.SelectNodes('//a:rPr[a:solidFill]', $n))) {
            $ce = $rp.SelectSingleNode('a:solidFill/*[1]', $n); $fgv = Clr-Hex $ce $mas
            if (-not $fgv) { $unk++; continue }
            $tc = $rp.SelectSingleNode('ancestor::a:tc[1]', $n)
            if ($tc) { $bg = Get-CellBg $tc $part $d $fills }
            else {
                $sp = $rp.SelectSingleNode('ancestor::p:sp[1]', $n)
                if (-not $sp -or $sp.ParentNode.LocalName -ne 'spTree') { $unk++; continue }
                $bg = Get-BehindHex $part $d $sp $fills
                if ($bg -eq '?') { $bg = Get-ImageBehind $part $d $sp $fills $fgv }
            }
            if (-not $bg -or $bg -eq '?') { $unk++; continue }
            $sz = 0; $szA = $rp.GetAttribute('sz'); if ($szA) { $sz = [int]$szA }; $bold = ($rp.GetAttribute('b') -eq '1')
            $need = if ($sz -ge 2400 -or ($bold -and $sz -ge 1400)) { 3.0 } else { 4.5 }
            $ratio = Get-Ratio $fgv $bg
            if ($ratio -lt $minAll) { $minAll = $ratio }
            if ($ratio -ge $need) { $okN++; continue }
            $bb = Hex-Rgb $bg
            if ($ce.LocalName -ne 'srgbClr' -or (Get-Lum $bb[0] $bb[1] $bb[2]) -lt 0.4) { $low++; continue }
            $new = Get-Darker $fgv $bg ($need + 0.2); $r2 = Get-Ratio $new $bg
            if ($r2 -lt $need) { $low++; continue }
            $ce.SetAttribute('val', $new); $fixed++; if ($r2 -lt $minAfter) { $minAfter = $r2 }
        }
        if ($fixed) { Mark-Dirty $part; $w = 'Darkened the text colour of ' + $fixed + ' run(s) so the contrast is at least ' + [math]::Round($minAfter, 2).ToString($ci) + ':1. Only the colour changed, no text.'; if ($low + $unk) { $w += ' ' + ($low + $unk) + ' other run(s) need a person to check.' }; return @{ Status = 'Fixed'; Why = $w } }
        if ($low) { return @{ Status = 'Not fixed - needs a person'; Why = $low + ' text run(s) are too close in colour to what is behind them, and the colour is from the theme or the background is dark, so darkening would not help. The text or background colour has to be chosen by a person.' } }
        if ($unk) { return @{ Status = 'Not fixed - needs a person'; Why = 'The background behind ' + $unk + ' coloured text run(s) is a picture, gradient or inherited colour that cannot be worked out here. Check the contrast by eye.' } }
        if ($okN) { return @{ Status = 'False positive (likely)'; Why = 'The checker could not resolve the background, so each coloured text run was checked against the real colour behind it (table cell fills from the table style, shape fills, pictures and the slide background). The lowest contrast is ' + [math]::Round($minAll, 2).ToString($ci) + ':1, which passes. Nothing changed.' } }
        [void](Test-BgBehindText $part $d 'none'); $bh = $script:lastBehind
        return @{ Status = 'False positive (likely)'; Why = 'No text colour is set on this slide itself; the text takes its colour from the theme' + $(if ($bh -and $bh -ne '?') { ' and sits on #' + $bh } else { '' }) + '. The checker says its theme resolution is approximate, so this is most likely a false positive. Nothing changed.' }
    }

    # ---------------------------------------------------------------- 3. go through the findings
    $res = @{}
    $nDone = 0
    foreach ($f in $findings) {
        $nDone++
        if ($nDone % 10 -eq 0) { Write-Host ('Looking up ' + $nDone + ' of ' + $findings.Count + ' findings') }
        $status = 'Not fixed - needs a person'; $why = 'This tool has no automatic check for this kind of finding yet.'
        $sl = 0; $m = [regex]::Match($f.Loc, '(?i)slide\s+(\d+)'); if ($m.Success) { $sl = [int]$m.Groups[1].Value }
        $part = if ($sl) { Slide-Part $sl } else { $null }
        $d = if ($part) { Get-Doc $part } else { $null }
        try {
        if (-not $d) { $why = 'The slide named in this finding was not found in the deck.' }
        elseif ($f.Cond -match '(?i)different regional language') {
            $mm = [regex]::Match($f.Mean, "declare\s+['\u2018\u2019""]?([A-Za-z]{2,3}(?:-[A-Za-z0-9]+)*)['\u2018\u2019""]?\s+while the presentation['\u2018\u2019]?s default is\s+['\u2018\u2019""]?([A-Za-z]{2,3}(?:-[A-Za-z0-9]+)*)")
            $done = $false
            if ($mm.Success) {
                $from = $mm.Groups[1].Value; $to = $mm.Groups[2].Value; $n = Get-Nsm $d; $cnt = 0
                foreach ($nd in @($d.SelectNodes('//a:rPr[@lang]|//a:endParaRPr[@lang]|//a:defRPr[@lang]', $n))) { if ($nd.GetAttribute('lang') -ieq $from) { $nd.SetAttribute('lang', $to); $cnt++ } }
                if ($cnt) { Mark-Dirty $part; $status = 'Fixed'; $why = 'Set ' + $cnt + ' text run(s) from ' + $from + ' to ' + $to + ' (the presentation default). Only the language tag changed, no text.'; $done = $true }
            }
            # the sheet text was missing, in a different wording, or the tag was already gone: compare the slide with the deck's language instead
            if (-not $done) { $qr = Quick-Lang $d $part; $status = $qr.Status; $why = $qr.Why }
        }
        elseif ($f.Cond -match '(?i)duplicate slide title') {
            $mm = [regex]::Match($f.Mean, "repeats the title '(.*)' \(also on slide (\d+)\)")
            $tl = if ($mm.Success) { $mm.Groups[1].Value } else { [string]$titles[$sl] }
            $run = 1; $k = $sl - 1; while ($k -ge 1 -and $titles[$k] -eq $titles[$sl]) { $run++; $k-- }; $k = $sl + 1; while ($k -le $slideParts.Count -and $titles[$k] -eq $titles[$sl]) { $run++; $k++ }
            if ($quizWords -contains $tl.ToLowerInvariant() -and $run -ge 3) {
                $status = 'False positive (likely)'; $why = 'The title "' + $tl + '" is a label repeated on ' + $run + ' slides in a row (question and answer slides). Nothing changed. A person should confirm that the repeated label is intended.'
            } else {
                $status = 'Not fixed - needs a content change'; $why = 'Making the title unique means changing the title text, which this tool never does. SLID Macro numbers repeated titles as (1 of N).'
            }
        }
        elseif (($f.Cond -match '(?i)contrast') -or ($f.Mean -match '(?i)contrast manually|background could not be resolved')) {
            $mm = [regex]::Match($f.Mean, 'text #([0-9A-Fa-f]{6}) on background #([0-9A-Fa-f]{6}) has a contrast ratio of ([0-9.]+):1, below the required ([0-9.]+):1')
            if ($mm.Success) {
                $fg = $mm.Groups[1].Value.ToUpperInvariant(); $bg = $mm.Groups[2].Value.ToUpperInvariant(); $need = [double]::Parse($mm.Groups[4].Value, $ci)
                $skipFix = $false
                if (-not (Test-BgBehindText $part $d $bg)) {
                    $real = $script:lastBehind; $rr = Get-Ratio $fg $real
                    if ($rr -ge $need) { $skipFix = $true; $status = 'False positive (likely)'; $why = 'The checker measured against #' + $bg + ', but nothing with that colour sits behind the text on this slide (it is a band or other decoration elsewhere on the layout). The text sits on #' + $real + ', where its contrast is ' + [math]::Round($rr, 2).ToString($ci) + ':1 (needed ' + $need.ToString($ci) + ':1). Nothing changed.' }
                    else { $bg = $real }
                }
                if (-not $skipFix) {
                    $bb = Hex-Rgb $bg
                    if ((Get-Lum $bb[0] $bb[1] $bb[2]) -lt 0.4) { $status = 'Not fixed - needs a person'; $why = 'The text is dark on a dark background (#' + $bg + '), so darkening would not help. The text or the background colour has to be chosen by a person.' }
                    else {
                        $new = Get-Darker $fg $bg ($need + 0.2); $ratio = Get-Ratio $new $bg
                        $n = Get-Nsm $d; $cnt = 0
                        foreach ($nd in @($d.SelectNodes('//a:rPr/a:solidFill/a:srgbClr|//a:endParaRPr/a:solidFill/a:srgbClr|//a:defRPr/a:solidFill/a:srgbClr', $n))) { if ($nd.GetAttribute('val').ToUpperInvariant() -eq $fg) { $nd.SetAttribute('val', $new); $cnt++ } }
                        if ($cnt) { Mark-Dirty $part; $status = 'Fixed'; $why = 'Darkened the text colour of ' + $cnt + ' run(s) from #' + $fg + ' to #' + $new + ' (contrast on #' + $bg + ' is now ' + [math]::Round($ratio, 2).ToString($ci) + ':1, needed ' + $need.ToString($ci) + ':1). Only the colour changed, no text.' }
                        else { $why = 'The colour #' + $fg + ' is not set on the text of this slide (it comes from the theme or layout), so it was left alone.' }
                    }
                }
            }
            else { $qr = Quick-Contrast $d $part; $status = $qr.Status; $why = $qr.Why }
        }
        elseif ($f.Cond -match '(?i)(no|missing|without|empty)\s+(non-?empty\s+)?title\s+placeholder|title\s+placeholder\s+(is\s+)?(missing|empty)' -or $f.Mean -match '(?i)no\s+non-?empty\s+title\s+placeholder') {
            # a slide whose title is not tied to the layout's title placeholder (typical after slides were pasted between decks): re-tie it. Text, position, size and look stay as they are.
            $n = Get-Nsm $d; $tree = $d.SelectSingleNode('//p:cSld/p:spTree', $n)
            $titleSh = @(); foreach ($s0 in (Shape-Children $tree)) { if ($s0.LocalName -ne 'sp') { continue }; $ph0 = $s0.SelectSingleNode('p:nvSpPr/p:nvPr/p:ph', $n); if ($ph0 -and (@('title', 'ctrTitle') -contains $ph0.GetAttribute('type'))) { $titleSh += $s0 } }
            $layoutIdx = $null; $layoutHas = $false; $layout = Rel-Target $part 'slideLayout'
            if ($layout) { $ld = Get-Doc $layout; if ($ld) { $ln = Get-Nsm $ld; foreach ($p2 in @($ld.SelectNodes('//p:sp/p:nvSpPr/p:nvPr/p:ph', $ln))) { if (@('title', 'ctrTitle') -contains $p2.GetAttribute('type')) { $layoutHas = $true; $layoutIdx = $p2.GetAttribute('idx'); break } } } }
            $switched = $null; $divDone = $false; $orphKept = $false
            # a divider-style slide (for example a section slide on a "Blank" layout with a colour band): its heading is a text placeholder that the LAYOUT styles
            # (big, centred, coloured). Moving such a slide to another layout would lose the band and the look, so the layout is kept: the heading becomes the title
            # placeholder and the look it got from the layout is written onto it. Text, position and size stay as they are.
            if (-not $layoutHas -and $layout -and $titleSh.Count -eq 0 -and $ld) {
                $txSp = @(); foreach ($s0 in (Shape-Children $tree)) { if ($s0.LocalName -eq 'sp' -and (Shape-Text $s0).Trim()) { $txSp += $s0 } }
                if ($txSp.Count -eq 1) {
                    $c0 = $txSp[0]; $q0 = $c0.SelectSingleNode('p:nvSpPr/p:nvPr/p:ph', $n)
                    if ($q0 -and (@('title', 'ctrTitle', 'subTitle', 'dt', 'ftr', 'sldNum') -notcontains $q0.GetAttribute('type'))) {
                        $qi = $q0.GetAttribute('idx'); $lph = $null
                        foreach ($p2 in @($ld.SelectNodes('//p:sp[p:nvSpPr/p:nvPr/p:ph]', $ln))) { $pp = $p2.SelectSingleNode('p:nvSpPr/p:nvPr/p:ph', $ln); if ($pp.GetAttribute('idx') -eq $qi) { $lph = $p2; break } }
                        $l1 = $null; if ($lph) { $l1 = $lph.SelectSingleNode('p:txBody/a:lstStyle/a:lvl1pPr', $ln) }
                        $l1r = $null; if ($l1) { $l1r = $l1.SelectSingleNode('a:defRPr', $ln) }
                        $heading = $false
                        if ($l1) { if ($l1.SelectSingleNode('a:buNone', $ln)) { $heading = $true }; if ($l1r -and $l1r.GetAttribute('sz') -match '^\d+$' -and [int]$l1r.GetAttribute('sz') -ge 3200) { $heading = $true } }
                        if ($heading) {
                            $q0.SetAttribute('type', 'title'); if ($q0.HasAttribute('sz')) { [void]$q0.Attributes.RemoveNamedItem('sz') }; if ($q0.HasAttribute('idx')) { [void]$q0.Attributes.RemoveNamedItem('idx') }
                            # the position and size come from the layout placeholder; a title placeholder would take them from the master, so they are written onto the slide
                            $spP = $c0.SelectSingleNode('p:spPr', $n); $lxf = $lph.SelectSingleNode('p:spPr/a:xfrm', $ln)
                            if ($spP -and $lxf -and -not $spP.SelectSingleNode('a:xfrm', $n)) { $nxf = $d.ImportNode($lxf, $true); if ($spP.FirstChild) { [void]$spP.InsertBefore($nxf, $spP.FirstChild) } else { [void]$spP.AppendChild($nxf) } }
                            $bp = $c0.SelectSingleNode('p:txBody/a:bodyPr', $n); $lbp = $lph.SelectSingleNode('p:txBody/a:bodyPr', $ln)
                            if ($bp -and $lbp) { foreach ($at in @('anchor', 'anchorCtr', 'lIns', 'tIns', 'rIns', 'bIns')) { if ($lbp.HasAttribute($at) -and -not $bp.HasAttribute($at)) { $bp.SetAttribute($at, $lbp.GetAttribute($at)) } } }
                            # the title style of the master has its own fill, margins and auto-fit: the look the layout gave (no fill, normal margins, no shrinking) is written onto the slide
                            if ($spP -and -not $spP.SelectSingleNode('a:noFill|a:solidFill|a:gradFill|a:blipFill', $n)) { $nf = $d.CreateElement('a', 'noFill', $nsA); $gx = $spP.SelectSingleNode('a:prstGeom|a:custGeom', $n); if ($gx) { [void]$spP.InsertAfter($nf, $gx) } else { $xx = $spP.SelectSingleNode('a:xfrm', $n); if ($xx) { [void]$spP.InsertAfter($nf, $xx) } else { [void]$spP.AppendChild($nf) } } }
                            if ($bp) {
                                foreach ($at in @(@('lIns', '91440'), @('tIns', '45720'), @('rIns', '91440'), @('bIns', '45720'))) { if (-not $bp.HasAttribute($at[0])) { $bp.SetAttribute($at[0], $at[1]) } }
                                if (-not $bp.SelectSingleNode('a:noAutofit|a:normAutofit|a:spAutoFit', $n)) { [void]$bp.AppendChild($d.CreateElement('a', 'noAutofit', $nsA)) }
                            }
                            foreach ($pa in @($c0.SelectNodes('p:txBody/a:p', $n))) {
                                $ppr = $pa.SelectSingleNode('a:pPr', $n)
                                if (-not $ppr) { $ppr = $d.CreateElement('a', 'pPr', $nsA); if ($pa.FirstChild) { [void]$pa.InsertBefore($ppr, $pa.FirstChild) } else { [void]$pa.AppendChild($ppr) } }
                                foreach ($at in @('marL', 'indent', 'algn')) { if ($l1.HasAttribute($at) -and -not $ppr.HasAttribute($at)) { $ppr.SetAttribute($at, $l1.GetAttribute($at)) } }
                                if (-not $ppr.SelectSingleNode('a:lnSpc', $n)) { $e1 = $d.CreateElement('a', 'lnSpc', $nsA); $e2 = $d.CreateElement('a', 'spcPct', $nsA); $e2.SetAttribute('val', '100000'); [void]$e1.AppendChild($e2); if ($ppr.FirstChild) { [void]$ppr.InsertBefore($e1, $ppr.FirstChild) } else { [void]$ppr.AppendChild($e1) } }
                                if (-not $ppr.SelectSingleNode('a:spcBef', $n)) { $e1 = $d.CreateElement('a', 'spcBef', $nsA); $e2 = $d.CreateElement('a', 'spcPts', $nsA); $e2.SetAttribute('val', '1500'); [void]$e1.AppendChild($e2); $ls = $ppr.SelectSingleNode('a:lnSpc', $n); [void]$ppr.InsertAfter($e1, $ls) }
                                if ($l1.SelectSingleNode('a:buNone', $ln) -and -not $ppr.SelectSingleNode('a:buNone|a:buChar|a:buAutoNum|a:buBlip', $n)) { $bn = $d.CreateElement('a', 'buNone', $nsA); $nx = $ppr.SelectSingleNode('a:tabLst|a:defRPr|a:extLst', $n); if ($nx) { [void]$ppr.InsertBefore($bn, $nx) } else { [void]$ppr.AppendChild($bn) } }
                            }
                            $rps = New-Object System.Collections.Generic.List[object]
                            foreach ($r0 in @($c0.SelectNodes('p:txBody/a:p/a:r', $n))) { $rp = $r0.SelectSingleNode('a:rPr', $n); if (-not $rp) { $rp = $d.CreateElement('a', 'rPr', $nsA); if ($r0.FirstChild) { [void]$r0.InsertBefore($rp, $r0.FirstChild) } else { [void]$r0.AppendChild($rp) } }; $rps.Add($rp) }
                            foreach ($e0 in @($c0.SelectNodes('p:txBody/a:p/a:endParaRPr', $n))) { $rps.Add($e0) }
                            foreach ($e0 in @($c0.SelectNodes('p:txBody/a:p/a:br', $n))) { $rp = $e0.SelectSingleNode('a:rPr', $n); if (-not $rp) { $rp = $d.CreateElement('a', 'rPr', $nsA); [void]$e0.AppendChild($rp) }; $rps.Add($rp) }
                            foreach ($rp in $rps) {
                                if ($l1r) {
                                    foreach ($at in @('sz', 'b', 'i')) { if ($l1r.HasAttribute($at) -and -not $rp.HasAttribute($at)) { $rp.SetAttribute($at, $l1r.GetAttribute($at)) } }
                                    $lf = $l1r.SelectSingleNode('a:solidFill', $ln)
                                    if ($lf -and -not $rp.SelectSingleNode('a:solidFill|a:noFill|a:gradFill', $n)) { $cp = $d.ImportNode($lf, $true); $after = $rp.SelectSingleNode('a:ln', $n); if ($after) { [void]$rp.InsertAfter($cp, $after) } elseif ($rp.FirstChild) { [void]$rp.InsertBefore($cp, $rp.FirstChild) } else { [void]$rp.AppendChild($cp) } }
                                }
                            }
                            $nv = $c0.SelectSingleNode('p:nvSpPr/p:cNvPr', $n); if ($nv -and $nv.GetAttribute('name') -notmatch '^Title') { $nv.SetAttribute('name', 'Title 1') }
                            $divDone = $true; $layoutHas = $true; $layoutIdx = ''; $titleSh = @($c0)
                        }
                    }
                }
            }
            # a slide that already has its own title placeholder (cut loose from the layout, for example idx 4294967295) on a layout that carries the design
            # (a background picture or colour band): the slide stays on that layout, because another layout would lose the design (white text on a white slide).
            # The title is simply tied to the master title again; its text, position, size and look stay as they are.
            if (-not $layoutHas -and $layout -and $titleSh.Count -gt 0 -and $ld) {
                $keepTxt = @($titleSh | Where-Object { (Shape-Text $_).Trim() })
                $lxml = Read-Entry $zip $layout
                $hasLook = ($lxml -match '<p:bg>') -or (@([regex]::Matches($lxml, '<p:sp>(?:(?!</p:sp>).)*?<p:nvPr[^>]*userDrawn="1"', 'Singleline')).Count -gt 0) -or ($lxml -match '<p:pic>')
                if ($keepTxt.Count -gt 0 -and $hasLook) { $layoutHas = $true; $layoutIdx = ''; $divDone = $true; $orphKept = $true }
            }
            if (-not $layoutHas -and $layout) {
                # the layout (usually Blank) has no title placeholder: move the slide to a layout of the same master that has one. Shapes keep their own position and size.
                $hasBodyPh = $false; foreach ($s0 in (Shape-Children $tree)) { if ($s0.LocalName -eq 'sp') { $q0 = $s0.SelectSingleNode('p:nvSpPr/p:nvPr/p:ph', $n); if ($q0 -and (@('title', 'ctrTitle', 'subTitle') -notcontains $q0.GetAttribute('type'))) { $hasBodyPh = $true } } }
                $curRel = Read-Entry $zip (($layout -replace '[^/]+$', '_rels/') + [IO.Path]::GetFileName($layout) + '.rels'); $curMaster = [regex]::Match($curRel, 'slideMasters/([^"]+)"').Groups[1].Value
                $best = $null; $bestScore = -1
                foreach ($en in @($zip.Entries | Where-Object { $_.FullName -match '^ppt/slideLayouts/slideLayout\d+\.xml$' })) {
                    $lx = Read-Entry $zip $en.FullName; if (-not $lx) { continue }
                    $lr = Read-Entry $zip ('ppt/slideLayouts/_rels/' + $en.Name + '.rels'); if ([regex]::Match($lr, 'slideMasters/([^"]+)"').Groups[1].Value -ne $curMaster) { continue }
                    $phs = @([regex]::Matches($lx, '<p:ph\b[^>]*/?>') | ForEach-Object { $_.Value })
                    $tcount = @($phs | Where-Object { $_ -match 'type="title"' -and $_ -notmatch 'orient="vert"' }).Count
                    if ($tcount -ne 1) { continue }
                    $others = @($phs | Where-Object { $_ -notmatch 'type="title"' })
                    $score = 0
                    if ($hasBodyPh) { if ($others.Count -eq 1 -and $others[0] -match 'idx="1"' -and $others[0] -notmatch 'orient=|sz="half"|type="pic"|type="body" sz') { $score = 3 } elseif ($others.Count -ge 1) { $score = 1 } }
                    else { if ($others.Count -eq 0) { $score = 3 } else { $score = 1 } }
                    if ($score -gt $bestScore) { $best = $en.FullName; $bestScore = $score }
                }
                if ($best) {
                    $relPath = ($part -replace '[^/]+$', '_rels/') + [IO.Path]::GetFileName($part) + '.rels'
                    if (-not $script:relEdits.ContainsKey($relPath)) { $script:relEdits[$relPath] = Read-Entry $zip $relPath }
                    $oldName = [IO.Path]::GetFileName($layout); $newName = [IO.Path]::GetFileName($best)
                    $script:relEdits[$relPath] = [regex]::Replace($script:relEdits[$relPath], 'slideLayouts/' + [regex]::Escape($oldName) + '"', 'slideLayouts/' + $newName + '"')
                    $oldLayName = [regex]::Match((Read-Entry $zip $layout), '<p:cSld\s+name="([^"]*)"').Groups[1].Value; if (-not $oldLayName) { $oldLayName = 'a layout' }
                    $newLayName = [regex]::Match((Read-Entry $zip $best), '<p:cSld\s+name="([^"]*)"').Groups[1].Value; if (-not $newLayName) { $newLayName = 'with a title' }
                    $layout = $best; $switched = $newName
                    $ld = Get-Doc $layout; $layoutHas = $false; $layoutIdx = $null
                    if ($ld) { $ln = Get-Nsm $ld; foreach ($p2 in @($ld.SelectNodes('//p:sp/p:nvSpPr/p:nvPr/p:ph', $ln))) { if (@('title', 'ctrTitle') -contains $p2.GetAttribute('type')) { $layoutHas = $true; $layoutIdx = $p2.GetAttribute('idx'); break } } }
                    # a text placeholder whose number does not exist on the new layout is tied to the layout's content placeholder
                    if ($layoutHas -and $hasBodyPh) {
                        $lidx = @{}; if ($ld) { foreach ($p2 in @($ld.SelectNodes('//p:sp/p:nvSpPr/p:nvPr/p:ph', $ln))) { $lidx[$p2.GetAttribute('idx')] = $p2.GetAttribute('type') } }
                        $cidx = $null; foreach ($k in $lidx.Keys) { if ($k -and (@('', 'body', 'obj') -contains $lidx[$k]) -and -not $cidx) { $cidx = $k } }
                        if ($cidx) { foreach ($s0 in (Shape-Children $tree)) { if ($s0.LocalName -ne 'sp') { continue }; $q0 = $s0.SelectSingleNode('p:nvSpPr/p:nvPr/p:ph', $n); if ($q0 -and (@('title', 'ctrTitle', 'subTitle') -notcontains $q0.GetAttribute('type')) -and -not $lidx.ContainsKey($q0.GetAttribute('idx'))) { $q0.SetAttribute('idx', $cidx); break } } }
                    }
                    Mark-Dirty $part
                }
            }
            if (-not $layoutHas) { $why = 'The layout this slide uses has no title placeholder and no layout with a title was found in the deck, so the slide title cannot be tied to one. Choose a layout with a title (Home > Layout) and put the title text in it.' }
            elseif ($titleSh.Count -gt 0) {
                $withText = @($titleSh | Where-Object { (Shape-Text $_).Trim() })
                if ($withText.Count -eq 0) { $why = 'The title placeholder on this slide is empty. Writing the title text is a content decision, so this tool leaves it to a person.' }
                else {
                    $want = if ($layoutIdx) { $layoutIdx } else { '' }; $cnt = 0
                    foreach ($ts in $withText) {
                        $ph1 = $ts.SelectSingleNode('p:nvSpPr/p:nvPr/p:ph', $n); $cur = $ph1.GetAttribute('idx'); $curN = if ($cur) { $cur } else { '0' }; $wantN = if ($want) { $want } else { '0' }
                        if ($curN -ne $wantN) { if ($want) { $ph1.SetAttribute('idx', $want) } else { [void]$ph1.Attributes.RemoveNamedItem('idx') }; $cnt++ }
                    }
                    if ($cnt -or $switched -or $divDone) { Mark-Dirty $part; $status = 'Fixed'; $why = $(if ($orphKept) { 'The slide has its own title placeholder, but it was cut loose from the layout, which has no title. The layout carries the design (background and colour band), so the slide stays on it, and the title is now tied to the master title.' } elseif ($divDone) { 'This is a divider-style slide: its heading was a text placeholder that the layout styles (size, colour, centring, colour band). The layout was kept so the design stays exactly as it was, and the heading is now the slide title placeholder. ' } elseif ($switched) { 'The slide used a layout with no title placeholder (' + '"' + $oldLayName + '"), so its title could not be recognised. The slide now uses the layout "' + $newLayName + '" and the title is tied to its title placeholder. ' } else { 'The slide title had a placeholder number that does not exist on the layout (typical after pasting slides from another deck), so it was not recognised as the title. It is now tied to the layout title placeholder. ' }) + 'Text, position, size and look are unchanged.' }
                    else { $status = 'False positive (likely)'; $why = 'The slide already has a title placeholder with text that is tied to the layout title. Nothing changed.' }
                }
            }
            else {
                # no title placeholder at all: the topmost loose text box in the top fifth of the slide becomes the title placeholder
                $sldH2 = 6858000.0; $mH2 = [regex]::Match($pres, '<p:sldSz\s[^>]*?cy="(\d+)"'); if ($mH2.Success) { $sldH2 = [double]$mH2.Groups[1].Value }
                $cand = $null; $candY = 1e12
                foreach ($s0 in (Shape-Children $tree)) {
                    if ($s0.LocalName -ne 'sp' -or $s0.SelectSingleNode('p:nvSpPr/p:nvPr/p:ph', $n)) { continue }
                    $tx = (Shape-Text $s0).Trim(); if (-not $tx -or $tx -match '^\s*.?\s*(©|\(c\))') { continue }
                    $bb2 = Get-Bounds $s0 $part; if (-not $bb2) { continue }
                    if ([double]$bb2[1] -lt ($sldH2 * 0.2) -and [double]$bb2[1] -lt $candY) { $cand = $s0; $candY = [double]$bb2[1] }
                }
                if (-not $cand) { $why = 'The slide has no title placeholder and no text box near the top that could be the title. A person has to add the title.' }
                else {
                    $nvPr = $cand.SelectSingleNode('p:nvSpPr/p:nvPr', $n); $ph2 = $d.CreateElement('p', 'ph', $nsP); $ph2.SetAttribute('type', 'title'); [void]$nvPr.PrependChild($ph2)
                    $cnv = $cand.SelectSingleNode('p:nvSpPr/p:cNvSpPr', $n)
                    if ($cnv) { if ($cnv.GetAttribute('txBox')) { [void]$cnv.Attributes.RemoveNamedItem('txBox') }; if (-not $cnv.SelectSingleNode('a:spLocks', $n)) { $lk = $d.CreateElement('a', 'spLocks', $nsA); $lk.SetAttribute('noGrp', '1'); [void]$cnv.AppendChild($lk) } }
                    $nv = $cand.SelectSingleNode('p:nvSpPr/p:cNvPr', $n); if ($nv -and $nv.GetAttribute('name') -notmatch '^Title') { $nv.SetAttribute('name', 'Title 1') }
                    Mark-Dirty $part; $status = 'Fixed'; $why = 'The slide had no title placeholder, so the text box at the top of the slide ("' + ((Shape-Text $cand).Trim() -replace '\s+', ' ') + '") was made the title placeholder. Text, position, size and look are unchanged.'
                }
            }
        }
        elseif ($f.Cond -match '(?i)title is not first') {
            $tree = $d.SelectSingleNode('//p:cSld/p:spTree', (Get-Nsm $d)); $sh = Shape-Children $tree
            $t = $null; foreach ($s in $sh) { if (Is-Title $s) { $t = $s; break } }
            if (-not $t) { $why = 'No title was found on this slide.' }
            elseif ($sh[0] -eq $t) { $status = 'False positive (likely)'; $why = 'The title is already the first shape in the reading order.' }
            else {
                $grp = $null; foreach ($c in $tree.ChildNodes) { if ($c.NodeType -eq 'Element' -and $c.LocalName -eq 'grpSpPr') { $grp = $c } }
                $tree.RemoveChild($t) | Out-Null; $tree.InsertAfter($t, $grp) | Out-Null; Mark-Dirty $part
                $status = 'Fixed'; $why = 'Moved the title to the start of the reading order. Nothing was moved on the slide and no text changed.'
            }
        }
        elseif ($f.Cond -match '(?i)(picture|image)s?\s+(is|are)?\s*not\s+(vertically\s+)?(centred|centered)') {
            $n = Get-Nsm $d; $tree = $d.SelectSingleNode('//p:cSld/p:spTree', $n); $kids = Shape-Children $tree
            $sldH3 = 6858000.0; $mH4 = [regex]::Match($pres, '<p:sldSz\s[^>]*?cy="(\d+)"'); if ($mH4.Success) { $sldH3 = [double]$mH4.Groups[1].Value }
            $sldW3 = 9144000.0; $mW4 = [regex]::Match($pres, '<p:sldSz\s[^>]*?cx="(\d+)"'); if ($mW4.Success) { $sldW3 = [double]$mW4.Groups[1].Value }
            # the largest top-level picture on the slide (a picture inside a group is left alone: a group's
            # children sit in a local coordinate space, so resizing just the picture would distort the group)
            $pic = $null; $picB = $null; $bestArea = 0.0
            foreach ($sh0 in $kids) {
                if ($sh0.LocalName -ne 'pic') { continue }
                $b0 = Get-Bounds $sh0 $part; if (-not $b0) { continue }
                $area = [double]$b0[2] * [double]$b0[3]
                if ($area -gt $bestArea) { $bestArea = $area; $pic = $sh0; $picB = $b0 }
            }
            if (-not $pic) { $why = 'No picture of its own (outside a group) was found on this slide.' }
            else {
                $px = [double]$picB[0]; $py = [double]$picB[1]; $pw = [double]$picB[2]; $ph0 = [double]$picB[3]
                # the space available for the picture: bounded by whatever sits directly above and below it
                # (its own current position is not one of those bounds, so a picture pinned at the very top is
                # still given the true space between the title above it and the caption/credit line below it)
                $margin = $sldH3 * 0.03; $topBound = $margin; $botBound = $sldH3 - $margin
                foreach ($sh0 in $kids) {
                    if ($sh0 -eq $pic) { continue }
                    $b0 = Get-Bounds $sh0 $part; if (-not $b0) { continue }
                    $ox = [double]$b0[0]; $oy = [double]$b0[1]; $ow = [double]$b0[2]; $oh = [double]$b0[3]
                    $overlapW = [Math]::Min($px + $pw, $ox + $ow) - [Math]::Max($px, $ox)
                    if ($overlapW -le 0) { continue }   # a shape in a different column does not bound the picture
                    $bottomEdge = $oy + $oh
                    if ($bottomEdge -le ($py + $ph0 * 0.5) -and $bottomEdge -gt $topBound) { $topBound = $bottomEdge }
                    if ($oy -ge ($py + $ph0 * 0.5) -and $oy -lt $botBound) { $botBound = $oy }
                }
                $avail = $botBound - $topBound
                if ($pw -ge ($sldW3 * 0.9) -and $ph0 -ge ($sldH3 * 0.9)) { $status = 'False positive (likely)'; $why = 'The picture fills the whole slide (a cover or background picture), so there is nothing to centre. Nothing changed.' }
                elseif ($avail -le ($sldH3 * 0.1)) { $why = 'There is not enough free space above and below the picture to centre it safely, so nothing was changed.' }
                else {
                    # preferred: centre the picture on the slide itself, up and down and side to side. Its bottom edge is kept where it
                    # is (the space under it stays free for a caption), so a picture pinned to the top becomes smaller and is mirrored
                    # around the middle of the slide. The size is also kept clear of whatever sits above and below it.
                    $slideCY = $sldH3 / 2.0; $curBottom = $py + $ph0
                    $half = [Math]::Min($slideCY - $topBound, $botBound - $slideCY)
                    if ($curBottom -gt $slideCY) { $half = [Math]::Min($half, $curBottom - $slideCY) }
                    if ($half -gt 0 -and ($half * 2.0) -ge ($ph0 * 0.5)) { $targetH = [Math]::Min($ph0, $half * 2.0); $centerY = $slideCY }
                    else { $targetH = [Math]::Min($ph0, $avail * 0.82); $centerY = $topBound + $avail / 2.0 }   # not possible on the slide centre: centre it in the free space instead
                    $targetW = $pw * ($targetH / $ph0)
                    $newY = $centerY - $targetH / 2.0
                    $newX = ($sldW3 - $targetW) / 2.0
                    $curCenterY = $py + $ph0 / 2.0; $curCenterX = $px + $pw / 2.0; $slideCenterX = $sldW3 / 2.0
                    $already = ([Math]::Abs($curCenterY - $centerY) -lt ($sldH3 * 0.025)) -and ([Math]::Abs($curCenterX - $slideCenterX) -lt ($sldW3 * 0.02)) -and ($ph0 -le ($targetH * 1.02))
                    if ($already) { $status = 'False positive (likely)'; $why = 'The picture is already centred, side to side and up and down. Nothing changed.' }
                    else {
                        [void](Set-ShapeXfrm $pic ([long]$newX) ([long]$newY) ([long]$targetW) ([long]$targetH))
                        Mark-Dirty $part
                        $status = 'Fixed'; $why = 'Resized the picture (keeping its proportions) and centred it, side to side and up and down on the slide, clear of the text above and below it.'
                    }
                }
            }
        }
        elseif ($f.Cond -match '(?i)reading order may not match|loose text box') {
            # handled after the other findings: the slide gets the SLID Macro reading order and shape names in one go
            $status = 'DEFER'
        }
        } catch { $status = 'Not fixed - needs a person'; $why = 'The tool could not process this finding: ' + $_.Exception.Message }
        $res[$f.Row] = @{ Status = $status; Why = $why; Sl = $sl; Part = $part }
    }
    # reading order + names (SLID Macro rules) once per slide, then every deferred finding on that slide gets the result
    $slideDone = @{}
    $looseParts = @{}; foreach ($f in $findings) { if ($res[$f.Row].Status -eq 'DEFER' -and $f.Cond -match '(?i)loose text box' -and $res[$f.Row].Part) { $looseParts[$res[$f.Row].Part] = $true } }
    foreach ($f in $findings) {
        if ($res[$f.Row].Status -ne 'DEFER') { continue }
        $part = $res[$f.Row].Part; $why = ''; $status = 'Not fixed - needs a person'
        try {
            if (-not $part) { $why = 'The slide named in this finding was not found in the deck.' }
            else {
                if (-not $slideDone.ContainsKey($part)) {
                    $idx = [int]$res[$f.Row].Sl - 1
                    $cv = $null
                    if ($looseParts.ContainsKey($part)) { $cv = Convert-Loose $part $idx; if ($cv.Credit + $cv.Title + $cv.Subtitle + $cv.Body) { Mark-Dirty $part } }
                    $slideDone[$part] = Apply-SlideOrder $part $idx $true
                    $slideDone[$part] | Add-Member -NotePropertyName Conv -NotePropertyValue $cv
                    if ($slideDone[$part].OrderChanged -or $slideDone[$part].Renamed) { Mark-Dirty $part }
                }
                $r = $slideDone[$part]; $isLoose = ($f.Cond -match '(?i)loose text box')
                $cvn = 0; if ($r.Conv) { $cvn = $r.Conv.Credit + $r.Conv.Title + $r.Conv.Subtitle + $r.Conv.Body }
                if ($isLoose -and $cvn) {
                    $status = 'Fixed'; $bits = @()
                    if ($r.Conv.Credit) { $bits += ('a text placeholder for ' + $r.Conv.Credit + ' credit line(s)') }
                    if ($r.Conv.Title) { $bits += 'the title placeholder for the slide title' }
                    if ($r.Conv.Subtitle) { $bits += 'the subtitle placeholder for the subtitle' }
                    if ($r.Conv.Body) { $bits += ('a text placeholder for ' + $r.Conv.Body + ' text box(es)') }
                    $why = 'Gave ' + ($bits -join ', ') + ', named TextBox in the Selection Pane and placed in the reading order. Text, position, size and look are unchanged.'
                } elseif ($r.OrderChanged -or $r.Renamed) {
                    $status = 'Fixed'
                    $why = 'Put the shapes in the reading order SLID Macro uses (title first, then column by column or top to bottom, left to right; anything sitting behind a picture stays behind it)'
                    if ($r.Renamed) { $why += ' and named the text boxes TextBox in the Selection Pane (TextBox 1, TextBox 2 when there are several)' }
                    $why += '. Credit lines are text boxes too. Text, position, size and look are unchanged.'
                } else {
                    $status = 'False positive (likely)'
                    if ($isLoose) { $why = 'The text boxes are already in the correct reading order and named TextBox in the Selection Pane. Credit lines normally stay as text boxes, so nothing was changed.' }
                    else { $why = 'The reading order already follows the visual order (title first, then the layout of the slide).' }
                }
            }
        } catch { $why = 'The tool could not process this finding: ' + $_.Exception.Message }
        $res[$f.Row] = @{ Status = $status; Why = $why }
    }

    # ---------------------------------------------------------------- 4. the content guard: no text may have changed
    foreach ($part in @($dirty.Keys)) {
        $before = Read-Entry $zip $part
        $bagB = Text-Bag (New-Xml $before); $bagA = Text-Bag $docs[$part]
        if ($bagB -ne $bagA) { throw ('Stopped: the text on ' + $part + ' would have changed. Nothing was saved.') }
    }
    foreach ($part in @($dirty.Keys)) { Write-Entry $zip $part (Save-Xml $docs[$part]) }
    foreach ($rk in @($script:relEdits.Keys)) { Write-Entry $zip $rk $script:relEdits[$rk] }
} catch {
    try { $zip.Dispose() } catch {}
    Remove-Item -LiteralPath $outPptx -Force -ErrorAction SilentlyContinue
    throw
}
$zip.Dispose()
Repair-ZipFlags $outPptx

# ---------------------------------------------------------------- 5. the report: the same sheet with Status / Owner / Comment filled in
if ($xin) {
Copy-Item -LiteralPath $xin -Destination $outXlsx -Force
$oz = [IO.Compression.ZipFile]::Open($outXlsx, 'Update')
try {
    foreach ($f in $findings) {
        $row = $rowsEl | Where-Object { [int]$_.GetAttribute('r') -eq $f.Row } | Select-Object -First 1
        foreach ($pair in @(@($cStat, $res[$f.Row].Status), @($cOwn, 'S4C Issue Fixer'), @($cCom, $res[$f.Row].Why))) {
            if (-not $pair[0]) { continue }
            $ref = $pair[0] + $f.Row
            $cell = $row.SelectSingleNode("m:c[@r='" + $ref + "']", $nsm)
            if (-not $cell) {
                $cell = $fx.CreateElement('c', $nsm.LookupNamespace('m')); $cell.SetAttribute('r', $ref)
                $row.AppendChild($cell) | Out-Null
            }
            while ($cell.HasChildNodes) { [void]$cell.RemoveChild($cell.FirstChild) }
            $cell.SetAttribute('t', 'inlineStr')
            $is = $fx.CreateElement('is', $nsm.LookupNamespace('m')); $t = $fx.CreateElement('t', $nsm.LookupNamespace('m')); $t.InnerText = [string]$pair[1]; $is.AppendChild($t) | Out-Null; $cell.AppendChild($is) | Out-Null
        }
    }
    Write-Entry $oz $findPath (Save-Xml $fx)
    # a short summary on the Notice sheet
    $noticeKey = $null; foreach ($k in $sheets.Keys) { if ($k -match '(?i)notice') { $noticeKey = $k } }
    if ($noticeKey) {
        $np = 'xl/' + ($targetOf[$sheets[$noticeKey]] -replace '^/?(xl/)?', '')
        $nx = New-Xml (Read-Entry $oz $np); $nn = New-Object Xml.XmlNamespaceManager($nx.NameTable); $nn.AddNamespace('m', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
        $sd = $nx.SelectSingleNode('//m:sheetData', $nn); $last = 0; foreach ($r in $sd.SelectNodes('m:row', $nn)) { $last = [math]::Max($last, [int]$r.GetAttribute('r')) }
        $cnt = @{}; foreach ($f in $findings) { $s = $res[$f.Row].Status; if ($cnt.ContainsKey($s)) { $cnt[$s]++ } else { $cnt[$s] = 1 } }
        $verLine = 'Version ' + $IF_VERSION + ', ' + (Get-Date).ToString('yyyy-MM-dd HH:mm', $ci)
        $lines = @(@('Issue Fixer (S4C)', $verLine), @('Findings checked', [string]$findings.Count))
        foreach ($k in ($cnt.Keys | Sort-Object)) { $lines += , @($k, [string]$cnt[$k]) }
        $lines += , @('Fixed copy of the deck', [IO.Path]::GetFileName($outPptx))
        $rn = $last + 2
        foreach ($ln in $lines) {
            $rEl = $nx.CreateElement('row', $nn.LookupNamespace('m')); $rEl.SetAttribute('r', [string]$rn)
            for ($ci2 = 0; $ci2 -lt 2; $ci2++) {
                $cEl = $nx.CreateElement('c', $nn.LookupNamespace('m')); $cEl.SetAttribute('r', @('A', 'B')[$ci2] + $rn); $cEl.SetAttribute('t', 'inlineStr')
                $is = $nx.CreateElement('is', $nn.LookupNamespace('m')); $t = $nx.CreateElement('t', $nn.LookupNamespace('m')); $t.InnerText = [string]$ln[$ci2]; $is.AppendChild($t) | Out-Null; $cEl.AppendChild($is) | Out-Null; $rEl.AppendChild($cEl) | Out-Null
            }
            $sd.AppendChild($rEl) | Out-Null; $rn++
        }
        Write-Entry $oz $np (Save-Xml $nx)
    }
} finally { $oz.Dispose() }
} else {
    Write-QuickReport $findings $res $src $outPptx $outXlsx 'Slide'
}

Add-WorkLog 'Issue Fixer' $src $outPptx
$sum = @{}; foreach ($f in $findings) { $s = $res[$f.Row].Status; if ($sum.ContainsKey($s)) { $sum[$s]++ } else { $sum[$s] = 1 } }
foreach ($k in ($sum.Keys | Sort-Object)) { Write-Host ('  ' + $k + ': ' + $sum[$k]) }
if (-not $xin) { foreach ($f in $findings) { Write-Host ('Result: ' + ($f.Loc -replace '(?i)^slide\s+', '') + '|' + ($f.Cond -replace '\|', '/') + '|' + $res[$f.Row].Status + '|' + (([string]$res[$f.Row].Why) -replace '\|', '/')) } }
Write-Host ('Saved: ' + $outPptx)
Write-Host ('Saved: ' + $outXlsx)
}


# ---------------------------------------------------------------- Word files: list levels (done by the Word Tool on a temporary copy)
# The Word Tool fixes every list of a copy (typed numbers become real lists, every item on its level, the look kept exactly);
# then only the lists that have an item on the pages the tester gave are taken into the fixed file, and the look check
# compares it with the original once more. Everything else in the file stays as it was.
function Invoke-ListLevelFix([string]$src, [int[]]$pages) {
    $r = @{ Ok = $false; Why = ''; File = $null; Merge = $null; PutBack = 0; Left = 0; Tmp = $null }
    $wf = Join-Path $PSScriptRoot 'Word_Fixer.ps1'
    if (-not (Test-Path -LiteralPath $wf)) { $r.Why = 'The Word Tool (Word_Fixer.ps1) is not in the Tools folder, so the list levels could not be fixed.'; return $r }
    if (-not ('S4CLook.Engine' -as [type])) {
        $txt = [IO.File]::ReadAllText($wf, $utf8); $mk = "`$script:LookSrc = @'"
        $a = $txt.IndexOf($mk); $b = if ($a -ge 0) { $txt.IndexOf("`n'@", $a) } else { -1 }
        if ($a -lt 0 -or $b -lt 0) { $r.Why = 'The Word Tool on this PC is too old for list fixes. Update it with Check for updates.'; return $r }
        $cs = $txt.Substring($a + $mk.Length, $b - $a - $mk.Length)
        try {
            if ($PSVersionTable.PSEdition -eq 'Core') { Add-Type -TypeDefinition $cs -IgnoreWarnings -ErrorAction Stop }
            else { Add-Type -TypeDefinition $cs -ReferencedAssemblies @('System.Xml', 'System.Core', 'System.IO.Compression') -IgnoreWarnings -ErrorAction Stop }
        } catch { $r.Why = 'The list check could not start on this PC (' + $_.Exception.Message + ').'; return $r }
    }
    if (-not ([S4CLook.Engine].GetMethod('MergeLists'))) { $r.Why = 'The list fix is not in the Word Tool on this PC yet.'; return $r }
    $tmp = Join-Path ([IO.Path]::GetTempPath()) ('S4C_lists_' + [guid]::NewGuid().ToString('N')); [void](New-Item -ItemType Directory -Path $tmp -Force); $r.Tmp = $tmp
    $copy = Join-Path $tmp ([IO.Path]::GetFileName($src)); Copy-Item -LiteralPath $src -Destination $copy -Force
    try { Set-ItemProperty -LiteralPath $copy -Name IsReadOnly -Value $false } catch { }
    $keep = @{}; foreach ($k in 'S4C_AUTO', 'WF_FILES', 'WF_PAGECHECK', 'WF_NOLOG', 'WF_FORMAT') { $keep[$k] = [Environment]::GetEnvironmentVariable($k) }
    $env:S4C_AUTO = '1'; $env:WF_FILES = $copy; $env:WF_PAGECHECK = '0'; $env:WF_NOLOG = '1'; $env:WF_FORMAT = 'AUTO'
    $log = @()
    # run in this same PowerShell (no second PowerShell is started: security software blocks that on some PCs)
    try { $log = @(& $wf *>&1 | ForEach-Object { [string]$_ }) }
    catch { $log += ('FAILED: ' + $_.Exception.Message) }
    finally { foreach ($k in $keep.Keys) { [Environment]::SetEnvironmentVariable($k, $keep[$k]) } }
    $fixed = Join-Path $tmp ([IO.Path]::GetFileNameWithoutExtension($src) + ' Remediated.docx')
    if (-not (Test-Path -LiteralPath $fixed)) {
        $fl = @($log | Where-Object { $_ -match 'FAILED' }) | Select-Object -First 1
        $r.Why = 'The Word Tool could not fix the lists of this file' + $(if ($fl) { ': ' + ($fl -replace '^\s*FAILED:?\s*', '') } else { '.' }); return $r
    }
    $merged = Join-Path $tmp ([IO.Path]::GetFileNameWithoutExtension($src) + ' lists.docx')
    $m = [S4CLook.Engine]::MergeLists($src, $fixed, $merged, [int[]]@($pages))
    $r.Merge = $m
    if ($m.Error) { $r.Why = 'The list fix could not be applied: ' + $m.Error; return $r }
    if ($m.ParasChanged -gt 0) {
        $lk = [S4CLook.Engine]::Run($src, $merged, [string[]]@(), 5, $true)
        if ($lk.Error) { $r.Why = 'The look check stopped: ' + $lk.Error; return $r }
        $r.PutBack = @($lk.Log | Where-Object { $_.Status -eq 'Put back' }).Count; $r.Left = @($lk.Left).Count
    }
    $r.Ok = $true; $r.File = $merged
    return $r
}
function Format-Pages([int[]]$p) {
    $p = @($p | Sort-Object -Unique); $o = @(); $i = 0
    while ($i -lt $p.Count) { $j = $i; while ($j + 1 -lt $p.Count -and $p[$j + 1] -eq $p[$j] + 1) { $j++ }; $o += $(if ($j -gt $i) { [string]$p[$i] + '-' + $p[$j] } else { [string]$p[$i] }); $i = $j + 1 }
    return ($o -join ', ')
}

# ---------------------------------------------------------------- Word files (typed issues only): list levels, repeat header row, header row marked, heading levels, language tag, document title
function Fix-WordIssues {
param([string]$DocPath, [string]$LinesPath)
$src = (Resolve-Path -LiteralPath $DocPath).Path
$dir = Split-Path -Parent $src; $base = [IO.Path]::GetFileNameWithoutExtension($src)
$outDocx = Join-Path $dir ($base + ' Fixed.docx'); $outXlsx = Join-Path $dir ($base + ' Issue Report.xlsx')
Write-Host ('Fixing: ' + [IO.Path]::GetFileName($src))
if (-not $LinesPath -or -not (Test-Path -LiteralPath $LinesPath)) { throw 'Word files need the issues typed in the S4C Tools page.' }
$lj = @(([IO.File]::ReadAllText($LinesPath, $utf8) | ConvertFrom-Json) | ForEach-Object { $_ })
$tableConds = @('repeat header row', 'table has no header row marked')
$findings = New-Object System.Collections.Generic.List[object]; $rowNo = 2
foreach ($ln in $lj) {
    $cond = ([string]$ln.cond).Trim(); if (-not $cond) { continue }
    if ($cond -match '(?i)^list level') {
        $nums = @(); $seen = @{}
        foreach ($t0 in ([string]$ln.slides -split '[,;]')) {
            $tk = ($t0 -replace '(?i)pages?|p\.|#', '').Trim(); if (-not $tk) { continue }
            $mr = [regex]::Match($tk, '^(\d+)\s*[-\u2013]\s*(\d+)$')
            if ($mr.Success) { $a1 = [int]$mr.Groups[1].Value; $b1 = [int]$mr.Groups[2].Value; if ($b1 -lt $a1) { $x0 = $a1; $a1 = $b1; $b1 = $x0 }; if ($b1 - $a1 -gt 400) { $b1 = $a1 + 400 }; foreach ($k in $a1..$b1) { if (-not $seen[$k]) { $seen[$k] = $true; $nums += $k } } }
            elseif ($tk -match '^\d+$') { $k = [int]$tk; if (-not $seen[$k]) { $seen[$k] = $true; $nums += $k } }
        }
        $findings.Add(@{ Row = $rowNo; Loc = $(if ($nums.Count) { $(if ($nums.Count -gt 1) { 'Pages ' } else { 'Page ' }) + (Format-Pages $nums) } else { 'Whole document' }); Tbl = 0; Pages = $nums; Rule = ''; Cond = $cond; Mean = ''; Id = ''; Quick = $true; Note = [string]$ln.note }); $rowNo++
        continue
    }
    if ($tableConds -contains $cond.ToLowerInvariant()) {
        $nums = @(); $seen = @{}
        foreach ($t0 in ([string]$ln.slides -split '[,;]')) {
            $tk = ($t0 -replace '(?i)tables?|pages?|#', '').Trim(); if (-not $tk) { continue }
            $mr = [regex]::Match($tk, '^(\d+)\s*[-\u2013]\s*(\d+)$')
            if ($mr.Success) { $a1 = [int]$mr.Groups[1].Value; $b1 = [int]$mr.Groups[2].Value; if ($b1 -lt $a1) { $x0 = $a1; $a1 = $b1; $b1 = $x0 }; if ($b1 - $a1 -gt 400) { $b1 = $a1 + 400 }; foreach ($k in $a1..$b1) { if (-not $seen[$k]) { $seen[$k] = $true; $nums += $k } } }
            elseif ($tk -match '^\d+$') { $k = [int]$tk; if (-not $seen[$k]) { $seen[$k] = $true; $nums += $k } }
        }
        if ($nums.Count -eq 0) { $findings.Add(@{ Row = $rowNo; Loc = 'All tables'; Tbl = 0; Rule = ''; Cond = $cond; Mean = ''; Id = ''; Quick = $true; Note = [string]$ln.note }); $rowNo++ }
        else { foreach ($k in $nums) { $findings.Add(@{ Row = $rowNo; Loc = ('Table ' + $k); Tbl = $k; Rule = ''; Cond = $cond; Mean = ''; Id = ''; Quick = $true; Note = [string]$ln.note }); $rowNo++ } }
    } else {
        $findings.Add(@{ Row = $rowNo; Loc = 'Whole document'; Tbl = 0; Rule = ''; Cond = $cond; Mean = ''; Id = ''; Quick = $true; Note = [string]$ln.note }); $rowNo++
    }
}
if ($findings.Count -eq 0) { throw 'No issues were typed in.' }
Write-Host ('Looking up ' + $findings.Count + ' of ' + $findings.Count + ' findings')
$listF = @($findings | Where-Object { $_.Cond -match '(?i)^list level' })
$listRes = $null; $startFrom = $src
if ($listF.Count) {
    # every page given in any list line (a line with no page means the whole document)
    $pgs = @(); $allPages = $false
    foreach ($f in $listF) { if (@($f.Pages).Count -eq 0) { $allPages = $true } else { $pgs += @($f.Pages) } }
    if ($allPages) { $pgs = @() }
    Write-Host 'Fixing the list levels (Word Tool on a copy, then the look check)...'
    try { $listRes = Invoke-ListLevelFix $src ([int[]]@($pgs | Sort-Object -Unique)) } catch { $listRes = @{ Ok = $false; Why = ('The list fix stopped: ' + $_.Exception.Message); Tmp = $null } }
    if ($listRes.Ok -and $listRes.Merge.ParasChanged -gt 0) { $startFrom = $listRes.File }
}
try { Copy-Item -LiteralPath $startFrom -Destination $outDocx -Force; Set-ItemProperty -LiteralPath $outDocx -Name IsReadOnly -Value $false; $zip = [IO.Compression.ZipFile]::Open($outDocx, 'Update') }
catch { Remove-Item -LiteralPath $outDocx -Force -ErrorAction SilentlyContinue; throw ('The file could not be opened. Close it in Word and check that it is a normal .docx file. (' + $_.Exception.Message + ')') }
$res = @{}
try {
    $nsW = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    $doc = New-Xml (Read-Entry $zip 'word/document.xml'); $dn = New-Object Xml.XmlNamespaceManager($doc.NameTable); $dn.AddNamespace('w', $nsW)
    $dirty = @{}; $docs = @{ 'word/document.xml' = $doc }
    $styles = $null; $sx = Read-Entry $zip 'word/styles.xml'; if ($sx) { $styles = New-Xml $sx }
    $sn = $null; if ($styles) { $sn = New-Object Xml.XmlNamespaceManager($styles.NameTable); $sn.AddNamespace('w', $nsW) }
    $tbls = @($doc.SelectNodes('//w:tbl[not(ancestor::w:tbl)]', $dn))
    function W([string]$n) { return $nsW }
    function Set-Header($tbl) {
        $tr = $tbl.SelectSingleNode('w:tr', $dn); if (-not $tr) { return 'none' }
        $pr = $tr.SelectSingleNode('w:trPr', $dn)
        if ($pr) { $h = $pr.SelectSingleNode('w:tblHeader', $dn); if ($h) { $v = $h.GetAttribute('val', $nsW); if ($v -ne '0' -and $v -ne 'false') { return 'already' } else { $h.RemoveAttribute('val', $nsW); $dirty['word/document.xml'] = $true; return 'set' } } }
        else {
            $pr = $doc.CreateElement('w', 'trPr', $nsW); $ex = $tr.SelectSingleNode('w:tblPrEx', $dn)
            if ($ex) { [void]$tr.InsertAfter($pr, $ex) } elseif ($tr.FirstChild) { [void]$tr.InsertBefore($pr, $tr.FirstChild) } else { [void]$tr.AppendChild($pr) }
        }
        [void]$pr.AppendChild($doc.CreateElement('w', 'tblHeader', $nsW)); $dirty['word/document.xml'] = $true; return 'set'
    }
    $cache = @{}
    foreach ($f in $findings) {
        $status = 'Not fixed - needs a person'; $why = 'This tool has no automatic check for this kind of finding yet.'
        try {
            $c = $f.Cond.ToLowerInvariant()
            if ($tableConds -contains $c) {
                $targets = @(); if ($f.Tbl -eq 0) { $targets = @(1..$tbls.Count) } elseif ($f.Tbl -le $tbls.Count) { $targets = @($f.Tbl) }
                if ($tbls.Count -eq 0) { $why = 'The document has no tables.' }
                elseif ($targets.Count -eq 0) { $why = 'Table ' + $f.Tbl + ' was not found (the document has ' + $tbls.Count + ' tables).' }
                else {
                    $set = 0; $al = 0; $one = 0
                    foreach ($ti in $targets) { $tb = $tbls[$ti - 1]; if (@($tb.SelectNodes('w:tr', $dn)).Count -lt 2) { $one++; continue }; $r = Set-Header $tb; if ($r -eq 'set') { $set++ } elseif ($r -eq 'already') { $al++ } }
                    if ($set) { $status = 'Fixed'; $why = 'Marked the first row as the header row (Repeat as header row) in ' + $set + ' table(s).'; if ($al) { $why += ' ' + $al + ' already had it.' }; if ($one) { $why += ' ' + $one + ' one-row table(s) were left for a person.' }; $why += ' Text and layout are unchanged.' }
                    elseif ($al) { $status = 'False positive (likely)'; $why = 'The first row is already marked as the header row. Nothing changed.' }
                    else { $why = 'The table has only one row, so a header row cannot be marked. A person should check it.' }
                }
            }
            elseif ($c -match '^list level') {
                $m = if ($listRes) { $listRes.Merge } else { $null }
                $where = if (@($f.Pages).Count) { $(if (@($f.Pages).Count -gt 1) { 'pages ' } else { 'page ' }) + (Format-Pages $f.Pages) } else { 'the whole document' }
                $noMark = ''
                if ($m -and @($f.Pages).Count -and -not $m.PageMarkers) { $noMark = ' The file has no page markers (open it in Word and save it once), so the lists of the whole document were checked.' }
                if (-not $listRes -or -not $listRes.Ok) { $why = [string]$listRes.Why }
                elseif ($m.ParasChanged -gt 0) {
                    $status = 'Fixed'
                    $why = 'Fixed the list levels of ' + $m.BlocksTaken + ' list(s) on ' + $where + ': ' + $m.ParasChanged + ' paragraph(s) now real list items on the right level (typed numbers made real lists, the same numbers shown).' + $noMark
                    if ($listRes.Left -gt 0) { $why += ' ' + $listRes.Left + ' place(s) still look different from the original - check by hand.' } else { $why += ' The pages look exactly as before.' }
                }
                else { $status = 'False positive (likely)'; $why = 'The lists on ' + $where + ' already have the right levels. Nothing changed.' + $noMark }
            }
            elseif ($c -eq 'heading level skipped') {
                if (-not $cache.ContainsKey('head')) {
                    $lvl = @{}; $idOf = @{}
                    if ($styles) { foreach ($st in @($styles.SelectNodes('//w:style[@w:type="paragraph"]', $sn))) { $nm = $st.SelectSingleNode('w:name', $sn); if ($nm) { $mm = [regex]::Match($nm.GetAttribute('val', $nsW), '(?i)^heading\s*(\d)$'); if ($mm.Success) { $lvl[$st.GetAttribute('styleId', $nsW)] = [int]$mm.Groups[1].Value; $idOf[[int]$mm.Groups[1].Value] = $st.GetAttribute('styleId', $nsW) } } } }
                    $stack = New-Object System.Collections.Generic.List[object]; $changed = 0; $missing = 0
                    foreach ($pa in @($doc.SelectNodes('//w:p', $dn))) {
                        $ps = $pa.SelectSingleNode('w:pPr/w:pStyle', $dn); if (-not $ps) { continue }
                        $sid = $ps.GetAttribute('val', $nsW); if (-not $lvl.ContainsKey($sid)) { continue }
                        $L = $lvl[$sid]
                        while ($stack.Count -gt 0 -and $stack[$stack.Count - 1][0] -ge $L) { $stack.RemoveAt($stack.Count - 1) }
                        $new = $L; if ($stack.Count -gt 0) { $new = [math]::Min($L, $stack[$stack.Count - 1][1] + 1) }
                        $stack.Add(@($L, $new))
                        if ($new -ne $L) { if ($idOf.ContainsKey($new)) { [void]$ps.SetAttribute('val', $nsW, $idOf[$new]); $changed++ } else { $missing++ } }
                    }
                    if ($changed) { $dirty['word/document.xml'] = $true }
                    $cache['head'] = @{ Changed = $changed; Missing = $missing }
                }
                $h = $cache['head']
                if ($h.Changed) { $status = 'Fixed'; $why = 'Moved ' + $h.Changed + ' heading(s) up one level at a time so no level is skipped (for example Heading 1 then Heading 3 became Heading 1 then Heading 2). Text is unchanged; the headings may look different.'; if ($h.Missing) { $why += ' ' + $h.Missing + ' could not be changed because the style is missing.' } }
                elseif ($h.Missing) { $why = 'A heading level is skipped but the document has no style for the level that is needed. A person should fix it.' }
                else { $status = 'False positive (likely)'; $why = 'No heading level is skipped in the document. Nothing changed.' }
            }
            elseif ($c -eq 'empty heading' -or $c -match 'heading.*has no text') {
                if (-not $cache.ContainsKey('emptyh')) {
                    $hid = @{}; $normId = $null
                    if ($styles) { foreach ($st in @($styles.SelectNodes('//w:style[@w:type="paragraph"]', $sn))) { $nm = $st.SelectSingleNode('w:name', $sn); if ($nm -and $nm.GetAttribute('val', $nsW) -match '(?i)^heading\s*\d') { $hid[$st.GetAttribute('styleId', $nsW)] = $true }; if ($st.GetAttribute('default', $nsW) -eq '1') { $normId = $st.GetAttribute('styleId', $nsW) } } }
                    $nEmpty = 0; $nKeep = 0
                    $hlv = @{}; if ($styles) { foreach ($st in @($styles.SelectNodes('//w:style[@w:type="paragraph"]', $sn))) { $nm = $st.SelectSingleNode('w:name', $sn); if ($nm) { $mh = [regex]::Match($nm.GetAttribute('val', $nsW), '(?i)^heading\s*(\d)'); if ($mh.Success) { $hlv[$st.GetAttribute('styleId', $nsW)] = [int]$mh.Groups[1].Value } } } }
                    $allP = @($doc.SelectNodes('//w:p', $dn))
                    # page numbers: Word saves a page-break marker where each page starts; without markers only the section is given
                    $useMarks = ($doc.SelectNodes('//w:lastRenderedPageBreak', $dn).Count -gt 0)
                    $page = 1; $sec = 'Start of the document'; $pgSec = New-Object System.Collections.Specialized.OrderedDictionary
                    foreach ($pa in $allP) {
                        if ($useMarks) { $page += $pa.SelectNodes('.//w:lastRenderedPageBreak', $dn).Count }
                        else { if ($pa.SelectSingleNode('w:pPr/w:pageBreakBefore', $dn)) { $page++ }; $page += $pa.SelectNodes('.//w:br[@w:type="page"]', $dn).Count }
                        $ps = $pa.SelectSingleNode('w:pPr/w:pStyle', $dn); if (-not $ps) { continue }
                        $sid0 = $ps.GetAttribute('val', $nsW)
                        if ($hlv.ContainsKey($sid0) -and $hlv[$sid0] -le 2) { $tx0 = ''; foreach ($tn in @($pa.SelectNodes('.//w:t', $dn))) { $tx0 += $tn.InnerText }; if ($tx0.Trim().Length -gt 0) { $sec = ($tx0.Trim() -replace '[|;]', ' ') ; if ($sec.Length -gt 60) { $sec = $sec.Substring(0, 60) } } }
                        if (-not $hid.ContainsKey($sid0)) { continue }
                        $txt = ''; foreach ($tn in @($pa.SelectNodes('.//w:t', $dn))) { $txt += $tn.InnerText }
                        if ($txt.Trim().Length -gt 0) { continue }
                        if ($pa.SelectSingleNode('.//w:drawing | .//w:pict | .//w:object | .//w:sym | .//w:fldChar | .//w:fldSimple | .//w:instrText | .//w:footnoteReference | .//w:endnoteReference | .//w:commentReference | .//*[local-name()="oMath"]', $dn)) { $nKeep++; continue }
                        if ($normId) { [void]$ps.SetAttribute('val', $nsW, $normId) } else { [void]$ps.ParentNode.RemoveChild($ps) }
                        $ol = $pa.SelectSingleNode('w:pPr/w:outlineLvl', $dn); if ($ol) { [void]$ol.ParentNode.RemoveChild($ol) }
                        $nEmpty++
                        $kk = $sec + '|' + $page; if ($pgSec.Contains($kk)) { $pgSec[$kk] = [int]$pgSec[$kk] + 1 } else { $pgSec[$kk] = 1 }
                    }
                    $whereTxt = ''
                    if ($nEmpty) {
                        $secs = New-Object System.Collections.Specialized.OrderedDictionary; $allPages = @()
                        foreach ($kk in @($pgSec.Keys)) { $sp = $kk.Split([char]'|'); $sn1 = $sp[0]; $pg1 = [int]$sp[1]; $cn1 = [int]$pgSec[$kk]; $allPages += $pg1
                            $lab = $(if ($useMarks) { 'page ' + $pg1 + ' (' } else { '(' }) + $cn1 + $(if ($cn1 -eq 1) { ' heading)' } else { ' headings)' })
                            if ($secs.Contains($sn1)) { $secs[$sn1] = $secs[$sn1] + ', ' + $lab } else { $secs[$sn1] = $lab } }
                        $lines = @(); foreach ($k1 in @($secs.Keys)) { $lines += ($k1 + ': ' + $secs[$k1]) }
                        if ($useMarks) { $mn = ($allPages | Measure-Object -Minimum).Minimum; $mx = ($allPages | Measure-Object -Maximum).Maximum; $head = $(if ($mn -eq $mx) { 'Page ' + $mn } else { 'Pages ' + $mn + ' - ' + $mx }) } else { $head = 'Page numbers not saved in this file' }
                        $whereTxt = $head + ' :: ' + ($lines -join ' ; ')
                    }
                    if ($nEmpty) { $dirty['word/document.xml'] = $true }
                    $cache['emptyh'] = @{ Fixed = $nEmpty; Kept = $nKeep; Where = $whereTxt }
                }
                $eh = $cache['emptyh']
                if ($eh.Fixed) { $status = 'Fixed'; if ($eh.Where) { $f.Loc = $eh.Where }; $why = 'Changed ' + $eh.Fixed + ' empty heading paragraph(s) to Normal. Nothing else changed, no text was added or removed.'; if ($eh.Kept) { $why += ' ' + $eh.Kept + ' empty-looking heading(s) hold a picture or field and were left alone.' } }
                elseif ($eh.Kept) { $why = 'The empty-looking heading(s) hold a picture, field or note reference, so they were left alone. A person should check them.' }
                else { $status = 'False positive (likely)'; $why = 'No empty heading was found in the document. Nothing changed.' }
            }
            elseif ($c -eq 'different language tag') {
                if (-not $cache.ContainsKey('lang')) {
                    $def = $null
                    if ($styles) { $dl = $styles.SelectSingleNode('//w:docDefaults/w:rPrDefault/w:rPr/w:lang', $sn); if ($dl) { $def = $dl.GetAttribute('val', $nsW) } }
                    $parts = @('word/document.xml'); foreach ($e in $zip.Entries) { if ($e.FullName -match '^word/(header\d*|footer\d*|footnotes|endnotes)\.xml$') { $parts += $e.FullName } }
                    $cnt = @{}
                    foreach ($pt in $parts) { if (-not $docs.ContainsKey($pt)) { $docs[$pt] = New-Xml (Read-Entry $zip $pt) }; $pn = New-Object Xml.XmlNamespaceManager($docs[$pt].NameTable); $pn.AddNamespace('w', $nsW); foreach ($lg in @($docs[$pt].SelectNodes('//w:rPr/w:lang[@w:val]', $pn))) { $v = $lg.GetAttribute('val', $nsW); if ($cnt.ContainsKey($v)) { $cnt[$v]++ } else { $cnt[$v] = 1 } } }
                    if (-not $def) { foreach ($k in $cnt.Keys) { if (-not $def -or $cnt[$k] -gt $cnt[$def]) { $def = $k } } }
                    $fixedN = 0; $other = 0
                    if ($def) {
                        $pre = ($def -split '-')[0]
                        foreach ($pt in $parts) { $pn = New-Object Xml.XmlNamespaceManager($docs[$pt].NameTable); $pn.AddNamespace('w', $nsW)
                            foreach ($lg in @($docs[$pt].SelectNodes('//w:rPr/w:lang[@w:val]', $pn))) { $v = $lg.GetAttribute('val', $nsW); if ($v -ieq $def) { continue }; if (($v -split '-')[0] -ieq $pre) { [void]$lg.SetAttribute('val', $nsW, $def); $fixedN++; $dirty[$pt] = $true } else { $other++ } } }
                    }
                    $cache['lang'] = @{ Def = $def; Fixed = $fixedN; Other = $other }
                }
                $l = $cache['lang']
                if (-not $l.Def) { $why = 'No language tag was found in the document to compare with.' }
                elseif ($l.Fixed) { $status = 'Fixed'; $why = 'Set ' + $l.Fixed + ' text run(s) to ' + $l.Def + ' (the document language). Only the language tag changed, no text.'; if ($l.Other) { $why += ' ' + $l.Other + ' run(s) in a different language were left alone.' } }
                elseif ($l.Other) { $why = 'The document has text tagged in a different language (not a regional variant of ' + $l.Def + '). It was left alone because it may be intended.' }
                else { $status = 'False positive (likely)'; $why = 'Every text run already uses ' + $l.Def + ', the language of the document. Nothing changed.' }
            }
            elseif ($c -eq 'document title not set') {
                $cp = Read-Entry $zip 'docProps/core.xml'
                if (-not $cp) { $why = 'The file has no document properties part, so a title could not be added.' }
                else {
                    $mt = [regex]::Match($cp, '<dc:title>([^<]*)</dc:title>')
                    if ($mt.Success -and $mt.Groups[1].Value.Trim()) { $status = 'False positive (likely)'; $why = 'The document title is already set (' + $mt.Groups[1].Value.Trim() + '). Nothing changed.' }
                    else {
                        $ttl = $null
                        foreach ($pa in @($doc.SelectNodes('//w:p', $dn))) { $ps = $pa.SelectSingleNode('w:pPr/w:pStyle', $dn); if ($ps -and $ps.GetAttribute('val', $nsW) -match '(?i)^(title|heading ?1)$') { $tx = (@($pa.SelectNodes('.//w:t', $dn)) | ForEach-Object { $_.InnerText }) -join ''; if ($tx.Trim()) { $ttl = $tx.Trim(); break } } }
                        $from = 'the first title or heading'; if (-not $ttl) { $ttl = $base; $from = 'the file name' }
                        $esc = [Security.SecurityElement]::Escape($ttl)
                        if ($mt.Success) { $cp2 = $cp.Replace($mt.Value, '<dc:title>' + $esc + '</dc:title>') } elseif ($cp -match '<dc:title\s*/>') { $cp2 = [regex]::Replace($cp, '<dc:title\s*/>', '<dc:title>' + $esc.Replace('$', '$$') + '</dc:title>') } else { $cp2 = $cp.Replace('</cp:coreProperties>', '<dc:title>' + $esc + '</dc:title></cp:coreProperties>') }
                        if ($cp2 -eq $cp) { $why = 'The document properties could not be updated.' }
                        else { $cache['core'] = $cp2; $status = 'Fixed'; $why = 'Set the document title to "' + $ttl + '" (taken from ' + $from + '). Only the file properties changed, not the pages.' }
                    }
                }
            }
        } catch { $status = 'Not fixed - needs a person'; $why = 'The tool could not process this finding: ' + $_.Exception.Message }
        $res[$f.Row] = @{ Status = $status; Why = $why }
    }
    # the content guard: no text may have changed
    foreach ($pt in @($dirty.Keys)) {
        $before = New-Xml (Read-Entry $zip $pt); $pn = New-Object Xml.XmlNamespaceManager($before.NameTable); $pn.AddNamespace('w', $nsW)
        $b1 = ((@($before.SelectNodes('//w:t', $pn)) | ForEach-Object { $_.InnerText }) -join "`n"); $a1 = ((@($docs[$pt].SelectNodes('//w:t', $pn)) | ForEach-Object { $_.InnerText }) -join "`n")
        if ($b1 -ne $a1) { throw ('Stopped: the text in ' + $pt + ' would have changed. Nothing was saved.') }
    }
    foreach ($pt in @($dirty.Keys)) { Write-Entry $zip $pt (Save-Xml $docs[$pt]) }
    if ($cache.ContainsKey('core')) { Write-Entry $zip 'docProps/core.xml' $cache['core'] }
} catch {
    try { $zip.Dispose() } catch {}
    Remove-Item -LiteralPath $outDocx -Force -ErrorAction SilentlyContinue
    throw
}
$zip.Dispose()
Repair-ZipFlags $outDocx
if ($listRes -and $listRes.Tmp) { try { Remove-Item -LiteralPath $listRes.Tmp -Recurse -Force -ErrorAction SilentlyContinue } catch { } }
Write-QuickReport $findings $res $src $outDocx $outXlsx 'Where'
Add-WorkLog 'Issue Fixer' $src $outDocx
$sum = @{}; foreach ($f in $findings) { $s0 = $res[$f.Row].Status; if ($sum.ContainsKey($s0)) { $sum[$s0]++ } else { $sum[$s0] = 1 } }
foreach ($k in ($sum.Keys | Sort-Object)) { Write-Host ('  ' + $k + ': ' + $sum[$k]) }
Write-Host ('Saved: ' + $outDocx)
Write-Host ('Saved: ' + $outXlsx)
foreach ($f in $findings) { Write-Host ('Result: ' + $f.Loc + '|' + ($f.Cond -replace '\|', '/') + '|' + $res[$f.Row].Status + '|' + (([string]$res[$f.Row].Why) -replace '\|', '/')) }
}

# ---------------------------------------------------------------- start
Write-Host ('Issue Fixer ' + $IF_VERSION) -ForegroundColor Cyan
$p = $env:IF_PPTX; $x = $env:IF_XLSX; $lnp = $env:IF_LINES
if (-not $p) { $p = (Read-Host 'Path of the PowerPoint file (.pptx)').Trim('"') }
if (-not $x -and -not $lnp -and $p -notmatch '(?i)\.docx$') { $x = (Read-Host 'Path of the issue sheet (.xlsx)').Trim('"') }
try { if ($p -match '(?i)\.docx$') { Fix-WordIssues -DocPath $p -LinesPath $lnp } else { Fix-Issues -PptxPath $p -XlsxPath $x -LinesPath $lnp } }
catch { Write-Host ('FAILED: ' + $_.Exception.Message) -ForegroundColor Red }
if (-not $env:S4C_AUTO) { [void](Read-Host 'Finished. Press Enter to close this window') }
