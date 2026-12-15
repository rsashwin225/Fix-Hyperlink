# WORD FIXER SCRIPT
# Word Fixer (S4Carlisle) - fixes the structure of a Word (.docx) file for accessibility, no Word needed.
#
#   1. Title lines at the top of the chapter (chapter number / chapter title) get the Title style.
#   2. Custom heading styles (a style with an outline level, e.g. "H1") become the real Word headings
#      (Heading 1, Heading 2 ...), keeping the same look.
#   3. Lists that start at list level 2 or deeper are moved up so they start at level 1, and every
#      level below moves up with them (the numbers and bullets you see stay the same).
#   4. Numbers typed by hand in front of list items ("I. Introduction") become real list numbering.
#   5. List items that had their numbering switched off by accident, or that sit in a separate copy
#      of the same list, are put back into the main list so the numbering runs on correctly.
#   6. The file's Title (File > Info) is set from the title lines.
#   7. Team format: headings start at Heading 1 (no skipped level), typed bullets become real bullets, and lecture-outline
#      lists ("LO ..." styles) become List Paragraph items with a separate list per parent item (as in the team's finished files).
#
# Version 3: the fixes above are only the SUGGESTION. A page opens in the browser where you choose each heading / list level, then Save
# ("<name> Remediated.docx"). Set WF_AUTO=1 to save the automatic result as "<name> Fixed.docx" without the page.
# The original file is never changed.
#
# Version 3.8: after the fix, a look check compares the remediated file with the original (text, spaces, tabs, punctuation, fonts,
# sizes, bold / italic, colours, indents, spacing, alignment, tab stops, borders, page flow, list numbers and their look) and puts
# back anything that changed, again and again until nothing is left (up to 5 rounds). Only the heading styles and the list levels
# differ from the original. Paragraphs are never joined. (Version 5.4: the page check in Word was removed.)
$WF_VERSION = '6.5'   # shown at the start of the window; the updater compares this number with GitHub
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

# ---- work log: notes each saved file (name, slides or pages) for the daily report in S4C Tools ----
# Only reads the saved file; never changes it and never stops the tool if something goes wrong.
function Add-WorkLog([string]$tool, [string]$inPath, [string]$outPath) {
    if ($env:WF_NOLOG -eq '1') { return }   # run by Issues Fix on a temporary copy: not part of today's work
    try {
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $count = ''; $unit = ''
        $ext = [IO.Path]::GetExtension($outPath).ToLowerInvariant()
        $z = [IO.Compression.ZipFile]::OpenRead($outPath)
        try {
            if ($ext -eq '.pptx') {
                $unit = 'slides'
                $e = $z.GetEntry('ppt/presentation.xml')
                if ($e) { $sr = New-Object IO.StreamReader($e.Open()); $t = $sr.ReadToEnd(); $sr.Close(); $count = [regex]::Matches($t, '<p:sldId\s').Count }
            } elseif ($ext -eq '.docx') {
                $unit = 'pages'
                $e = $z.GetEntry('docProps/app.xml')
                if ($e) { $sr = New-Object IO.StreamReader($e.Open()); $t = $sr.ReadToEnd(); $sr.Close(); $m = [regex]::Match($t, '<Pages>(\d+)</Pages>'); if ($m.Success) { $count = $m.Groups[1].Value } }
            }
        } finally { $z.Dispose() }
        $base = if ($env:LOCALAPPDATA) { $env:LOCALAPPDATA } else { [IO.Path]::GetTempPath() }
        $dir = Join-Path (Join-Path $base 'S4C_Tools') 'WorkLog'
        if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
        $ci = [Globalization.CultureInfo]::InvariantCulture; $now = Get-Date
        $line = @($now.ToString('yyyy-MM-dd', $ci), $now.ToString('HH:mm', $ci), $env:USERNAME, $tool, [IO.Path]::GetFullPath($inPath), [IO.Path]::GetFullPath($outPath), $count, $unit) -join "`t"
        [IO.File]::AppendAllText((Join-Path $dir 'worklog.tsv'), $line + "`r`n", (New-Object Text.UTF8Encoding($false)))
    } catch { }
}
#
# Version 5.9: "Edit list levels" and "Fix" on the S4C Tools page. WF_FORMAT=OUTLINE lists the headings and list lines of a remediated file;
# WF_FORMAT=APPLY (WF_EDITS = a JSON file) sets the list level, number style, typed number or plain text and (if asked) the words of chosen lines,
# keeps the earlier file as "<name> (before level edits).docx" and checks that no text changed except what was renamed.

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$NS_W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
$NS_CP = 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties'
$NS_DC = 'http://purl.org/dc/elements/1.1/'

# ----------------------------------------------------------------- helpers
function New-XmlDoc([string]$text) { $d = New-Object Xml.XmlDocument; $d.PreserveWhitespace = $true; $d.LoadXml($text); return $d }
function New-Ns([Xml.XmlDocument]$doc) {
    $m = New-Object Xml.XmlNamespaceManager($doc.NameTable)
    [void]$m.AddNamespace('w', $NS_W); [void]$m.AddNamespace('cp', $NS_CP); [void]$m.AddNamespace('dc', $NS_DC); [void]$m.AddNamespace('m', 'http://schemas.openxmlformats.org/officeDocument/2006/math')
    return ,$m
}
function Read-Entry($zip, [string]$name) {
    $e = $zip.GetEntry($name); if ($null -eq $e) { return $null }
    $sr = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8)
    try { return $sr.ReadToEnd() } finally { $sr.Dispose() }
}
function Write-Entry($zip, [string]$name, [string]$text) {
    $e = $zip.GetEntry($name); if ($e) { $e.Delete() }
    $ne = $zip.CreateEntry($name)
    $sw = New-Object IO.StreamWriter($ne.Open(), (New-Object Text.UTF8Encoding($false)))
    try { $sw.Write($text) } finally { $sw.Dispose() }
}
function SSN($node, [string]$xp, $ns) { if ($null -eq $node) { return $null }; return $node.SelectSingleNode($xp, $ns) }
function WAttr($el, [string]$name) { if ($null -eq $el) { return $null }; $a = $el.GetAttributeNode($name, $NS_W); if ($a) { return $a.Value }; return $null }
function Set-WAttr($el, [string]$name, [string]$val) { [void]$el.SetAttribute($name, $NS_W, $val) }
function New-W($doc, [string]$name) { return $doc.CreateElement('w', $name, $NS_W) }
function Get-ParaText($p, $nsm) { return (($p.SelectNodes('.//w:t', $nsm) | ForEach-Object { $_.InnerText }) -join '') }
# true when the first tab of the paragraph sits right after the first $len characters of its text (e.g. "a.<tab>12 to 20": the number is typed, then a tab)
function Test-TabAfter($p, $nsm, [int]$len) {
    $acc = 0
    foreach ($n in $p.SelectNodes('.//*[self::w:t or self::w:tab]', $nsm)) {
        if ($n.LocalName -eq 'tab') { if ($acc -eq $len) { return $true }; if ($acc -gt $len) { return $false } }
        else { $acc += $n.InnerText.Length }
    }
    return $false
}
# the typed number (i. / ii. / b. / 3.) at the start of the next paragraph that has text, or $null
function Get-NextMarker($p, $nsm) {
    $q = $p.NextSibling
    while ($q) {
        if ($q.LocalName -eq 'p') { $tx = Get-ParaText $q $nsm; if ($tx.Trim()) { $m = [regex]::Match($tx, '^\s*\(?([0-9]{1,3}|[A-Za-z]{1,6})[\.\)]'); if ($m.Success) { return $m.Groups[1].Value }; return $null } }
        $q = $q.NextSibling
    }
    return $null
}

# ----------------------------------------------------------------- styles
function Get-StyleInfo($stylesDoc, $nsm) {
    $info = @{}
    foreach ($s in $stylesDoc.SelectNodes('/w:styles/w:style[@w:type="paragraph"]', $nsm)) {
        $id = WAttr $s 'styleId'
        $nm = WAttr (SSN $s 'w:name' $nsm) 'val'
        $info[$id] = @{
            node = $s; name = [string]$nm; basedOn = (WAttr (SSN $s 'w:basedOn' $nsm) 'val')
            numPr = $s.SelectSingleNode('w:pPr/w:numPr', $nsm); outline = (WAttr (SSN $s 'w:pPr/w:outlineLvl' $nsm) 'val')
        }
    }
    return $info
}
function Get-StyleChainValue($info, [string]$sid, [string]$what) {
    $seen = @{}
    while ($sid -and $info.ContainsKey($sid) -and -not $seen.ContainsKey($sid)) {
        $seen[$sid] = $true
        $v = $info[$sid][$what]
        if ($null -ne $v -and $v -ne '') { return $v }
        $sid = $info[$sid].basedOn
    }
    return $null
}
function Get-DefaultParaStyle($stylesDoc, $nsm) {
    $d = $stylesDoc.SelectSingleNode('/w:styles/w:style[@w:type="paragraph" and @w:default="1"]', $nsm)
    if ($d) { return (WAttr $d 'styleId') }
    return 'Normal'
}
function Test-BuiltinHeading([string]$name) { return ($name -match '^(?i)heading [1-9]$') }

# Returns the styleId of the built-in style with this name (e.g. "heading 1", "Title"), creating it if needed.
# When the built-in style is not used anywhere in the document yet, it takes over the look of $lookFrom
# (the custom style it replaces), so the page looks the same as before.
function Use-BuiltinStyle($stylesDoc, $nsm, $info, [string]$builtinName, [string]$builtinId, [string]$lookFrom, $usedIds, [int]$outline = -1) {
    $existing = $null
    foreach ($k in $info.Keys) { if ($info[$k].name -ieq $builtinName) { $existing = $k; break } }
    $target = $existing
    $takeLook = $false
    if (-not $existing) {
        $target = $builtinId
        $s = New-W $stylesDoc 'style'; Set-WAttr $s 'type' 'paragraph'; Set-WAttr $s 'styleId' $target
        $n = New-W $stylesDoc 'name'; Set-WAttr $n 'val' $builtinName; [void]$s.AppendChild($n)
        $q = New-W $stylesDoc 'qFormat'; [void]$s.AppendChild($q)
        [void]$stylesDoc.DocumentElement.AppendChild($s)
        $info[$target] = @{ node = $s; name = $builtinName; basedOn = $null; numPr = $null; outline = $null }
        $takeLook = $true
    } elseif (-not $usedIds.ContainsKey($existing)) { $takeLook = $true }
    if ($takeLook -and $lookFrom -and $info.ContainsKey($lookFrom)) {
        $s = $info[$target].node; $src = $info[$lookFrom].node
        foreach ($tag in @('basedOn', 'pPr', 'rPr')) {
            $old = $s.SelectSingleNode('w:' + $tag, $nsm); if ($old) { [void]$s.RemoveChild($old) }
            $new = $src.SelectSingleNode('w:' + $tag, $nsm)
            if ($new) { [void]$s.AppendChild($new.CloneNode($true)) }
        }
        $pPr = $s.SelectSingleNode('w:pPr', $nsm)
        if ($pPr) { foreach ($x in @($pPr.SelectNodes('w:numPr|w:outlineLvl', $nsm))) { [void]$pPr.RemoveChild($x) } }
        $info[$target].basedOn = WAttr (SSN $s 'w:basedOn' $nsm) 'val'
        $info[$target].numPr = $null
        $script:LookOf[$target] = $lookFrom
    }
    if ($outline -ge 0) {
        $s = $info[$target].node
        $pPr = $s.SelectSingleNode('w:pPr', $nsm); if (-not $pPr) { $pPr = New-W $stylesDoc 'pPr'; [void]$s.AppendChild($pPr) }
        $ol = $pPr.SelectSingleNode('w:outlineLvl', $nsm); if (-not $ol) { $ol = New-W $stylesDoc 'outlineLvl'; [void]$pPr.AppendChild($ol) }
        Set-WAttr $ol 'val' ([string]$outline)
        $info[$target].outline = [string]$outline
    }
    # keep the w:style children in the order Word expects
    $s = $info[$target].node
    $order = @('name', 'aliases', 'basedOn', 'next', 'link', 'autoRedefine', 'hidden', 'uiPriority', 'semiHidden', 'unhideWhenUsed', 'qFormat', 'locked', 'personal', 'personalCompose', 'personalReply', 'rsid', 'pPr', 'rPr', 'tblPr', 'trPr', 'tcPr', 'tblStylePr')
    $kids = @($s.ChildNodes | Where-Object { $_.NodeType -eq 'Element' })
    foreach ($k in $kids) { [void]$s.RemoveChild($k) }
    foreach ($k in ($kids | Sort-Object { $i = [array]::IndexOf($order, $_.LocalName); if ($i -lt 0) { 99 } else { $i } })) { [void]$s.AppendChild($k) }
    return $target
}
function Set-ParaStyle($p, $nsm, [string]$sid) {
    $doc = $p.OwnerDocument
    $pPr = $p.SelectSingleNode('w:pPr', $nsm)
    if (-not $pPr) { $pPr = New-W $doc 'pPr'; [void]$p.PrependChild($pPr) }
    $ps = $pPr.SelectSingleNode('w:pStyle', $nsm)
    if (-not $ps) { $ps = New-W $doc 'pStyle'; [void]$pPr.PrependChild($ps) }
    Set-WAttr $ps 'val' $sid
}

$PPR_ORDER = @('pStyle','keepNext','keepLines','pageBreakBefore','framePr','widowControl','numPr','suppressLineNumbers','pBdr','shd','tabs','suppressAutoHyphens','kinsoku','wordWrap','overflowPunct','topLinePunct','autoSpaceDE','autoSpaceDN','bidi','adjustRightInd','snapToGrid','spacing','ind','contextualSpacing','mirrorIndents','suppressOverlap','jc','textDirection','textAlignment','textboxTightWrap','outlineLvl','divId','cnfStyle','rPr','sectPr','pPrChange')
$RPR_ORDER = @('rStyle','rFonts','b','bCs','i','iCs','caps','smallCaps','strike','dstrike','outline','shadow','emboss','imprint','noProof','snapToGrid','vanish','webHidden','color','spacing','w','kern','position','sz','szCs','highlight','u','effect','bdr','shd','fitText','vertAlign','rtl','cs','em','lang','eastAsianLayout','specVanish','oMath','rPrChange')
# puts the children of a w:pPr / w:rPr back in the order Word requires (unknown ones keep their place at the end)
function Sort-Kids($el, $order) {
    if ($null -eq $el) { return }
    $kids = @($el.ChildNodes | Where-Object { $_.NodeType -eq 'Element' })
    if ($kids.Count -lt 2) { return }
    $sorted = @($kids | Sort-Object { $i = [array]::IndexOf($order, $_.LocalName); if ($i -lt 0) { 999 } else { $i } })
    foreach ($k in $kids) { [void]$el.RemoveChild($k) }
    foreach ($k in $sorted) { [void]$el.AppendChild($k) }
}
# formatting a style really gives (its own, plus what it inherits): localName -> node, the nearest style wins
function Get-ChainProps($info, $snsm, [string]$sid, [string]$tag) {
    $out = @{}; $seen = @{}
    while ($sid -and $info.ContainsKey($sid) -and -not $seen.ContainsKey($sid)) {
        $seen[$sid] = $true
        $pr = $info[$sid].node.SelectSingleNode('w:' + $tag, $snsm)
        if ($pr) { foreach ($c in $pr.ChildNodes) { if ($c.NodeType -eq 'Element' -and -not $out.ContainsKey($c.LocalName)) { $out[$c.LocalName] = $c } } }
        $sid = $info[$sid].basedOn
    }
    return $out
}
$script:TypedRemoved = @{}  # paragraph -> typed number text that was replaced by real numbering
$script:Adopted = @{}  # parent list level -> the sublist level whose look it took
$script:LookOf = @{}   # built-in style -> the custom style whose look it took over
# Gives a paragraph a new style but keeps exactly how it looked: what the old style gave it is written onto the
# paragraph, and what the new style would add (bold, numbering ...) is switched off.
function Set-StyleKeepLook($p, $nsm, $info, $snsm, $sty, [string]$srcSid, [string]$tgtSid, [string]$defSid) {
    $doc = $p.OwnerDocument
    if ($script:LookOf.ContainsKey($tgtSid) -and $script:LookOf[$tgtSid] -eq $srcSid) { Set-ParaStyle $p $nsm $tgtSid; return }
    $srcP = Get-ChainProps $info $snsm $srcSid 'pPr'; $tgtP = Get-ChainProps $info $snsm $tgtSid 'pPr'; $defP = Get-ChainProps $info $snsm $defSid 'pPr'
    $srcR = Get-ChainProps $info $snsm $srcSid 'rPr'; $tgtR = Get-ChainProps $info $snsm $tgtSid 'rPr'; $defR = Get-ChainProps $info $snsm $defSid 'rPr'
    $ddR = $sty.SelectSingleNode('/w:styles/w:docDefaults/w:rPrDefault/w:rPr', $snsm)
    if ($ddR) { foreach ($c in $ddR.ChildNodes) { if ($c.NodeType -eq 'Element' -and -not $defR.ContainsKey($c.LocalName)) { $defR[$c.LocalName] = $c } } }
    $ddP = $sty.SelectSingleNode('/w:styles/w:docDefaults/w:pPrDefault/w:pPr', $snsm)
    if ($ddP) { foreach ($c in $ddP.ChildNodes) { if ($c.NodeType -eq 'Element' -and -not $defP.ContainsKey($c.LocalName)) { $defP[$c.LocalName] = $c } } }
    Set-ParaStyle $p $nsm $tgtSid
    $pPr = $p.SelectSingleNode('w:pPr', $nsm)
    foreach ($k in $srcP.Keys) {
        if ($k -in @('numPr', 'outlineLvl', 'pStyle', 'rPr')) { continue }
        if (-not $pPr.SelectSingleNode('w:' + $k, $nsm)) { [void]$pPr.AppendChild($doc.ImportNode($srcP[$k], $true)) }
    }
    foreach ($k in $tgtP.Keys) {
        if ($k -in @('numPr', 'outlineLvl', 'pStyle', 'rPr') -or $srcP.ContainsKey($k)) { continue }
        if (-not $pPr.SelectSingleNode('w:' + $k, $nsm) -and $defP.ContainsKey($k)) { [void]$pPr.AppendChild($doc.ImportNode($defP[$k], $true)) }
    }
    if ($tgtP.ContainsKey('numPr') -and -not $srcP.ContainsKey('numPr') -and -not $pPr.SelectSingleNode('w:numPr', $nsm)) {
        $np = New-W $doc 'numPr'; $il = New-W $doc 'ilvl'; Set-WAttr $il 'val' '0'; $ni = New-W $doc 'numId'; Set-WAttr $ni 'val' '0'
        [void]$np.AppendChild($il); [void]$np.AppendChild($ni); [void]$pPr.AppendChild($np)
    }
    Sort-Kids $pPr $PPR_ORDER
    foreach ($r in $p.SelectNodes('.//w:r', $nsm)) {
        $rPr = $r.SelectSingleNode('w:rPr', $nsm); if (-not $rPr) { $rPr = New-W $doc 'rPr'; [void]$r.PrependChild($rPr) }
        $csNames = @{}
        $rs = WAttr (SSN $rPr 'w:rStyle' $nsm) 'val'
        if ($rs) { $cs = $sty.SelectSingleNode('/w:styles/w:style[@w:styleId="' + $rs + '"]/w:rPr', $snsm); if ($cs) { foreach ($c in $cs.ChildNodes) { if ($c.NodeType -eq 'Element') { $csNames[$c.LocalName] = $true } } } }
        foreach ($k in $srcR.Keys) {
            if ($csNames.ContainsKey($k) -or $rPr.SelectSingleNode('w:' + $k, $nsm)) { continue }
            [void]$rPr.AppendChild($doc.ImportNode($srcR[$k], $true))
        }
        foreach ($k in $tgtR.Keys) {
            if ($srcR.ContainsKey($k) -or $csNames.ContainsKey($k) -or $rPr.SelectSingleNode('w:' + $k, $nsm)) { continue }
            if ($k -in @('b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'vanish', 'u')) {
                $off = New-W $doc $k; Set-WAttr $off 'val' $(if ($k -eq 'u') { 'none' } else { '0' }); [void]$rPr.AppendChild($off)
            } elseif ($defR.ContainsKey($k)) { [void]$rPr.AppendChild($doc.ImportNode($defR[$k], $true)) }
            elseif ($k -eq 'color') { $cl = New-W $doc 'color'; Set-WAttr $cl 'val' 'auto'; [void]$rPr.AppendChild($cl) }
        }
        Sort-Kids $rPr $RPR_ORDER
    }
}

# ----------------------------------------------------------------- numbering
$ROMAN = @{ 'I' = 1; 'V' = 5; 'X' = 10; 'L' = 50; 'C' = 100 }
function ConvertFrom-Roman([string]$r) {
    $t = 0; $prev = 0
    $chars = $r.ToUpperInvariant().ToCharArray()
    for ($i = $chars.Count - 1; $i -ge 0; $i--) { $v = $ROMAN[[string]$chars[$i]]; if ($v -lt $prev) { $t -= $v } else { $t += $v; $prev = $v } }
    return $t
}
# typed number at the start of a list item: returns @{ kind; value; length } or $null
function Get-TypedNumber([string]$text) {
    $m = [regex]::Match($text, '^\s*([IVXLC]+)[\.\)]\s+')
    if ($m.Success) { return @{ kind = 'upperRoman'; value = (ConvertFrom-Roman $m.Groups[1].Value); length = $m.Length } }
    $m = [regex]::Match($text, '^\s*([ivxlc]+)[\.\)]\s+')
    if ($m.Success) { return @{ kind = 'lowerRoman'; value = (ConvertFrom-Roman $m.Groups[1].Value); length = $m.Length } }
    $m = [regex]::Match($text, '^\s*(\d{1,3})[\.\)]\s+')
    if ($m.Success) { return @{ kind = 'decimal'; value = [int]$m.Groups[1].Value; length = $m.Length } }
    $m = [regex]::Match($text, '^\s*([A-Z])[\.\)]\s+')
    if ($m.Success) { return @{ kind = 'upperLetter'; value = ([int][char]$m.Groups[1].Value - 64); length = $m.Length } }
    $m = [regex]::Match($text, '^\s*([a-z])[\.\)]\s+')
    if ($m.Success) { return @{ kind = 'lowerLetter'; value = ([int][char]$m.Groups[1].Value - 96); length = $m.Length } }
    return $null
}
function Remove-LeadingChars($p, $nsm, [int]$count) {
    foreach ($t in $p.SelectNodes('.//w:t', $nsm)) {
        if ($count -le 0) { break }
        $s = $t.InnerText
        if ($s.Length -le $count) { $count -= $s.Length; $t.InnerText = '' }
        else { $t.InnerText = $s.Substring($count); $count = 0 }
    }
    # strip any tab (and empty text) left right after the typed number, so no gap is left in front of the text
    $done = $false
    foreach ($r in @($p.SelectNodes('.//w:r', $nsm))) {
        if ($done) { break }
        foreach ($ch in @($r.ChildNodes)) {
            if ($ch.LocalName -eq 'rPr' -or $ch.LocalName -eq 'lastRenderedPageBreak') { continue }   # (a page-break marker in front of the number must not stop the clean-up)
            if ($ch.LocalName -eq 'tab' -or ($ch.LocalName -eq 't' -and $ch.InnerText.Length -eq 0)) { [void]$r.RemoveChild($ch); continue }
            $done = $true; break
        }
        if (-not $done -and -not @($r.ChildNodes | Where-Object { $_.LocalName -ne 'rPr' }).Count) { [void]$r.ParentNode.RemoveChild($r) }
    }
}
function Format-Number([string]$kind, [int]$n) {
    switch ($kind) {
        'upperRoman' { return (ConvertTo-Roman $n) }
        'lowerRoman' { return (ConvertTo-Roman $n).ToLowerInvariant() }
        'upperLetter' { return [string][char](64 + $n) }
        'lowerLetter' { return [string][char](96 + $n) }
        default { return [string]$n }
    }
}
function ConvertTo-Roman([int]$n) {
    $vals = @(100, 90, 50, 40, 10, 9, 5, 4, 1); $syms = @('C', 'XC', 'L', 'XL', 'X', 'IX', 'V', 'IV', 'I'); $s = ''
    for ($i = 0; $i -lt $vals.Count; $i++) { while ($n -ge $vals[$i]) { $s += $syms[$i]; $n -= $vals[$i] } }
    return $s
}

# ----------------------------------------------------------------- safety check: what the reader sees
# Works out, for every paragraph, the list number / bullet Word shows in front of it (the same way for the file
# before and after the fix), so the two can be compared.
function Get-ListLabels($paras, $nsm, $sty, $snsm, $num, $nnsm, [string]$defStyle, $sInfoIn = $null) {
    $state = New-LabelState
    Step-ListLabels $state $paras $paras.Count $nsm $sty $snsm $num $nnsm $defStyle $sInfoIn
    return $state.labels
}

# The same work done in steps: the numbers are worked out from the start of the document up to a paragraph,
# and later carried on from there (used while lists are being added, so the document is not read again each time).
function New-LabelState { return @{ pos = 0; counters = @{}; seenNum = @{}; labels = @{}; styleNum = @{}; defKey = '' } }
function Step-ListLabels($state, $paras, [int]$upTo, $nsm, $sty, $snsm, $num, $nnsm, [string]$defStyle, $sInfoIn = $null) {
    $labels = $state.labels
    if (-not $num) { for ($i = $state.pos; $i -lt $upTo; $i++) { $labels[$paras[$i]] = '' }; $state.pos = [math]::Max($state.pos, $upTo); return }
    $sInfo = if ($sInfoIn) { $sInfoIn } else { Get-StyleInfo $sty $snsm }
    # the list definitions are read again only when lists were added since the last step
    $nNum = $num.SelectNodes('/w:numbering/w:num', $nnsm).Count; $nAbs = $num.SelectNodes('/w:numbering/w:abstractNum', $nnsm).Count
    if ($state.defKey -ne "$nNum|$nAbs") {
        $numToAbs = @{}; $starts = @{}
        foreach ($n in $num.SelectNodes('/w:numbering/w:num', $nnsm)) {
            $id = WAttr $n 'numId'; $numToAbs[$id] = WAttr (SSN $n 'w:abstractNumId' $nnsm) 'val'
            $starts[$id] = @{}
            foreach ($ov in $n.SelectNodes('w:lvlOverride', $nnsm)) { $so = SSN $ov 'w:startOverride' $nnsm; if ($so) { $starts[$id][[int](WAttr $ov 'ilvl')] = [int](WAttr $so 'val') } }
        }
        # every list level is read once (start number, number format, text such as "%1.")
        $lvlInfo = @{}
        foreach ($an in $num.SelectNodes('/w:numbering/w:abstractNum', $nnsm)) {
            $aid = WAttr $an 'abstractNumId'; $m = @{}
            foreach ($lv in $an.SelectNodes('w:lvl', $nnsm)) {
                $m[[int](WAttr $lv 'ilvl')] = @{ start = (WAttr (SSN $lv 'w:start' $nnsm) 'val'); txt = [string](WAttr (SSN $lv 'w:lvlText' $nnsm) 'val'); fmt = (WAttr (SSN $lv 'w:numFmt' $nnsm) 'val') }
            }
            $lvlInfo[$aid] = $m
        }
        $state.numToAbs = $numToAbs; $state.starts = $starts; $state.lvlInfo = $lvlInfo; $state.defKey = "$nNum|$nAbs"
    }
    $numToAbs = $state.numToAbs; $starts = $state.starts; $lvlInfo = $state.lvlInfo
    $styleNum = $state.styleNum; $counters = $state.counters; $seenNum = $state.seenNum
    for ($i = $state.pos; $i -lt $upTo; $i++) {
        $p = $paras[$i]
        if (-not $p.ParentNode) { continue }
        $labels[$p] = ''
        $pPr = $p.SelectSingleNode('w:pPr', $nsm)
        $sid = $null; $pn = $null
        if ($pPr) { $sid = WAttr (SSN $pPr 'w:pStyle' $nsm) 'val'; $pn = SSN $pPr 'w:numPr' $nsm }
        if (-not $sid) { $sid = $defStyle }
        if (-not $styleNum.ContainsKey($sid)) {
            $sn = Get-StyleChainValue $sInfo $sid 'numPr'
            $styleNum[$sid] = if ($sn) { @{ nid = (WAttr (SSN $sn 'w:numId' $snsm) 'val'); il = (WAttr (SSN $sn 'w:ilvl' $snsm) 'val') } } else { $null }
        }
        $sn = $styleNum[$sid]
        $pnid = $null; $il = $null
        if ($pn) { $pnid = WAttr (SSN $pn 'w:numId' $nsm) 'val'; $il = WAttr (SSN $pn 'w:ilvl' $nsm) 'val' }
        $nid = $pnid
        if (-not $nid -and $sn) { $nid = $sn.nid }
        if (-not $il -and $sn -and -not $pnid) { $il = $sn.il }
        if (-not $il) { $il = '0' }
        if (-not $nid -or $nid -eq '0' -or -not $numToAbs.ContainsKey($nid)) { continue }
        $a = $numToAbs[$nid]; if (-not $lvlInfo.ContainsKey($a)) { continue }
        $li = $lvlInfo[$a]; $L = [int]$il
        if (-not $counters.ContainsKey($a)) { $counters[$a] = @{} }
        $ctr = $counters[$a]
        if (-not $seenNum.ContainsKey($nid)) { $seenNum[$nid] = $true; foreach ($k in $starts[$nid].Keys) { $ctr[$k] = $starts[$nid][$k] - 1 } }
        if (-not $li.ContainsKey($L)) { continue }
        $lvI = $li[$L]
        $st = $lvI.start; if (-not $st) { $st = '0' }
        if (-not $ctr.ContainsKey($L)) { $ctr[$L] = [int]$st - 1 }
        $ctr[$L] = $ctr[$L] + 1
        foreach ($k in @($ctr.Keys)) { if ($k -gt $L) { [void]$ctr.Remove($k) } }
        $txt = $lvI.txt
        if ($lvI.fmt -eq 'bullet' -or $txt.IndexOf('%') -lt 0) { $labels[$p] = $txt; continue }
        $labels[$p] = [regex]::Replace($txt, '%(\d)', {
            param($mm)
            $k = [int]$mm.Groups[1].Value - 1
            $l2 = if ($li.ContainsKey($k)) { $li[$k] } else { $null }
            $f2 = if ($l2) { $l2.fmt } else { $null }
            $v = if ($ctr.ContainsKey($k)) { $ctr[$k] } else { $s2 = if ($l2) { $l2.start } else { $null }; if ($s2) { [int]$s2 } else { 1 } }
            switch ($f2) { 'none' { '' } 'upperRoman' { ConvertTo-Roman $v } 'lowerRoman' { (ConvertTo-Roman $v).ToLowerInvariant() } 'upperLetter' { [string][char](64 + (($v - 1) % 26) + 1) } 'lowerLetter' { [string][char](96 + (($v - 1) % 26) + 1) } default { [string]$v } }
        })
    }
    $state.pos = [math]::Max($state.pos, $upTo)
}


# ----------------------------------------------------------------- book format (chosen on the page, or found from the file name)
# WF_FORMAT: AUTO (default) = from the file name, or LOUT / LPxx / EXLP / SESx / DCxx / STD. The text of the document is never changed.
$WF_FORMAT_NAMES = @{ 'LOUT' = 'LOUT - Lecture Outline'; 'LOUT2' = 'LOUT - Lecture Outline (Format 2)'; 'LPxx' = 'LPxx - Lesson Plan'; 'LPLN' = 'LPLN - Lesson Plan (Lecture Notes)'; 'EXLP' = 'EXLP - EMS Lesson Plan'; 'SESx' = 'SESx - Skill Sheet'; 'DCxx' = 'DCxx - Discussion Chapter'; 'STD' = 'Standard (no format)' }
function Get-WfFormat([string]$path) {
    $want = [string]$env:WF_FORMAT
    foreach ($k in $WF_FORMAT_NAMES.Keys) { if ($want -ieq $k) { return $k } }
    $m = [regex]::Match([IO.Path]::GetFileName($path), '_(LOUT|LPxx|LPLN|EXLP|SESx|DCxx)(?=[_.\s])', 'IgnoreCase')
    if ($m.Success) { foreach ($k in $WF_FORMAT_NAMES.Keys) { if ($m.Groups[1].Value -ieq $k) { return $k } } }
    return 'STD'
}

# ----------------------------------------------------------------- format profiles (the rules per book format live in S4C_Profiles.json)
# Order: the built-in copy below (always there), then S4C_Profiles.json next to this script (delivered by the updater), then
# S4C_Profiles.local.json (made on this PC by "learn from a corrected file"). A profile is used only when it is valid; otherwise the
# next one down stays in force, so a broken file can never stop the tool.
$script:BuiltinProfiles = @'
{
  "note": "Format profiles for the Word Tool. Edit or add a profile here; the Word Tool reads it on every run. Delivered by the updater like the other files.",
  "schema": 1,
  "version": "1.0",
  "profiles": {
    "LOUT": {
      "name": "LOUT - Lecture Outline",
      "teamBook": true,
      "ladder": ["upperRoman", "upperLetter", "decimal", "lowerLetter", "lowerRoman", "pLowerLetter", "pLowerRoman", "pDecimal"],
      "listStyleRx": "^(?i)LO[_\\s]"
    },
    "LOUT2": {
      "name": "LOUT - Lecture Outline (Format 2)",
      "teamBook": true,
      "ladder": ["upperRoman", "upperLetter", "decimal", "lowerLetter", "lowerRoman", "pLowerLetter", "pLowerRoman", "pDecimal"],
      "listStyleRx": "^(?i)LO[_\\s]",
      "titles": { "styleRx": "^(?i)chapter[_\\s]?(number|title|ttl)", "count": 2 },
      "headingRules": [
        { "origStyleRx": "^(?i)LO[_\\s]?1[_\\s]?B$", "level": 2 },
        { "textEq": "Instructor Directions", "afterHeadingEq": "You are the Provider", "level": 2 }
      ],
      "keepLevel0StyleRx": "^(?i)LO[_\\s]?1[_\\s]?A$"
    },
    "LPxx": {
      "name": "LPxx - Lesson Plan",
      "teamBook": true,
      "lessonPlan": true,
      "ladder": ["upperRoman", "upperLetter", "decimal", "lowerLetter", "lowerRoman", "pLowerLetter", "pLowerRoman", "pDecimal"],
      "listStyleRx": "^(?i)LO[_\\s]"
    },
    "LPLN": {
      "name": "LPLN - Lesson Plan (Lecture Notes)",
      "ladder": ["upperRoman", "upperLetter", "decimal", "lowerLetter", "lowerRoman", "pLowerLetter", "pLowerRoman", "pDecimal"],
      "listStyleRx": "^(?i)LO[_\\s]"
    }
  }
}
'@
function Read-WfProfileFile([string]$json, [string]$src) {
    try {
        $o = $json.TrimStart([char]0xFEFF) | ConvertFrom-Json
        if (-not $o -or [int]$o.schema -ne 1 -or -not $o.profiles) { return $null }
        $o | Add-Member -NotePropertyName src -NotePropertyValue $src -Force
        return $o
    } catch { return $null }
}
function Get-WfProfile([string]$fmt) {
    $dir = $PSScriptRoot; if (-not $dir) { $dir = Split-Path -Parent $MyInvocation.MyCommand.Path }
    $srcs = @(); $srcs += , (Read-WfProfileFile $script:BuiltinProfiles 'built-in')
    foreach ($fn in @('S4C_Profiles.json', 'S4C_Profiles.local.json')) {
        $fp = Join-Path $dir $fn
        if (Test-Path -LiteralPath $fp) { $srcs += , (Read-WfProfileFile ([IO.File]::ReadAllText($fp)) $fn) }
    }
    $res = $null
    foreach ($o in $srcs) {
        if (-not $o) { continue }
        $pp = $o.profiles.PSObject.Properties[$fmt]
        if (-not $pp) { continue }
        $v = $pp.Value; $h = @{ src = [string]$o.src; ver = [string]$o.version; name = [string]$v.name; teamBook = ($v.teamBook -eq $true); lessonPlan = ($v.lessonPlan -eq $true)
            ladder = $null; listStyleRx = '^(?i)LO[_\s]'; titles = $null; headingRules = @(); keepLevel0StyleRx = $null }
        if ($v.ladder) { $h.ladder = @($v.ladder | ForEach-Object { [string]$_ }) }
        if ($v.listStyleRx) { try { [void][regex]::new([string]$v.listStyleRx); $h.listStyleRx = [string]$v.listStyleRx } catch {} }
        if ($v.titles -and $v.titles.styleRx) { $h.titles = @{ styleRx = [string]$v.titles.styleRx; count = [int]$v.titles.count } }
        if ($v.headingRules) { $h.headingRules = @($v.headingRules | ForEach-Object { @{ origStyleRx = [string]$_.origStyleRx; textEq = [string]$_.textEq; afterHeadingEq = [string]$_.afterHeadingEq; level = [int]$_.level; anyStyle = ($_.anyStyle -eq $true) } }) }
        if ($v.keepLevel0StyleRx) { $h.keepLevel0StyleRx = [string]$v.keepLevel0StyleRx }
        $res = $h
    }
    return $res
}

# ----------------------------------------------------------------- learn a profile from a corrected file
# The original and the team's corrected file are compared (paragraphs are matched by their Word paragraph id). The tool's own result for
# the original is the starting point; what the corrected file does differently becomes new rules for the chosen format profile.
function Read-LearnDoc([string]$path) {
    $W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'; $W14 = 'http://schemas.microsoft.com/office/word/2010/wordml'
    $res = @{ list = (New-Object System.Collections.Generic.List[object]); byId = @{} }
    $zip = [IO.Compression.ZipFile]::OpenRead($path); $xml = $null; $stx = $null
    try {
        foreach ($en in $zip.Entries) {
            if ($en.FullName -eq 'word/document.xml' -or $en.FullName -eq 'word/styles.xml') {
                $sr = New-Object IO.StreamReader($en.Open(), [Text.Encoding]::UTF8); $txt = $sr.ReadToEnd(); $sr.Close()
                $dd = New-Object Xml.XmlDocument; $dd.XmlResolver = $null; $dd.LoadXml($txt)
                if ($en.FullName -eq 'word/document.xml') { $xml = $dd } else { $stx = $dd }
            }
        }
    } finally { $zip.Dispose() }
    $styName = @{}; $styNum = @{}; $styIl = @{}
    if ($stx) { foreach ($st in $stx.GetElementsByTagName('style', $W)) {
        $id = $st.GetAttribute('styleId', $W); $nn = $st.GetElementsByTagName('name', $W); if ($nn.Count -gt 0) { $styName[$id] = $nn[0].GetAttribute('val', $W) }
        $np = $st.GetElementsByTagName('numPr', $W); if ($np.Count -gt 0) { foreach ($c in $np[0].ChildNodes) { if ($c.LocalName -eq 'numId') { $styNum[$id] = $c.GetAttribute('val', $W) } elseif ($c.LocalName -eq 'ilvl') { $styIl[$id] = $c.GetAttribute('val', $W) } } } } }
    $main = 0
    foreach ($p in $xml.GetElementsByTagName('p', $W)) {
        $skip = $false
        for ($x = $p.ParentNode; $x -ne $null; $x = $x.ParentNode) { $ln = $x.LocalName; if ($ln -eq 'txbxContent' -or $ln -eq 'Fallback' -or $ln -eq 'del' -or $ln -eq 'moveFrom') { $skip = $true; break } }
        if ($skip) { continue }
        $sid = ''; $nid = ''; $il = ''
        foreach ($c in $p.ChildNodes) { if ($c.LocalName -eq 'pPr') { foreach ($d in $c.ChildNodes) {
            if ($d.LocalName -eq 'pStyle') { $sid = $d.GetAttribute('val', $W) }
            elseif ($d.LocalName -eq 'numPr') { foreach ($e in $d.ChildNodes) { if ($e.LocalName -eq 'numId') { $nid = $e.GetAttribute('val', $W) } elseif ($e.LocalName -eq 'ilvl') { $il = $e.GetAttribute('val', $W) } } } } ; break } }
        if (-not $nid -and $sid -and $styNum.ContainsKey($sid)) { $nid = $styNum[$sid] }
        if (-not $il -and $sid -and $styIl.ContainsKey($sid)) { $il = $styIl[$sid] }
        $sb = New-Object Text.StringBuilder; foreach ($n in $p.GetElementsByTagName('t', $W)) { [void]$sb.Append($n.InnerText) }
        $nm = if ($sid -and $styName.ContainsKey($sid)) { [string]$styName[$sid] } else { 'Normal' }
        $o = [pscustomobject]@{ Main = $main; Id = $p.GetAttribute('paraId', $W14); Style = $nm; Text = $sb.ToString(); Num = ($nid -and $nid -ne '0'); Lvl = $(if ($il) { [int]$il } else { 0 }) }
        $res.list.Add($o); if ($o.Id -and -not $res.byId.ContainsKey($o.Id)) { $res.byId[$o.Id] = $o }; $main++
    }
    return $res
}
function Get-LearnPairs($a, $b, $c) {
    # returns @( @{ A; B; C } ) for paragraphs present in all three (matched by paragraph id, or by position when the ids were lost)
    $out = New-Object System.Collections.Generic.List[object]
    $hit = 0; foreach ($o in $a.list) { if ($o.Id -and $b.byId.ContainsKey($o.Id) -and $c.byId.ContainsKey($o.Id)) { $hit++ } }
    if ($a.list.Count -gt 0 -and $hit -ge 0.8 * $a.list.Count) {
        foreach ($o in $a.list) { if ($o.Id -and $b.byId.ContainsKey($o.Id) -and $c.byId.ContainsKey($o.Id)) { $out.Add(@{ A = $o; B = $b.byId[$o.Id]; C = $c.byId[$o.Id] }) } }
    } elseif ($a.list.Count -eq $c.list.Count -and $a.list.Count -eq $b.list.Count) {
        for ($i = 0; $i -lt $a.list.Count; $i++) { $out.Add(@{ A = $a.list[$i]; B = $b.list[$i]; C = $c.list[$i] }) }
    }
    return , $out
}
function Get-LearnDiffs($pairs) {
    $heads = @(); $lists = @(); $prevHead = ''
    foreach ($pr in $pairs) {
        $cH = ($pr.C.Style -match '^(?i)(Title|Heading [1-9])$'); $bH = ($pr.B.Style -match '^(?i)(Title|Heading [1-9])$')
        if ($pr.B.Style -ne $pr.C.Style -and $cH) { $heads += , @{ a = $pr.A; b = $pr.B; c = $pr.C; prev = $prevHead } }
        elseif ($pr.B.Style -ne $pr.C.Style -and $bH -and -not $cH) { $heads += , @{ a = $pr.A; b = $pr.B; c = $pr.C; prev = $prevHead; lost = $true } }
        if ($pr.B.Num -and $pr.C.Num -and $pr.B.Lvl -ne $pr.C.Lvl) { $lists += , @{ a = $pr.A; b = $pr.B; c = $pr.C } }
        elseif ($pr.B.Num -ne $pr.C.Num) { $lists += , @{ a = $pr.A; b = $pr.B; c = $pr.C; kind = 'numbered' } }
        if ($cH) { $prevHead = ($pr.C.Text.Trim() -replace '[:\s]+$', '') }
    }
    return @{ heads = $heads; lists = $lists }
}
function Invoke-Learn([string]$origPath, [string]$corrPath, [bool]$save) {
    $tmp = Join-Path ([IO.Path]::GetTempPath()) 'S4C_Learn'; if (-not (Test-Path -LiteralPath $tmp)) { [void](New-Item -ItemType Directory -Path $tmp -Force) }
    Write-Host ('Learning from: ' + [IO.Path]::GetFileName($corrPath))
    $savedEnv = $env:WF_FORMAT; $env:WF_FORMAT = ''
    $det = Get-WfFormat $origPath; $env:WF_FORMAT = $savedEnv
    $cands = @(); if ([string]$env:WF_LEARN_BASE) { $cands = @([string]$env:WF_LEARN_BASE) } elseif ($det -eq 'LOUT') { $cands = @('LOUT2', 'LOUT') } elseif ($det -ne 'STD') { $cands = @($det) }
    if ($cands.Count -eq 0) { Write-Host '  Could not tell the book format from the file name (it needs _LOUT_, _LPxx_ ...). Nothing was learned.' -ForegroundColor Yellow; return }
    $a = Read-LearnDoc $origPath; $c = Read-LearnDoc $corrPath; $best = $null
    foreach ($fm in $cands) {
        Write-Host ('Step: ' + $fm + ' (trying this format as the starting point)')
        $env:WF_FORMAT = $fm; $bp = Join-Path $tmp ('base_' + $fm + '.docx'); if (Test-Path -LiteralPath $bp) { Remove-Item -LiteralPath $bp -Force }
        $null = Repair-Docx $origPath $bp
        $env:WF_FORMAT = $savedEnv
        $b = Read-LearnDoc $bp; $pairs = Get-LearnPairs $a $b $c
        if ($pairs.Count -eq 0) { Write-Host '  The two files could not be matched paragraph by paragraph (are they the same chapter?).' -ForegroundColor Yellow; continue }
        $d = Get-LearnDiffs $pairs; $score = $d.heads.Count + $d.lists.Count
        Write-Host ('  ' + $fm + ': ' + $d.heads.Count + ' heading difference(s), ' + $d.lists.Count + ' list difference(s) against the corrected file')
        if (-not $best -or $score -lt $best.score) { $best = @{ fmt = $fm; d = $d; score = $score; pairs = $pairs } }
    }
    if (-not $best) { return }
    $fmt = $best.fmt; $d = $best.d
    $env:WF_FORMAT = $fmt; $base = Get-WfProfile $fmt; $env:WF_FORMAT = $savedEnv
    # ---- rules from the heading differences
    $newTitles = $null; $newRules = New-Object System.Collections.Generic.List[object]; $ask = New-Object System.Collections.Generic.List[string]; $plain = New-Object System.Collections.Generic.List[string]
    $byStyle = @{}; foreach ($h in $d.heads) { if ($h.lost) { $ask.Add('Heading removed in the corrected file: "' + $h.c.Text.Trim() + '" (was ' + $h.b.Style + ', now ' + $h.c.Style + '). A rule for removing headings is not learned automatically.'); continue }; $k = $h.a.Style; if (-not $byStyle.ContainsKey($k)) { $byStyle[$k] = @() }; $byStyle[$k] += , $h }
    $titleStyles = @(); $titleCount = 0
    foreach ($k in @($byStyle.Keys)) {
        $hs = @($byStyle[$k]); $targets = @($hs | ForEach-Object { $_.c.Style } | Select-Object -Unique)
        if ($targets.Count -eq 1 -and $targets[0] -match '^(?i)Title$') {
            $titleStyles += [regex]::Escape($k); $titleCount += $hs.Count
            $plain.Add('The first ' + $hs.Count + ' line(s) in style "' + $k + '" become Title.'); continue
        }
        if ($targets.Count -eq 1 -and $targets[0] -match '^(?i)Heading ([1-9])$') {
            $lv = [int]$Matches[1]
            # the same original style may also stay something else elsewhere in the corrected file
            $others = @($best.pairs | Where-Object { $_.A.Style -eq $k -and $_.C.Style -ne $targets[0] }).Count
            if ($others -eq 0) { $newRules.Add(@{ origStyleRx = '^(?i)' + [regex]::Escape($k) + '$'; textEq = ''; afterHeadingEq = ''; level = $lv }); $plain.Add('Every line in style "' + $k + '" becomes Heading ' + $lv + ' (' + $hs.Count + ' line(s) in this chapter).'); continue }
        }
        foreach ($h in $hs) {
            $tl = ($h.c.Text.Trim() -replace '[:\s]+$', ''); if (-not $tl -or $tl.Length -gt 150 -or $h.c.Style -notmatch '^(?i)Heading ([1-9])$') { $ask.Add('Line "' + $h.c.Text.Trim() + '" (style "' + $k + '") becomes ' + $h.c.Style + ' but other "' + $k + '" lines do not - decide by hand.'); continue }
            $lv2 = [int]$Matches[1]
            $newRules.Add(@{ origStyleRx = ''; textEq = $tl; afterHeadingEq = [string]$h.prev; level = $lv2; anyStyle = ($h.b.Style -notmatch '^(?i)Heading [1-9]$') })
            $plain.Add('The line "' + $tl + '"' + $(if ($h.prev) { ' (after the heading "' + $h.prev + '")' } else { '' }) + ' becomes Heading ' + $lv2 + ' - only this exact line, because other "' + $k + '" lines are not made headings.')
        }
    }
    if ($titleStyles.Count) { $newTitles = @{ styleRx = '^(?i)(' + ($titleStyles -join '|') + ')$'; count = $titleCount } }
    # ---- the draft profile = the current profile + the new rules
    $prof = [ordered]@{ name = [string]$base.name; teamBook = [bool]$base.teamBook }
    if ($base.lessonPlan) { $prof.lessonPlan = $true }
    if ($base.ladder) { $prof.ladder = @($base.ladder) }
    $prof.listStyleRx = [string]$base.listStyleRx
    $titles = if ($newTitles) { $newTitles } else { $base.titles }
    if ($titles) { $prof.titles = [ordered]@{ styleRx = [string]$titles.styleRx; count = [int]$titles.count } }
    $rules = @(); foreach ($r in @($base.headingRules)) { $rules += , $r }
    foreach ($r in $newRules) { $dup = $false; foreach ($x in $rules) { if ([string]$x.origStyleRx -eq [string]$r.origStyleRx -and [string]$x.textEq -eq [string]$r.textEq -and [string]$x.afterHeadingEq -eq [string]$r.afterHeadingEq -and [int]$x.level -eq [int]$r.level) { $dup = $true } }; if (-not $dup) { $rules += , $r } }
    if ($rules.Count) { $prof.headingRules = @($rules | ForEach-Object { $o = [ordered]@{}; if ($_.origStyleRx) { $o.origStyleRx = [string]$_.origStyleRx }; if ($_.textEq) { $o.textEq = [string]$_.textEq }; if ($_.afterHeadingEq) { $o.afterHeadingEq = [string]$_.afterHeadingEq }; if ($_.anyStyle) { $o.anyStyle = $true }; $o.level = [int]$_.level; $o }) }
    if ($base.keepLevel0StyleRx) { $prof.keepLevel0StyleRx = [string]$base.keepLevel0StyleRx }
    $prof.learnedFrom = @([IO.Path]::GetFileName($corrPath))
    $dirOut = [IO.Path]::GetDirectoryName($corrPath)
    $stem = [IO.Path]::GetFileNameWithoutExtension($corrPath)
    $draftPath = Join-Path $dirOut ($stem + ' - learned profile.json')
    $doc = [ordered]@{ note = 'Draft made by the Word Tool from a corrected file. Not used until saved.'; schema = 1; version = ('learned ' + (Get-Date -Format 'yyyy-MM-dd HH:mm')); profiles = [ordered]@{ $fmt = $prof } }
    [IO.File]::WriteAllText($draftPath, ($doc | ConvertTo-Json -Depth 8), (New-Object Text.UTF8Encoding($false)))
    # ---- plain-words summary
    Write-Host ''
    Write-Host ('LEARNED: Format ' + $fmt + ' (' + [string]$base.name + ')') -ForegroundColor Cyan
    if ($plain.Count -eq 0) { Write-Host '  No new heading rule is needed: the tool already makes the headings the same as the corrected file.' }
    foreach ($l in $plain) { Write-Host ('  RULE: ' + $l) }
    foreach ($l in $ask) { Write-Host ('  ASK: ' + $l) -ForegroundColor Yellow }
    if ($d.lists.Count -gt 0) {
        Write-Host ('  LISTS: ' + $d.lists.Count + ' line(s) have a different list level (or list) than the corrected file. The level ladder is fixed, so no rule is made for these. First ones:') -ForegroundColor Yellow
        $n = 0; foreach ($l in $d.lists) { if ($n -ge 8) { break }; Write-Host ('    "' + $l.c.Text.Trim().Substring(0, [Math]::Min(50, $l.c.Text.Trim().Length)) + '": tool level ' + ($l.b.Lvl + 1) + $(if (-not $l.b.Num) { ' (not a list)' } else { '' }) + ', corrected file level ' + ($l.c.Lvl + 1) + $(if (-not $l.c.Num) { ' (not a list)' } else { '' })) -ForegroundColor Yellow; $n++ }
    } else { Write-Host '  LISTS: every list level already matches the corrected file.' }
    Write-Host ('  Draft saved: ' + $draftPath)
    # ---- save (only when asked): into the local profile file; the shared one on GitHub is not touched
    if ($save) {
        $dir = $PSScriptRoot; if (-not $dir) { $dir = Split-Path -Parent $MyInvocation.MyCommand.Path }
        $lp = Join-Path $dir 'S4C_Profiles.local.json'; $existing = $null
        if (Test-Path -LiteralPath $lp) { Copy-Item -LiteralPath $lp -Destination ($lp + '.bak') -Force; $existing = Read-WfProfileFile ([IO.File]::ReadAllText($lp)) 'local' }
        $profs = [ordered]@{}
        if ($existing) { foreach ($pp in $existing.profiles.PSObject.Properties) { if ($pp.Name -ne $fmt) { $profs[$pp.Name] = $pp.Value } } }
        $profs[$fmt] = $prof
        $out = [ordered]@{ note = 'Rules learned on this PC from corrected files. Delete this file to go back to the shared rules.'; schema = 1; version = ('local ' + (Get-Date -Format 'yyyy-MM-dd HH:mm')); profiles = $profs }
        [IO.File]::WriteAllText($lp, ($out | ConvertTo-Json -Depth 8), (New-Object Text.UTF8Encoding($false)))
        Write-Host ('  SAVED: the rules are now used for every ' + $fmt + ' file on this PC (file: S4C_Profiles.local.json). To go back, delete that file.') -ForegroundColor Green
    } else { Write-Host '  Nothing is saved yet. Choose "Learn and save the rules" with the same two files to use these rules.' }
}

# ----------------------------------------------------------------- the fix
function Repair-Docx([string]$inPath, [string]$outPath) {
    $script:RenumTexts = @()
    Copy-Item -LiteralPath $inPath -Destination $outPath -Force
    $report = New-Object System.Collections.Generic.List[string]
    $zip = [IO.Compression.ZipFile]::Open($outPath, 'Update')
    try {
        $doc = New-XmlDoc (Read-Entry $zip 'word/document.xml'); $nsm = New-Ns $doc
        $sty = New-XmlDoc (Read-Entry $zip 'word/styles.xml'); $snsm = New-Ns $sty
        $numText = Read-Entry $zip 'word/numbering.xml'
        $num = $null; $nnsm = $null
        if ($numText) { $num = New-XmlDoc $numText; $nnsm = New-Ns $num }
        $info = Get-StyleInfo $sty $snsm
        $defStyle = Get-DefaultParaStyle $sty $snsm
        $body = $doc.SelectSingleNode('/w:document/w:body', $nsm)
        $paras = @($body.SelectNodes('.//w:p', $nsm))
        $script:OutlineStripped = 0; $script:OrigStyleName = @{}; $script:TypedRemoved = @{}; $script:Adopted = @{}; $script:LookOf = @{}; $script:Absorbed = @{}; $script:UnsureIds = @{}; $script:NewNumbering = $false; $script:MarkerAdded = @{}
        # what the reader sees before the fix: text and list number of every paragraph
        $textBefore = @{}; foreach ($p in $paras) { $textBefore[$p] = Get-ParaText $p $nsm }
        $labelsBefore = Get-ListLabels $paras $nsm $sty $snsm $num $nnsm $defStyle
        $pStyleOf = { param($p) $v = WAttr (SSN $p 'w:pPr/w:pStyle' $nsm) 'val'; if ($v) { $v } else { $defStyle } }
        $usedIds = @{}; foreach ($p in $paras) { $usedIds[(& $pStyleOf $p)] = $true }
        $script:Format = Get-WfFormat $inPath
        $script:Prof = Get-WfProfile $script:Format
        $report.Add('Format: ' + $WF_FORMAT_NAMES[$script:Format] + $(if ([string]$env:WF_FORMAT -and [string]$env:WF_FORMAT -ine 'AUTO') { ' (chosen on the page)' } elseif ($script:Format -ne 'STD') { ' (found from the file name)' } else { '' }) + $(if ($script:Format -eq 'EXLP' -or $script:Format -eq 'DCxx') { ' - no special rules for this format yet, the standard fix is used' } else { '' }))
        if ($script:Format -eq 'SESx') {
            # skill sheet: only the skill title line (SKILL_TTL) becomes Heading 1; everything else keeps its style
            $nT = 0
            foreach ($p in $paras) {
                $sid0 = & $pStyleOf $p; $nm0 = if ($info.ContainsKey($sid0)) { [string]$info[$sid0].name } else { '' }
                if ($nm0 -match '^(?i)SKILL[_\s]?TTL$' -and (Get-ParaText $p $nsm).Trim()) {
                    $tgt = Use-BuiltinStyle $sty $snsm $info 'heading 1' 'Heading1' $null $usedIds 0
                    Set-StyleKeepLook $p $nsm $info $snsm $sty $sid0 $tgt $defStyle; $nT++
                }
            }
            Write-Entry $zip 'word/document.xml' $doc.OuterXml
            Write-Entry $zip 'word/styles.xml' $sty.OuterXml
            $report.Add('Skill title set to Heading 1: ' + $nT)
            if ($nT -eq 0) { $report.Add('Nothing needed fixing in this file.') }
            return ,$report
        }
        # Learned from the team's finished lesson plans and lecture outlines (30 files): these books keep their own outline styles and
        # their bold lines stay plain text; only the section headings are set, from the team's section list.
        $script:LessonPlan = $false; $script:TeamBook = $false
        $secHit = @{}
        foreach ($p in $paras) { $t0 = ((Get-ParaText $p $nsm).Trim() -replace '[:\s]+$', '').ToLowerInvariant(); if ($t0.Length -le 40 -and $LP_SECTIONS.ContainsKey($t0)) { $secHit[$t0] = $true } }
        if ($secHit.Count -ge 6 -and $secHit.ContainsKey('chapter overview') -and $secHit.ContainsKey('presentation overview')) { $script:LessonPlan = $true }
        $loCount = 0; foreach ($p in $paras) { $sid0 = & $pStyleOf $p; if ($info.ContainsKey($sid0) -and ([string]$info[$sid0].name) -match '(?i)lect_?outln\d') { $loCount++ } }
        if ($script:LessonPlan -or $loCount -ge 10) { $script:TeamBook = $true }
        # a format chosen on the page (or found in the file name) decides the team layout; otherwise the document is read as before
        if ($script:Prof -and $script:Prof.lessonPlan) { $script:LessonPlan = $true }
        if ($script:Prof -and $script:Prof.teamBook) { $script:TeamBook = $true }
        $joined = 0; $levelFixes = 0

        Write-Host ('    ' + 'Reading the document and finding headings...') -ForegroundColor DarkGray
        # ---- 1. custom heading styles -> real headings
        $headingMap = @{}
        # styles whose lines all start with a typed Roman numeral / letter ("I. Approaching the Scene", "A. ...") are LIST
        # items, not headings, even when the style carries an outline level: they stay out of the headings
        $typedStyle = @{}; $bySid = @{}
        foreach ($p in $paras) { $t0 = (Get-ParaText $p $nsm).Trim(); if (-not $t0 -or $p.SelectSingleNode('ancestor::w:tbl|ancestor::w:txbxContent', $nsm)) { continue }; $s0 = & $pStyleOf $p; if (-not $bySid.ContainsKey($s0)) { $bySid[$s0] = New-Object System.Collections.Generic.List[object] }; $bySid[$s0].Add($p) }
        foreach ($sid in $bySid.Keys) {
            $lst = $bySid[$sid]; if ($lst.Count -lt 2) { continue }
            $hit = @($lst | Where-Object { (Get-ParaText $_ $nsm).Trim() -cmatch '^(?:[IVXL]{1,6}|[A-Z])[\.\)](?:\s|(?=[A-Za-z]))' }).Count
            if ($hit -ge 2 -and $hit -ge [math]::Ceiling($lst.Count * 0.6)) { $typedStyle[$sid] = $true }
        }
        $noOutline = 0
        foreach ($sid in $typedStyle.Keys) { foreach ($p in $bySid[$sid]) {
            if ($true) {
                $ol0 = Get-StyleChainValue $info $sid 'outline'; $pol0 = SSN $p 'w:pPr/w:outlineLvl' $nsm
                if (($null -ne $ol0 -and [int]$ol0 -le 8) -or $pol0) {
                    $pPr = $p.SelectSingleNode('w:pPr', $nsm); if (-not $pPr) { $pPr = New-W $doc 'pPr'; [void]$p.PrependChild($pPr) }
                    foreach ($x in @($pPr.SelectNodes('w:outlineLvl', $nsm))) { [void]$pPr.RemoveChild($x) }
                    $o9 = New-W $doc 'outlineLvl'; Set-WAttr $o9 'val' '9'; [void]$pPr.AppendChild($o9); Sort-Kids $pPr $PPR_ORDER; $noOutline++
                }
            }
        } }
        if ($noOutline) { $report.Add("Headings: $noOutline line(s) numbered I., II. ... / A., B. ... are list items, not headings - taken out of the headings (they become list items below)") }
        # a style whose lines are short and where some of them carry a heading level of their own (Chapter Summary,
        # Lecture ...) is a heading style: all its lines become headings of that level
        $declStyle = @{}
        foreach ($sid in $bySid.Keys) {
            if ($typedStyle.ContainsKey($sid) -or -not $info.ContainsKey($sid)) { continue }
            $nm0 = [string]$info[$sid].name
            if ((Test-BuiltinHeading $nm0) -or $nm0 -ieq 'Title' -or $sid -eq $defStyle -or $nm0 -match '(?i)^(normal|text|body text|list|toc|index|caption|header|footer)') { continue }
            if (Get-StyleChainValue $info $sid 'numPr') { continue }
            $lst = $bySid[$sid]
            $levels = @($lst | ForEach-Object { WAttr (SSN $_ 'w:pPr/w:outlineLvl' $nsm) 'val' } | Where-Object { $null -ne $_ -and $_ -ne '' -and [int]$_ -le 8 } | ForEach-Object { [int]$_ })
            if ($levels.Count -eq 0) { continue }
            $bad = @($lst | Where-Object { (Get-ParaText $_ $nsm).Trim().Length -gt 120 -or ((WAttr (SSN $_ 'w:pPr/w:numPr/w:numId' $nsm) 'val') -notin @($null, '0')) })
            if ($bad.Count -gt 0) { continue }
            $declStyle[$sid] = 1 + ($levels | Measure-Object -Minimum).Minimum
        }
        # styles are taken in the order they first appear in the document, so every run gives the same result
        $styleOrder = New-Object System.Collections.Generic.List[string]; $seenSid = @{}
        foreach ($p in $paras) { $sid0 = & $pStyleOf $p; if (-not $seenSid.ContainsKey($sid0)) { $seenSid[$sid0] = $true; $styleOrder.Add($sid0) } }
        foreach ($sid in @($usedIds.Keys)) { if (-not $seenSid.ContainsKey($sid)) { $styleOrder.Add($sid) } }
        foreach ($sid in $styleOrder) {
            if (-not $info.ContainsKey($sid)) { continue }
            if ($typedStyle.ContainsKey($sid)) { continue }
            if (Test-BuiltinHeading $info[$sid].name) { continue }
            if ($info[$sid].name -ieq 'Title') { continue }
            if ($info[$sid].name -match '(?i)^(toc|index|caption|header|footer|footnote|endnote)') { continue }
            if (Get-StyleChainValue $info $sid 'numPr') { continue }   # numbered outline styles are lists, not headings
            $ol = Get-StyleChainValue $info $sid 'outline'
            if ($declStyle.ContainsKey($sid)) { $lvl = $declStyle[$sid]; $ol = [string]($lvl - 1) }
            elseif ($null -ne $ol -and [int]$ol -le 8) { $lvl = [int]$ol + 1 }
            else {
                # a heading style that was never marked as one: its name says so (H1, OBJ_H2, Head2, Heading A ...)
                $mh = [regex]::Match($info[$sid].name, '(?i)(?:^|[_\s\-])(?:h|head|heading)\s?([1-6])(?=$|[_\s\-])')
                if (-not $mh.Success) { continue }
                # only when its paragraphs really look like headings: short, outside tables, not list items
                $ps = @($paras | Where-Object { (& $pStyleOf $_) -eq $sid -and (Get-ParaText $_ $nsm).Trim() })
                if ($ps.Count -eq 0) { continue }
                $long = @($ps | Where-Object { (Get-ParaText $_ $nsm).Trim().Length -gt 150 -or $_.SelectSingleNode('ancestor::w:tbl', $nsm) -or ((WAttr (SSN $_ 'w:pPr/w:numPr/w:numId' $nsm) 'val') -notin @($null, '0')) })
                if ($long.Count -gt 0) { continue }
                $lvl = [int]$mh.Groups[1].Value
                $ol = [string]($lvl - 1)
            }
            $target = Use-BuiltinStyle $sty $snsm $info ('heading ' + $lvl) ('Heading' + $lvl) $sid $usedIds $ol
            $headingMap[$sid] = $target
        }
        # lines in a heading style that are really a typed list ("1. D & I", "2. H" ...) stay out of the headings
        $typedRun = @{}; $runL = New-Object System.Collections.Generic.List[object]; $prevV = 0
        foreach ($p in $paras) {
            $t = (Get-ParaText $p $nsm).Trim(); if (-not $t) { continue }
            $m = [regex]::Match($t, '^(\d{1,3})[\.\)](?:\s+|(?=[^\d\s]))(?=\S)')
            if ($m.Success -and ($runL.Count -eq 0 -or [int]$m.Groups[1].Value -eq $prevV + 1)) { $runL.Add($p); $prevV = [int]$m.Groups[1].Value; continue }
            if ($runL.Count -ge 2) { foreach ($x in $runL) { $typedRun[$x] = $true } }
            $runL = New-Object System.Collections.Generic.List[object]; $prevV = 0
            if ($m.Success) { $runL.Add($p); $prevV = [int]$m.Groups[1].Value }
        }
        if ($runL.Count -ge 2) { foreach ($x in $runL) { $typedRun[$x] = $true } }
        $nHead = 0
        $refText = @{}   # old style name -> text of its first paragraph (for STYLEREF fields in headers/footers)
        foreach ($p in $paras) { $sid = & $pStyleOf $p; if ($headingMap.ContainsKey($sid) -and -not $typedRun.ContainsKey($p)) { $script:OrigStyleName[$p] = [string]$info[$sid].name; if (-not $refText.ContainsKey($info[$sid].name)) { $refText[$info[$sid].name] = (Get-ParaText $p $nsm).Trim() }; Set-StyleKeepLook $p $nsm $info $snsm $sty $sid $headingMap[$sid] $defStyle; foreach ($x in @($p.SelectNodes('w:pPr/w:outlineLvl', $nsm))) { [void]$x.ParentNode.RemoveChild($x) }; $nHead++ } }
        foreach ($k in @($styleOrder | Where-Object { $headingMap.ContainsKey($_) })) { $report.Add("Headings: style '" + $info[$k].name + "' changed to '" + $info[$headingMap[$k]].name + "'") }
        # empty paragraphs in a heading style are read out as empty headings: make them plain paragraphs (same look)
        $emptyH = 0
        foreach ($p in $paras) {
            if ((Get-ParaText $p $nsm).Trim() -or $p.SelectSingleNode('.//w:drawing|.//w:pict|.//w:object|.//m:oMath', $nsm)) { continue }
            $sid = & $pStyleOf $p
            if (-not $info.ContainsKey($sid) -or -not (Test-BuiltinHeading $info[$sid].name)) { continue }
            Set-StyleKeepLook $p $nsm $info $snsm $sty $sid $defStyle $defStyle
            $emptyH++
        }
        if ($emptyH) { $report.Add("Headings: $emptyH empty paragraph(s) in a heading style made plain paragraphs (empty headings confuse screen readers)") }
        $usedIds = @{}; foreach ($p in $paras) { $usedIds[(& $pStyleOf $p)] = $true }

        Write-Host ('    ' + 'Checking lines that look like headings...') -ForegroundColor DarkGray
        # ---- 1b. lines that only LOOK like headings (bold / italic / bigger text, but no heading style)
        $isListPara = { param($p) $n0 = WAttr (SSN $p 'w:pPr/w:numPr/w:numId' $nsm) 'val'; if ($n0) { return ($n0 -ne '0') }; return [bool](Get-StyleChainValue $info (& $pStyleOf $p) 'numPr') }
        $isHeadPara = { param($p) $sid = & $pStyleOf $p; $ol = Get-StyleChainValue $info $sid 'outline'; $pol = WAttr (SSN $p 'w:pPr/w:outlineLvl' $nsm) 'val'; if ($null -ne $pol -and $pol -ne '') { return ([int]$pol -le 8) }; return ($null -ne $ol -and [int]$ol -le 8) }
        $inBox = { param($p) [bool]$p.SelectSingleNode('ancestor::w:tbl|ancestor::w:txbxContent', $nsm) }
        $docDefSz = 20; $dd = $sty.SelectSingleNode('/w:styles/w:docDefaults/w:rPrDefault/w:rPr/w:sz', $snsm); if ($dd) { $docDefSz = [int](WAttr $dd 'val') }
        $onOff = { param($node) if ($null -eq $node) { return $null }; $v = WAttr $node 'val'; return -not ($v -in @('0', 'false', 'off')) }
        # the look of a paragraph's text: @{ b; i; caps; sz } when every text run agrees, else $null
        $paraLook = {
            param($p)
            $sid = & $pStyleOf $p
            $pr = Get-ChainProps $info $snsm $sid 'rPr'
            $res = $null
            foreach ($r in $p.SelectNodes('.//w:r[w:t]', $nsm)) {
                $t = (($r.SelectNodes('w:t', $nsm) | ForEach-Object { $_.InnerText }) -join ''); if (-not $t.Trim()) { continue }
                $rPr = SSN $r 'w:rPr' $nsm
                $cs = @{}; $rs = WAttr (SSN $rPr 'w:rStyle' $nsm) 'val'
                if ($rs) { $cn = $sty.SelectSingleNode('/w:styles/w:style[@w:styleId="' + $rs + '"]/w:rPr', $snsm); if ($cn) { foreach ($c in $cn.ChildNodes) { if ($c.NodeType -eq 'Element') { $cs[$c.LocalName] = $c } } } }
                $get = { param($k) $d = SSN $rPr ('w:' + $k) $nsm; if ($d) { return $d }; if ($cs.ContainsKey($k)) { return $cs[$k] }; if ($pr.ContainsKey($k)) { return $pr[$k] }; return $null }
                $b = & $onOff (& $get 'b'); $i = & $onOff (& $get 'i'); $c = & $onOff (& $get 'caps')
                $szn = & $get 'sz'; $sz = if ($szn) { [int](WAttr $szn 'val') } else { $docDefSz }
                $one = @{ b = [bool]$b; i = [bool]$i; caps = [bool]$c; sz = $sz }
                if ($null -eq $res) { $res = $one }
                elseif ($res.b -ne $one.b -or $res.i -ne $one.i -or $res.caps -ne $one.caps -or $res.sz -ne $one.sz) { return $null }
            }
            return $res
        }
        $szCount = @{}
        foreach ($p in $paras) { $t = (Get-ParaText $p $nsm).Trim(); if ($t.Length -ge 80 -and -not (& $inBox $p)) { $lk = & $paraLook $p; if ($lk) { $szCount[$lk.sz] = 1 + [int]$szCount[$lk.sz] } } }
        $bodySz = if ($szCount.Count) { ($szCount.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 1).Key } else { $docDefSz }
        $cands = New-Object System.Collections.Generic.List[object]
        $nonEmpty = @($paras | Where-Object { (Get-ParaText $_ $nsm).Trim() -or $_.SelectSingleNode('.//w:drawing|.//w:pict', $nsm) })
        for ($ix = 0; $ix -lt $nonEmpty.Count; $ix++) {
            $p = $nonEmpty[$ix]
            $t = (Get-ParaText $p $nsm).Trim()
            # a line that carries a heading level of its own (outline level set on the paragraph) in a style that is not a heading
            $sid = & $pStyleOf $p; $sn = [string]$info[$sid].name
            $pol = WAttr (SSN $p 'w:pPr/w:outlineLvl' $nsm) 'val'
            $romLine = ($script:TeamBook -and $t -cmatch '^(?:[IVXL]{1,6})\.\s')   # team rule: a Roman numeral line is a list item, never a heading
            $isDecl = ($null -ne $pol -and $pol -ne '' -and [int]$pol -le 8 -and -not $romLine -and -not (Test-BuiltinHeading $sn) -and $sn -ine 'Title' -and -not $typedStyle.ContainsKey($sid) -and $t.Length -ge 2 -and $t.Length -le 100 -and $t -notmatch '[\.,;:]$' -and -not (& $inBox $p) -and -not (& $isListPara $p))
            if (-not $isDecl -and $null -ne $pol -and $pol -ne '' -and [int]$pol -le 8 -and -not (Test-BuiltinHeading $sn) -and $sn -ine 'Title' -and ($romLine -or -not $typedStyle.ContainsKey($sid)) -and -not (& $inBox $p)) {
                # a long sentence marked as a heading level by mistake: plain text again
                foreach ($x in @($p.SelectNodes('w:pPr/w:outlineLvl', $nsm))) { [void]$x.ParentNode.RemoveChild($x) }; $script:OutlineStripped++
            }
            if ($isDecl) {
                $lkd = & $paraLook $p; if (-not $lkd) { $lkd = @{ b = $false; i = $false; caps = $false; sz = $bodySz } }
                $cands.Add(@{ p = $p; ix = $ix; sig = ('{0:D3}|{1}|{2}|{3}' -f $lkd.sz, [int]$lkd.b, [int]$lkd.i, [int]$lkd.caps); look = $lkd; decl = $true }); continue
            }
            if ($t.Length -lt 2 -or $t.Length -gt 100 -or $t -match '[\.,;]$' -or $t -match '^\s*(\d{1,3}|[A-Za-z]|[IVXLCivxlc]{2,6})[\.\)]' -or $typedStyle.ContainsKey($sid)) { continue }
            if (& $inBox $p) { continue }; if (& $isListPara $p) { continue }; if (& $isHeadPara $p) { continue }
            if ($sn -match '(?i)(title|ttl|chapter|chap|_num|ch_?no|\bnum\b|caption|toc|header|footer|table|figure|note|quote|list)') { continue }
            if (Get-StyleChainValue $info $sid 'numPr') { continue }   # a list style whose number is switched off
            if ($ix -eq $nonEmpty.Count - 1) { continue }
            $lk = & $paraLook $p; if (-not $lk) { continue }
            if (-not ($lk.b -or $lk.i -or $lk.sz -ge $bodySz + 4)) { continue }
            $cands.Add(@{ p = $p; ix = $ix; sig = ('{0:D3}|{1}|{2}|{3}' -f $lk.sz, [int]$lk.b, [int]$lk.i, [int]$lk.caps); look = $lk })
        }
        if ($script:OutlineStripped) { $report.Add("Headings: " + $script:OutlineStripped + " long sentence(s) wrongly marked as a heading level made plain text") }
        # three or more formatted lines in a row are a block of text, not headings
        $drop = @{}
        for ($k = 0; $k -lt $cands.Count; $k++) {
            $run = 1; while (($k + $run) -lt $cands.Count -and $cands[$k + $run].ix -eq $cands[$k].ix + $run -and $cands[$k + $run].sig -eq $cands[$k].sig) { $run++ }
            if ($run -ge 3) { for ($m = 0; $m -lt $run; $m++) { $drop[$k + $m] = $true } }
        }
        $cands = @(for ($k = 0; $k -lt $cands.Count; $k++) { if (-not $drop.ContainsKey($k)) { $cands[$k] } })
        # the first line of the document, bigger than any other such line, is the title
        $hasTitle = @($paras | Where-Object { $info.ContainsKey((& $pStyleOf $_)) -and $info[(& $pStyleOf $_)].name -ieq 'Title' }).Count -gt 0
        if (-not $hasTitle -and $cands.Count -gt 1 -and $cands[0].ix -eq 0) {
            $first = $cands[0]; $others = @($cands | Select-Object -Skip 1)
            if (@($others | Where-Object { $_.sig -eq $first.sig -and $_.ix -ne 1 }).Count -eq 0 -and $first.look.sz -ge (($others | ForEach-Object { $_.look.sz } | Measure-Object -Maximum).Maximum)) {
                $tId = Use-BuiltinStyle $sty $snsm $info 'Title' 'Title' $null $usedIds
                Set-StyleKeepLook $first.p $nsm $info $snsm $sty (& $pStyleOf $first.p) $tId $defStyle
                $report.Add("Title: '" + (Get-ParaText $first.p $nsm).Trim() + "' set to the Title style")
                $cands = $others; $hasTitle = $true
                # a second, centered / big line right under it ("Chapter 55" / "Crime Scene Awareness") is part of the title too
                if ($cands.Count -gt 1 -and $cands[0].ix -eq 1 -and $cands[0].look.sz -ge $first.look.sz - 4 -and $cands[0].look.sz -gt $bodySz) {
                    Set-StyleKeepLook $cands[0].p $nsm $info $snsm $sty (& $pStyleOf $cands[0].p) $tId $defStyle
                    $report.Add("Title: '" + (Get-ParaText $cands[0].p $nsm).Trim() + "' set to the Title style")
                    $cands = @($cands | Select-Object -Skip 1)
                }
            }
        }
        if ($script:LessonPlan) { $cands = @($cands | Where-Object { $_.decl }) }   # lesson plans: bold / italic lines stay plain text, as in the team's finished files
        if ($cands.Count -gt 0) {
            $sigs = @($cands | ForEach-Object { $_.sig } | Sort-Object -Unique | Sort-Object @{ Expression = { [int]$_.Split('|')[0] }; Descending = $true }, @{ Expression = { [int]$_.Split('|')[1] }; Descending = $true }, @{ Expression = { [int]$_.Split('|')[3] }; Descending = $true })
            $rankOf = @{}; for ($k = 0; $k -lt $sigs.Count; $k++) { $rankOf[$sigs[$k]] = $k + 1 }
            $candSet = @{}; foreach ($c in $cands) { $candSet[$c.p] = $c }
            $base = 0; $made = 0
            foreach ($p in $paras) {
                if ($candSet.ContainsKey($p)) {
                    $lvl = [math]::Min(6, $base + $rankOf[$candSet[$p].sig])
                    $tId = Use-BuiltinStyle $sty $snsm $info ('heading ' + $lvl) ('Heading' + $lvl) $null $usedIds ($lvl - 1)
                    Set-StyleKeepLook $p $nsm $info $snsm $sty (& $pStyleOf $p) $tId $defStyle
                    foreach ($x in @($p.SelectNodes('w:pPr/w:outlineLvl', $nsm))) { [void]$x.ParentNode.RemoveChild($x) }
                    $made++
                    continue
                }
                $sid = & $pStyleOf $p
                if ($info.ContainsKey($sid) -and (Test-BuiltinHeading $info[$sid].name) -and (Get-ParaText $p $nsm).Trim()) { $base = [int]($info[$sid].name -replace '\D', '') }
            }
            if ($made) { $report.Add("Headings: $made line(s) that were only bold / italic / bigger text made real headings (keeping their look)") }
        }
        # titles of boxes and features (styles like "BoxTitle", "Feature Head"): a heading one level below the heading before them
        $boxMade = 0; $base = 0
        foreach ($p in $paras) {
            $sid = & $pStyleOf $p; if (-not $info.ContainsKey($sid)) { continue }
            $nm = [string]$info[$sid].name; $t = (Get-ParaText $p $nsm).Trim()
            if ((Test-BuiltinHeading $nm) -and $t) { $base = [int]($nm -replace '\D', ''); continue }
            if (-not $t -or $t.Length -gt 150 -or $nm -notmatch '(?i)(box|sidebar|feature|case|callout)\s*_?(title|head|heading|ttl)') { continue }
            if ((& $inBox $p) -or (& $isListPara $p) -or (& $isHeadPara $p)) { continue }
            $lvl = [math]::Min(6, $base + 1)
            $tId = Use-BuiltinStyle $sty $snsm $info ('heading ' + $lvl) ('Heading' + $lvl) $null $usedIds ($lvl - 1)
            Set-StyleKeepLook $p $nsm $info $snsm $sty $sid $tId $defStyle
            $boxMade++
        }
        if ($boxMade) { $report.Add("Headings: $boxMade box / feature title(s) made real headings (keeping their look)") }
        # headings that repeat the same opening words with numbers (e.g. "NAACLS Entry Level Competencies: 9.0 ...")
        # are labels, not headings
        $hp = @($paras | Where-Object { $s0 = & $pStyleOf $_; $info.ContainsKey($s0) -and (Test-BuiltinHeading $info[$s0].name) -and (Get-ParaText $_ $nsm).Trim() })
        $lead = @{}; foreach ($p in $hp) { $w = ((Get-ParaText $p $nsm).Trim() -split '\s+' | Select-Object -First 3) -join ' '; $lead[$w] = 1 + [int]$lead[$w] }
        $demoted = 0
        foreach ($p in $hp) {
            $t = (Get-ParaText $p $nsm).Trim(); $w = ($t -split '\s+' | Select-Object -First 3) -join ' '
            if ($lead[$w] -lt 3 -or ([regex]::Matches($t, '\d+(\.\d+)?')).Count -lt 2) { continue }
            $next = $null; $seen = $false
            foreach ($q in $paras) { if ($seen -and (Get-ParaText $q $nsm).Trim() -and -not (& $isHeadPara $q)) { $next = $q; break }; if ([object]::ReferenceEquals($q, $p)) { $seen = $true } }
            $bodySid = if ($next) { & $pStyleOf $next } else { $defStyle }
            if ($info.ContainsKey($bodySid) -and (Test-BuiltinHeading $info[$bodySid].name)) { $bodySid = $defStyle }
            Set-StyleKeepLook $p $nsm $info $snsm $sty (& $pStyleOf $p) $bodySid $defStyle
            $demoted++
        }
        if ($demoted) { $report.Add("Headings: $demoted repeated label line(s) (same words and numbers each time) were wrongly marked as headings - made normal text") }
        # the first line is a heading 1 and more heading 1s follow: it is the document's title (e.g. the book title)
        if (-not $hasTitle) {
            $firstP = @($paras | Where-Object { (Get-ParaText $_ $nsm).Trim() })[0]
            if ($firstP) {
                $s1 = & $pStyleOf $firstP
                $h1s = @($paras | Where-Object { $s0 = & $pStyleOf $_; $info.ContainsKey($s0) -and $info[$s0].name -ieq 'heading 1' -and (Get-ParaText $_ $nsm).Trim() })
                # ... and the very next line with text is another heading 1 (no text in between)
                $nextT = $null; $seen1 = $false
                foreach ($q in $paras) { if ($seen1 -and (Get-ParaText $q $nsm).Trim()) { $nextT = $q; break }; if ([object]::ReferenceEquals($q, $firstP)) { $seen1 = $true } }
                $nextIsH1 = $nextT -and $info.ContainsKey((& $pStyleOf $nextT)) -and $info[(& $pStyleOf $nextT)].name -ieq 'heading 1'
                if ($info.ContainsKey($s1) -and $info[$s1].name -ieq 'heading 1' -and $nextIsH1 -and (Get-ParaText $firstP $nsm).Trim().Length -le 150) {
                    $tId = Use-BuiltinStyle $sty $snsm $info 'Title' 'Title' $null $usedIds
                    Set-StyleKeepLook $firstP $nsm $info $snsm $sty $s1 $tId $defStyle
                    $report.Add("Title: '" + (Get-ParaText $firstP $nsm).Trim() + "' (the first line, a heading 1) set to the Title style")
                    # the title lines right under it that came from a title style ("Chapter_Title") are part of the title too
                    $cntT = 0; $seenF = $false
                    foreach ($q in $paras) {
                        if ($seenF) {
                            if (-not (Get-ParaText $q $nsm).Trim()) { continue }
                            if ($cntT -ge 2 -or -not $script:OrigStyleName.ContainsKey($q) -or $script:OrigStyleName[$q] -notmatch '(?i)(title|ttl)' -or -not ($info.ContainsKey((& $pStyleOf $q)) -and $info[(& $pStyleOf $q)].name -ieq 'heading 1')) { break }
                            Set-StyleKeepLook $q $nsm $info $snsm $sty (& $pStyleOf $q) $tId $defStyle
                            $report.Add("Title: '" + (Get-ParaText $q $nsm).Trim() + "' (a title line under it) set to the Title style"); $cntT++
                        }
                        if ([object]::ReferenceEquals($q, $firstP)) { $seenF = $true }
                    }
                }
            }
        }
        $usedIds = @{}; foreach ($p in $paras) { $usedIds[(& $pStyleOf $p)] = $true }

        # ---- 2. title lines at the top
        $isHeading = { param($p) $sid = & $pStyleOf $p; $ol = Get-StyleChainValue $info $sid 'outline'; $pol = WAttr (SSN $p 'w:pPr/w:outlineLvl' $nsm) 'val'; if ($null -ne $pol -and $pol -ne '') { return ([int]$pol -le 8) }; return ($null -ne $ol -and [int]$ol -le 8) }
        $titleParas = @()
        foreach ($p in $paras) {
            $txt = (Get-ParaText $p $nsm).Trim()
            if (-not $txt) { continue }
            if (& $isHeading $p) { break }
            $sid = & $pStyleOf $p
            if ($info.ContainsKey($sid) -and $info[$sid].name -ieq 'Title') { $titleParas += $p; continue }
            if ($txt.Length -le 150 -and $titleParas.Count -lt 3 -and $info.ContainsKey($sid) -and $info[$sid].name -match '(?i)(title|ttl|chapter|chap|_num|ch_?no|\bnum\b)') { $titleParas += $p; continue }
            break
        }
        $titleText = ''
        if ($titleParas.Count -gt 0) {
            $lookFrom = & $pStyleOf $titleParas[-1]
            $titleId = $null
            foreach ($p in $titleParas) {
                $sid = & $pStyleOf $p
                if ($info.ContainsKey($sid) -and $info[$sid].name -ieq 'Title') { continue }
                if (-not $titleId) { $titleId = Use-BuiltinStyle $sty $snsm $info 'Title' 'Title' $lookFrom $usedIds }
                if (-not $refText.ContainsKey($info[$sid].name)) { $refText[$info[$sid].name] = (Get-ParaText $p $nsm).Trim() }
                Set-StyleKeepLook $p $nsm $info $snsm $sty $sid $titleId $defStyle
                $report.Add("Title: '" + (Get-ParaText $p $nsm).Trim() + "' set to the Title style")
            }
            $parts = @()
            foreach ($p in $titleParas) {
                $t = (Get-ParaText $p $nsm).Trim()
                $caps = $p.SelectSingleNode('.//w:rPr/w:caps|.//w:rPr/w:smallCaps', $nsm)
                $sid0 = & $pStyleOf $p
                if (-not $caps -and $info.ContainsKey($sid0)) { $caps = $info[$sid0].node.SelectSingleNode('w:rPr/w:caps|w:rPr/w:smallCaps', $snsm) }
                if ($caps -and (WAttr $caps 'val') -notin @('0', 'false')) { $t = $t.ToUpperInvariant() }
                if ($t -match '^(?i)chapter\s+\d+$') { $t = $t.ToUpperInvariant() }
                $parts += $t
                # stop once the title itself is in (a line that is only "Chapter 6" needs the next line too)
                if ($t -notmatch '^(?i)(chapter|chap\.?|lesson|unit|part|module|section)?\s*[\dIVXLC]+[\.:]?$') { break }
            }
            $titleText = ($parts -join ' ').Trim()
        }

        Write-Host ('    ' + 'Working on the lists (the longest step)...') -ForegroundColor DarkGray
        # ---- 3. lists
        if ($num) {
            $numToAbs = @{}
            foreach ($n in $num.SelectNodes('/w:numbering/w:num', $nnsm)) { $numToAbs[(WAttr $n 'numId')] = (WAttr (SSN $n 'w:abstractNumId' $nnsm) 'val') }
            $absNode = @{}
            foreach ($a in $num.SelectNodes('/w:numbering/w:abstractNum', $nnsm)) { $absNode[(WAttr $a 'abstractNumId')] = $a }
            # effective numbering of every paragraph
            $eff = @{}
            foreach ($p in $paras) {
                $sid = & $pStyleOf $p
                $pn = $p.SelectSingleNode('w:pPr/w:numPr', $nsm)
                $sn = Get-StyleChainValue $info $sid 'numPr'
                $nid = WAttr (SSN $pn 'w:numId' $nsm) 'val'
                $il = WAttr (SSN $pn 'w:ilvl' $nsm) 'val'
                if (-not $nid -and $sn) { $nid = WAttr (SSN $sn 'w:numId' $snsm) 'val' }
                if (-not $il -and $sn -and -not (WAttr (SSN $pn 'w:numId' $nsm) 'val')) { $il = WAttr (SSN $sn 'w:ilvl' $snsm) 'val' }
                if (-not $il) { $il = '0' }
                $styleNid = $null; $styleIl = $null
                if ($sn) { $styleNid = WAttr (SSN $sn 'w:numId' $snsm) 'val'; $styleIl = WAttr (SSN $sn 'w:ilvl' $snsm) 'val'; if (-not $styleIl) { $styleIl = '0' } }
                $eff[$p] = @{ numId = $nid; ilvl = [int]$il; style = $sid; styleNumId = $styleNid; styleIlvl = $styleIl; heading = (& $isHeading $p) }
            }
            # 3a. items switched off by accident (numId 0) or sitting in a copy of the same list - only when they sit
            #     right inside their own list (the list item before them belongs to the main list), so separate lists
            #     that were deliberately restarted are left alone.
            $fixedOff = 0; $merged = 0
            $prevItemOf = @{}; $nextItemOf = @{}; $lastItem = $null
            foreach ($p in $paras) {
                $e = $eff[$p]
                $txt = (Get-ParaText $p $nsm).Trim()
                $listish = ($e.numId -and $numToAbs.ContainsKey($e.numId)) -or ($e.numId -eq '0' -and $e.styleNumId)
                if ($listish -and -not $e.heading) {
                    if ($lastItem) { $prevItemOf[$p] = $lastItem; $nextItemOf[$lastItem] = $p }
                    $lastItem = $p
                } elseif ($e.heading -or $txt) { $lastItem = $null }
            }
            foreach ($p in $paras) {
                $e = $eff[$p]
                if (-not $e.styleNumId -or $e.styleNumId -eq '0' -or $e.heading) { continue }
                if (-not $numToAbs.ContainsKey($e.styleNumId)) { continue }
                $styleAbs = $numToAbs[$e.styleNumId]
                $pn = $p.SelectSingleNode('w:pPr/w:numPr', $nsm)
                if (-not $pn) { continue }
                $prev = $prevItemOf[$p]; $next = $nextItemOf[$p]
                $prevMain = $prev -and $eff[$prev].numId -eq $e.styleNumId
                if (-not $prevMain) { continue }
                if ($e.numId -eq '0') {
                    if (-not (Get-ParaText $p $nsm).Trim()) { continue }
                    $nextSame = $next -and $eff[$next].numId -and $numToAbs.ContainsKey($eff[$next].numId) -and $numToAbs[$eff[$next].numId] -eq $styleAbs
                    if (-not $nextSame) { continue }
                    [void]$pn.ParentNode.RemoveChild($pn); $e.numId = $e.styleNumId; $e.ilvl = [int]$e.styleIlvl; $fixedOff++
                } elseif ($e.numId -ne $e.styleNumId -and $numToAbs.ContainsKey($e.numId) -and $numToAbs[$e.numId] -eq $styleAbs) {
                    $nextMain = $next -and $eff[$next].numId -eq $e.styleNumId
                    if (-not $nextMain) { continue }
                    [void]$pn.ParentNode.RemoveChild($pn); $e.numId = $e.styleNumId; $e.ilvl = [int]$e.styleIlvl; $merged++
                }
            }
            if ($fixedOff) { $report.Add("Lists: $fixedOff list item(s) had their numbering switched off - put back into their list") }
            if ($merged) { $report.Add("Lists: $merged list item(s) were in a separate copy of their list - joined to the main list") }

            $containerOf = {
                param($p)
                $n = $p.ParentNode
                while ($n -and $n.LocalName -ne 'tc' -and $n.LocalName -ne 'txbxContent' -and $n.LocalName -ne 'body') { $n = $n.ParentNode }
                return $n
            }
            if (-not $script:TeamBook) {   # the team's finished outlines keep their own list levels
            # 3a2. a separate list that is only indented further (e.g. "List Bullet 3" under "List Bullet 2") is
            #      really a sublist: it joins the list above it one level deeper. Only done when that deeper level
            #      is free, so it can take over the sublist's own bullet / number look.
            $indentOf = {
                param($p)
                $e = $eff[$p]
                $d = SSN $p 'w:pPr/w:ind' $nsm
                if ($d) { $v = WAttr $d 'left'; if (-not $v) { $v = WAttr $d 'start' }; if ($v) { return [int]$v } }
                if ($e.numId -and $numToAbs.ContainsKey($e.numId) -and $absNode.ContainsKey($numToAbs[$e.numId])) {
                    $lv = $absNode[$numToAbs[$e.numId]].SelectSingleNode('w:lvl[@w:ilvl="' + $e.ilvl + '"]/w:pPr/w:ind', $nnsm)
                    if ($lv) { $v = WAttr $lv 'left'; if (-not $v) { $v = WAttr $lv 'start' }; if ($v) { return [int]$v } }
                }
                $sp = Get-ChainProps $info $snsm $e.style 'pPr'
                if ($sp.ContainsKey('ind')) { $v = WAttr $sp['ind'] 'left'; if (-not $v) { $v = WAttr $sp['ind'] 'start' }; if ($v) { return [int]$v } }
                return 0
            }
            $levelUse = @{}
            foreach ($p in $paras) { $e = $eff[$p]; if ($e.numId -and $e.numId -ne '0' -and $numToAbs.ContainsKey($e.numId)) { $k0 = $numToAbs[$e.numId] + '|' + $e.ilvl; $levelUse[$k0] = 1 + [int]$levelUse[$k0] } }
            # runs of list items in reading order (text or a heading ends a run, empty paragraphs do not)
            $seqs = New-Object System.Collections.Generic.List[object]; $cur = $null
            foreach ($p in $paras) {
                $e = $eff[$p]
                $isItem = $e.numId -and $e.numId -ne '0' -and -not $e.heading -and $numToAbs.ContainsKey($e.numId)
                if ($isItem) {
                    if (-not $cur -or -not [object]::ReferenceEquals((& $containerOf $cur[-1]), (& $containerOf $p))) { $cur = New-Object System.Collections.Generic.List[object]; $seqs.Add($cur) }
                    $cur.Add($p)
                } elseif ($e.heading -or (Get-ParaText $p $nsm).Trim()) { $cur = $null }
            }
            $styleStep = {
                param($sidA, $sidB)
                $na = [string]$info[$sidA].name; $nb = [string]$info[$sidB].name
                $ma = [regex]::Match($na, '^(.*?)\s*(\d*)$'); $mb = [regex]::Match($nb, '^(.*?)\s*(\d*)$')
                if ($ma.Groups[1].Value -ne $mb.Groups[1].Value -or -not $ma.Groups[1].Value) { return $false }
                $da = if ($ma.Groups[2].Value) { [int]$ma.Groups[2].Value } else { 1 }
                $db = if ($mb.Groups[2].Value) { [int]$mb.Groups[2].Value } else { 1 }
                return ($db -gt $da)
            }
            $joined = 0
            foreach ($sq in $seqs) {
                $i = 1
                while ($i -lt $sq.Count) {
                    $par = $sq[$i - 1]; $pe = $eff[$par]
                    $x0 = $sq[$i]; $xe = $eff[$x0]
                    $pa = $numToAbs[$pe.numId]; $xa = $numToAbs[$xe.numId]
                    if ($pa -eq $xa -or $xe.ilvl -gt $pe.ilvl -or $pe.ilvl -ge 8 -or -not $absNode.ContainsKey($pa) -or -not $absNode.ContainsKey($xa)) { $i++; continue }
                    # the run of the other list, all at one level
                    $j = $i; while ($j -lt $sq.Count -and $eff[$sq[$j]].numId -eq $xe.numId -and $eff[$sq[$j]].ilvl -eq $xe.ilvl) { $j++ }
                    $sandwich = ($j -lt $sq.Count) -and ($numToAbs[$eff[$sq[$j]].numId] -eq $pa) -and ($eff[$sq[$j]].ilvl -le $pe.ilvl)
                    $deeper = (& $indentOf $x0) -gt (& $indentOf $par) + 100
                    $named = & $styleStep $pe.style $xe.style
                    if (-not (($sandwich -and $deeper) -or $named)) { $i = $j; continue }
                    $target = $pe.ilvl + 1
                    $parentLvl = $absNode[$pa].SelectSingleNode('w:lvl[@w:ilvl="' + $target + '"]', $nnsm)
                    $childLvl = $absNode[$xa].SelectSingleNode('w:lvl[@w:ilvl="' + $xe.ilvl + '"]', $nnsm)
                    $free = -not $levelUse.ContainsKey($pa + '|' + $target)
                    $ok = $childLvl -and ($free -or $script:Adopted[$pa + '|' + $target] -eq ($xa + '|' + $xe.ilvl))
                    if (-not $ok) { $i = $j; continue }
                    if (-not $parentLvl) {
                        # a one-level list: give it the extra level
                        $parentLvl = New-W $num 'lvl'; Set-WAttr $parentLvl 'ilvl' ([string]$target)
                        $before = @($absNode[$pa].SelectNodes('w:lvl', $nnsm) | Where-Object { [int](WAttr $_ 'ilvl') -lt $target })
                        if ($before.Count) { [void]$absNode[$pa].InsertAfter($parentLvl, $before[-1]) } else { [void]$absNode[$pa].AppendChild($parentLvl) }
                        $mlt = $absNode[$pa].SelectSingleNode('w:multiLevelType', $nnsm)
                        if ($mlt) { Set-WAttr $mlt 'val' 'hybridMultilevel' }
                    }
                    if ($free) {
                        $nl = $childLvl.CloneNode($true)
                        Set-WAttr $nl 'ilvl' ([string]$target)
                        foreach ($x in @($nl.SelectNodes('w:pStyle', $nnsm))) { [void]$nl.RemoveChild($x) }
                        $lt = $nl.SelectSingleNode('w:lvlText', $nnsm)
                        if ($lt) { $v = WAttr $lt 'val'; $own = $xe.ilvl; $v = [regex]::Replace($v, '%(\d)', { param($mm) if ([int]$mm.Groups[1].Value -eq $own + 1) { '%' + ($target + 1) } else { '' } }); Set-WAttr $lt 'val' $v }
                        [void]$absNode[$pa].ReplaceChild($nl, $parentLvl)
                        $levelUse[$pa + '|' + $target] = 1
                        $script:Adopted[$pa + '|' + $target] = $xa + '|' + $xe.ilvl
                    }
                    for ($k = $i; $k -lt $j; $k++) {
                        $p = $sq[$k]; $e = $eff[$p]
                        $pPr = $p.SelectSingleNode('w:pPr', $nsm); if (-not $pPr) { $pPr = New-W $doc 'pPr'; [void]$p.PrependChild($pPr) }
                        $pn = $pPr.SelectSingleNode('w:numPr', $nsm)
                        if (-not $pn) { $pn = New-W $doc 'numPr'; [void]$pPr.AppendChild($pn); Sort-Kids $pPr $PPR_ORDER }
                        foreach ($x in @($pn.ChildNodes)) { [void]$pn.RemoveChild($x) }
                        $il = New-W $doc 'ilvl'; Set-WAttr $il 'val' ([string]$target); [void]$pn.AppendChild($il)
                        $ni = New-W $doc 'numId'; Set-WAttr $ni 'val' $pe.numId; [void]$pn.AppendChild($ni)
                        $e.numId = $pe.numId; $e.ilvl = $target
                        $joined++
                    }
                    $i = $j
                }
            }
            if ($joined) { $report.Add("Lists: $joined item(s) of a separate, further-indented list made a real sublist of the list above them") }
            }

            # 3a3. a paragraph that sits in a list only on a HIDDEN level (number format "none", no text) shows no number or bullet at all:
            #      it is not a list item. Taking it out lets the real list below it start at level 1 (the look is put back by the look check).
            $hiddenOut = 0
            foreach ($p in $(if (@('LOUT', 'LOUT2', 'LPLN') -contains $script:Format) { $paras } else { @() })) {
                $e = $eff[$p]
                if (-not $e.numId -or $e.numId -eq '0' -or $e.heading -or -not $numToAbs.ContainsKey($e.numId) -or -not $absNode.ContainsKey($numToAbs[$e.numId])) { continue }
                $lvN = $absNode[$numToAbs[$e.numId]].SelectSingleNode('w:lvl[@w:ilvl="' + $e.ilvl + '"]', $nnsm)
                if (-not $lvN) { continue }
                $fmt = WAttr (SSN $lvN 'w:numFmt' $nnsm) 'val'; $ltx = WAttr (SSN $lvN 'w:lvlText' $nnsm) 'val'
                if ($fmt -ne 'none' -or ([regex]::Replace([string]$ltx, '%\d', '')).Trim().Length -gt 0) { continue }
                $pPr = $p.SelectSingleNode('w:pPr', $nsm); if (-not $pPr) { continue }
                $pn = $pPr.SelectSingleNode('w:numPr', $nsm)
                if ($pn) { [void]$pPr.RemoveChild($pn) }
                if (Get-StyleChainValue $info $e.style 'numPr') {
                    $pn = New-W $doc 'numPr'; $ni = New-W $doc 'numId'; Set-WAttr $ni 'val' '0'; [void]$pn.AppendChild($ni); [void]$pPr.AppendChild($pn); Sort-Kids $pPr $PPR_ORDER
                }
                $eff[$p].numId = $null; $eff[$p].ilvl = 0; $hiddenOut++
            }
            if ($hiddenOut) { $report.Add("Lists: $hiddenOut line(s) on a hidden list level (no number or bullet shown) taken out of the list") }
            # (team books skip 3a2 above, so the indent reader 3b needs is made here)
            if (-not $indentOf) {
            $indentOf = {
                param($p)
                $e = $eff[$p]
                $d = SSN $p 'w:pPr/w:ind' $nsm
                if ($d) { $v = WAttr $d 'left'; if (-not $v) { $v = WAttr $d 'start' }; if ($v) { return [int]$v } }
                if ($e.numId -and $numToAbs.ContainsKey($e.numId) -and $absNode.ContainsKey($numToAbs[$e.numId])) {
                    $lv = $absNode[$numToAbs[$e.numId]].SelectSingleNode('w:lvl[@w:ilvl="' + $e.ilvl + '"]/w:pPr/w:ind', $nnsm)
                    if ($lv) { $v = WAttr $lv 'left'; if (-not $v) { $v = WAttr $lv 'start' }; if ($v) { return [int]$v } }
                }
                $sp = Get-ChainProps $info $snsm $e.style 'pPr'
                if ($sp.ContainsKey('ind')) { $v = WAttr $sp['ind'] 'left'; if (-not $v) { $v = WAttr $sp['ind'] 'start' }; if ($v) { return [int]$v } }
                return 0
            }
            }
            if ($true) {   # the team's finished outlines keep their own list levels - except a list that starts deeper than level 1 (its first levels are hidden)
            # 3b. list levels: inside every heading section, the outermost list level becomes level 1,
            #     its sublist level 2, and so on, with no gaps. The look of every item stays the same:
            #     the level definitions move together with the items.
            $absUsedByHeading = @{}
            foreach ($p in $paras) { $e = $eff[$p]; if ($e.heading -and $e.numId -and $numToAbs.ContainsKey($e.numId)) { $absUsedByHeading[$numToAbs[$e.numId]] = $true } }
            foreach ($sid in $info.Keys) {
                $ol = Get-StyleChainValue $info $sid 'outline'; $sn = $info[$sid].numPr
                if ($null -ne $ol -and $sn) { $nid = WAttr (SSN $sn 'w:numId' $snsm) 'val'; if ($nid -and $numToAbs.ContainsKey($nid)) { $absUsedByHeading[$numToAbs[$nid]] = $true } }
            }
            # runs of list items (empty paragraphs do not break a run; text, headings and table cells do)
            $groups = New-Object System.Collections.Generic.List[object]
            $cur = $null; $section = 0
            foreach ($p in $paras) {
                $e = $eff[$p]
                $isItem = $e.numId -and $e.numId -ne '0' -and -not $e.heading -and $numToAbs.ContainsKey($e.numId)
                $cont = & $containerOf $p
                if ($e.heading) { $section++; $cur = $null; continue }
                if ($isItem) {
                    if (-not $cur -or -not [object]::ReferenceEquals($cur.cont, $cont)) {
                        $cur = @{ cont = $cont; section = $section; items = (New-Object System.Collections.Generic.List[object]); abs = @{} }
                        $groups.Add($cur)
                    }
                    $cur.items.Add($p); $cur.abs[$numToAbs[$e.numId]] = $true
                } elseif ((Get-ParaText $p $nsm).Trim()) { $cur = $null }
            }
            # runs in the same section that use the same list belong together (text between items of one list)
            $merged = New-Object System.Collections.Generic.List[object]
            foreach ($g in $groups) {
                $homeGrp = $null
                foreach ($m in $merged) {
                    if ($m.section -ne $g.section -or -not [object]::ReferenceEquals($m.cont, $g.cont)) { continue }
                    foreach ($a0 in $g.abs.Keys) { if ($m.abs.ContainsKey($a0)) { $homeGrp = $m; break } }
                    if ($homeGrp) { break }
                }
                if ($homeGrp) { foreach ($it in $g.items) { $homeGrp.items.Add($it) }; foreach ($a0 in $g.abs.Keys) { $homeGrp.abs[$a0] = $true } }
                else {
                    $li = New-Object System.Collections.Generic.List[object]; foreach ($it in $g.items) { $li.Add($it) }
                    $merged.Add(@{ cont = $g.cont; section = $g.section; items = $li; abs = $g.abs.Clone() })
                }
            }
            # wanted level for every item, and the level map each list needs
            $mapsOfAbs = @{}    # abstract -> @{ key -> map }
            $itemMapKey = @{}   # paragraph -> map key for its abstract
            foreach ($m in $merged) {
                # Each list gets its own levels 1, 2, 3 ... A list that starts right under an item of another list,
                # one level deeper than that item, is a sublist of it and continues below that item's level.
                $order = New-Object System.Collections.Generic.List[string]; $parentOf = @{}
                for ($i = 0; $i -lt $m.items.Count; $i++) {
                    $ab = $numToAbs[$eff[$m.items[$i]].numId]
                    if ($order.Contains($ab)) { continue }
                    $order.Add($ab)
                    if ($i -gt 0) {
                        $pp = $m.items[$i - 1]; $pab = $numToAbs[$eff[$pp].numId]
                        if ($pab -ne $ab -and ($eff[$m.items[$i]].ilvl -gt $eff[$pp].ilvl -or (& $indentOf $m.items[$i]) -gt (& $indentOf $pp) + 100)) { $parentOf[$ab] = @($pab, $eff[$pp].ilvl) }
                    }
                }
                $mapOf = @{}
                foreach ($ab in $order) {
                    $lv = @($m.items | Where-Object { $numToAbs[$eff[$_].numId] -eq $ab } | ForEach-Object { $eff[$_].ilvl } | Sort-Object -Unique)
                    $base = 0
                    if ($parentOf.ContainsKey($ab) -and $mapOf.ContainsKey($parentOf[$ab][0])) { $pm = $mapOf[$parentOf[$ab][0]]; if ($pm.ContainsKey($parentOf[$ab][1])) { $base = $pm[$parentOf[$ab][1]] + 1 } }
                    $mm2 = @{}; for ($i = 0; $i -lt $lv.Count; $i++) { $mm2[[int]$lv[$i]] = [math]::Min(8, $base + $i) }
                    # team books keep their own levels, except a list that starts deeper than level 1 (its first levels are hidden): that one starts at level 1
                    if ($script:TeamBook -and -not (($script:Format -eq 'LOUT' -or $script:Format -eq 'LOUT2') -and $lv.Count -gt 0 -and [int]$lv[0] -ge 1 -and -not $parentOf.ContainsKey($ab))) { $mm2 = @{}; foreach ($lx in $lv) { $mm2[[int]$lx] = [int]$lx } }
                    $mapOf[$ab] = $mm2
                }
                foreach ($a0 in $m.abs.Keys) {
                    $mine = @{}
                    foreach ($p in $m.items) { if ($numToAbs[$eff[$p].numId] -eq $a0) { $mine[$eff[$p].ilvl] = $mapOf[$a0][$eff[$p].ilvl] } }
                    $key = (($mine.Keys | Sort-Object | ForEach-Object { "$_>$($mine[$_])" }) -join ',')
                    if (-not $mapsOfAbs.ContainsKey($a0)) { $mapsOfAbs[$a0] = @{} }
                    $mapsOfAbs[$a0][$key] = $mine
                    foreach ($p in $m.items) { if ($numToAbs[$eff[$p].numId] -eq $a0) { $itemMapKey[$p] = $key } }
                }
            }
            $isIdentity = { param($mp) foreach ($k in $mp.Keys) { if ($k -ne $mp[$k]) { return $false } }; return $true }
            $mapLevel = {
                param($mp, [int]$old)
                if ($mp.ContainsKey($old)) { return [int]$mp[$old] }
                $maxOld = ($mp.Keys | Measure-Object -Maximum).Maximum; $maxNew = ($mp.Values | Measure-Object -Maximum).Maximum
                if ($old -gt $maxOld) { return [int][math]::Min(8, $old - $maxOld + $maxNew) }
                $minOld = ($mp.Keys | Measure-Object -Minimum).Minimum
                if ($old -lt $minOld) { return -1 }
                # a level between two used levels: take the next used one below it
                $below = @($mp.Keys | Where-Object { $_ -lt $old } | Sort-Object -Descending)[0]
                return [int]$mp[$below]
            }
            $remapAbs = {
                param($an, $mp, [bool]$stripLinks)
                $lvls = @($an.SelectNodes('w:lvl', $nnsm))
                $byL = @{}; foreach ($l in $lvls) { $byL[[int](WAttr $l 'ilvl')] = $l }
                $inv = @{}; foreach ($k in $mp.Keys) { $inv[[int]$mp[$k]] = [int]$k }
                $maxOld = ($mp.Keys | Measure-Object -Maximum).Maximum; $maxNew = ($mp.Values | Measure-Object -Maximum).Maximum
                foreach ($l in $lvls) { [void]$an.RemoveChild($l) }
                for ($k = 0; $k -le 8; $k++) {
                    $old = if ($inv.ContainsKey($k)) { $inv[$k] } else { [math]::Min(8, $maxOld + $k - $maxNew) }
                    $src = $byL[[int]$old]; if (-not $src) { $src = $lvls[-1] }
                    $nl = $src.CloneNode($true)
                    Set-WAttr $nl 'ilvl' ([string]$k)
                    if ($stripLinks) { foreach ($x in @($nl.SelectNodes('w:pStyle', $nnsm))) { [void]$nl.RemoveChild($x) } }
                    $lt = $nl.SelectSingleNode('w:lvlText', $nnsm)
                    if ($lt) {
                        $v = WAttr $lt 'val'
                        $v = [regex]::Replace($v, '%(\d)', { param($mm) $n2 = & $mapLevel $mp ([int]$mm.Groups[1].Value - 1); if ($n2 -ge 0) { '%' + ($n2 + 1) } else { '' } })
                        Set-WAttr $lt 'val' $v
                    }
                    [void]$an.AppendChild($nl)
                }
            }
            $remapOverrides = {
                param($n, $mp)
                foreach ($ov in @($n.SelectNodes('w:lvlOverride', $nnsm))) {
                    $nl = & $mapLevel $mp ([int](WAttr $ov 'ilvl'))
                    if ($nl -lt 0) { [void]$n.RemoveChild($ov) } else { Set-WAttr $ov 'ilvl' ([string]$nl); $il2 = $ov.SelectSingleNode('w:lvl', $nnsm); if ($il2) { Set-WAttr $il2 'ilvl' ([string]$nl) } }
                }
            }
            $nextAbs = 1 + (@($absNode.Keys | ForEach-Object { [int]$_ }) + 0 | Measure-Object -Maximum).Maximum
            $nextNum = 1 + (@($numToAbs.Keys | ForEach-Object { [int]$_ }) + 0 | Measure-Object -Maximum).Maximum
            $variant = @{}   # "numId|key" -> new numId
            $levelFixes = 0
            $origIlvl = @{}; foreach ($p in $paras) { $origIlvl[$p] = $eff[$p].ilvl }
            $countOfKey = @{}; foreach ($p in $itemMapKey.Keys) { $k0 = $numToAbs[$eff[$p].numId] + '#' + $itemMapKey[$p]; $countOfKey[$k0] = 1 + [int]$countOfKey[$k0] }
            # two level maps can be used together when they agree wherever they overlap and keep the order
            $mergeMaps = {
                param($m1, $m2)
                $u = @{}; foreach ($k in $m1.Keys) { $u[$k] = $m1[$k] }
                foreach ($k in $m2.Keys) { if ($u.ContainsKey($k) -and $u[$k] -ne $m2[$k]) { return $null }; $u[$k] = $m2[$k] }
                $ks = @($u.Keys | Sort-Object); for ($i = 1; $i -lt $ks.Count; $i++) { if ($u[$ks[$i]] -le $u[$ks[$i - 1]]) { return $null } }
                return $u
            }
            foreach ($a in @($mapsOfAbs.Keys | Sort-Object { [int]$_ })) {
                if (-not $absNode.ContainsKey($a)) { continue }
                $an = $absNode[$a]
                if ($an.SelectNodes('w:lvl', $nnsm).Count -eq 0) { continue }   # list defined by a list style elsewhere
                $keys = @($mapsOfAbs[$a].Keys | Sort-Object { - [int]$countOfKey[$a + '#' + $_] }, { [string]$_ })
                $clusters = New-Object System.Collections.Generic.List[object]
                foreach ($k in $keys) {
                    $done = $false
                    foreach ($c in $clusters) { $u = & $mergeMaps $c.map $mapsOfAbs[$a][$k]; if ($u) { $c.map = $u; $c.keys += $k; $done = $true; break } }
                    if (-not $done) { $clusters.Add(@{ map = $mapsOfAbs[$a][$k].Clone(); keys = @($k) }) }
                }
                if (@($clusters | Where-Object { -not (& $isIdentity $_.map) }).Count -eq 0) { continue }
                $orig = $an.CloneNode($true)
                $inPlace = $false
                $main = $clusters[0]
                if (-not (& $isIdentity $main.map) -and -not $absUsedByHeading.ContainsKey($a)) {
                    # the way most of this list is used: change the list itself
                    $inPlace = $true
                    $mp = $main.map
                    & $remapAbs $an $mp $false
                    foreach ($n in $num.SelectNodes('/w:numbering/w:num', $nnsm)) { if ((WAttr (SSN $n 'w:abstractNumId' $nnsm) 'val') -eq $a) { & $remapOverrides $n $mp } }
                    foreach ($sid in $info.Keys) {
                        $sn = $info[$sid].numPr; if (-not $sn) { continue }
                        $nid = WAttr (SSN $sn 'w:numId' $snsm) 'val'
                        if (-not $nid -or -not $numToAbs.ContainsKey($nid) -or $numToAbs[$nid] -ne $a) { continue }
                        $il = $sn.SelectSingleNode('w:ilvl', $snsm)
                        $old = if ($il) { [int](WAttr $il 'val') } else { 0 }
                        $nw = & $mapLevel $mp $old; if ($nw -lt 0) { $nw = 0 }
                        if (-not $il) { $il = New-W $sty 'ilvl'; [void]$sn.PrependChild($il) }
                        Set-WAttr $il 'val' ([string]$nw)
                    }
                    foreach ($p in $paras) {
                        $e = $eff[$p]
                        if (-not $e.numId -or -not $numToAbs.ContainsKey($e.numId) -or $numToAbs[$e.numId] -ne $a) { continue }
                        $nw = & $mapLevel $mp $e.ilvl; if ($nw -lt 0) { $nw = 0 }
                        if ($nw -ne $e.ilvl -and $itemMapKey.ContainsKey($p) -and ($main.keys -contains $itemMapKey[$p])) { $levelFixes++ }
                        $e.ilvl = $nw
                        $il = $p.SelectSingleNode('w:pPr/w:numPr/w:ilvl', $nsm)
                        if ($il) { Set-WAttr $il 'val' ([string]$nw) }
                    }
                }
                # every other way this list is used gets its own copy of the list, with its own levels
                for ($ci = 0; $ci -lt $clusters.Count; $ci++) {
                    $c = $clusters[$ci]
                    if ($inPlace -and $ci -eq 0) { continue }
                    if ((& $isIdentity $c.map) -and -not $inPlace) { continue }
                    foreach ($p in $paras) {
                        if (-not $itemMapKey.ContainsKey($p) -or ($c.keys -notcontains $itemMapKey[$p])) { continue }
                        $e = $eff[$p]
                        if ($numToAbs[$e.numId] -ne $a) { continue }
                        $vk = $e.numId + '|' + $a + '|' + $ci
                        if (-not $variant.ContainsKey($vk)) {
                            $na = $orig.CloneNode($true)
                            Set-WAttr $na 'abstractNumId' ([string]$nextAbs)
                            foreach ($x in @($na.SelectNodes('w:styleLink|w:numStyleLink', $nnsm))) { [void]$na.RemoveChild($x) }
                            $nsid = $na.SelectSingleNode('w:nsid', $nnsm); if ($nsid) { Set-WAttr $nsid 'val' ('{0:X8}' -f (Get-Random -Minimum 268435456 -Maximum 2147483647)) }
                            if (-not (& $isIdentity $c.map)) { & $remapAbs $na $c.map $true } else { foreach ($l in $na.SelectNodes('w:lvl', $nnsm)) { foreach ($x in @($l.SelectNodes('w:pStyle', $nnsm))) { [void]$l.RemoveChild($x) } } }
                            $firstNum = $num.SelectSingleNode('/w:numbering/w:num', $nnsm)
                            if ($firstNum) { [void]$num.DocumentElement.InsertBefore($na, $firstNum) } else { [void]$num.DocumentElement.AppendChild($na) }
                            $origNum = $num.SelectSingleNode('/w:numbering/w:num[@w:numId="' + $e.numId + '"]', $nnsm)
                            $nn = $origNum.CloneNode($true)
                            Set-WAttr $nn 'numId' ([string]$nextNum)
                            Set-WAttr $nn.SelectSingleNode('w:abstractNumId', $nnsm) 'val' ([string]$nextAbs)
                            foreach ($x in @($nn.Attributes | Where-Object { $_.LocalName -eq 'durableId' })) { [void]$nn.Attributes.Remove($x) }
                            if ($inPlace) {
                                # the overrides were already moved with the main list: move them back first
                                $inv = @{}; foreach ($k in $main.map.Keys) { $inv[[int]$main.map[$k]] = [int]$k }
                                foreach ($ov in @($nn.SelectNodes('w:lvlOverride', $nnsm))) { $o = [int](WAttr $ov 'ilvl'); if ($inv.ContainsKey($o)) { Set-WAttr $ov 'ilvl' ([string]$inv[$o]); $l2 = $ov.SelectSingleNode('w:lvl', $nnsm); if ($l2) { Set-WAttr $l2 'ilvl' ([string]$inv[$o]) } } }
                            }
                            if (-not (& $isIdentity $c.map)) { & $remapOverrides $nn $c.map }
                            $cleanup = $num.SelectSingleNode('/w:numbering/w:numIdMacAtCleanup', $nnsm)
                            if ($cleanup) { [void]$num.DocumentElement.InsertBefore($nn, $cleanup) } else { [void]$num.DocumentElement.AppendChild($nn) }
                            $absNode[[string]$nextAbs] = $na; $numToAbs[[string]$nextNum] = [string]$nextAbs
                            $variant[$vk] = [string]$nextNum
                            $nextAbs++; $nextNum++
                        }
                        $o = $origIlvl[$p]
                        $nw = if ($c.map.ContainsKey($o)) { [int]$c.map[$o] } else { $o }
                        $pPr = $p.SelectSingleNode('w:pPr', $nsm)
                        if (-not $pPr) { $pPr = New-W $doc 'pPr'; [void]$p.PrependChild($pPr) }
                        $pn = $pPr.SelectSingleNode('w:numPr', $nsm)
                        if (-not $pn) { $pn = New-W $doc 'numPr'; [void]$pPr.AppendChild($pn); Sort-Kids $pPr $PPR_ORDER }
                        foreach ($x in @($pn.ChildNodes)) { [void]$pn.RemoveChild($x) }
                        $il = New-W $doc 'ilvl'; Set-WAttr $il 'val' ([string]$nw); [void]$pn.AppendChild($il)
                        $ni = New-W $doc 'numId'; Set-WAttr $ni 'val' $variant[$vk]; [void]$pn.AppendChild($ni)
                        if ($nw -ne $o) { $levelFixes++ }
                        $e.numId = $variant[$vk]; $e.ilvl = $nw
                    }
                }
            }
            if ($levelFixes) { $report.Add("Lists: $levelFixes list item(s) moved to the right list level (first level after each heading = level 1, each sublist one level deeper, no gaps)") }
            }

            # 3c. numbers typed by hand -> real numbering
            $usedLv = @{}
            foreach ($p in $paras) { $e = $eff[$p]; if ($e.numId -and $e.numId -ne '0' -and -not $e.heading -and $numToAbs.ContainsKey($e.numId)) { $usedLv[$numToAbs[$e.numId]] = $true } }
            foreach ($a in @($usedLv.Keys)) {
                if (-not $absNode.ContainsKey($a)) { continue }
                $an = $absNode[$a]
                for ($k = 0; $k -le 8; $k++) {
                    $lv = $an.SelectSingleNode('w:lvl[@w:ilvl="' + $k + '"]', $nnsm)
                    if (-not $lv) { continue }
                    $fmt = WAttr (SSN $lv 'w:numFmt' $nnsm) 'val'
                    $ltxt = WAttr (SSN $lv 'w:lvlText' $nnsm) 'val'
                    if ($fmt -ne 'none' -and $ltxt -match '%') { continue }
                    $items = @($paras | Where-Object { $e = $eff[$_]; $e.numId -and $numToAbs.ContainsKey($e.numId) -and $numToAbs[$e.numId] -eq $a -and $e.ilvl -eq $k })
                    if ($items.Count -lt 2) { continue }
                    $typed = @($items | ForEach-Object { Get-TypedNumber (Get-ParaText $_ $nsm) })
                    $kinds = @($typed | Where-Object { $_ } | ForEach-Object { $_.kind } | Group-Object | Sort-Object Count -Descending)
                    if ($kinds.Count -eq 0) { continue }
                    $kind = $kinds[0].Name
                    $hits = $kinds[0].Count
                    if ($hits -lt [math]::Ceiling($items.Count * 0.8)) { continue }
                    $nf = $lv.SelectSingleNode('w:numFmt', $nnsm); if (-not $nf) { $nf = New-W $num 'numFmt'; [void]$lv.AppendChild($nf) }
                    Set-WAttr $nf 'val' $kind
                    $lt = $lv.SelectSingleNode('w:lvlText', $nnsm); if (-not $lt) { $lt = New-W $num 'lvlText'; [void]$lv.AppendChild($lt) }
                    Set-WAttr $lt 'val' ('%' + ($k + 1) + '.')
                    $st = $lv.SelectSingleNode('w:start', $nnsm); if (-not $st) { $st = New-W $num 'start'; [void]$lv.PrependChild($st) }
                    Set-WAttr $st 'val' '1'
                    $sfx = $lv.SelectSingleNode('w:suff', $nnsm); if (-not $sfx) { $sfx = New-W $num 'suff'; [void]$lv.InsertBefore($sfx, $lv.SelectSingleNode('w:lvlText', $nnsm)) }
                    Set-WAttr $sfx 'val' 'space'
                    # remove the typed numbers; where the typed numbers start again from 1 (a new section),
                    # the real numbering starts again from 1 there too
                    $expect = 0; $odd = @(); $restartAt = @{}
                    for ($i = 0; $i -lt $items.Count; $i++) {
                        $expect++
                        $tn = $typed[$i]
                        if ($tn -and $tn.kind -eq $kind) {
                            if ($tn.value -eq 1 -and $expect -ne 1) { $restartAt[$items[$i]] = $true; $expect = 1 }
                            if ($tn.value -ne $expect) { $odd += ("'" + (Get-ParaText $items[$i] $nsm).Trim() + "' was typed as " + (Format-Number $kind $tn.value) + ", Word now numbers it " + (Format-Number $kind $expect)) }
                            $script:TypedRemoved[$items[$i]] = (Get-ParaText $items[$i] $nsm).Substring(0, $tn.length)
                            Remove-LeadingChars $items[$i] $nsm $tn.length
                        } else { $odd += ("'" + (Get-ParaText $items[$i] $nsm).Trim() + "' had no typed number, Word now numbers it " + (Format-Number $kind $expect)) }
                    }
                    if ($restartAt.Count -gt 0) {
                        $nextNum2 = 1 + (@($num.SelectNodes('/w:numbering/w:num', $nnsm) | ForEach-Object { [int](WAttr $_ 'numId') }) + 0 | Measure-Object -Maximum).Maximum
                        $segNum = $null
                        foreach ($p in $paras) {
                            $e = $eff[$p]
                            if (-not $e.numId -or -not $numToAbs.ContainsKey($e.numId) -or $numToAbs[$e.numId] -ne $a) { continue }
                            if ($restartAt.ContainsKey($p)) {
                                $src = $num.SelectSingleNode('/w:numbering/w:num[@w:numId="' + $e.numId + '"]', $nnsm)
                                $nn = $src.CloneNode($true)
                                Set-WAttr $nn 'numId' ([string]$nextNum2)
                                foreach ($x in @($nn.Attributes | Where-Object { $_.LocalName -eq 'durableId' })) { [void]$nn.Attributes.Remove($x) }
                                foreach ($ov in @($nn.SelectNodes('w:lvlOverride[@w:ilvl="' + $k + '"]', $nnsm))) { [void]$nn.RemoveChild($ov) }
                                $ov = New-W $num 'lvlOverride'; Set-WAttr $ov 'ilvl' ([string]$k)
                                $so = New-W $num 'startOverride'; Set-WAttr $so 'val' '1'; [void]$ov.AppendChild($so); [void]$nn.AppendChild($ov)
                                $cleanup = $num.SelectSingleNode('/w:numbering/w:numIdMacAtCleanup', $nnsm)
                                if ($cleanup) { [void]$num.DocumentElement.InsertBefore($nn, $cleanup) } else { [void]$num.DocumentElement.AppendChild($nn) }
                                $numToAbs[[string]$nextNum2] = $a
                                $segNum = [string]$nextNum2; $nextNum2++
                            }
                            if ($segNum) {
                                $pPr = $p.SelectSingleNode('w:pPr', $nsm); if (-not $pPr) { $pPr = New-W $doc 'pPr'; [void]$p.PrependChild($pPr) }
                                $pn = $pPr.SelectSingleNode('w:numPr', $nsm)
                                if (-not $pn) { $pn = New-W $doc 'numPr'; [void]$pPr.AppendChild($pn); Sort-Kids $pPr $PPR_ORDER }
                                foreach ($x in @($pn.ChildNodes)) { [void]$pn.RemoveChild($x) }
                                $il = New-W $doc 'ilvl'; Set-WAttr $il 'val' ([string]$e.ilvl); [void]$pn.AppendChild($il)
                                $ni = New-W $doc 'numId'; Set-WAttr $ni 'val' $segNum; [void]$pn.AppendChild($ni)
                                $e.numId = $segNum
                            }
                        }
                        $report.Add("Lists: the typed numbers started again from " + (Format-Number $kind 1) + " in " + $restartAt.Count + " place(s) - the real numbering starts again there too")
                    }
                    $report.Add("Lists: $hits typed numbers (" + (Format-Number $kind 1) + ", " + (Format-Number $kind 2) + ", ...) at list level " + ($k + 1) + " replaced by real list numbering")
                    foreach ($o in $odd) { $report.Add('CHECK: ' + $o) }
                }
            }
        }


        Write-Host ('    ' + 'Turning typed outlines (I. / A. / 1. / a. / i.) into real multilevel lists...') -ForegroundColor DarkGray
        # ---- 3c2. typed outlines: lines that start with a typed I. / A. / 1. / a. / i. / (a) / (i) and sit one under the other
        #      become ONE real multilevel list: the first kind of marker after a heading is list level 1, the kind that
        #      comes under it level 2, and so on (Roman -> A -> 1 -> a -> i -> (a) -> (i)). The numbers shown stay the same.
        $markOf = {
            param($t)
            $r = New-Object System.Collections.Generic.List[object]
            $m = [regex]::Match($t, '^\s*\(([a-z]{1,4}|\d{1,3})\)\s*(?=\S)')
            if ($m.Success) {
                $g = $m.Groups[1].Value
                if ($g -cmatch '^[ivxlc]+$') { $r.Add(@{ kind = 'pLowerRoman'; value = (ConvertFrom-Roman $g); len = $m.Length }) }
                if ($g -cmatch '^[a-z]$') { $r.Add(@{ kind = 'pLowerLetter'; value = ([int][char]$g - 96); len = $m.Length }) }
                return $r
            }
            $m = [regex]::Match($t, '^\s*(\d{1,3})[\.\)](?:\s+|(?=[^\d\s]))(?=\S)')
            if ($m.Success) { $r.Add(@{ kind = 'decimal'; value = [int]$m.Groups[1].Value; len = $m.Length }); return $r }
            $m = [regex]::Match($t, '^\s*([IVXLC]+|[A-Z])[\.\)](?:\s+|(?=[A-Za-z]))(?![A-Z][\.\)])(?=\S)')
            if ($m.Success) {
                $g = $m.Groups[1].Value
                if ($g.Length -eq 1 -or $g -cmatch '^[IVXLC]+$') { if ($g -cmatch '^[IVXLC]+$') { $r.Add(@{ kind = 'upperRoman'; value = (ConvertFrom-Roman $g); len = $m.Length }) } }
                if ($g.Length -eq 1) { $r.Add(@{ kind = 'upperLetter'; value = ([int][char]$g - 64); len = $m.Length }) }
                return $r
            }
            $m = [regex]::Match($t, '^\s*([ivxlc]+|[a-z])[\.\)](?:\s+|(?=[A-Za-z]))(?![a-z][\.\)])(?=\S)')
            if ($m.Success) {
                $g = $m.Groups[1].Value
                if ($g -cmatch '^[ivxlc]+$') { $r.Add(@{ kind = 'lowerRoman'; value = (ConvertFrom-Roman $g); len = $m.Length }) }
                if ($g.Length -eq 1) { $r.Add(@{ kind = 'lowerLetter'; value = ([int][char]$g - 96); len = $m.Length }) }
                return $r
            }
            return $r
        }
        $outGroups = New-Object System.Collections.Generic.List[object]; $curG = $null
        $prevItem = $false
        foreach ($p in $paras) {
            if (-not $p.ParentNode) { continue }
            if (& $inBox $p) { continue }
            $t = Get-ParaText $p $nsm
            if (& $isHeadPara $p) { if ($t.Trim()) { $curG = $null; $prevItem = $false }; continue }
            if (-not $t.Trim()) { continue }
            if (& $isListPara $p) {
                # a numbered item that Word numbers by itself (for example "1." "2.") right after a typed outline line belongs to that outline:
                # it is read by the number the reader sees, and put on the right level together with the typed lines around it
                $lbl = ([string]$labelsBefore[$p]).Trim()
                if ($prevItem -and $null -ne $curG -and $lbl) {
                    $mkr = @(& $markOf ($lbl + 'X'))
                    if ($mkr.Count -gt 0) { $curG.total++; $curG.items.Add(@{ p = $p; cands = $mkr; real = $true }); continue }
                }
                $prevItem = $false; continue
            }
            $mk = @(& $markOf $t)
            if ($null -eq $curG) { $curG = @{ items = (New-Object System.Collections.Generic.List[object]); total = 0 }; $outGroups.Add($curG) }
            $curG.total++
            if ($mk.Count -gt 0) { $curG.items.Add(@{ p = $p; cands = $mk }); $prevItem = $true } else { $prevItem = $false }
        }
        $nOutline = 0; $script:RenumNotes = @()
        foreach ($g in $outGroups) {
            if ($g.items.Count -lt 4 -or $g.items.Count -lt [math]::Ceiling($g.total * 0.5)) { continue }
            # work out the level of every marker line: a marker that carries on a level (next number / letter) stays on it;
            # a new kind of marker starting at 1/A/i goes one level deeper; a kind seen before starts again at its level
            $stack = New-Object System.Collections.Generic.List[object]; $levelKind = @{}; $ok = $true
            # "i." / "v." / "x." ... can be a letter (after h. / u. / w.) or a Roman number (the first item one level deeper).
            # The styles of the lines that can only be Roman (ii., iii.) or only letters (a., b.) and the next line decide.
            $romanSty = @{}; $letterSty = @{}
            foreach ($it in $g.items) {
                $ks = @($it.cands | ForEach-Object { $_.kind })
                $sty0 = [string](& $pStyleOf $it.p)
                if ($ks.Count -eq 1 -and $ks[0] -match 'Roman$') { $romanSty[$ks[0] + '|' + $sty0] = 1 + [int]$romanSty[$ks[0] + '|' + $sty0] }
                if ($ks.Count -eq 1 -and $ks[0] -match 'Letter$') { $letterSty[$ks[0] + '|' + $sty0] = 1 + [int]$letterSty[$ks[0] + '|' + $sty0] }
            }
            for ($ii = 0; $ii -lt $g.items.Count; $ii++) {
                $it = $g.items[$ii]
                $romC = @($it.cands | Where-Object { $_.kind -match 'Roman$' }) | Select-Object -First 1
                $letC = @($it.cands | Where-Object { $_.kind -match 'Letter$' }) | Select-Object -First 1
                if (-not $romC -or -not $letC) { continue }
                $nx = if ($ii + 1 -lt $g.items.Count) { $g.items[$ii + 1] } else { $null }
                $nxRoman = $nx -and @($nx.cands | Where-Object { $_.kind -eq $romC.kind -and $_.value -eq $romC.value + 1 }).Count -gt 0
                $nxLetter = $nx -and @($nx.cands | Where-Object { $_.kind -eq $letC.kind -and $_.value -eq $letC.value + 1 }).Count -gt 0
                $sty0 = [string](& $pStyleOf $it.p)
                # the style is mostly used for Roman lines, or mostly for letter lines (at least twice as often)
                $nR = [int]$romanSty[$romC.kind + '|' + $sty0]; $nL = [int]$letterSty[$letC.kind + '|' + $sty0]
                $styRoman = $nR -ge 2 -and $nR -ge 2 * $nL
                $styLetter = $nL -ge 2 -and $nL -ge 2 * $nR
                # a hint only: it is used below when both readings carry on the list
                $it.hint = $null
                if ($nxRoman -and -not $nxLetter) { $it.hint = 'roman' } elseif ($styRoman) { $it.hint = 'roman' } elseif ($nxLetter -and -not $nxRoman) { $it.hint = 'letter' } elseif ($styLetter) { $it.hint = 'letter' }
            }
            foreach ($it in $g.items) {
                $pick = $null; $lv = -1; $restart = $false; $jump = $false
                $romC = @($it.cands | Where-Object { $_.kind -match 'Roman$' }) | Select-Object -First 1
                $letC = @($it.cands | Where-Object { $_.kind -match 'Letter$' }) | Select-Object -First 1
                if ($romC -and $letC) {
                    # the letter reading counts only if it carries on the letters above (h. -> i.); the Roman reading if it carries on
                    # the Roman numbers above (ii. -> iii.) or starts a new level (i.)
                    $letCont = @($stack | Where-Object { $_.kind -eq $letC.kind -and $_.last + 1 -eq $letC.value }).Count -gt 0
                    $romCont = ($romC.value -eq 1) -or (@($stack | Where-Object { $_.kind -eq $romC.kind -and $_.last + 1 -eq $romC.value }).Count -gt 0)
                    if ($letCont -and -not $romCont) { $it.cands = @($letC) }
                    elseif ($romCont -and -not $letCont) { $it.cands = @($romC) }
                    elseif ($it.hint -eq 'roman') { $it.cands = @($romC) }
                    elseif ($it.hint -eq 'letter') { $it.cands = @($letC) }
                }
                for ($j = $stack.Count - 1; $j -ge 0 -and -not $pick; $j--) { foreach ($c in $it.cands) { if ($c.kind -eq $stack[$j].kind -and $c.value -eq $stack[$j].last + 1) { $pick = $c; $lv = $j; break } } }
                if (-not $pick) {
                    foreach ($c in $it.cands) { if ($c.value -eq 1) { $pick = $c; break } }
                    if ($pick) {
                        $lv = $stack.Count
                        for ($j = 0; $j -lt $stack.Count; $j++) { if ($stack[$j].kind -eq $pick.kind) { $lv = $j; $restart = $true; break } }
                    }
                }
                if (-not $pick) {
                    # a number that jumps far ahead (for example XV. after VII.: more than two numbers missing) carries on from the number before it; a small gap keeps the typed number
                    foreach ($c in $it.cands) { for ($j = $stack.Count - 1; $j -ge 0; $j--) { if ($stack[$j].kind -eq $c.kind -and $c.value -gt $stack[$j].last) { if ($c.value - $stack[$j].last -gt 2) { $pick = @{ kind = $c.kind; value = ($stack[$j].last + 1); len = $c.len; typed = $c.value }; $it.renum = $true } else { $pick = $c; $jump = $true }; $lv = $j; break } }; if ($pick) { break } }
                }
                if (-not $pick) {
                    # same kind of marker as a level in use (a repeated or out-of-order number): stays on that level
                    foreach ($c in $it.cands) { for ($j = $stack.Count - 1; $j -ge 0; $j--) { if ($stack[$j].kind -eq $c.kind) { $pick = $c; $lv = $j; $jump = $true; break } }; if ($pick) { break } }
                }
                if (-not $pick) { $pick = $it.cands[0]; $lv = $stack.Count; $jump = $true }
                if ($lv -gt 8) { $ok = $false; break }
                if ($levelKind.ContainsKey($lv) -and $levelKind[$lv] -ne $pick.kind) { $ok = $false; break }
                $levelKind[$lv] = $pick.kind
                while ($stack.Count -gt $lv) { $stack.RemoveAt($stack.Count - 1) }
                $stack.Add(@{ kind = $pick.kind; last = $pick.value })
                $it.pick = $pick; $it.lv = $lv; $it.restart = $restart; $it.jump = $jump
                if ($it.renum) { $uid = $it.p.GetAttribute('paraId', 'http://schemas.microsoft.com/office/word/2010/wordml'); if ($uid) { $script:UnsureIds[[string]$uid] = ('the typed number jumps (typed ' + (Format-Number $pick.kind $pick.typed) + ', the list counts ' + (Format-Number $pick.kind $pick.value) + ')') } }
                if ($it.renum) { $script:RenumTexts += ((Get-ParaText $it.p $nsm).Substring([math]::Min($pick.len, (Get-ParaText $it.p $nsm).Length)).Trim()) }
                if ($it.renum) { $script:RenumNotes += ("'" + (((Get-ParaText $it.p $nsm).Substring([math]::Min($pick.len, (Get-ParaText $it.p $nsm).Length)).Trim()) -replace '^(.{50}).+$', '$1...') + "' typed " + (Format-Number $pick.kind $pick.typed) + ' now ' + (Format-Number $pick.kind $pick.value)) }
            }
            if (-not $ok) { continue }
            $maxLv = ($g.items | ForEach-Object { $_.lv } | Measure-Object -Maximum).Maximum
            if ($maxLv -lt 1) { continue }   # one kind of marker only: the simpler steps below handle it
            # a level used again with no item of the level above in between needs its own numbering start
            if (-not $num) { $num = New-XmlDoc ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="' + $NS_W + '"/>'); $nnsm = New-Ns $num; $script:NewNumbering = $true }
            $nextA = 1 + (@($num.SelectNodes('/w:numbering/w:abstractNum', $nnsm) | ForEach-Object { [int](WAttr $_ 'abstractNumId') }) + 0 | Measure-Object -Maximum).Maximum
            $nextN = 1 + (@($num.SelectNodes('/w:numbering/w:num', $nnsm) | ForEach-Object { [int](WAttr $_ 'numId') }) + 0 | Measure-Object -Maximum).Maximum
            $an = $num.CreateElement('w', 'abstractNum', $NS_W); Set-WAttr $an 'abstractNumId' ([string]$nextA)
            $mt = New-W $num 'multiLevelType'; Set-WAttr $mt 'val' 'multilevel'; [void]$an.AppendChild($mt)
            $ladder = @('upperRoman', 'upperLetter', 'decimal', 'lowerLetter', 'lowerRoman', 'pLowerLetter', 'pLowerRoman', 'decimal', 'lowerLetter')
            for ($d = 0; $d -le 8; $d++) {
                $kd = if ($levelKind.ContainsKey($d)) { $levelKind[$d] } else { $ladder[$d] }
                $fmtName = switch ($kd) { 'pLowerRoman' { 'lowerRoman' } 'pLowerLetter' { 'lowerLetter' } default { $kd } }
                $txt = if ($kd -like 'p*') { '(%' + ($d + 1) + ')' } else { '%' + ($d + 1) + '.' }
                # indent of the first line at this level: the marker sits where the typed one did
                # (every line of a level gets the indent most lines of that level already have, so the levels line up)
                $rep = $null; $bestN = 0; $cntI = @{}
                foreach ($it in $g.items) {
                    if ($it.lv -ne $d) { continue }
                    $dd0 = SSN $it.p 'w:pPr/w:ind' $nsm
                    if (-not $dd0) { $sp0 = Get-ChainProps $info $snsm (& $pStyleOf $it.p) 'pPr'; if ($sp0.ContainsKey('ind')) { $dd0 = $sp0['ind'] } }
                    $k0 = if ($dd0) { [string](WAttr $dd0 'left') + '|' + [string](WAttr $dd0 'start') + '|' + [string](WAttr $dd0 'hanging') + '|' + [string](WAttr $dd0 'firstLine') } else { 'none' }
                    $cntI[$k0] = 1 + [int]$cntI[$k0]
                    if ($cntI[$k0] -gt $bestN) { $bestN = $cntI[$k0]; $rep = $it.p }
                }
                $indL = 720 * ($d + 1) / 2; $hang = 360
                if ($rep) {
                    $dd = SSN $rep 'w:pPr/w:ind' $nsm
                    if (-not $dd) { $sp = Get-ChainProps $info $snsm (& $pStyleOf $rep) 'pPr'; if ($sp.ContainsKey('ind')) { $dd = $sp['ind'] } }
                    if ($dd) { $v = WAttr $dd 'left'; if (-not $v) { $v = WAttr $dd 'start' }; $indL = if ($v) { [int]$v } else { 0 }; $h = WAttr $dd 'hanging'; $hang = if ($h) { [int]$h } else { 0 }; $fl = WAttr $dd 'firstLine'; if (-not $h -and $fl) { $indL += [int]$fl } }
                }
                $lv0 = New-W $num 'lvl'; Set-WAttr $lv0 'ilvl' ([string]$d)
                $sfx = if ($hang -gt 0) { 'tab' } else { 'space' }
                foreach ($pair in @(@('start', '1'), @('numFmt', $fmtName), @('suff', $sfx), @('lvlText', $txt), @('lvlJc', 'left'))) { $x = New-W $num $pair[0]; Set-WAttr $x 'val' $pair[1]; [void]$lv0.AppendChild($x) }
                $lp = New-W $num 'pPr'; $ind = New-W $num 'ind'; Set-WAttr $ind 'left' ([string][int]$indL); if ($hang -gt 0) { Set-WAttr $ind 'hanging' ([string]$hang) } else { Set-WAttr $ind 'firstLine' '0' }; [void]$lp.AppendChild($ind); [void]$lv0.AppendChild($lp)
                [void]$an.AppendChild($lv0)
            }
            $firstNum = $num.SelectSingleNode('/w:numbering/w:num', $nnsm)
            if ($firstNum) { [void]$num.DocumentElement.InsertBefore($an, $firstNum) } else { [void]$num.DocumentElement.AppendChild($an) }
            $curNum = $null; $lastAtLevel = @{}; $segCount = 0
            $newNum = {
                param($startAt)
                $nn = $num.CreateElement('w', 'num', $NS_W); Set-WAttr $nn 'numId' ([string]$script:nxN)
                $ai = New-W $num 'abstractNumId'; Set-WAttr $ai 'val' ([string]$script:nxA); [void]$nn.AppendChild($ai)
                foreach ($k in $startAt.Keys) { $ov = New-W $num 'lvlOverride'; Set-WAttr $ov 'ilvl' ([string]$k); $so = New-W $num 'startOverride'; Set-WAttr $so 'val' ([string]$startAt[$k]); [void]$ov.AppendChild($so); [void]$nn.AppendChild($ov) }
                $cleanup = $num.SelectSingleNode('/w:numbering/w:numIdMacAtCleanup', $nnsm)
                if ($cleanup) { [void]$num.DocumentElement.InsertBefore($nn, $cleanup) } else { [void]$num.DocumentElement.AppendChild($nn) }
                $id = [string]$script:nxN; $script:nxN++; return $id
            }
            $script:nxN = $nextN; $script:nxA = $nextA
            $seenLv = @{}; $parentSince = @{}   # parentSince[level]: an item of a higher level came after the last item of this level
            foreach ($it in $g.items) {
                $lv = $it.lv; $first = $it.pick
                $needNew = $false; $startAt = @{}
                if (-not $curNum) { $needNew = $true; if ($first.value -ne 1) { $startAt[$lv] = $first.value } }
                elseif ($it.jump) { $needNew = $true; $startAt[$lv] = $first.value }
                elseif ($it.restart -and $seenLv.ContainsKey($lv) -and -not $parentSince[$lv]) { $needNew = $true; $startAt[$lv] = 1 }
                if ($needNew) { $curNum = & $newNum $startAt; $segCount++ }
                $seenLv[$lv] = $true
                for ($k = $lv + 1; $k -le 8; $k++) { $parentSince[$k] = $true }
                $parentSince[$lv] = $false
                $p = $it.p
                if (-not $it.real) {
                    $script:TypedRemoved[$p] = (Get-ParaText $p $nsm).Substring(0, $first.len)
                    Remove-LeadingChars $p $nsm $first.len
                }
                $pPr = $p.SelectSingleNode('w:pPr', $nsm); if (-not $pPr) { $pPr = New-W $doc 'pPr'; [void]$p.PrependChild($pPr) }
                $pn = $pPr.SelectSingleNode('w:numPr', $nsm); if (-not $pn) { $pn = New-W $doc 'numPr'; [void]$pPr.AppendChild($pn); Sort-Kids $pPr $PPR_ORDER }
                foreach ($x in @($pn.ChildNodes)) { [void]$pn.RemoveChild($x) }
                $di = $pPr.SelectSingleNode('w:ind', $nsm); if ($di) { [void]$pPr.RemoveChild($di) }   # the indent now comes from the list level, the same for every line of that level
                $il = New-W $doc 'ilvl'; Set-WAttr $il 'val' ([string]$lv); [void]$pn.AppendChild($il)
                $ni = New-W $doc 'numId'; Set-WAttr $ni 'val' $curNum; [void]$pn.AppendChild($ni)
                $nOutline++
            }
        }
        foreach ($rn in @($script:RenumNotes)) { $report.Add('Lists: numbering that jumped ahead was made continuous - ' + $rn) }
        if ($nOutline) { $report.Add("Lists: $nOutline typed outline line(s) (I. / A. / 1. / a. / i. ...) made one real multilevel list - first marker after a heading is level 1, each kind under it one level deeper (same numbers shown)") }

        Write-Host ('    ' + 'Turning typed numbers into real lists...') -ForegroundColor DarkGray
        # ---- 3d. lists typed by hand ("1. U", "2. C" ...): they become real numbered lists. The number shown stays
        #      exactly the same (also where a list carries on after a heading, e.g. 27, 28 ...).
        $script:Absorbed = @{}
        $typedSegs = New-Object System.Collections.Generic.List[object]
        $isRealItem = { param($p) $n0 = WAttr (SSN $p 'w:pPr/w:numPr/w:numId' $nsm) 'val'; if ($n0) { return ($n0 -ne '0') }; return [bool](Get-StyleChainValue $info (& $pStyleOf $p) 'numPr') }
        $typedOf = {
            param($p, $allowTab)
            if ($p.SelectSingleNode('ancestor::w:tbl|ancestor::w:txbxContent', $nsm)) { return $null }
            if (& $isRealItem $p) { return $null }
            $s0 = & $pStyleOf $p; if ($info.ContainsKey($s0) -and ((Test-BuiltinHeading $info[$s0].name) -or $info[$s0].name -ieq 'Title')) { return $null }
            $t = Get-ParaText $p $nsm
            $m = [regex]::Match($t, '^(\s*(\d{1,3})[\.\)](?:\s+|(?=[^\d\s])))(?=\S)')
            if ($m.Success) { return @{ kind = 'decimal'; value = [int]$m.Groups[2].Value; len = $m.Groups[1].Length } }
            $m = [regex]::Match($t, '^(\s*([A-Z])[\.\)]\s+)(?=\S)')
            if (-not $m.Success -and $allowTab) { $m = [regex]::Match($t, '^(\s*([A-Z])[\.\)])(?=\S)'); if ($m.Success -and -not (Test-TabAfter $p $nsm $m.Groups[1].Length)) { $m = [regex]::Match('', 'x') } }
            if ($m.Success) { return @{ kind = 'upperLetter'; value = ([int][char]$m.Groups[2].Value - 64); len = $m.Groups[1].Length } }
            $m = [regex]::Match($t, '^(\s*([a-z])[\.\)]\s+)(?=\S)')
            if ($m.Success) { return @{ kind = 'lowerLetter'; value = ([int][char]$m.Groups[2].Value - 96); len = $m.Groups[1].Length } }
            return $null
        }
        $cur = $null; $afterHead = $false
        foreach ($p in $paras) {
            $t = (Get-ParaText $p $nsm).Trim()
            if (-not $t) { continue }   # empty lines do not break a typed list
            # LOUT Format 2: "A.<tab>text" typed right after a heading (and the lines that carry it on) is a list too
            $s9 = & $pStyleOf $p
            $tn = & $typedOf $p ($script:Format -eq 'LOUT2' -and ($afterHead -or ($cur -and $cur.open)))
            $afterHead = ($info.ContainsKey($s9) -and (Test-BuiltinHeading $info[$s9].name))
            if ($tn -and $cur -and $cur.kind -eq $tn.kind -and $tn.value -eq $cur.last + 1 -and (& $pStyleOf $p) -eq $cur.style -and $cur.open) {
                $cur.items.Add(@{ p = $p; tn = $tn }); $cur.last = $tn.value; continue
            }
            if ($tn) {
                $cur = @{ kind = $tn.kind; first = $tn.value; last = $tn.value; style = (& $pStyleOf $p); items = (New-Object System.Collections.Generic.List[object]); open = $true }
                $cur.items.Add(@{ p = $p; tn = $tn }); $typedSegs.Add($cur); continue
            }
            if ($cur) { $cur.open = $false; $cur = $null }
        }
        $toConvert = @($typedSegs | ForEach-Object { @{ seg = $_; join = $null } })
        $joinLast = @{}   # style -> @{ numId; ilvl; value } of the last typed item made a real list item
        if ($toConvert.Count -gt 0) {
            if (-not $num) {
                if (@($toConvert | Where-Object { $_.seg.items.Count -ge 2 }).Count -eq 0) { $toConvert = @() }
                $num = New-XmlDoc ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="' + $NS_W + '"/>'); $nnsm = New-Ns $num
                $script:NewNumbering = $true
            }
            $nextA = 1 + (@($num.SelectNodes('/w:numbering/w:abstractNum', $nnsm) | ForEach-Object { [int](WAttr $_ 'abstractNumId') }) + 0 | Measure-Object -Maximum).Maximum
            $nextN = 1 + (@($num.SelectNodes('/w:numbering/w:num', $nnsm) | ForEach-Object { [int](WAttr $_ 'numId') }) + 0 | Measure-Object -Maximum).Maximum
            $absFor = @{}
            $nItems = 0
            $paraIdx = New-Object 'System.Collections.Generic.Dictionary[object,int]'
            for ($qi = 0; $qi -lt $paras.Count; $qi++) { $paraIdx[$paras[$qi]] = $qi }
            $curLabels = $null; $labState = New-LabelState
            $sInfo3d = Get-StyleInfo $sty $snsm   # the styles do not change in this step: read them once
            # real list items by style, in document order (to find the one before a typed item without scanning back)
            $realIdx = @{}
            for ($qi = 0; $qi -lt $paras.Count; $qi++) {
                $q = $paras[$qi]; if (-not $q.ParentNode -or -not (& $isRealItem $q)) { continue }
                $qs = [string](& $pStyleOf $q); if (-not $realIdx.ContainsKey($qs)) { $realIdx[$qs] = New-Object 'System.Collections.Generic.List[int]' }
                $realIdx[$qs].Add($qi)
            }
            foreach ($c in $toConvert) {
                $sg = $c.seg
                if ($sg.items.Count -lt 2) {
                    # a single typed item counts only when it carries on a real list just before it (e.g. questions 1, 2
                    # are a real list and "3." was typed)
                    if ($sg.kind -ne 'decimal' -or $sg.first -lt 2) { continue }
                    $p0 = $sg.items[0].p; $lastReal = $null
                    # look back from the item for the nearest real list item in the same style (fast: no full scan)
                    $lst = $realIdx[[string]$sg.style]
                    if ($lst) {
                        $k = $lst.BinarySearch($paraIdx[$p0] - 1); if ($k -lt 0) { $k = (-bnot $k) - 1 }
                        while ($k -ge 0) { $q = $paras[$lst[$k]]; if ($q.ParentNode -and (& $isRealItem $q)) { $lastReal = $q; break }; $k-- }
                    }
                    if (-not $lastReal) { continue }
                    # list numbers up to this item (carried on from the last item, not worked out again from the start)
                    Step-ListLabels $labState $paras $paraIdx[$p0] $nsm $sty $snsm $num $nnsm $defStyle $sInfo3d; $curLabels = $labState.labels
                    $lv = [string]$curLabels[$lastReal]
                    if ($lv -notmatch '^(\d+)\.$' -or [int]$Matches[1] -ne $sg.first - 1) { continue }
                    $pnR = SSN $lastReal 'w:pPr/w:numPr' $nsm; $snR = Get-StyleChainValue $info (& $pStyleOf $lastReal) 'numPr'
                    $jn = WAttr (SSN $pnR 'w:numId' $nsm) 'val'; if (-not $jn -and $snR) { $jn = WAttr (SSN $snR 'w:numId' $snsm) 'val' }
                    $ji = WAttr (SSN $pnR 'w:ilvl' $nsm) 'val'; if (-not $ji -and $snR) { $ji = WAttr (SSN $snR 'w:ilvl' $snsm) 'val' }; if (-not $ji) { $ji = '0' }
                    $c.join = @{ numId = $jn; ilvl = $ji }
                }
                if ($c.join) { $numId = $c.join.numId; $ilvl = $c.join.ilvl }
                else {
                    # the number sits where the typed number was: same indent, followed by a space
                    $p0 = $sg.items[0].p
                    $indL = 0; $d = SSN $p0 'w:pPr/w:ind' $nsm
                    if (-not $d) { $sp = Get-ChainProps $info $snsm (& $pStyleOf $p0) 'pPr'; if ($sp.ContainsKey('ind')) { $d = $sp['ind'] } }
                    if ($d) { $v = WAttr $d 'left'; if (-not $v) { $v = WAttr $d 'start' }; if ($v) { $indL = [int]$v }; $fl = WAttr $d 'firstLine'; if ($fl) { $indL += [int]$fl }; $hg = WAttr $d 'hanging'; if ($hg) { $indL -= [int]$hg } }
                    $ak = $sg.kind + '|' + $indL
                    if (-not $absFor.ContainsKey($ak)) {
                        $fmtTxt = '%1.'
                        $an = $num.CreateElement('w', 'abstractNum', $NS_W); Set-WAttr $an 'abstractNumId' ([string]$nextA)
                        $mt = New-W $num 'multiLevelType'; Set-WAttr $mt 'val' 'singleLevel'; [void]$an.AppendChild($mt)
                        $lv = New-W $num 'lvl'; Set-WAttr $lv 'ilvl' '0'
                        foreach ($pair in @(@('start', '1'), @('numFmt', $sg.kind), @('suff', 'space'), @('lvlText', $fmtTxt), @('lvlJc', 'left'))) { $x = New-W $num $pair[0]; Set-WAttr $x 'val' $pair[1]; [void]$lv.AppendChild($x) }
                        $lp = New-W $num 'pPr'; $ind = New-W $num 'ind'; Set-WAttr $ind 'left' ([string][math]::Max(0, $indL)); Set-WAttr $ind 'firstLine' '0'; [void]$lp.AppendChild($ind); [void]$lv.AppendChild($lp)
                        [void]$an.AppendChild($lv)
                        $firstNum = $num.SelectSingleNode('/w:numbering/w:num', $nnsm)
                        if ($firstNum) { [void]$num.DocumentElement.InsertBefore($an, $firstNum) } else { [void]$num.DocumentElement.AppendChild($an) }
                        $absFor[$ak] = [string]$nextA; $nextA++
                    }
                    $nn = $num.CreateElement('w', 'num', $NS_W); Set-WAttr $nn 'numId' ([string]$nextN)
                    $ai = New-W $num 'abstractNumId'; Set-WAttr $ai 'val' $absFor[$ak]; [void]$nn.AppendChild($ai)
                    $ov = New-W $num 'lvlOverride'; Set-WAttr $ov 'ilvl' '0'; $so = New-W $num 'startOverride'; Set-WAttr $so 'val' ([string]$sg.first); [void]$ov.AppendChild($so); [void]$nn.AppendChild($ov)
                    $cleanup = $num.SelectSingleNode('/w:numbering/w:numIdMacAtCleanup', $nnsm)
                    if ($cleanup) { [void]$num.DocumentElement.InsertBefore($nn, $cleanup) } else { [void]$num.DocumentElement.AppendChild($nn) }
                    $numId = [string]$nextN; $ilvl = '0'; $nextN++
                }
                foreach ($it in $sg.items) {
                    $p = $it.p
                    $script:TypedRemoved[$p] = (Get-ParaText $p $nsm).Substring(0, $it.tn.len)
                    Remove-LeadingChars $p $nsm $it.tn.len
                    $pPr = $p.SelectSingleNode('w:pPr', $nsm); if (-not $pPr) { $pPr = New-W $doc 'pPr'; [void]$p.PrependChild($pPr) }
                    $pn = $pPr.SelectSingleNode('w:numPr', $nsm); if (-not $pn) { $pn = New-W $doc 'numPr'; [void]$pPr.AppendChild($pn); Sort-Kids $pPr $PPR_ORDER }
                    foreach ($x in @($pn.ChildNodes)) { [void]$pn.RemoveChild($x) }
                    $il = New-W $doc 'ilvl'; Set-WAttr $il 'val' $ilvl; [void]$pn.AppendChild($il)
                    $ni = New-W $doc 'numId'; Set-WAttr $ni 'val' $numId; [void]$pn.AppendChild($ni)
                    $nItems++
                    $qs = [string](& $pStyleOf $p); if (-not $realIdx.ContainsKey($qs)) { $realIdx[$qs] = New-Object 'System.Collections.Generic.List[int]' }
                    $pos = $realIdx[$qs].BinarySearch($paraIdx[$p]); if ($pos -lt 0) { $realIdx[$qs].Insert((-bnot $pos), $paraIdx[$p]) }
                    # (paragraphs are never joined: the remediated file must look exactly like the original, so a sentence
                    #  broken over two paragraphs stays as two paragraphs)
                    $nx = $null
                    while ($nx -and $nx.LocalName -eq 'p' -and (Get-ParaText $nx $nsm).Trim() -and -not (& $typedOf $nx) -and -not (& $isRealItem $nx) -and (& $pStyleOf $nx) -eq (& $pStyleOf $p) -and (Get-ParaText $nx $nsm).Trim() -notmatch '^(?i)answer\b' -and -not $nx.SelectSingleNode('.//w:drawing|.//w:pict|.//w:object', $nsm)) {
                        $after2 = $nx.NextSibling
                        $blockEnds = (-not $after2) -or ($after2.LocalName -ne 'p') -or -not (Get-ParaText $after2 $nsm).Trim()
                        if (-not $blockEnds) { break }
                        $sep = New-W $doc 'r'; $st = New-W $doc 't'; [void]$st.SetAttribute('xml:space', 'preserve'); $st.InnerText = ' '; [void]$sep.AppendChild($st)
                        [void]$p.AppendChild($sep)
                        foreach ($ch in @($nx.ChildNodes)) { if ($ch.LocalName -ne 'pPr') { [void]$p.AppendChild($ch) } }
                        if (-not $script:Absorbed.ContainsKey($p)) { $script:Absorbed[$p] = New-Object System.Collections.Generic.List[object] }
                        $script:Absorbed[$p].Add($nx)
                        $nx2 = $nx.NextSibling; [void]$nx.ParentNode.RemoveChild($nx); $nx = $nx2
                    }
                }
            }
            if ($nItems) { $report.Add("Lists: $nItems paragraph(s) with numbers or letters typed by hand made a real list (same numbers shown)") }
            if ($script:Absorbed.Count) { $report.Add("Lists: " + $script:Absorbed.Count + " list item(s) that ran on into the next paragraph joined into one item (no text changed)") }
        }

        # ---- 3e. lists with no bullets or numbers at all, right under a heading such as "Key Terms" or "Learning
        #      Objectives" (one term / objective per line): they become a real list. Terms get bullets, objectives
        #      get numbers - this adds a marker in front of each line, the text stays the same.
        $unmarked = 0; $headRx = '(?i)(key\s*terms|terms|vocabulary|glossary|abbreviations|objectives|outcomes|goals|competencies|materials|resources|equipment|supplies)'
        $live2 = @($paras | Where-Object { $_.ParentNode })
        for ($ix = 0; $ix -lt $live2.Count; $ix++) {
            $h = $live2[$ix]
            $hs = & $pStyleOf $h
            if (-not $info.ContainsKey($hs) -or -not (Test-BuiltinHeading $info[$hs].name)) { continue }
            $ht = (Get-ParaText $h $nsm).Trim(); if ($ht -notmatch $headRx) { continue }
            $isObj = $ht -match '(?i)(objectives|outcomes|goals|competencies)'
            $run = New-Object System.Collections.Generic.List[object]; $j = $ix + 1; $rs = $null
            while ($j -lt $live2.Count) {
                $q = $live2[$j]; $t = (Get-ParaText $q $nsm).Trim()
                if (-not $t) { if ($run.Count) { break } else { $j++; continue } }
                if ((& $isHeadPara $q) -or (& $isListPara $q) -or (& $inBox $q)) { break }
                $qs = & $pStyleOf $q
                if ($rs -and $qs -ne $rs) { break }
                if (-not $isObj -and ($t.Length -gt 80 -or $t -match '[\.;]$')) { break }
                if ($t.Length -gt 400) { break }
                $rs = $qs; $run.Add($q); $j++
            }
            if ($run.Count -lt 3) { continue }
            if (-not $num) { $num = New-XmlDoc ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="' + $NS_W + '"/>'); $nnsm = New-Ns $num; $script:NewNumbering = $true }
            $uAbsId = 1 + (@($num.SelectNodes('/w:numbering/w:abstractNum', $nnsm) | ForEach-Object { [int](WAttr $_ 'abstractNumId') }) + 0 | Measure-Object -Maximum).Maximum
            $uNumId = 1 + (@($num.SelectNodes('/w:numbering/w:num', $nnsm) | ForEach-Object { [int](WAttr $_ 'numId') }) + 0 | Measure-Object -Maximum).Maximum
            $an = $num.CreateElement('w', 'abstractNum', $NS_W); Set-WAttr $an 'abstractNumId' ([string]$uAbsId)
            $mt = New-W $num 'multiLevelType'; Set-WAttr $mt 'val' 'singleLevel'; [void]$an.AppendChild($mt)
            $lv = New-W $num 'lvl'; Set-WAttr $lv 'ilvl' '0'
            # no marker is shown and the lines keep their own indent: the page looks exactly as before, only the structure is a list
            foreach ($pair in @(@('start', '1'), @('numFmt', 'none'), @('suff', 'nothing'), @('lvlText', ''), @('lvlJc', 'left'))) { $x = New-W $num $pair[0]; Set-WAttr $x 'val' $pair[1]; [void]$lv.AppendChild($x) }
            [void]$an.AppendChild($lv)
            $firstNum = $num.SelectSingleNode('/w:numbering/w:num', $nnsm)
            if ($firstNum) { [void]$num.DocumentElement.InsertBefore($an, $firstNum) } else { [void]$num.DocumentElement.AppendChild($an) }
            $nn = $num.CreateElement('w', 'num', $NS_W); Set-WAttr $nn 'numId' ([string]$uNumId)
            $ai = New-W $num 'abstractNumId'; Set-WAttr $ai 'val' ([string]$uAbsId); [void]$nn.AppendChild($ai)
            $cleanup = $num.SelectSingleNode('/w:numbering/w:numIdMacAtCleanup', $nnsm)
            if ($cleanup) { [void]$num.DocumentElement.InsertBefore($nn, $cleanup) } else { [void]$num.DocumentElement.AppendChild($nn) }
            foreach ($q in $run) {
                $pPr = $q.SelectSingleNode('w:pPr', $nsm); if (-not $pPr) { $pPr = New-W $doc 'pPr'; [void]$q.PrependChild($pPr) }
                $pn = New-W $doc 'numPr'; $il = New-W $doc 'ilvl'; Set-WAttr $il 'val' '0'; [void]$pn.AppendChild($il)
                $ni = New-W $doc 'numId'; Set-WAttr $ni 'val' ([string]$uNumId); [void]$pn.AppendChild($ni)
                foreach ($x in @($pPr.SelectNodes('w:numPr', $nsm))) { [void]$pPr.RemoveChild($x) }
                [void]$pPr.AppendChild($pn); Sort-Kids $pPr $PPR_ORDER
                $script:MarkerAdded[$q] = $true; $unmarked++
            }
            $report.Add("Lists: " + $run.Count + " line(s) under '" + $ht + "' made a real list (no marker is added, so the lines look the same)")
        }

        # ---- 3f. LOUT / LPLN / LPxx lecture outline: every outline line sits on the SAME fixed list level, in ONE real multilevel list,
        #      even when the original has no list there (typed "I." / "II." lines, or separate lists that start at "A."):
        #      I = level 1, A = level 2, 1 = level 3, a = level 4, i = level 5, (a) = level 6, (i) = level 7.
        #      The numbers and indents the reader sees stay the same.
        $fixedOut = 0; $fixedTyped = 0; $outMember = @{}
        if ($script:Prof -and $script:Prof.ladder -and $num) {
            $ladderKinds = @($script:Prof.ladder)
            $n2a = @{}; foreach ($n in $num.SelectNodes('/w:numbering/w:num', $nnsm)) { $n2a[(WAttr $n 'numId')] = $n }
            $a2n = @{}; foreach ($a in $num.SelectNodes('/w:numbering/w:abstractNum', $nnsm)) { $a2n[(WAttr $a 'abstractNumId')] = $a }
            $lvlOf = {
                param($nid, $il)
                if (-not $n2a.ContainsKey($nid)) { return $null }
                $ov = $n2a[$nid].SelectSingleNode('w:lvlOverride[@w:ilvl="' + $il + '"]/w:lvl', $nnsm)
                if ($ov) { return $ov }
                $ab = WAttr (SSN $n2a[$nid] 'w:abstractNumId' $nnsm) 'val'
                if (-not $a2n.ContainsKey($ab)) { return $null }
                return $a2n[$ab].SelectSingleNode('w:lvl[@w:ilvl="' + $il + '"]', $nnsm)
            }
            $indOfNode = {
                param($d)
                if (-not $d) { return 'none' }
                $l = WAttr $d 'left'; if (-not $l) { $l = WAttr $d 'start' }
                return ([string][int]$l + '|' + [string][int](WAttr $d 'hanging') + '|' + [string][int](WAttr $d 'firstLine'))
            }
            $regions = New-Object System.Collections.Generic.List[object]; $cur = $null; $lastRoman = 0; $broken = $false; $typLast = @{}
            foreach ($p in $paras) {
                if (-not $p.ParentNode) { continue }
                if (& $inBox $p) { continue }
                $t = Get-ParaText $p $nsm
                # a heading interrupts the outline: the lists under it stay as they are until the next Roman line (I. / II. ...);
                # a Roman line that carries on the numbers (II. after I.) carries on the same outline, I. starts a new one
                if (& $isHeadPara $p) { if ($t.Trim()) { $broken = $true }; continue }
                if (-not $t.Trim()) { continue }
                $pn = $p.SelectSingleNode('w:pPr/w:numPr', $nsm)
                $sn = Get-StyleChainValue $info (& $pStyleOf $p) 'numPr'
                $nid = WAttr (SSN $pn 'w:numId' $nsm) 'val'; $il = WAttr (SSN $pn 'w:ilvl' $nsm) 'val'
                if (-not $nid -and $sn) { $nid = WAttr (SSN $sn 'w:numId' $snsm) 'val'; if (-not $il) { $il = WAttr (SSN $sn 'w:ilvl' $snsm) 'val' } }
                if (-not $il) { $il = '0' }
                $mem = $null
                if ($nid -and $nid -ne '0') {
                    $lvN = & $lvlOf $nid $il
                    if ($lvN) {
                        $fm = WAttr (SSN $lvN 'w:numFmt' $nnsm) 'val'; $lt = [string](WAttr (SSN $lvN 'w:lvlText' $nnsm) 'val')
                        $kd = switch ($fm) { 'upperRoman' { 'upperRoman' } 'upperLetter' { 'upperLetter' } 'decimal' { if ($lt -like '(*' -or $lt -match '\)$') { 'pDecimal' } else { 'decimal' } } 'lowerLetter' { if ($lt -like '(*' -or $lt -match '\)$') { 'pLowerLetter' } else { 'lowerLetter' } } 'lowerRoman' { if ($lt -like '(*' -or $lt -match '\)$') { 'pLowerRoman' } else { 'lowerRoman' } } default { $null } }
                        if ($kd) { $mem = @{ p = $p; kind = $kd; lv = [array]::IndexOf($ladderKinds, $kd); real = $true; node = $lvN; fmt = $fm; text = $lt; ind = (& $indOfNode (SSN $lvN 'w:pPr/w:ind' $nnsm)) } }
                    }
                } else {
                    $m = [regex]::Match($t, '^\s*([IVXLC]+)[\.\)](?:\s+|(?=[A-Za-z]))(?=\S)')
                    if ($m.Success -and $m.Groups[1].Value -cmatch '^[IVXLC]+$') {
                        $rv = ConvertFrom-Roman $m.Groups[1].Value
                        if ($rv -eq $lastRoman + 1 -or $rv -eq 1) { if (-not ($m.Groups[1].Value -ceq 'I' -and $null -ne $cur -and [int]$typLast['upperLetter'] -eq 8)) { $mem = @{ p = $p; kind = 'upperRoman'; lv = 0; real = $false; len = $m.Length; value = $rv; tmpl = ('%' + $t.Substring($m.Groups[1].Index + $m.Groups[1].Length, 1)) } } }
                    }
                    # LOUT Format 2: every line of the outline has its number typed by hand (A. / 1. / a. / i. / (a) / (i)): read the number
                    if (-not $mem -and $script:Format -eq 'LOUT2' -and $null -ne $cur) {
                        $mk2 = [regex]::Match($t, '^\s*(\()?([0-9]{1,3}|[A-Za-z]{1,6})([\.\)])(?:\s+|(?=[^\s\d\.\)]))(?=\S)')
                        if (-not $mk2.Success) {
                            # "a.<tab>12 to 20 ...": the text after the typed number starts with a digit - fine when a tab follows the number
                            $mk3 = [regex]::Match($t, '^\s*(\()?([0-9]{1,3}|[A-Za-z]{1,6})([\.\)])(?=\S)')
                            if ($mk3.Success -and (Test-TabAfter $p $nsm $mk3.Length)) { $mk2 = $mk3 }
                        }
                        if ($mk2.Success -and -not ($mk2.Groups[1].Success -and $mk2.Groups[3].Value -ne ')')) {
                            $g2 = $mk2.Groups[2].Value; $par2 = $mk2.Groups[1].Success; $kd2 = $null; $vl2 = 0
                            if ($g2 -match '^\d+$') { $kd2 = if ($par2 -or $mk2.Groups[3].Value -eq ')') { 'pDecimal' } else { 'decimal' }; $vl2 = [int]$g2 }
                            elseif ($g2 -cmatch '^[A-Z]$' -and -not ($g2 -cmatch '^[IVXLC]$' -and (ConvertFrom-Roman $g2) -eq $lastRoman + 1 -and [int]$typLast['upperLetter'] + 1 -ne ([int][char]$g2 - 64))) { $kd2 = 'upperLetter'; $vl2 = [int][char]$g2 - 64 }
                            elseif ($g2 -cmatch '^[a-z]+$') {
                                $isRom = ($g2 -cmatch '^[ivxlc]+$')
                                $asLet = ($g2.Length -eq 1) -and ([int]$typLast['lowerLetter'] + 1 -eq ([int][char]$g2 - 96))
                                $asRom = $isRom -and (((ConvertFrom-Roman $g2.ToUpperInvariant()) -eq 1) -or ((ConvertFrom-Roman $g2.ToUpperInvariant()) -eq [int]$typLast['lowerRoman'] + 1))
                                # "i." after "h." is the next letter - unless the next line is "ii." (then it is the first Roman number of a sub-list)
                                if ($asLet -and $asRom -and ($g2 -ceq 'i' -or $g2 -ceq 'v' -or $g2 -ceq 'x')) {
                                    $nx = Get-NextMarker $p $nsm
                                    if ($nx -and $nx -cmatch '^[ivxlc]+$' -and (ConvertFrom-Roman $nx.ToUpperInvariant()) -eq (ConvertFrom-Roman $g2.ToUpperInvariant()) + 1) { $asLet = $false; $uid = $p.GetAttribute('paraId', 'http://schemas.microsoft.com/office/word/2010/wordml'); if ($uid) { $script:UnsureIds[[string]$uid] = ("'" + $g2 + ".' could be a letter or a Roman number - read as a Roman number because 'ii.' follows") } }
                                    elseif ($asLet -and $asRom) { $uid = $p.GetAttribute('paraId', 'http://schemas.microsoft.com/office/word/2010/wordml'); if ($uid) { $script:UnsureIds[[string]$uid] = ("'" + $g2 + ".' could be a letter or a Roman number - read as the next letter") } }
                                }
                                if ($asLet -and -not ($asRom -and $g2 -ne 'i' -and $g2 -ne 'v' -and $g2 -ne 'x')) { $kd2 = 'lowerLetter'; $vl2 = [int][char]$g2 - 96 }
                                elseif ($asRom) { $kd2 = 'lowerRoman'; $vl2 = ConvertFrom-Roman $g2.ToUpperInvariant() }
                                elseif ($g2.Length -eq 1) { $kd2 = 'lowerLetter'; $vl2 = [int][char]$g2 - 96 }
                                if ($kd2 -and ($par2 -or $mk2.Groups[3].Value -eq ')')) { $kd2 = 'p' + $kd2.Substring(0, 1).ToUpperInvariant() + $kd2.Substring(1) }
                            }
                            if ($kd2) {
                                $pat = if ($par2) { '(%)' } else { '%' + $mk2.Groups[3].Value }
                                $mem = @{ p = $p; kind = $kd2; lv = [array]::IndexOf($ladderKinds, $kd2); real = $false; len = $mk2.Length; value = $vl2; tmpl = $pat; typedAny = $true }
                            }
                        }
                    }
                }
                if ($mem) {
                    $en = SSN $p 'w:pPr/w:ind' $nsm
                    if (-not $en -and $mem.real) { $en = SSN $mem.node 'w:pPr/w:ind' $nnsm }
                    if (-not $en) { $sp1 = Get-ChainProps $info $snsm (& $pStyleOf $p) 'pPr'; if ($sp1.ContainsKey('ind')) { $en = $sp1['ind'] } }
                    $mem.effNode = if ($en) { $en.CloneNode($true) } else { $null }
                    $mem.eff = & $indOfNode $en
                    if (-not $mem.real -and $en -and $script:Format -eq 'LOUT2') {
                        # LOUT Format 2: a typed line can start with a tab ("<tab>i.<tab>Thorax") - the tab pushes the number one step to the right, which is how
                        # the sub-level was drawn. The tab goes away with the typed number, so the indent takes over the same position.
                        $lead = 0
                        foreach ($tn0 in $p.SelectNodes('.//*[self::w:t or self::w:tab]', $nsm)) { if ($tn0.LocalName -eq 'tab') { $lead++ } elseif ($tn0.InnerText.Length -gt 0) { break } }
                        if ($lead -gt 0) {
                            $iL = [int](WAttr $en 'left'); if (-not $iL) { $iL = [int](WAttr $en 'start') }; $iH = [int](WAttr $en 'hanging')
                            $pos = $iL - $iH
                            for ($k0 = 0; $k0 -lt $lead; $k0++) { if ($pos -lt $iL) { $pos = $iL } else { $pos = ([math]::Floor($pos / 720) + 1) * 720 } }
                            $wd = 0; foreach ($ch0 in ([string]$t.Substring(0, [math]::Min($mem.len, $t.Length))).Trim().ToCharArray()) { if ($ch0 -ceq 'i' -or $ch0 -ceq 'l' -or $ch0 -ceq 'j') { $wd += 67 } elseif ($ch0 -eq '.' -or $ch0 -eq ',') { $wd += 60 } elseif ($ch0 -eq '(' -or $ch0 -eq ')') { $wd += 80 } elseif ($ch0 -cmatch '[A-Z]') { $wd += 160 } else { $wd += 120 } }
                            $tp = ([math]::Floor(($pos + $wd) / 720) + 1) * 720; if ($iL -gt ($pos + $wd) -and $iL -lt $tp) { $tp = $iL }
                            $ni0 = New-W $doc 'ind'; Set-WAttr $ni0 'left' ([string][int]$tp); Set-WAttr $ni0 'hanging' ([string][int]($tp - $pos))
                            $mem.effNode = $ni0; $mem.eff = & $indOfNode $ni0
                        }
                    }
                    if ($mem.typedAny -or $mem.kind -eq 'upperRoman') {
                        $ixK = [array]::IndexOf($ladderKinds, $mem.kind)
                        foreach ($kk in @($typLast.Keys)) { if ([array]::IndexOf($ladderKinds, $kk) -gt $ixK) { $typLast[$kk] = 0 } }
                        if ($mem.typedAny) { $typLast[$mem.kind] = $mem.value }
                    }
                    if ($mem.kind -eq 'upperRoman') {
                        # the number the reader sees: typed, or the list number shown in the original
                        $rv2 = if ($mem.real) { $null } else { $mem.value }
                        if ($null -eq $rv2) {
                            $lb = ([string]$labelsBefore[$p]).Trim(); if (-not $lb -and $script:TypedRemoved.ContainsKey($p)) { $lb = ([string]$script:TypedRemoved[$p]).Trim() }
                            $mr = [regex]::Match($lb, '^([IVXLC]+)[\.\)]?$'); $rv2 = if ($mr.Success) { ConvertFrom-Roman $mr.Groups[1].Value } else { $lastRoman + 1 }
                        }
                        if ($null -eq $cur -or $rv2 -ne $lastRoman + 1) { $cur = $null }
                        $lastRoman = $rv2; $broken = $false
                    }
                    elseif ($broken) { continue }
                    # the outline starts at its first Roman line (I.); lists before it are not part of it
                    if ($null -eq $cur -and $mem.kind -ne 'upperRoman') { continue }
                    if ($null -eq $cur) { $cur = New-Object System.Collections.Generic.List[object]; $regions.Add($cur) }
                    $cur.Add($mem)
                }
            }
            # an outline with one Roman line only (for example "I. Case Study" under Pre-lecture) is a list too, when its
            # line has the same style as the Roman lines of the full outlines in this document
            $romStyles = @{}
            foreach ($rg in $regions) { $nR0 = @($rg | Where-Object { $_.kind -eq 'upperRoman' }).Count; if ($nR0 -ge 2 -and $rg.Count -gt $nR0) { foreach ($x in @($rg | Where-Object { $_.kind -eq 'upperRoman' })) { $romStyles[[string](& $pStyleOf $x.p)] = $true } } }
            foreach ($rg in $regions) {
                $nRom = @($rg | Where-Object { $_.kind -eq 'upperRoman' }).Count
                $nTyped = @($rg | Where-Object { -not $_.real }).Count
                $lone = ($nRom -eq 1 -and $romStyles.ContainsKey([string](& $pStyleOf $rg[0].p)))
                if (-not $lone -and ($nRom -lt 2 -or $rg.Count -le $nRom)) { continue }
                # lines deeper than i. follow their parent line (the nearest line above that starts further left):
                # a) / 1) / (i) ... under a level-5 line go one level deeper each time, with no gap (a) = 6, the line under it = 7, ...)
                $stk = New-Object System.Collections.Generic.List[object]
                foreach ($mem in $rg) {
                    $lf = 0; $pr0 = ([string]$mem.eff).Split('|'); if ($pr0.Count -ge 1 -and $pr0[0] -match '^-?\d+$') { $lf = [int]$pr0[0] }
                    while ($stk.Count -gt 0 -and $stk[$stk.Count - 1].left -ge $lf) { $stk.RemoveAt($stk.Count - 1) }
                    $par = if ($stk.Count -gt 0) { $stk[$stk.Count - 1] } else { $null }
                    $base = [int]$mem.lv
                    if ($par -and $par.kind -eq $mem.kind) { $base = $par.lv }   # the same kind of number does not sit under itself: a line of the same list
                    elseif ($mem.kind -eq 'pDecimal') { $base = if ($par) { $par.lv + 1 } else { 7 } }
                    elseif ($par -and ($base -ge 5 -or $par.lv -ge 5) -and $base -le $par.lv) { $base = $par.lv + 1 }
                    if ($base -gt 8) { $base = 8 }
                    $mem.lv = $base
                    $stk.Add(@{ left = $lf; lv = $base; kind = $mem.kind })
                }
                $needs = @($rg | Where-Object { -not $_.real -or [int](WAttr (SSN $_.p 'w:pPr/w:numPr/w:ilvl' $nsm) 'val') -ne $_.lv }).Count
                if ($needs -eq 0) { continue }
                $uAbs = 1 + (@($num.SelectNodes('/w:numbering/w:abstractNum', $nnsm) | ForEach-Object { [int](WAttr $_ 'abstractNumId') }) + 0 | Measure-Object -Maximum).Maximum
                $uNum = 1 + (@($num.SelectNodes('/w:numbering/w:num', $nnsm) | ForEach-Object { [int](WAttr $_ 'numId') }) + 0 | Measure-Object -Maximum).Maximum
                $an = $num.CreateElement('w', 'abstractNum', $NS_W); Set-WAttr $an 'abstractNumId' ([string]$uAbs)
                $mt = New-W $num 'multiLevelType'; Set-WAttr $mt 'val' 'multilevel'; [void]$an.AppendChild($mt)
                $levelInd = @{}
                for ($d = 0; $d -le 8; $d++) {
                    $kd = if ($d -lt 8) { $ladderKinds[$d] } else { 'lowerLetter' }
                    # template: the most used real level of this kind; typed lines take the indent of their own paragraph
                    $mine = @($rg | Where-Object { $_.lv -eq $d })
                    $tpl = $null; $bestN = 0; $cnt = @{}
                    foreach ($x in @($mine | Where-Object { $_.real })) { $k0 = $x.fmt + '|' + $x.text + '|' + $x.ind; $cnt[$k0] = 1 + [int]$cnt[$k0]; if ($cnt[$k0] -gt $bestN) { $bestN = $cnt[$k0]; $tpl = $x } }
                    $fmtName = switch ($kd) { 'pLowerRoman' { 'lowerRoman' } 'pLowerLetter' { 'lowerLetter' } 'pDecimal' { 'decimal' } default { $kd } }
                    $txt = if ($kd -like 'p*') { '(%' + ($d + 1) + ')' } else { '%' + ($d + 1) + '.' }
                    $indL = 720 * ($d + 1) / 2; $hang = 360; $indNode = $null; $rPrSrc = $null
                    if ($tpl) {
                        if ($tpl.fmt) { $fmtName = [string]$tpl.fmt }   # the number format the lines of this level show
                        if ($tpl.text -match '^\(') { $txt = '(%' + ($d + 1) + ')' } elseif ($tpl.text -match '\)$') { $txt = '%' + ($d + 1) + ')' } else { $txt = '%' + ($d + 1) + '.' }
                        $indNode = SSN $tpl.node 'w:pPr/w:ind' $nnsm; $rPrSrc = SSN $tpl.node 'w:rPr' $nnsm
                    } elseif ($mine.Count -gt 0) {
                        # typed numbers only: the number looks as typed ("A." / "1)" / "(a)")
                        $pc = @{}; foreach ($x in $mine) { if ($x.tmpl) { $pc[$x.tmpl] = 1 + [int]$pc[$x.tmpl] } }
                        if ($pc.Count) { $best = ($pc.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 1).Key; $txt = if ($best -eq '(%)') { '(%' + ($d + 1) + ')' } else { '%' + ($d + 1) + $best.Substring(1) } }
                        $pp = $mine[0].p
                        $indNode = SSN $pp 'w:pPr/w:ind' $nsm
                        if (-not $indNode) { $sp0 = Get-ChainProps $info $snsm (& $pStyleOf $pp) 'pPr'; if ($sp0.ContainsKey('ind')) { $indNode = $sp0['ind'] } }
                    }
                    if ($indNode) { $v = WAttr $indNode 'left'; if (-not $v) { $v = WAttr $indNode 'start' }; $indL = if ($v) { [int]$v } else { 0 }; $h = WAttr $indNode 'hanging'; $hang = if ($h) { [int]$h } else { 0 }; $fl = WAttr $indNode 'firstLine'; if (-not $h -and $fl) { $indL += [int]$fl } }
                    $levelInd[$d] = (& $indOfNode $(if ($indNode) { $indNode } else { $null }))
                    $lv0 = New-W $num 'lvl'; Set-WAttr $lv0 'ilvl' ([string]$d)
                    # what follows the number: the most common one among the lines of this level (typed: the space or tab typed after it)
                    $nTab = 0; $nSp = 0; $nNo = 0
                    foreach ($x in $mine) {
                        if ($x.real) { if ((WAttr (SSN $x.node 'w:suff' $nnsm) 'val') -eq 'space') { $nSp++ } else { $nTab++ } }
                        else { $tt = Get-ParaText $x.p $nsm; $ch = if ($x.len -gt 0 -and $x.len -le $tt.Length) { $tt[$x.len - 1] } else { ' ' }; if ($ch -eq [char]9) { $nTab++ } elseif ($ch -eq ' ') { $nSp++ } elseif (Test-TabAfter $x.p $nsm $x.len) { $nTab++ } else { $nNo++ } }
                    }
                    $sfx = if ($nNo -gt $nSp -and $nNo -gt $nTab) { 'nothing' } elseif ($nSp -gt $nTab) { 'space' } elseif ($nTab -gt 0) { 'tab' } elseif ($hang -gt 0) { 'tab' } else { 'space' }
                    $jc = 'left'; if ($tpl) { $jv = WAttr (SSN $tpl.node 'w:lvlJc' $nnsm) 'val'; if ($jv) { $jc = $jv } }
                    foreach ($pair in @(@('start', '1'), @('numFmt', $fmtName), @('suff', $sfx), @('lvlText', $txt), @('lvlJc', $jc))) { $x = New-W $num $pair[0]; Set-WAttr $x 'val' $pair[1]; [void]$lv0.AppendChild($x) }
                    $lp = New-W $num 'pPr'
                    $ind = New-W $num 'ind'; Set-WAttr $ind 'left' ([string][int]$indL); if ($hang -gt 0) { Set-WAttr $ind 'hanging' ([string]$hang) } else { Set-WAttr $ind 'firstLine' '0' }; [void]$lp.AppendChild($ind); [void]$lv0.AppendChild($lp)
                    if ($rPrSrc) { [void]$lv0.AppendChild($num.ImportNode($rPrSrc, $true)) }
                    [void]$an.AppendChild($lv0)
                    $levelInd[$d] = ([string][int]$indL + '|' + [string][int]$hang + '|0')
                }
                $firstNum = $num.SelectSingleNode('/w:numbering/w:num', $nnsm)
                if ($firstNum) { [void]$num.DocumentElement.InsertBefore($an, $firstNum) } else { [void]$num.DocumentElement.AppendChild($an) }
                $nn = $num.CreateElement('w', 'num', $NS_W); Set-WAttr $nn 'numId' ([string]$uNum)
                $ai = New-W $num 'abstractNumId'; Set-WAttr $ai 'val' ([string]$uAbs); [void]$nn.AppendChild($ai)
                $cleanup = $num.SelectSingleNode('/w:numbering/w:numIdMacAtCleanup', $nnsm)
                if ($cleanup) { [void]$num.DocumentElement.InsertBefore($nn, $cleanup) } else { [void]$num.DocumentElement.AppendChild($nn) }
                foreach ($mem in $rg) {
                    $p = $mem.p
                    $curInd = $null
                    $pPr = $p.SelectSingleNode('w:pPr', $nsm); if (-not $pPr) { $pPr = New-W $doc 'pPr'; [void]$p.PrependChild($pPr) }
                    $di = $pPr.SelectSingleNode('w:ind', $nsm)
                    if (-not $mem.real) {
                        $script:TypedRemoved[$p] = (Get-ParaText $p $nsm).Substring(0, $mem.len)
                        Remove-LeadingChars $p $nsm $mem.len
                        $fixedTyped++
                    }
                    foreach ($x in @($pPr.SelectNodes('w:numPr', $nsm))) { [void]$pPr.RemoveChild($x) }
                    $pn = New-W $doc 'numPr'
                    $il = New-W $doc 'ilvl'; Set-WAttr $il 'val' ([string]$mem.lv); [void]$pn.AppendChild($il)
                    $ni = New-W $doc 'numId'; Set-WAttr $ni 'val' ([string]$uNum); [void]$pn.AppendChild($ni)
                    [void]$pPr.AppendChild($pn); Sort-Kids $pPr $PPR_ORDER
                    # a direct indent that equals the level's indent is not needed; a different one stays (the page looks the same)
                    if ($di -and $di.ParentNode) { [void]$pPr.RemoveChild($di) }
                    if ($mem.eff -ne $levelInd[$mem.lv] -and $mem.effNode) { [void]$pPr.AppendChild($doc.ImportNode($mem.effNode, $true)); Sort-Kids $pPr $PPR_ORDER }
                    $fixedOut++; $outMember[$p] = $true
                }
            }
            if ($fixedOut) { $report.Add("Lists: $fixedOut lecture outline line(s) put on the fixed list levels in one real list (I = level 1, A = level 2, 1 = level 3, a = level 4, i = level 5, (a) = level 6, (i) = level 7, (1) = level 8)" + $(if ($fixedTyped) { " - $fixedTyped typed Roman line(s) (I. / II. ...) made real list items" } else { '' }) + " - same numbers shown") }
        }

        # ---- 3g. question-and-answer lists under a sub-heading (Review Question Answers, Discussion Question Answers ...):
        #      the numbered items are list level 1 and the bullets right under a numbered item are level 2 (LOUT / LPLN / LPxx).
        #      Only the level changes: every number and bullet looks the same.
        $qaNum = 0; $qaBul = 0
        if ($script:Prof -and $script:Prof.ladder -and $num) {
            $q2n = @{}; foreach ($n in $num.SelectNodes('/w:numbering/w:num', $nnsm)) { $q2n[(WAttr $n 'numId')] = $n }
            $q2a = @{}; foreach ($a in $num.SelectNodes('/w:numbering/w:abstractNum', $nnsm)) { $q2a[(WAttr $a 'abstractNumId')] = $a }
            $qNumOf = {
                param($p)
                $pn = $p.SelectSingleNode('w:pPr/w:numPr', $nsm); $sn = Get-StyleChainValue $info (& $pStyleOf $p) 'numPr'
                $nid = WAttr (SSN $pn 'w:numId' $nsm) 'val'; $il = WAttr (SSN $pn 'w:ilvl' $nsm) 'val'
                if (-not $nid -and $sn) { $nid = WAttr (SSN $sn 'w:numId' $snsm) 'val'; if (-not $il) { $il = WAttr (SSN $sn 'w:ilvl' $snsm) 'val' } }
                if (-not $il) { $il = '0' }
                if (-not $nid -or $nid -eq '0' -or -not $q2n.ContainsKey($nid)) { return $null }
                $ab = WAttr (SSN $q2n[$nid] 'w:abstractNumId' $nnsm) 'val'
                $lvN = $q2n[$nid].SelectSingleNode('w:lvlOverride[@w:ilvl="' + $il + '"]/w:lvl', $nnsm)
                if (-not $lvN -and $q2a.ContainsKey($ab)) { $lvN = $q2a[$ab].SelectSingleNode('w:lvl[@w:ilvl="' + $il + '"]', $nnsm) }
                $fm = if ($lvN) { [string](WAttr (SSN $lvN 'w:numFmt' $nnsm) 'val') } else { '' }
                return @{ nid = $nid; il = [int]$il; bullet = ($fm -eq 'bullet'); none = ($fm -eq 'none' -or $fm -eq ''); ab = $ab }
            }
            # every paragraph of the document that uses a list
            $useOf = @{}
            foreach ($p in $paras) { if (-not $p.ParentNode) { continue }; $q = & $qNumOf $p; if ($q) { if (-not $useOf.ContainsKey($q.nid)) { $useOf[$q.nid] = New-Object System.Collections.Generic.List[object] }; $useOf[$q.nid].Add(@{ p = $p; q = $q }) } }
            # the sections: paragraphs between two headings, outside the lecture outline and outside tables / text boxes
            # only sections whose heading is about questions / answers (Review Question Answers, Discussion Questions, Quiz ...)
            $qaRx = '(?i)\b(questions?|answers?|quiz|q\s*&\s*a)\b'
            $sections = New-Object System.Collections.Generic.List[object]; $sec = New-Object System.Collections.Generic.List[object]; $secOn = $false
            foreach ($p in $paras) {
                if (-not $p.ParentNode) { continue }
                if (& $isHeadPara $p) { $ht0 = (Get-ParaText $p $nsm).Trim(); if (-not $ht0) { continue }; if ($sec.Count) { $sections.Add($sec) }; $sec = New-Object System.Collections.Generic.List[object]; $secOn = ($ht0 -match $qaRx -and $ht0.Length -le 80); continue }
                if (-not $secOn) { continue }
                if (& $inBox $p) { continue }
                if ($outMember.ContainsKey($p)) { if ($sec.Count) { $sections.Add($sec) }; $sec = New-Object System.Collections.Generic.List[object]; $secOn = $false; continue }
                $q = & $qNumOf $p; if (-not $q -or $q.none) { continue }
                $sec.Add(@{ p = $p; q = $q })
            }
            if ($sec.Count) { $sections.Add($sec) }
            $shiftWant = @{}   # numId -> how many levels it moves (negative = up)
            $badNid = @{}
            foreach ($sc in $sections) {
                $nums = @($sc | Where-Object { -not $_.q.bullet }); if ($nums.Count -eq 0) { continue }
                # numbered items: the outermost numbered level of each list in this section becomes level 1
                $minOf = @{}; foreach ($x in $nums) { if (-not $minOf.ContainsKey($x.q.nid) -or $x.q.il -lt $minOf[$x.q.nid]) { $minOf[$x.q.nid] = $x.q.il } }
                foreach ($k in $minOf.Keys) { $d0 = - $minOf[$k]; if ($shiftWant.ContainsKey($k) -and $shiftWant[$k] -ne $d0) { $badNid[$k] = $true } else { $shiftWant[$k] = $d0 } }
                # bullets right under a numbered item: one level deeper than that item
                $lastNumLv = $null
                foreach ($x in $sc) {
                    if (-not $x.q.bullet) { $lastNumLv = $x.q.il + [int]$shiftWant[$x.q.nid]; continue }
                    if ($null -eq $lastNumLv) { continue }
                    if ($minOf.ContainsKey($x.q.nid)) { continue }   # a bullet level of a numbered list moves with that list
                    $now = $x.q.il; $want = $lastNumLv + 1
                    if ($now -ge $want) { continue }
                    $d1 = $want - $now
                    if ($shiftWant.ContainsKey($x.q.nid) -and $shiftWant[$x.q.nid] -ne $d1) { $badNid[$x.q.nid] = $true } else { $shiftWant[$x.q.nid] = $d1 }
                }
            }
            foreach ($nid in @($shiftWant.Keys)) {
                $k = [int]$shiftWant[$nid]
                if ($k -eq 0 -or $badNid.ContainsKey($nid) -or -not $useOf.ContainsKey($nid)) { continue }
                # only when every line of that list moves the same way and stays between level 1 and 9
                $okAll = $true
                foreach ($u in $useOf[$nid]) { $ni = $u.q.il + $k; if ($ni -lt 0 -or $ni -gt 8 -or $outMember.ContainsKey($u.p) -or (& $inBox $u.p)) { $okAll = $false; break } }
                if (-not $okAll) { continue }
                # a copy of the list's definition with every level moved by k (so the numbers and bullets look the same)
                $ab = WAttr (SSN $q2n[$nid] 'w:abstractNumId' $nnsm) 'val'; if (-not $q2a.ContainsKey($ab)) { continue }
                $cl = $q2a[$ab].CloneNode($true)
                $newAb = 1 + (@($num.SelectNodes('/w:numbering/w:abstractNum', $nnsm) | ForEach-Object { [int](WAttr $_ 'abstractNumId') }) + 0 | Measure-Object -Maximum).Maximum
                Set-WAttr $cl 'abstractNumId' ([string]$newAb)
                $ns0 = SSN $cl 'w:nsid' $nnsm; if ($ns0) { Set-WAttr $ns0 'val' ('{0:X8}' -f (Get-Random -Minimum 268435456 -Maximum 2147483647)) }
                foreach ($nm0 in @($cl.SelectNodes('w:numStyleLink|w:styleLink', $nnsm))) { [void]$cl.RemoveChild($nm0) }
                $lvls = @($cl.SelectNodes('w:lvl', $nnsm))
                foreach ($lv in $lvls) {
                    $oi = [int](WAttr $lv 'ilvl'); $ni = $oi + $k
                    if ($ni -lt 0 -or $ni -gt 8) { [void]$cl.RemoveChild($lv); continue }
                    Set-WAttr $lv 'ilvl' ([string]$ni)
                    $lt = SSN $lv 'w:lvlText' $nnsm
                    if ($lt) { $v = [string](WAttr $lt 'val'); $v = [regex]::Replace($v, '%(\d)', { param($mm) $j = [int]$mm.Groups[1].Value + $k; if ($j -lt 1 -or $j -gt 9) { '' } else { '%' + $j } }); Set-WAttr $lt 'val' $v }
                }
                # the levels that are now empty get a copy of the nearest level
                $have = @{}; foreach ($lv in @($cl.SelectNodes('w:lvl', $nnsm))) { $have[[int](WAttr $lv 'ilvl')] = $lv }
                for ($d = 0; $d -le 8; $d++) {
                    if ($have.ContainsKey($d)) { continue }
                    $src = $null; for ($e = 0; $e -le 8 -and -not $src; $e++) { foreach ($c in @(($d + $e), ($d - $e))) { if ($have.ContainsKey($c)) { $src = $have[$c]; break } } }
                    if (-not $src) { continue }
                    $cp = $src.CloneNode($true); Set-WAttr $cp 'ilvl' ([string]$d)
                    $lt = SSN $cp 'w:lvlText' $nnsm; if ($lt -and (WAttr $lt 'val') -match '%\d') { Set-WAttr $lt 'val' ([regex]::Replace([string](WAttr $lt 'val'), '%\d', ('%' + ($d + 1)))) }
                    $have[$d] = $cp
                }
                foreach ($lv in @($cl.SelectNodes('w:lvl', $nnsm))) { [void]$cl.RemoveChild($lv) }
                for ($d = 0; $d -le 8; $d++) { if ($have.ContainsKey($d)) { [void]$cl.AppendChild($have[$d]) } }
                $firstNum = $num.SelectSingleNode('/w:numbering/w:num', $nnsm)
                if ($firstNum) { [void]$num.DocumentElement.InsertBefore($cl, $firstNum) } else { [void]$num.DocumentElement.AppendChild($cl) }
                $q2a[[string]$newAb] = $cl
                Set-WAttr (SSN $q2n[$nid] 'w:abstractNumId' $nnsm) 'val' ([string]$newAb)
                foreach ($ov in @($q2n[$nid].SelectNodes('w:lvlOverride', $nnsm))) { $ni = [int](WAttr $ov 'ilvl') + $k; if ($ni -lt 0 -or $ni -gt 8) { [void]$q2n[$nid].RemoveChild($ov) } else { Set-WAttr $ov 'ilvl' ([string]$ni) } }
                foreach ($u in $useOf[$nid]) {
                    $p = $u.p
                    $pPr = $p.SelectSingleNode('w:pPr', $nsm); if (-not $pPr) { $pPr = New-W $doc 'pPr'; [void]$p.PrependChild($pPr) }
                    foreach ($x in @($pPr.SelectNodes('w:numPr', $nsm))) { [void]$pPr.RemoveChild($x) }
                    $pn = New-W $doc 'numPr'
                    $il = New-W $doc 'ilvl'; Set-WAttr $il 'val' ([string]($u.q.il + $k)); [void]$pn.AppendChild($il)
                    $ni2 = New-W $doc 'numId'; Set-WAttr $ni2 'val' $nid; [void]$pn.AppendChild($ni2)
                    [void]$pPr.AppendChild($pn); Sort-Kids $pPr $PPR_ORDER
                    if ($u.q.bullet) { $qaBul++ } else { $qaNum++ }
                }
            }
            if ($qaNum + $qaBul) { $report.Add("Lists: question / answer lists under sub-headings - $qaNum numbered item(s) put on list level 1 and $qaBul bullet(s) under them one level deeper (numbers and bullets look the same)") }
        }

        # ---- 3h. every list that comes after a heading: the outermost list line is level 1, the lines under it level 2,
        #      level 3 ... (one level deeper each time, no gap), however many levels there are. Which line sits under which is
        #      read from where the text starts on the page. Only the level changes: every number and bullet looks the same.
        $genMoved = 0
        if ($num) {
            $g2n = @{}; foreach ($n in $num.SelectNodes('/w:numbering/w:num', $nnsm)) { $g2n[(WAttr $n 'numId')] = $n }
            $g2a = @{}; foreach ($a in $num.SelectNodes('/w:numbering/w:abstractNum', $nnsm)) { $g2a[(WAttr $a 'abstractNumId')] = $a }
            $gInfo = {
                param($p)
                $pn = $p.SelectSingleNode('w:pPr/w:numPr', $nsm); $sn = Get-StyleChainValue $info (& $pStyleOf $p) 'numPr'
                $nid = WAttr (SSN $pn 'w:numId' $nsm) 'val'; $il = WAttr (SSN $pn 'w:ilvl' $nsm) 'val'
                if (-not $nid -and $sn) { $nid = WAttr (SSN $sn 'w:numId' $snsm) 'val'; if (-not $il) { $il = WAttr (SSN $sn 'w:ilvl' $snsm) 'val' } }
                if (-not $il) { $il = '0' }
                if (-not $nid -or $nid -eq '0' -or -not $g2n.ContainsKey($nid)) { return $null }
                $ab = WAttr (SSN $g2n[$nid] 'w:abstractNumId' $nnsm) 'val'
                $lvN = $g2n[$nid].SelectSingleNode('w:lvlOverride[@w:ilvl="' + $il + '"]/w:lvl', $nnsm)
                if (-not $lvN -and $g2a.ContainsKey($ab)) { $lvN = $g2a[$ab].SelectSingleNode('w:lvl[@w:ilvl="' + $il + '"]', $nnsm) }
                $fm = if ($lvN) { [string](WAttr (SSN $lvN 'w:numFmt' $nnsm) 'val') } else { '' }
                $lt = if ($lvN) { [string](WAttr (SSN $lvN 'w:lvlText' $nnsm) 'val') } else { '' }
                # where the text starts: the paragraph's own indent, else the list level's, else the style's
                $en = SSN $p 'w:pPr/w:ind' $nsm
                if (-not $en -and $lvN) { $en = SSN $lvN 'w:pPr/w:ind' $nnsm }
                if (-not $en) { $sp1 = Get-ChainProps $info $snsm (& $pStyleOf $p) 'pPr'; if ($sp1.ContainsKey('ind')) { $en = $sp1['ind'] } }
                $lf = 0; if ($en) { $v = WAttr $en 'left'; if (-not $v) { $v = WAttr $en 'start' }; if ($v -match '^-?\d+$') { $lf = [int]$v } }
                return @{ nid = $nid; il = [int]$il; ab = $ab; left = $lf; hidden = ($fm -eq 'none' -or $fm -eq '' -or ($fm -ne 'bullet' -and -not ($lt -match '%\d'))) }
            }
            $gUse = @{}; $gSkipNid = @{}; $gWant = @{}
            $stack = New-Object System.Collections.Generic.List[object]
            foreach ($p in $paras) {
                if (-not $p.ParentNode) { continue }
                $t = Get-ParaText $p $nsm
                $q = & $gInfo $p
                if (& $isHeadPara $p) { if ($t.Trim()) { $stack.Clear() }; if ($q) { $gSkipNid[$q.nid] = $true }; continue }
                if ((& $inBox $p) -or $outMember.ContainsKey($p)) { if ($q) { $gSkipNid[$q.nid] = $true }; continue }
                if (-not $q -and $t.Trim() -and $t -match '^\s*(\(?([0-9]{1,3}|[a-zA-Z]|[ivxlcIVXLC]{1,6})[\.\)])\s*\S') {
                    # a line with a number typed by hand ("(1)Carefully ...", "a. ...") counts as a line of the outline: a list under it sits deeper
                    $en0 = SSN $p 'w:pPr/w:ind' $nsm; if (-not $en0) { $sp0 = Get-ChainProps $info $snsm (& $pStyleOf $p) 'pPr'; if ($sp0.ContainsKey('ind')) { $en0 = $sp0['ind'] } }
                    $lf0 = 0; if ($en0) { $v0 = WAttr $en0 'left'; if (-not $v0) { $v0 = WAttr $en0 'start' }; if ($v0 -match '^-?\d+$') { $lf0 = [int]$v0 } }
                    while ($stack.Count -gt 0 -and $stack[$stack.Count - 1].left -gt $lf0 + 30) { $stack.RemoveAt($stack.Count - 1) }
                    if ($stack.Count -gt 0 -and [math]::Abs($stack[$stack.Count - 1].left - $lf0) -le 30) { $stack[$stack.Count - 1] = @{ left = $lf0; dep = $stack[$stack.Count - 1].dep } }
                    else { $stack.Add(@{ left = $lf0; dep = $stack.Count }) }
                    continue
                }
                if (-not $q) { if ($t.Trim()) { $stack.Clear() }; continue }
                if ($q.hidden) { $gSkipNid[$q.nid] = $true; continue }
                if (-not $t.Trim()) { continue }
                # the line's level: under the nearest line above that starts further left (a small difference counts as the same place)
                while ($stack.Count -gt 0 -and $stack[$stack.Count - 1].left -gt $q.left + 30) { $stack.RemoveAt($stack.Count - 1) }
                if ($stack.Count -gt 0 -and [math]::Abs($stack[$stack.Count - 1].left - $q.left) -le 30) { $dep = $stack[$stack.Count - 1].dep; $stack[$stack.Count - 1] = @{ left = $q.left; dep = $dep } }
                else { $dep = $stack.Count; $stack.Add(@{ left = $q.left; dep = $dep }) }
                if ($dep -gt 8) { $dep = 8 }
                if (-not $gUse.ContainsKey($q.nid)) { $gUse[$q.nid] = New-Object System.Collections.Generic.List[object]; $gWant[$q.nid] = @{} }
                $gUse[$q.nid].Add(@{ p = $p; q = $q; dep = $dep })
                $mp = $gWant[$q.nid]
                if ($mp.ContainsKey($q.il) -and $mp[$q.il] -ne $dep) { $gSkipNid[$q.nid] = $true } else { $mp[$q.il] = $dep }
            }
            foreach ($nid in @($gUse.Keys)) {
                if ($gSkipNid.ContainsKey($nid)) { continue }
                $mp = $gWant[$nid]
                $same = $true; foreach ($o in $mp.Keys) { if ($mp[$o] -ne $o) { $same = $false } }; if ($same) { continue }
                # two levels of the list must not land on the same level
                $tgtSeen = @{}; $clash = $false; foreach ($o in $mp.Keys) { if ($tgtSeen.ContainsKey($mp[$o])) { $clash = $true }; $tgtSeen[$mp[$o]] = $true }; if ($clash) { continue }
                # the list must not be used anywhere else (another part of the document, a table, a numbered heading)
                $cnt = 0; foreach ($p in $paras) { if ($p.ParentNode) { $q0 = & $gInfo $p; if ($q0 -and $q0.nid -eq $nid) { $cnt++ } } }
                if ($cnt -ne $gUse[$nid].Count) { continue }
                $ab = WAttr (SSN $g2n[$nid] 'w:abstractNumId' $nnsm) 'val'; if (-not $g2a.ContainsKey($ab)) { continue }
                $src = $g2a[$ab]
                $cl = $src.CloneNode($true)
                $newAb = 1 + (@($num.SelectNodes('/w:numbering/w:abstractNum', $nnsm) | ForEach-Object { [int](WAttr $_ 'abstractNumId') }) + 0 | Measure-Object -Maximum).Maximum
                Set-WAttr $cl 'abstractNumId' ([string]$newAb)
                $ns0 = SSN $cl 'w:nsid' $nnsm; if ($ns0) { Set-WAttr $ns0 'val' ('{0:X8}' -f (Get-Random -Minimum 268435456 -Maximum 2147483647)) }
                foreach ($nm0 in @($cl.SelectNodes('w:numStyleLink|w:styleLink', $nnsm))) { [void]$cl.RemoveChild($nm0) }
                $oldL = @{}; foreach ($lv in @($cl.SelectNodes('w:lvl', $nnsm))) { $oldL[[int](WAttr $lv 'ilvl')] = $lv; [void]$cl.RemoveChild($lv) }
                # where a level goes: as asked for the levels in use, the others keep their distance to the nearest level in use
                $mapAll = @{}
                for ($o = 0; $o -le 8; $o++) {
                    if ($mp.ContainsKey($o)) { $mapAll[$o] = $mp[$o]; continue }
                    $near = $null; foreach ($k in $mp.Keys) { if ($null -eq $near -or [math]::Abs($k - $o) -lt [math]::Abs($near - $o)) { $near = $k } }
                    $mapAll[$o] = $o + ($mp[$near] - $near)
                }
                $have = @{}
                foreach ($o in ($mp.Keys | Sort-Object)) {
                    if (-not $oldL.ContainsKey($o)) { continue }
                    $lv = $oldL[$o].CloneNode($true); $n0 = $mp[$o]; Set-WAttr $lv 'ilvl' ([string]$n0)
                    $lt = SSN $lv 'w:lvlText' $nnsm
                    if ($lt) { $v = [string](WAttr $lt 'val'); $v = [regex]::Replace($v, '%(\d)', { param($mm) $j = [int]$mm.Groups[1].Value - 1; $nj = if ($mapAll.ContainsKey($j)) { $mapAll[$j] } else { $j }; if ($nj -lt 0 -or $nj -gt 8) { '' } else { '%' + ($nj + 1) } }); Set-WAttr $lt 'val' $v }
                    $have[$n0] = $lv
                }
                foreach ($o in ($oldL.Keys | Sort-Object)) {
                    if ($mp.ContainsKey($o)) { continue }
                    $n0 = $mapAll[$o]; if ($n0 -lt 0 -or $n0 -gt 8 -or $have.ContainsKey($n0)) { continue }
                    $lv = $oldL[$o].CloneNode($true); Set-WAttr $lv 'ilvl' ([string]$n0)
                    $lt = SSN $lv 'w:lvlText' $nnsm
                    if ($lt) { $v = [string](WAttr $lt 'val'); $v = [regex]::Replace($v, '%(\d)', { param($mm) $j = [int]$mm.Groups[1].Value - 1; $nj = if ($mapAll.ContainsKey($j)) { $mapAll[$j] } else { $j }; if ($nj -lt 0 -or $nj -gt 8) { '' } else { '%' + ($nj + 1) } }); Set-WAttr $lt 'val' $v }
                    $have[$n0] = $lv
                }
                for ($d = 0; $d -le 8; $d++) {
                    if ($have.ContainsKey($d)) { continue }
                    $srcL = $null; for ($e = 1; $e -le 8 -and -not $srcL; $e++) { foreach ($c in @(($d - $e), ($d + $e))) { if ($have.ContainsKey($c) -and -not $srcL) { $srcL = $have[$c] } } }
                    if (-not $srcL) { continue }
                    $cp = $srcL.CloneNode($true); Set-WAttr $cp 'ilvl' ([string]$d)
                    $lt = SSN $cp 'w:lvlText' $nnsm; if ($lt -and (WAttr $lt 'val') -match '%\d') { Set-WAttr $lt 'val' ([regex]::Replace([string](WAttr $lt 'val'), '%\d', ('%' + ($d + 1)))) }
                    $have[$d] = $cp
                }
                for ($d = 0; $d -le 8; $d++) { if ($have.ContainsKey($d)) { [void]$cl.AppendChild($have[$d]) } }
                $firstNum = $num.SelectSingleNode('/w:numbering/w:num', $nnsm)
                if ($firstNum) { [void]$num.DocumentElement.InsertBefore($cl, $firstNum) } else { [void]$num.DocumentElement.AppendChild($cl) }
                $g2a[[string]$newAb] = $cl
                Set-WAttr (SSN $g2n[$nid] 'w:abstractNumId' $nnsm) 'val' ([string]$newAb)
                foreach ($ov in @($g2n[$nid].SelectNodes('w:lvlOverride', $nnsm))) { $o = [int](WAttr $ov 'ilvl'); $n0 = $mapAll[$o]; if ($null -eq $n0 -or $n0 -lt 0 -or $n0 -gt 8) { [void]$g2n[$nid].RemoveChild($ov) } else { Set-WAttr $ov 'ilvl' ([string]$n0) } }
                foreach ($u in $gUse[$nid]) {
                    $p = $u.p
                    $pPr = $p.SelectSingleNode('w:pPr', $nsm); if (-not $pPr) { $pPr = New-W $doc 'pPr'; [void]$p.PrependChild($pPr) }
                    foreach ($x in @($pPr.SelectNodes('w:numPr', $nsm))) { [void]$pPr.RemoveChild($x) }
                    $pn = New-W $doc 'numPr'
                    $il = New-W $doc 'ilvl'; Set-WAttr $il 'val' ([string]$mp[$u.q.il]); [void]$pn.AppendChild($il)
                    $ni2 = New-W $doc 'numId'; Set-WAttr $ni2 'val' $nid; [void]$pn.AppendChild($ni2)
                    [void]$pPr.AppendChild($pn); Sort-Kids $pPr $PPR_ORDER
                    if ($mp[$u.q.il] -ne $u.q.il) { $genMoved++ }
                }
                # a list whose first line now sits on a deeper level: the levels above it start at 1 (so the first line on level 1 shows 1.)
                $firstLv = [int]$mp[$gUse[$nid][0].q.il]
                for ($lo = 0; $lo -lt $firstLv; $lo++) {
                    if ($g2n[$nid].SelectSingleNode('w:lvlOverride[@w:ilvl="' + $lo + '"]', $nnsm)) { continue }
                    $lov = New-W $num 'lvlOverride'; Set-WAttr $lov 'ilvl' ([string]$lo); $sov = New-W $num 'startOverride'; Set-WAttr $sov 'val' '1'; [void]$lov.AppendChild($sov); [void]$g2n[$nid].AppendChild($lov)
                }
            }
            if ($genMoved) { $report.Add("Lists: $genMoved list line(s) after a heading put on the right level (the first list after a heading is level 1, each sublist one level deeper - numbers and bullets look the same)") }
        }

        # ---- checks the tool reports but does not change
        $prevH = 0
        foreach ($p in $paras) {
            $sid = & $pStyleOf $p
            if (-not $info.ContainsKey($sid) -or -not (Test-BuiltinHeading $info[$sid].name)) { continue }
            $txt = (Get-ParaText $p $nsm).Trim(); if (-not $txt) { continue }
            $h = [int]($info[$sid].name -replace '\D', '')
            if ($h -gt $prevH + 1) { $report.Add("CHECK: heading '" + $txt + "' is Heading $h but the heading before it is " + $(if ($prevH) { "Heading $prevH" } else { 'none' }) + " (a heading level is skipped)") }
            $prevH = $h
        }
        $fake = New-Object System.Collections.Generic.List[object]; $run = New-Object System.Collections.Generic.List[object]
        foreach ($p in $paras) {
            if (-not $p.ParentNode) { continue }
            $txt = Get-ParaText $p $nsm
            $hasNum = $p.SelectSingleNode('w:pPr/w:numPr/w:numId[@w:val!="0"]', $nsm) -or (Get-StyleChainValue $info (& $pStyleOf $p) 'numPr')
            if (-not $hasNum -and $txt -match '^\s*([\u2022\u25CF\u25AA\u25A0\u2013\u2014\-\*\u00B7]|\d{1,2}[\.\)]|[a-z][\.\)])[\s\t]') { $run.Add($p) }
            elseif ($txt.Trim()) { if ($run.Count -ge 2) { $fake.Add($run.ToArray()) }; $run = New-Object System.Collections.Generic.List[object] }
        }
        if ($run.Count -ge 2) { $fake.Add($run.ToArray()) }
        foreach ($f in $fake) { $report.Add("CHECK: " + $f.Count + " paragraphs starting '" + ((Get-ParaText $f[0] $nsm).Trim() -replace '^(.{50}).+$', '$1...') + "' look like a list typed by hand (bullets or numbers typed as text, not a real Word list)") }

        # ---- 4. document title
        if ($titleText) {
            $coreText = Read-Entry $zip 'docProps/core.xml'
            if ($coreText) {
                $core = New-XmlDoc $coreText; $cnsm = New-Ns $core
                $t = $core.SelectSingleNode('//dc:title', $cnsm)
                if (-not $t) { $t = $core.CreateElement('dc', 'title', $NS_DC); [void]$core.DocumentElement.PrependChild($t) }
                if ($t.InnerText -ne $titleText) {
                    $t.InnerText = $titleText
                    Write-Entry $zip 'docProps/core.xml' $core.OuterXml
                    $report.Add("Document title set to '" + $titleText + "'")
                }
            }
        }

        # ---- 5. running heads: STYLEREF fields that point to a style that is no longer used become plain text
        if ($refText.Count -gt 0) {
            foreach ($ent in @($zip.Entries | Where-Object { $_.FullName -match '^word/(header|footer)\d*\.xml$' } | ForEach-Object { $_.FullName })) {
                $hd = New-XmlDoc (Read-Entry $zip $ent); $hn = New-Ns $hd; $changed = $false
                foreach ($hp in @($hd.SelectNodes('//w:p', $hn))) {
                    $runs = @($hp.SelectNodes('.//w:r', $hn))
                    $i = 0
                    while ($i -lt $runs.Count) {
                        $fc = $runs[$i].SelectSingleNode('w:fldChar', $hn)
                        if (-not $fc -or (WAttr $fc 'fldCharType') -ne 'begin') { $i++; continue }
                        $instr = ''; $j = $i + 1; $sep = -1; $end = -1
                        while ($j -lt $runs.Count) {
                            $f2 = $runs[$j].SelectSingleNode('w:fldChar', $hn)
                            if ($f2 -and (WAttr $f2 'fldCharType') -eq 'separate') { $sep = $j }
                            elseif ($f2 -and (WAttr $f2 'fldCharType') -eq 'end') { $end = $j; break }
                            elseif ($sep -lt 0) { $it = $runs[$j].SelectSingleNode('w:instrText', $hn); if ($it) { $instr += $it.InnerText } }
                            $j++
                        }
                        if ($end -lt 0) { break }
                        $mm = [regex]::Match($instr, '^\s*STYLEREF\s+"?([^"\\]+?)"?\s*(\\|$)')
                        if ($mm.Success -and $refText.ContainsKey($mm.Groups[1].Value.Trim())) {
                            $txt = $refText[$mm.Groups[1].Value.Trim()]
                            $result = @(); if ($sep -ge 0) { $result = @($runs[($sep + 1)..($end - 1)] | Where-Object { $_ -and $_.SelectSingleNode('w:t', $hn) }) }
                            if ($result.Count -eq 0) {
                                $nr = $runs[$i].CloneNode($true); foreach ($x in @($nr.SelectNodes('w:fldChar', $hn))) { [void]$nr.RemoveChild($x) }
                                $t = New-W $hd 't'; [void]$t.SetAttribute('xml:space', 'preserve'); $t.InnerText = $txt; [void]$nr.AppendChild($t)
                                [void]$runs[$i].ParentNode.InsertBefore($nr, $runs[$i]); $result = @($nr)
                            } else {
                                $first = $true
                                foreach ($rr in $result) { $t = $rr.SelectSingleNode('w:t', $hn); if ($first) { $t.InnerText = $txt; [void]$t.SetAttribute('xml:space', 'preserve'); $first = $false } else { $t.InnerText = '' } }
                            }
                            for ($k = $i; $k -le $end; $k++) { if ($result -notcontains $runs[$k] -and $runs[$k].ParentNode) { [void]$runs[$k].ParentNode.RemoveChild($runs[$k]) } }
                            $changed = $true
                            $report.Add("Running head: the reference to style '" + $mm.Groups[1].Value.Trim() + "' replaced by its text '" + $txt + "'")
                        }
                        $i = $end + 1
                    }
                }
                if ($changed) { Write-Entry $zip $ent $hd.OuterXml }
            }
        }

        Write-Host ('    ' + 'Safety check: comparing every paragraph with the original...') -ForegroundColor DarkGray
        # ---- safety check: the text must be exactly the same (only typed list numbers may have become real
        #      numbering); any list number / bullet the reader sees that changed is listed to check
        $absorbedSet = @{}; foreach ($h in $script:Absorbed.Keys) { foreach ($x in $script:Absorbed[$h]) { $absorbedSet[$x] = $true } }
        foreach ($p in $paras) {
            if ($absorbedSet.ContainsKey($p)) { continue }
            $before = $textBefore[$p]; $after = Get-ParaText $p $nsm
            $expected = $before
            if ($script:TypedRemoved.ContainsKey($p)) { $expected = $before.Substring($script:TypedRemoved[$p].Length) }
            if ($script:Absorbed.ContainsKey($p)) { foreach ($x in $script:Absorbed[$p]) { $expected += ' ' + $textBefore[$x] } }
            if ($after -ne $expected) { throw ("Safety check failed - the text of a paragraph would change ('" + $before.Trim() + "'). Nothing was saved.") }
        }
        $live = @($paras | Where-Object { -not $absorbedSet.ContainsKey($_) })
        $labelsAfter = Get-ListLabels $live $nsm $sty $snsm $num $nnsm $defStyle
        $changedLabels = @()
        foreach ($p in $live) {
            if ($script:MarkerAdded.ContainsKey($p)) { continue }
            $bt = $textBefore[$p]; if ($script:Absorbed.ContainsKey($p)) { foreach ($x in $script:Absorbed[$p]) { $bt += $textBefore[$x] } }
            $vb = (([string]$labelsBefore[$p]) + $bt) -replace '\s', ''
            $va = (([string]$labelsAfter[$p]) + (Get-ParaText $p $nsm)) -replace '\s', ''
            if ($vb -ne $va) { $changedLabels += ("'" + ((Get-ParaText $p $nsm).Trim() -replace '^(.{60}).+$', '$1...') + "': shown as '" + ([string]$labelsBefore[$p] + ' ' + $(if ($script:TypedRemoved.ContainsKey($p)) { $script:TypedRemoved[$p].Trim() } else { '' })).Trim() + "' before, '" + ([string]$labelsAfter[$p]).Trim() + "' now") }
        }
        if ($changedLabels.Count -eq 0) { $report.Add('Safety check: all text is unchanged, and every list number and bullet looks exactly as before.') }
        elseif ($script:Format -eq 'LOUT2') { $report.Add('Safety check: all text is unchanged. ' + $changedLabels.Count + ' list number(s) are set back to the typed numbers by the look check below.') }
        else {
            $report.Add('Safety check: all text is unchanged. ' + $changedLabels.Count + ' list number(s) / bullet(s) look different now:')
            foreach ($c in ($changedLabels | Select-Object -First 40)) { $report.Add('CHECK: ' + $c) }
            if ($changedLabels.Count -gt 40) { $report.Add('CHECK: ... and ' + ($changedLabels.Count - 40) + ' more') }
        }

        # ---- the team's structure (headings, real bullets, lecture-outline lists)
        $numRef = [ref]$num; $nnsmRef = [ref]$nnsm
        Invoke-TeamFormat $doc $nsm $sty $snsm $numRef $nnsmRef $info $defStyle $report
        $num = $numRef.Value; $nnsm = $nnsmRef.Value
        Write-Entry $zip 'word/document.xml' $doc.OuterXml
        Write-Entry $zip 'word/styles.xml' $sty.OuterXml
        if ($num) { Write-Entry $zip 'word/numbering.xml' $num.OuterXml }
        if ($script:NewNumbering) {
            # a document that had no lists at all: register the new numbering part
            $ct = New-XmlDoc (Read-Entry $zip '[Content_Types].xml')
            if (-not ($ct.DocumentElement.ChildNodes | Where-Object { $_.LocalName -eq 'Override' -and $_.GetAttribute('PartName') -eq '/word/numbering.xml' })) {
                $o = $ct.CreateElement('Override', $ct.DocumentElement.NamespaceURI); [void]$o.SetAttribute('PartName', '/word/numbering.xml'); [void]$o.SetAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml'); [void]$ct.DocumentElement.AppendChild($o)
                Write-Entry $zip '[Content_Types].xml' $ct.OuterXml
            }
            $rl = New-XmlDoc (Read-Entry $zip 'word/_rels/document.xml.rels')
            if (-not ($rl.DocumentElement.ChildNodes | Where-Object { $_.LocalName -eq 'Relationship' -and $_.GetAttribute('Type') -match '/numbering$' })) {
                $ids = @($rl.DocumentElement.ChildNodes | Where-Object { $_.LocalName -eq 'Relationship' } | ForEach-Object { $_.GetAttribute('Id') })
                $k = 1; while ($ids -contains ('rId' + $k)) { $k++ }
                $r0 = $rl.CreateElement('Relationship', $rl.DocumentElement.NamespaceURI); [void]$r0.SetAttribute('Id', 'rId' + $k); [void]$r0.SetAttribute('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering'); [void]$r0.SetAttribute('Target', 'numbering.xml'); [void]$rl.DocumentElement.AppendChild($r0)
                Write-Entry $zip 'word/_rels/document.xml.rels' $rl.OuterXml
            }
        }
    } finally { $zip.Dispose() }
    Repair-ZipFlags $outPath
    $chk = [IO.Compression.ZipFile]::OpenRead($outPath); $chk.Dispose()
    if ($report.Count -eq 0) { $report.Add('Nothing needed fixing in this file.') }
    return ,$report
}

# ----------------------------------------------------------------- team format
# Learned from files the remediation team finished by hand (CH24 and others). After the fixes above, the file is put in the
# same structure the team uses. The look (fonts, sizes, indents) is kept; only the structure changes:
#   a. Headings start at Heading 1 with no skipped level; the chapter's main sections (Unit Summary ... Lecture) are Heading 1;
#      a short unnumbered "LO 1 A" line right under a heading (for example "Trauma") becomes the next heading level.
#   b. Bullets typed by hand ("* text") become real bullet lists (the typed bullet is removed).
#   c. Lecture-outline lists (styles named "LO ...") become List Paragraph items, one list per parent item so each level
#      restarts correctly (I. / A. / 1. / a. ...), with the same numbers the reader saw before.
$LP_SECTIONS = @{ 'chapter overview' = 1; 'objectives and resources' = 1; 'teaching tips' = 1; 'presentation overview' = 1; 'pre-lecture' = 1; 'lecture' = 1; 'post-lecture' = 1
    'learning objectives' = 2; 'support materials' = 3; 'reading and preparation' = 2; 'purpose' = 2; 'instructor directions' = 2; 'review questions' = 2; 'discussion questions' = 2; 'applying the key terms' = 2
    'knowledge objectives' = 3; 'skills objectives' = 3; 'additional nfpa standards' = 3 }
$TEAM_TOP_SECTIONS = @('unit summary', 'national ems education standard competencies', 'knowledge objectives', 'skills objectives', 'readings and preparation', 'support materials', 'enhancements', 'teaching tips', 'unit activities', 'pre-lecture', 'lecture', 'post-lecture')
$TEAM_LIST_STYLE_RX = '^(?i)LO[_\s]'   # default; a profile can set its own (listStyleRx)
$TEAM_BULLET_CHARS = -join ([char[]](0x2022, 0xB7, 0x25CF, 0x25AA, 0x25E6, 0x2023, 0xF0B7))   # typed bullet characters (kept as numbers so the file stays plain ASCII)
$TEAM_BULLET_RX = '^[' + $TEAM_BULLET_CHARS + ']\s*'
function Invoke-TeamFormat($doc, $nsm, $sty, $snsm, $numRef, $nnsmRef, $info, [string]$defStyle, $report) {
    $num = $numRef.Value; $nnsm = $nnsmRef.Value
    $all = @($doc.SelectNodes('/w:document/w:body//w:p', $nsm))
    $pStyleId = { param($p) $v = WAttr (SSN $p 'w:pPr/w:pStyle' $nsm) 'val'; if ($v) { $v } else { $defStyle } }
    $styName = { param($sid) if ($info.ContainsKey($sid)) { [string]$info[$sid].name } else { '' } }
    $textBefore = @{}; foreach ($p in $all) { $textBefore[$p] = Get-ParaText $p $nsm }
    $labelsBefore = Get-ListLabels $all $nsm $sty $snsm $num $nnsm $defStyle
    $usedIds = @{}
    $nHead = 0; $nBul = 0; $nList = 0

    # a style that is based on itself is broken (Word may refuse the file): base it on Normal instead
    foreach ($k in @($info.Keys)) { $b = $info[$k].basedOn; if ($b -and $b -eq $k) { $bn = SSN $info[$k].node 'w:basedOn' $snsm; if ($bn) { if ($defStyle -and $defStyle -ne $k) { Set-WAttr $bn 'val' $defStyle } else { [void]$bn.ParentNode.RemoveChild($bn) }; $info[$k].basedOn = $null } } }

    # ---- a. headings
    $heads = New-Object System.Collections.Generic.List[object]; $prevHead = $null; $prevAny = $null
    foreach ($p in $all) {
        $t = (Get-ParaText $p $nsm).Trim()
        if (-not $t) { continue }
        if ($p.SelectSingleNode('ancestor::w:tbl|ancestor::w:txbxContent', $nsm)) { $prevAny = $null; continue }
        $sid = & $pStyleId $p; $nm = & $styName $sid
        $m = [regex]::Match($nm, '^(?i)heading ([1-9])$')
        if ($m.Success) { $h = @{ p = $p; sid = $sid; lvl = [int]$m.Groups[1].Value; new = 0; pend = $false; parent = $null; text = $t }; $heads.Add($h); $prevHead = $h; $prevAny = $h; continue }
        $isLine = ($script:Format -ne 'LOUT2') -and ($nm -match '^(?i)LO[_\s]?1[_\s]?A$') -and $t.Length -le 80 -and -not (SSN $p 'w:pPr/w:numPr/w:numId' $nsm) -and -not (Get-StyleChainValue $info $sid 'numPr')
        if ($isLine -and $prevAny -ne $null -and $prevAny.ContainsKey('parent')) { $h = @{ p = $p; sid = $sid; lvl = 0; new = 0; pend = $true; parent = $prevAny; text = $t }; $heads.Add($h); $prevAny = $h; continue }
        $prevAny = $null
    }
    $real = @($heads | Where-Object { -not $_.pend })
    if ($real.Count -gt 0) {
        $lv = @($real | ForEach-Object { $_.lvl } | Sort-Object -Unique); $map = @{}; $i = 1; foreach ($l in $lv) { $map[$l] = $i; $i++ }
        foreach ($h in $real) {
            $h.new = $map[$h.lvl]
            if ($TEAM_TOP_SECTIONS -contains (($h.text -replace '[:\s]+$', '').ToLowerInvariant())) { $h.new = 1 }
        }
        if ($script:LessonPlan) {
            # the team's lesson-plan outline: Heading 1 = main sections, Heading 2 = parts of them, Heading 3 = objectives (and
            # "Instructor Directions" under "Applying the Key Terms"). Any other heading keeps the level worked out above.
            $prevText = ''
            foreach ($h in $real) {
                $k0 = ($h.text -replace '[:\s]+$', '').ToLowerInvariant()
                if ($LP_SECTIONS.ContainsKey($k0)) { $h.new = $LP_SECTIONS[$k0]; if ($k0 -eq 'instructor directions' -and $prevText -eq 'applying the key terms') { $h.new = 3 } }
                $prevText = $k0
            }
        }
        $prevL = 0; $bump = $null
        foreach ($h in $heads) {
            if ($h.pend) { $h.new = $h.parent.new + 1; $bump = @{ lvl = $h.parent.lvl } }
            elseif ($bump) { if ($h.lvl -gt $bump.lvl) { $h.new = $h.new + 1 } else { $bump = $null } }
            if ($h.new -gt $prevL + 1) { $h.new = $prevL + 1 }
            if ($h.new -gt 9) { $h.new = 9 }
            $prevL = $h.new
        }
        foreach ($h in $heads) {
            if (-not $h.pend -and $h.new -eq $h.lvl) { continue }
            $tgt = Use-BuiltinStyle $sty $snsm $info ('heading ' + $h.new) ('Heading' + $h.new) $null $usedIds ($h.new - 1)
            Set-StyleKeepLook $h.p $nsm $info $snsm $sty $h.sid $tgt $defStyle
            $nHead++
        }
    }

    # ---- profile rules: title lines and extra heading rules (LOUT Format 2 was learned from the team's corrected file): both title lines (chapter number + chapter title) are Title, a
    #      "LO_1_B" line is a Heading 2 like the "LO_1_A" lines, and "Instructor Directions" is a Heading 2
    if ($script:Prof -and ($script:Prof.titles -or $script:Prof.headingRules.Count)) {
        if ($script:Prof.titles) {
            $titleDone = 0; $tRx = [string]$script:Prof.titles.styleRx; $tMax = [int]$script:Prof.titles.count
            foreach ($p in $all) {
                $t = (Get-ParaText $p $nsm).Trim(); if (-not $t) { continue }
                if ($titleDone -ge $tMax) { break }
                $cn = & $styName (& $pStyleId $p); $on = if ($script:OrigStyleName.ContainsKey($p)) { [string]$script:OrigStyleName[$p] } else { '' }
                if (($cn -match $tRx) -or ($on -match $tRx)) {
                    $tId = Use-BuiltinStyle $sty $snsm $info 'Title' 'Title' $null $usedIds
                    if ((& $pStyleId $p) -ne $tId) { Set-StyleKeepLook $p $nsm $info $snsm $sty (& $pStyleId $p) $tId $defStyle; $nHead++ }
                    $titleDone++
                } else { break }
            }
        }
        if ($script:Prof.headingRules.Count) {
            $prevHeadText = ''
            foreach ($p in $all) {
                $t = (Get-ParaText $p $nsm).Trim(); if (-not $t -or $t.Length -gt 150) { continue }
                if ($p.SelectSingleNode('ancestor::w:tbl|ancestor::w:txbxContent', $nsm)) { continue }
                $on = if ($script:OrigStyleName.ContainsKey($p)) { [string]$script:OrigStyleName[$p] } else { '' }
                $isHd = ((& $styName (& $pStyleId $p)) -match '^(?i)heading [1-9]$')
                $tl = ($t -replace '[:\s]+$', ''); $wantLvl = 0
                foreach ($hr in $script:Prof.headingRules) {
                    if ($hr.origStyleRx -and (($on -match $hr.origStyleRx) -or ((& $styName (& $pStyleId $p)) -match $hr.origStyleRx))) { $wantLvl = $hr.level; break }
                    if ($hr.textEq -and ($tl -ieq ($hr.textEq -replace '[:\s]+$', '')) -and ($isHd -or $hr.anyStyle) -and (-not $hr.afterHeadingEq -or $prevHeadText -ieq $hr.afterHeadingEq)) { $wantLvl = $hr.level; break }
                }
                if ($isHd) { $prevHeadText = $tl }
                if ($wantLvl -ge 1 -and $wantLvl -le 9) {
                    $hN = Use-BuiltinStyle $sty $snsm $info ('heading ' + $wantLvl) ('Heading' + $wantLvl) $null $usedIds ($wantLvl - 1)
                    if ((& $pStyleId $p) -ne $hN) { Set-StyleKeepLook $p $nsm $info $snsm $sty (& $pStyleId $p) $hN $defStyle; $nHead++ }
                }
            }
        }
    }

    # ---- list definitions are added to numbering.xml when needed
    if (-not $num) {
        $num = New-XmlDoc ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="' + $NS_W + '"/>'); $nnsm = New-Ns $num; $script:NewNumbering = $true
        $numRef.Value = $num; $nnsmRef.Value = $nnsm
    }
    $nroot = $num.DocumentElement
    $maxNum = 0; foreach ($n in $num.SelectNodes('/w:numbering/w:num', $nnsm)) { $v = [int](WAttr $n 'numId'); if ($v -gt $maxNum) { $maxNum = $v } }
    $maxAbs = -1; foreach ($n in $num.SelectNodes('/w:numbering/w:abstractNum', $nnsm)) { $v = [int](WAttr $n 'abstractNumId'); if ($v -gt $maxAbs) { $maxAbs = $v } }
    $addAbs = { param($absNode)
        $first = $num.SelectSingleNode('/w:numbering/w:num', $nnsm)
        if ($first) { [void]$nroot.InsertBefore($absNode, $first) } else { [void]$nroot.AppendChild($absNode) } }
    $addNum = { param([string]$absId, [int]$lvl, [int]$start)
        $script:TFmaxNum++
        $n = New-W $num 'num'; Set-WAttr $n 'numId' ([string]$script:TFmaxNum)
        $a = New-W $num 'abstractNumId'; Set-WAttr $a 'val' $absId; [void]$n.AppendChild($a)
        if ($start -ge 0) { $o = New-W $num 'lvlOverride'; Set-WAttr $o 'ilvl' ([string]$lvl); $s = New-W $num 'startOverride'; Set-WAttr $s 'val' ([string]$start); [void]$o.AppendChild($s); [void]$n.AppendChild($o) }
        $cl = $num.SelectSingleNode('/w:numbering/w:numIdMacAtCleanup', $nnsm)
        if ($cl) { [void]$nroot.InsertBefore($n, $cl) } else { [void]$nroot.AppendChild($n) }
        return [string]$script:TFmaxNum }
    $script:TFmaxNum = $maxNum

    # ---- b. typed bullets -> real bullets
    $bulNum = $null; $bulNums = @{}
    foreach ($p in $all) {
        if (SSN $p 'w:pPr/w:numPr/w:numId' $nsm) { continue }
        $sid = & $pStyleId $p; if ((& $styName $sid) -match '^(?i)(heading \d|title)') { continue }
        $t = Get-ParaText $p $nsm
        $m = [regex]::Match($t, $TEAM_BULLET_RX); if (-not $m.Success -or $t.Trim().Length -le $m.Length) { continue }
        if (Get-StyleChainValue $info $sid 'numPr') { continue }
        $typedCh = $m.Value.Trim()
        if (-not $bulNums) { $bulNums = @{} }
        $bulNum = $bulNums[$typedCh]
        if (-not $bulNum) {
            $maxAbs++; $ab = New-W $num 'abstractNum'; Set-WAttr $ab 'abstractNumId' ([string]$maxAbs)
            $mt = New-W $num 'multiLevelType'; Set-WAttr $mt 'val' 'hybridMultilevel'; [void]$ab.AppendChild($mt)
            for ($l = 0; $l -lt 9; $l++) {
                $lvl = New-W $num 'lvl'; Set-WAttr $lvl 'ilvl' ([string]$l)
                $st = New-W $num 'start'; Set-WAttr $st 'val' '1'; [void]$lvl.AppendChild($st)
                $nf = New-W $num 'numFmt'; Set-WAttr $nf 'val' 'bullet'; [void]$lvl.AppendChild($nf)
                # level 1 shows the very character that was typed (same look as before); deeper levels keep the usual bullets
                $lt = New-W $num 'lvlText'; $ch = $(if ($l -eq 0) { $typedCh } else { @([string][char]0xF0B7, 'o', [string][char]0xF0A7)[$l % 3] }); Set-WAttr $lt 'val' $ch; [void]$lvl.AppendChild($lt)
                $jc = New-W $num 'lvlJc'; Set-WAttr $jc 'val' 'left'; [void]$lvl.AppendChild($jc)
                $pp = New-W $num 'pPr'; $ind = New-W $num 'ind'; Set-WAttr $ind 'left' ([string](720 + 720 * $l)); Set-WAttr $ind 'hanging' '360'; [void]$pp.AppendChild($ind); [void]$lvl.AppendChild($pp)
                if ($l -gt 0) {
                    $rp = New-W $num 'rPr'; $rf = New-W $num 'rFonts'; $fn = @('Symbol', 'Courier New', 'Wingdings')[$l % 3]; Set-WAttr $rf 'ascii' $fn; Set-WAttr $rf 'hAnsi' $fn; Set-WAttr $rf 'cs' $fn; Set-WAttr $rf 'hint' 'default'; [void]$rp.AppendChild($rf); [void]$lvl.AppendChild($rp)
                }
                [void]$ab.AppendChild($lvl)
            }
            & $addAbs $ab
            $bulNum = & $addNum ([string]$maxAbs) 0 -1
            $bulNums[$typedCh] = $bulNum
        }
        Remove-LeadingChars $p $nsm $m.Length
        $pPr = $p.SelectSingleNode('w:pPr', $nsm); if (-not $pPr) { $pPr = New-W $doc 'pPr'; [void]$p.PrependChild($pPr) }
        $np = New-W $doc 'numPr'; $il = New-W $doc 'ilvl'; Set-WAttr $il 'val' '0'; $ni = New-W $doc 'numId'; Set-WAttr $ni 'val' $bulNum; [void]$np.AppendChild($il); [void]$np.AppendChild($ni); [void]$pPr.AppendChild($np)
        Sort-Kids $pPr $PPR_ORDER
        $nBul++
    }

    # ---- c. lecture-outline lists -> List Paragraph items, one list per parent item
    $numToAbs = @{}; $ovr = @{}
    foreach ($n in $num.SelectNodes('/w:numbering/w:num', $nnsm)) {
        $id = WAttr $n 'numId'; $numToAbs[$id] = WAttr (SSN $n 'w:abstractNumId' $nnsm) 'val'; $ovr[$id] = @{}
        foreach ($o in $n.SelectNodes('w:lvlOverride', $nnsm)) { $so = SSN $o 'w:startOverride' $nnsm; if ($so) { $ovr[$id][[int](WAttr $o 'ilvl')] = [int](WAttr $so 'val') } }
    }
    $absNodes = @{}; foreach ($an in $num.SelectNodes('/w:numbering/w:abstractNum', $nnsm)) { $absNodes[(WAttr $an 'abstractNumId')] = $an }
    $lpId = $null
    foreach ($k in $info.Keys) { if ($info[$k].name -ieq 'List Paragraph') { $lpId = $k; break } }
    $perDepth = @{}; $cnt = @{}; $seen = @{}; $prevItem = @{}
    foreach ($p in $all) {
        $nid = WAttr (SSN $p 'w:pPr/w:numPr/w:numId' $nsm) 'val'; if (-not $nid -or $nid -eq '0' -or -not $numToAbs.ContainsKey($nid)) { continue }
        $a = $numToAbs[$nid]; if (-not $absNodes.ContainsKey($a)) { continue }
        $d = 0; $ilv = WAttr (SSN $p 'w:pPr/w:numPr/w:ilvl' $nsm) 'val'; if ($ilv) { $d = [int]$ilv }
        $lvN = $absNodes[$a].SelectSingleNode('w:lvl[@w:ilvl="' + $d + '"]', $nnsm); if (-not $lvN) { continue }
        if (-not $cnt.ContainsKey($a)) { $cnt[$a] = @{} }
        if (-not $seen.ContainsKey($nid)) { $seen[$nid] = $true; foreach ($k in $ovr[$nid].Keys) { $cnt[$a][$k] = $ovr[$nid][$k] - 1 } }
        if (-not $cnt[$a].ContainsKey($d)) { $s0 = WAttr (SSN $lvN 'w:start' $nnsm) 'val'; $cnt[$a][$d] = $(if ($s0) { [int]$s0 } else { 1 }) - 1 }
        $cnt[$a][$d] = $cnt[$a][$d] + 1
        foreach ($k in @($cnt[$a].Keys)) { if ($k -gt $d) { [void]$cnt[$a].Remove($k) } }
        $kv = $cnt[$a][$d]
        $sid = & $pStyleId $p
        if ((& $styName $sid) -notmatch $(if ($script:Prof) { $script:Prof.listStyleRx } else { $TEAM_LIST_STYLE_RX })) { $prevItem.Remove($nid); continue }
        if ($script:Prof -and $script:Prof.keepLevel0StyleRx -and $d -eq 0 -and (& $styName $sid) -match $script:Prof.keepLevel0StyleRx) { $prevItem.Remove($nid); continue }   # a typed A. / B. list outside the outline keeps its book style (as in the team's file)
        if (-not $lpId) {
            $lpId = Use-BuiltinStyle $sty $snsm $info 'List Paragraph' 'ListParagraph' $null $usedIds
            $ls = $info[$lpId].node
            if (-not (SSN $ls 'w:basedOn' $snsm)) { $bo = New-W $sty 'basedOn'; Set-WAttr $bo 'val' $defStyle; $nn = SSN $ls 'w:name' $snsm; [void]$ls.InsertAfter($bo, $nn) }
            if (-not (SSN $ls 'w:pPr' $snsm)) { $sp = New-W $sty 'pPr'; $ci = New-W $sty 'contextualSpacing'; $ind = New-W $sty 'ind'; Set-WAttr $ind 'left' '720'; [void]$sp.AppendChild($ind); [void]$sp.AppendChild($ci); [void]$ls.AppendChild($sp) }
        }
        $key = $a + '|' + $d
        if (-not $perDepth.ContainsKey($key)) {
            $maxAbs++; $ab = New-W $num 'abstractNum'; Set-WAttr $ab 'abstractNumId' ([string]$maxAbs)
            $mt = New-W $num 'multiLevelType'; Set-WAttr $mt 'val' 'hybridMultilevel'; [void]$ab.AppendChild($mt)
            $txt0 = WAttr (SSN $lvN 'w:lvlText' $nnsm) 'val'
            for ($l = 0; $l -lt 9; $l++) {
                $nl = $lvN.CloneNode($true); Set-WAttr $nl 'ilvl' ([string]$l)
                foreach ($x in @($nl.SelectNodes('w:pStyle|w:tplc', $nnsm))) { [void]$nl.RemoveChild($x) }
                $nt = SSN $nl 'w:lvlText' $nnsm; if ($nt) { Set-WAttr $nt 'val' ($txt0 -replace ('%' + ($d + 1)), ('%' + ($l + 1))) }
                $pp = SSN $nl 'w:pPr' $nnsm; if (-not $pp) { $pp = New-W $num 'pPr'; [void]$nl.AppendChild($pp) }
                $ind = SSN $pp 'w:ind' $nnsm; if (-not $ind) { $ind = New-W $num 'ind'; [void]$pp.AppendChild($ind) }
                Set-WAttr $ind 'left' ([string](720 + 360 * $l)); Set-WAttr $ind 'hanging' '360'
                foreach ($at in @('firstLine', 'start', 'end')) { [void]$ind.RemoveAttribute($at, $NS_W) }
                [void]$ab.AppendChild($nl)
            }
            & $addAbs $ab; $perDepth[$key] = [string]$maxAbs
        }
        $pi = $prevItem[$nid]
        if ($pi -and $pi.d -eq $d -and $pi.k + 1 -eq $kv) { $newNum = $pi.n }
        else { $newNum = & $addNum $perDepth[$key] $d $kv }
        $prevItem[$nid] = @{ d = $d; k = $kv; n = $newNum }
        Set-StyleKeepLook $p $nsm $info $snsm $sty $sid $lpId $defStyle
        $pPr = $p.SelectSingleNode('w:pPr', $nsm)
        foreach ($x in @($pPr.SelectNodes('w:ind', $nsm))) { [void]$pPr.RemoveChild($x) }   # the indent now comes from the list level, as in the team's files
        $np = $pPr.SelectSingleNode('w:numPr', $nsm)
        if (-not $np) { $np = New-W $doc 'numPr'; [void]$pPr.AppendChild($np) }
        foreach ($c in @($np.ChildNodes)) { [void]$np.RemoveChild($c) }
        $il = New-W $doc 'ilvl'; Set-WAttr $il 'val' ([string]$d); $ni = New-W $doc 'numId'; Set-WAttr $ni 'val' $newNum; [void]$np.AppendChild($il); [void]$np.AppendChild($ni)
        Sort-Kids $pPr $PPR_ORDER
        $nList++
    }

    # ---- check: what the reader sees must be the same as before
    $norm = { param([string]$s) ((($s -replace ('[' + $TEAM_BULLET_CHARS + ']'), '*') -replace '\s', '')) }
    $labelsAfter = Get-ListLabels $all $nsm $sty $snsm $num $nnsm $defStyle
    $bad = @()
    foreach ($p in $all) {
        $vb = & $norm (([string]$labelsBefore[$p]) + $textBefore[$p]); $va = & $norm (([string]$labelsAfter[$p]) + (Get-ParaText $p $nsm))
        if ($vb -ne $va) { $bad += ("'" + ((Get-ParaText $p $nsm).Trim() -replace '^(.{60}).+$', '$1...') + "'") }
    }
    if ($nHead) { [void]$report.RemoveAll([Predicate[string]]{ param($x) $x -like 'CHECK: heading *(a heading level is skipped)' }) }
    if ($nBul) { [void]$report.RemoveAll([Predicate[string]]{ param($x) $x -match "^CHECK: \d+ paragraphs starting '[\u2022\u00B7\u25CF\u25AA\u25E6\u2023\uF0B7]" }) }
    if ($nHead) { $report.Add("Team format: $nHead heading(s) set to the team's levels (Heading 1 for the main sections, no skipped levels)") }
    if ($nBul) { $report.Add("Team format: $nBul typed bullet(s) turned into real bullet lists") }
    if ($nList) { $report.Add("Team format: $nList lecture-outline line(s) turned into List Paragraph items (one list per parent item, numbering restarts correctly)") }
    if ($bad.Count -and $script:Format -eq 'LOUT2') { $report.Add('Team format: ' + $bad.Count + ' line(s) get their numbers set back to the typed ones by the look check below.') }
    elseif ($bad.Count) { $report.Add('Team format: ' + $bad.Count + ' line(s) show a different number or bullet than before:'); foreach ($b in ($bad | Select-Object -First 30)) { $report.Add('CHECK: ' + $b) } }
    elseif ($nHead + $nBul + $nList) { $report.Add('Team format: all text, numbers and bullets look exactly as before.') }
}

$WE_HTML = @'
<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Word Tool - headings and lists</title>
<style>
*{box-sizing:border-box}
body{margin:0;background:#f4eee2;font-family:"Segoe UI",Inter,Arial,sans-serif;color:#1f2a24}
.top{display:flex;align-items:center;gap:12px;padding:12px 22px;background:#fffdf7;border-bottom:1px solid #e6dcc7;position:sticky;top:0;z-index:5}
.top h1{font-family:Georgia,serif;font-size:19px;margin:0;font-weight:600}
.m{color:#6b6a5e;font-size:13px}.sp{flex:1}
.btn{border:1px solid #d9ceb4;background:#fff;border-radius:10px;padding:8px 16px;font-size:13.5px;cursor:pointer;color:#1f2a24;font-family:inherit}
.btn:hover{background:#faf6ea}.btn:disabled{opacity:.5;cursor:default}
.btn.pr{background:#2d5a45;color:#fff;border-color:#2d5a45;font-weight:600}.btn.pr:hover{background:#264d3b}
.wrap{display:flex;gap:18px;padding:18px 22px;align-items:flex-start}
.doc{flex:1;min-width:0;background:#fff;border:1px solid #e6dcc7;border-radius:14px;padding:18px 22px 26px}
.tabs{display:flex;gap:8px;margin-bottom:12px;flex-wrap:wrap}
.tab{padding:6px 13px;border-radius:99px;background:#efe8d6;color:#5a584b;font-size:12.5px;cursor:pointer;border:0;font-family:inherit}
.tab.on{background:#2d5a45;color:#fff}
.p{position:relative;padding:5px 10px 5px 78px;border-radius:8px;margin:2px 0;cursor:pointer;font-family:Georgia,serif;font-size:15px;line-height:1.55;border:2px solid transparent;word-wrap:break-word}
.p:hover{background:#faf6ea}
.p.sel{background:#fbf3df;border-color:#d9a93a}
.p.mine{box-shadow:inset 4px 0 0 #2d5a45}
.b{position:absolute;left:6px;top:7px;font-family:"Segoe UI",Arial,sans-serif;font-size:10.5px;font-weight:600;border-radius:6px;padding:2px 6px;background:#e3efe6;color:#2d5a45;min-width:54px;text-align:center}
.b.n{background:#eee;color:#888}.b.l{background:#e8e2f3;color:#4b3d7a}.b.t{background:#dbe7f3;color:#1f4a78}
.k-head{font-weight:700}.k-h1{font-size:23px}.k-h2{font-size:20px}.k-h3{font-size:17.5px}.k-title{font-size:25px;font-weight:700}
.k-list{padding-left:100px}.k-list .b{left:30px}
.k-list2{padding-left:126px}.k-list2 .b{left:56px}.k-list3{padding-left:152px}.k-list3 .b{left:82px}
.tb{font-family:"Segoe UI",Arial,sans-serif;font-size:10.5px;color:#8a8672;margin-left:6px}
.side{width:340px;flex:none;position:sticky;top:70px;background:#fffdf7;border:1px solid #e6dcc7;border-radius:14px;padding:18px;font-size:13.5px;max-height:calc(100vh - 90px);overflow:auto}
.side h2{font-family:Georgia,serif;font-size:17px;margin:0 0 4px;font-weight:600}
.cap{color:#7a786a;font-size:12px}
.q{background:#f4eee2;border-radius:8px;padding:8px 10px;margin:10px 0 4px;font-family:Georgia,serif;font-size:13.5px;max-height:110px;overflow:auto}
.lbl{font-size:10.5px;letter-spacing:.08em;color:#8a8672;font-weight:600;text-transform:uppercase;margin:14px 0 6px}
.o{display:inline-block;border:1px solid #d9ceb4;background:#fff;border-radius:8px;padding:6px 11px;margin:0 4px 6px 0;font-size:13px;cursor:pointer;font-family:inherit;color:#1f2a24}
.o:hover{background:#faf6ea}.o.on{background:#2d5a45;color:#fff;border-color:#2d5a45}.o.sg{border-color:#d9a93a;background:#fbf3df;color:#1f2a24}
.o.sg.on{background:#2d5a45;color:#fff;border-color:#2d5a45}
.prog{height:6px;border-radius:9px;background:#e8dfc9;margin:6px 0 4px}.prog i{display:block;height:6px;border-radius:9px;background:#2d5a45;width:0}
.foot{border-top:1px solid #efe6d2;margin-top:16px;padding-top:12px;color:#6b6a5e;font-size:12px;line-height:1.5}
.keys{margin-top:10px;color:#8a8672;font-size:11.5px;line-height:1.6}
kbd{background:#f1ead7;border:1px solid #e0d5b8;border-radius:4px;padding:0 5px;font-size:11px}
.msg{padding:50px 20px;text-align:center;color:#6b6a5e;font-size:15px}
.done{max-width:640px;margin:60px auto;background:#fffdf7;border:1px solid #e6dcc7;border-radius:16px;padding:30px 34px;text-align:center}
.done h1{font-family:Georgia,serif;margin:0 0 8px;font-weight:600}
.toast{position:fixed;bottom:22px;left:50%;transform:translateX(-50%);background:#1f2a24;color:#fff;padding:10px 18px;border-radius:10px;font-size:13px;display:none;z-index:9;max-width:80vw}
.warn{background:#fbf3df;border:1px solid #ecd9a4;border-radius:10px;padding:10px 14px;margin:12px 0;font-size:13px;text-align:left}
</style></head><body>
<div class="top"><h1>Word Tool</h1><span class="m" id="fn"></span><span class="sp"></span><span class="m" id="cnt"></span>
<button class="btn" id="undoAll" onclick="resetAll()">Back to the tool's suggestions</button>
<button class="btn pr" id="saveBtn" onclick="save()">Save Remediated file</button></div>
<div id="app"><div class="msg">Reading the document and finding headings...</div></div>
<div class="toast" id="toast"></div>
<script>
var TOKEN='__TOKEN__';
var FILES=[],FI=0,P=[],CUR={},SEL=-1,TAB='sug',SAVED={};
function esc(s){return String(s).replace(/[&<>"]/g,function(c){return{'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]})}
function api(path,body){return fetch(path,body===undefined?{headers:{'X-Token':TOKEN}}:{method:'POST',headers:{'X-Token':TOKEN,'Content-Type':'application/json'},body:JSON.stringify(body)}).then(function(r){return r.json()})}
function toast(t){var e=document.getElementById('toast');e.textContent=t;e.style.display='block';clearTimeout(toast.t);toast.t=setTimeout(function(){e.style.display='none'},3500)}
function label(k,n){if(k==='head')return 'Heading '+n;if(k==='list')return 'List level '+n;if(k==='title')return 'Title';return 'Normal text'}
function short(k,n){if(k==='head')return 'H'+n;if(k==='list')return 'List '+n;if(k==='title')return 'Title';return 'Normal'}
function same(a,b){return a.k===b.k&&(a.k==='normal'||a.k==='title'||a.n===b.n)}
function isMine(x){return !same(CUR[x.i],{k:x.sk,n:x.sn})}
function load(i){
  FI=i;SEL=-1;TAB='sug';document.getElementById('app').innerHTML='<div class="msg">Reading the document and finding headings...</div>';
  document.getElementById('saveBtn').disabled=true;
  api('/api/plan?i='+i).then(function(d){
    if(d.auto){SAVED[i]=d.out;toast('This file cannot be shown here. The tool saved its automatic fix: '+d.out);if(d.next>=0)load(d.next);else finish({});return}
    if(d.error){document.getElementById('app').innerHTML='<div class="msg">This file could not be shown here.<br><br>'+esc(d.error)+'</div>';return}
    P=d.paras;CUR={};P.forEach(function(x){CUR[x.i]={k:x.sk,n:x.sn}});
    document.getElementById('fn').textContent=d.name+(FILES.length>1?'  (file '+(i+1)+' of '+FILES.length+')':'');
    var nsug=P.filter(function(x){return x.ch}).length;if(nsug===0)TAB='hl';
    draw();document.getElementById('saveBtn').disabled=false;
    var f=P.filter(function(x){return TAB==='sug'?x.ch:true})[0];if(f)select(f.i);
  }).catch(function(){document.getElementById('app').innerHTML='<div class="msg">The tool window was closed. Open the Word Tool again.</div>'})
}
function vis(){
  if(TAB==='all')return P;
  if(TAB==='hl')return P.filter(function(x){var c=CUR[x.i];return c.k!=='normal'});
  if(TAB==='mine')return P.filter(isMine);
  return P.filter(function(x){return x.ch||isMine(x)});
}
function rowHtml(x){
  var c=CUR[x.i],cls='p',bc='b';
  if(c.k==='head')cls+=' k-head k-h'+Math.min(c.n,3);if(c.k==='title')cls+=' k-title k-head';
  if(c.k==='list'){cls+=' k-list'+(c.n===2?'2':c.n>=3?'3':'');bc+=' l'}
  if(c.k==='normal')bc+=' n';if(c.k==='title')bc+=' t';
  if(x.i===SEL)cls+=' sel';if(isMine(x))cls+=' mine';
  return '<div class="'+cls+'" id="r'+x.i+'" onclick="select('+x.i+')"><span class="'+bc+'">'+short(c.k,c.n)+'</span>'+esc(x.t)+(x.box?'<span class="tb">in a table or box</span>':'')+'</div>';
}
function draw(){
  var nsug=P.filter(function(x){return x.ch}).length,nhl=P.filter(function(x){return CUR[x.i].k!=='normal'}).length,nm=P.filter(isMine).length;
  var tabs=[['sug','Tool changed ('+nsug+')'],['hl','Headings and lists ('+nhl+')'],['all','All paragraphs ('+P.length+')'],['mine','Changed by me ('+nm+')']];
  var h='<div class="wrap"><div class="doc"><div class="tabs">'+tabs.map(function(t){return '<button class="tab'+(TAB===t[0]?' on':'')+'" onclick="setTab(\''+t[0]+'\')">'+t[1]+'</button>'}).join('')+'</div><div id="rows">';
  var v=vis();h+=v.length?v.map(rowHtml).join(''):'<div class="msg">Nothing here.</div>';
  h+='</div></div><div class="side" id="side"></div></div>';
  document.getElementById('app').innerHTML=h;side();
  document.getElementById('cnt').textContent=nm?nm+' changed by you':'No changes by you';
}
function setTab(t){TAB=t;draw();var e=document.getElementById('r'+SEL);if(e)e.scrollIntoView({block:'center'})}
function refreshRow(i){
  var x=P.filter(function(y){return y.i===i})[0];var e=document.getElementById('r'+i);
  if(e&&x){var t=document.createElement('div');t.innerHTML=rowHtml(x);e.replaceWith(t.firstChild)}
  var nm=P.filter(isMine).length;document.getElementById('cnt').textContent=nm?nm+' changed by you':'No changes by you';
  var tb=document.querySelectorAll('.tab');if(tb[3])tb[3].textContent='Changed by me ('+nm+')';
}
function select(i){var old=SEL;SEL=i;if(old>=0)refreshRow(old);refreshRow(i);side();var e=document.getElementById('r'+i);if(e)e.scrollIntoView({block:'nearest'})}
function side(){
  var s=document.getElementById('side');if(!s)return;
  var nm=P.filter(isMine).length;
  var h='';
  if(SEL<0){s.innerHTML='<h2>Pick a paragraph</h2><div class="cap">Click any line on the left.</div>';return}
  var x=P.filter(function(y){return y.i===SEL})[0],c=CUR[SEL];
  var sg={k:x.sk,n:x.sn};
  h+='<h2>Selected paragraph</h2><div class="cap">The tool suggests: '+label(x.sk,x.sn)+(x.ok!==x.sk||x.on!==x.sn?' (it was '+label(x.ok,x.on).toLowerCase()+')':'')+'</div><div class="q">'+esc(x.t)+'</div>';
  function chip(k,n,txt){var on=same(c,{k:k,n:n}),sgst=same(sg,{k:k,n:n});return '<button class="o'+(sgst?' sg':'')+(on?' on':'')+'" onclick="setKind(\''+k+'\','+n+')">'+txt+'</button>'}
  h+='<div class="lbl">Make it</div>'+chip('normal',0,'Normal text')+chip('title',0,'Title');
  h+='<div class="lbl">A heading</div>'+[1,2,3,4,5,6].map(function(n){return chip('head',n,'Heading '+n)}).join('');
  h+='<div class="lbl">Or a list item</div>'+[1,2,3,4].map(function(n){return chip('list',n,'Level '+n)}).join('');
  if(x.sk!==c.k||x.sn!==c.n)h+='<div class="lbl">Tool suggestion</div><button class="o sg" onclick="setKind(\''+x.sk+'\','+x.sn+')">Use '+label(x.sk,x.sn)+'</button>';
  h+='<div class="lbl">Progress</div><div class="prog"><i style="width:'+Math.round(100*nm/Math.max(1,P.length))+'%"></i></div><div class="cap">'+nm+' changed by you &middot; the rest is as the tool suggests</div>';
  h+='<div class="keys">Keys: <kbd>&uarr;</kbd> <kbd>&darr;</kbd> next / previous &middot; <kbd>0</kbd> normal &middot; <kbd>1</kbd>-<kbd>6</kbd> heading &middot; <kbd>Q</kbd> <kbd>W</kbd> <kbd>E</kbd> list level 1-3</div>';
  h+='<div class="foot">Only the structure changes. The words, their order and spacing stay exactly as they are. Save makes a new file called <b>'+esc(FILES[FI].replace(/\.docx$/i,''))+' Remediated.docx</b> next to the original; your original is not touched.</div>';
  s.innerHTML=h;
}
function setKind(k,n){if(SEL<0)return;CUR[SEL]={k:k,n:n};refreshRow(SEL);side();if(TAB==='mine'||TAB==='sug'){}}
function resetAll(){if(!P.length)return;P.forEach(function(x){CUR[x.i]={k:x.sk,n:x.sn}});draw();toast("Back to the tool's suggestions")}
function move(d){
  var v=vis();if(!v.length)return;var ix=-1;for(var j=0;j<v.length;j++)if(v[j].i===SEL)ix=j;
  var n=Math.min(v.length-1,Math.max(0,ix+d));select(v[n].i)
}
document.addEventListener('keydown',function(e){
  if(e.ctrlKey||e.altKey||e.metaKey||!P.length)return;var k=e.key;
  if(k==='ArrowDown'){e.preventDefault();move(1)}else if(k==='ArrowUp'){e.preventDefault();move(-1)}
  else if(k==='0')setKind('normal',0);else if(/^[1-6]$/.test(k))setKind('head',+k);
  else if(k==='q'||k==='Q')setKind('list',1);else if(k==='w'||k==='W')setKind('list',2);else if(k==='e'||k==='E')setKind('list',3)
});
function save(){
  var ch={};P.forEach(function(x){if(isMine(x))ch[x.i]=CUR[x.i]});
  var b=document.getElementById('saveBtn');b.disabled=true;b.textContent='Saving...';
  api('/api/save',{i:FI,choices:ch}).then(function(d){
    b.textContent='Save Remediated file';
    if(d.error){b.disabled=false;toast('Not saved: '+d.error);return}
    SAVED[FI]=d.out;
    if(d.next>=0){toast('Saved '+d.out+'. Next file...');load(d.next)}else finish(d)
  }).catch(function(){b.disabled=false;b.textContent='Save Remediated file';toast('The tool window was closed, nothing was saved.')})
}
function finish(d){
  var list=Object.keys(SAVED).map(function(k){return '<div style="margin:6px 0"><b>'+esc(SAVED[k])+'</b> <button class="btn" onclick="openF('+k+')">Show in folder</button></div>'}).join('');
  var warn=(d.skipped&&d.skipped.length)?'<div class="warn"><b>Left as the tool had it:</b><br>'+d.skipped.map(esc).join('<br>')+'</div>':'';
  document.getElementById('app').innerHTML='<div class="done"><h1>Saved</h1><div class="m">Your original file was not changed.</div><div style="margin-top:16px">'+list+'</div>'+warn+'<div class="m" style="margin-top:18px">You can close this tab. S4C Tools has noted the file in Today\'s work.</div><div style="margin-top:14px"><button class="btn" onclick="api(\'/api/quit\',{});window.close()">Finish</button></div></div>';
  document.getElementById('saveBtn').style.display='none';document.getElementById('undoAll').style.display='none';document.getElementById('cnt').textContent='';
}
function openF(i){api('/api/open',{i:+i})}
api('/api/state').then(function(d){FILES=d.files;load(0)}).catch(function(){document.getElementById('app').innerHTML='<div class="msg">The tool window was closed. Open the Word Tool again.</div>'});
</script></body></html>
'@
# ----------------------------------------------------------------- editor: the page where you choose headings and list levels
# The automatic fixes above make the SUGGESTION. The page shows every paragraph with what the tool suggests; you accept it or
# pick another heading / list level, then press Save. Only the structure is changed - the words are never edited.
function Get-ParaKind($p, $nsm, $info, [string]$defStyle) {
    $sid = WAttr (SSN $p 'w:pPr/w:pStyle' $nsm) 'val'; if (-not $sid) { $sid = $defStyle }
    $nm = ''; if ($info.ContainsKey($sid)) { $nm = [string]$info[$sid].name }
    $pol = WAttr (SSN $p 'w:pPr/w:outlineLvl' $nsm) 'val'
    $ol = Get-StyleChainValue $info $sid 'outline'
    $lvl = $null
    if ($null -ne $pol -and $pol -ne '') { $lvl = [int]$pol } elseif ($null -ne $ol -and "$ol" -ne '') { $lvl = [int]$ol }
    if ($nm -ieq 'Title') { return @{ k = 'title'; n = 0 } }
    if ($null -ne $lvl -and $lvl -le 8) { return @{ k = 'head'; n = ($lvl + 1) } }
    $nid = WAttr (SSN $p 'w:pPr/w:numPr/w:numId' $nsm) 'val'
    $isList = $false; $ilv = 0
    if ($nid) { $isList = ($nid -ne '0') } elseif (Get-StyleChainValue $info $sid 'numPr') { $isList = $true }
    if ($isList) {
        $iv = WAttr (SSN $p 'w:pPr/w:numPr/w:ilvl' $nsm) 'val'
        if ($iv) { $ilv = [int]$iv }
        else { $sn = Get-StyleChainValue $info $sid 'numPr'; $iv2 = WAttr (SSN $sn 'w:ilvl' $nsm) 'val'; if ($iv2) { $ilv = [int]$iv2 } }
        return @{ k = 'list'; n = ($ilv + 1) }
    }
    return @{ k = 'normal'; n = 0 }
}
function Get-WordPlan([string]$inPath, [string]$sugPath) {
    $null = Repair-Docx $inPath $sugPath
    $zo = [IO.Compression.ZipFile]::OpenRead($inPath); $zs = [IO.Compression.ZipFile]::OpenRead($sugPath)
    try {
        $dO = New-XmlDoc (Read-Entry $zo 'word/document.xml'); $nO = New-Ns $dO
        $sO = New-XmlDoc (Read-Entry $zo 'word/styles.xml'); $snO = New-Ns $sO
        $dS = New-XmlDoc (Read-Entry $zs 'word/document.xml'); $nS = New-Ns $dS
        $sS = New-XmlDoc (Read-Entry $zs 'word/styles.xml'); $snS = New-Ns $sS
    } finally { $zo.Dispose(); $zs.Dispose() }
    $iO = Get-StyleInfo $sO $snO; $iS = Get-StyleInfo $sS $snS
    $dfO = Get-DefaultParaStyle $sO $snO; $dfS = Get-DefaultParaStyle $sS $snS
    $pO = @($dO.SelectNodes('/w:document/w:body//w:p', $nO)); $pS = @($dS.SelectNodes('/w:document/w:body//w:p', $nS))
    if ($pO.Count -ne $pS.Count) { return $null }
    $items = New-Object System.Collections.Generic.List[object]; $orig = @{}
    for ($i = 0; $i -lt $pO.Count; $i++) {
        $tO = Get-ParaText $pO[$i] $nO; $tS = Get-ParaText $pS[$i] $nS
        if ($tO.Trim() -eq '' -and $tS.Trim() -eq '') { continue }
        $kO = Get-ParaKind $pO[$i] $nO $iO $dfO; $kS = Get-ParaKind $pS[$i] $nS $iS $dfS
        $orig[$i] = $tO
        $shown = $tO; if ($shown.Length -gt 400) { $shown = $shown.Substring(0, 400) + '...' }
        $sid = WAttr (SSN $pS[$i] 'w:pPr/w:pStyle' $nS) 'val'; if (-not $sid) { $sid = $dfS }
        $sn = ''; if ($iS.ContainsKey($sid)) { $sn = [string]$iS[$sid].name }
        $items.Add([ordered]@{ i = $i; t = $shown; sk = $kS.k; sn = [int]$kS.n; ok = $kO.k; on = [int]$kO.n; ch = [bool]($kO.k -ne $kS.k -or $kO.n -ne $kS.n -or $tO -ne $tS); box = [bool]$pS[$i].SelectSingleNode('ancestor::w:tbl|ancestor::w:txbxContent', $nS); sty = $sn })
    }
    return @{ Items = $items.ToArray(); Orig = $orig; Count = $pO.Count }
}
function Remove-ParaDirect($p, $nsm, [string[]]$tags) {
    $pPr = $p.SelectSingleNode('w:pPr', $nsm); if (-not $pPr) { return }
    foreach ($t in $tags) { foreach ($x in @($pPr.SelectNodes('w:' + $t, $nsm))) { [void]$pPr.RemoveChild($x) } }
}
function Restore-TypedStart($p, $nsm, [string]$prefix) {
    $t = $p.SelectSingleNode('.//w:t', $nsm); if (-not $t) { return }
    $t.InnerText = $prefix + $t.InnerText
    # xml:space must keep its own "xml" prefix (SetAttribute with the namespace would invent another prefix and Word would refuse the file)
    $a = $t.Attributes['xml:space']
    if (-not $a) { $a = $t.OwnerDocument.CreateAttribute('xml', 'space', 'http://www.w3.org/XML/1998/namespace'); $a.Value = 'preserve'; [void]$t.Attributes.Append($a) } else { $a.Value = 'preserve' }
}
# $choices: paragraph number -> @{ k = 'normal'|'title'|'head'|'list'; n = level }. Returns the lines that could not be applied.
function Save-WordEdit([string]$sugPath, [string]$outPath, $choices, $origText) {
    Copy-Item -LiteralPath $sugPath -Destination $outPath -Force
    $skipped = New-Object System.Collections.Generic.List[string]
    if ($choices.Count -eq 0) { return ,$skipped }
    $script:LookOf = @{}
    $zip = [IO.Compression.ZipFile]::Open($outPath, 'Update')
    try {
        $doc = New-XmlDoc (Read-Entry $zip 'word/document.xml'); $nsm = New-Ns $doc
        $sty = New-XmlDoc (Read-Entry $zip 'word/styles.xml'); $snsm = New-Ns $sty
        $info = Get-StyleInfo $sty $snsm; $defStyle = Get-DefaultParaStyle $sty $snsm
        $paras = @($doc.SelectNodes('/w:document/w:body//w:p', $nsm))
        $usedIds = @{}; foreach ($p in $paras) { $s0 = WAttr (SSN $p 'w:pPr/w:pStyle' $nsm) 'val'; if (-not $s0) { $s0 = $defStyle }; $usedIds[$s0] = $true }
        foreach ($idx in (@($choices.Keys) | Sort-Object { [int]$_ })) {
            $i = [int]$idx; if ($i -lt 0 -or $i -ge $paras.Count) { continue }
            $p = $paras[$i]; $c = $choices[$idx]; $k = [string]$c.k; $n = [int]$c.n
            $curSid = WAttr (SSN $p 'w:pPr/w:pStyle' $nsm) 'val'; if (-not $curSid) { $curSid = $defStyle }
            $label = ((Get-ParaText $p $nsm).Trim() -replace '^(.{50}).+$', '$1...')
            $sugText = Get-ParaText $p $nsm; $o = [string]$origText[$i]
            if ($k -eq 'list') {
                if ((Get-ParaKind $p $nsm $info $defStyle).k -eq 'list') {
                    $pPr = $p.SelectSingleNode('w:pPr', $nsm)
                    $np = $pPr.SelectSingleNode('w:numPr', $nsm); if (-not $np) { $np = New-W $doc 'numPr'; [void]$pPr.AppendChild($np) }
                    $il = $np.SelectSingleNode('w:ilvl', $nsm); if (-not $il) { $il = New-W $doc 'ilvl'; [void]$np.InsertBefore($il, $np.FirstChild) }
                    Set-WAttr $il 'val' ([string]([math]::Max(0, $n - 1))); Sort-Kids $pPr $PPR_ORDER
                    continue
                }
                # not a list item yet: join the list of the paragraph just above it, when that one is a list item
                $prev = $null
                for ($j = $i - 1; $j -ge [math]::Max(0, $i - 8); $j--) { if ((Get-ParaText $paras[$j] $nsm).Trim()) { $prev = $paras[$j]; break } }
                $pn = $null; if ($prev -and $prev.ParentNode -eq $p.ParentNode) { $pn = WAttr (SSN $prev 'w:pPr/w:numPr/w:numId' $nsm) 'val' }
                if (-not $pn -or $pn -eq '0') { $skipped.Add("'" + $label + "': a list item needs a list item right above it, so it was left as the tool had it"); continue }
                $psid = WAttr (SSN $prev 'w:pPr/w:pStyle' $nsm) 'val'
                Remove-ParaDirect $p $nsm @('numPr', 'outlineLvl')
                if ($psid) { Set-ParaStyle $p $nsm $psid } else { Remove-ParaDirect $p $nsm @('pStyle') }
                $pPr = $p.SelectSingleNode('w:pPr', $nsm); if (-not $pPr) { $pPr = New-W $doc 'pPr'; [void]$p.PrependChild($pPr) }
                $np = New-W $doc 'numPr'; $il = New-W $doc 'ilvl'; Set-WAttr $il 'val' ([string]([math]::Max(0, $n - 1))); $ni = New-W $doc 'numId'; Set-WAttr $ni 'val' $pn
                [void]$np.AppendChild($il); [void]$np.AppendChild($ni); [void]$pPr.AppendChild($np); Sort-Kids $pPr $PPR_ORDER
                continue
            }
            # heading, title or normal text: no list number, no outline level of its own, then the chosen style
            if ($k -eq 'head') { $n = [math]::Min([math]::Max($n, 1), 9); $sid = Use-BuiltinStyle $sty $snsm $info ('heading ' + $n) ('Heading' + $n) $curSid $usedIds ($n - 1); Remove-ParaDirect $p $nsm @('numPr', 'outlineLvl'); Set-ParaStyle $p $nsm $sid }
            elseif ($k -eq 'title') { $sid = Use-BuiltinStyle $sty $snsm $info 'Title' 'Title' $curSid $usedIds; Remove-ParaDirect $p $nsm @('numPr', 'outlineLvl'); Set-ParaStyle $p $nsm $sid }
            else { Remove-ParaDirect $p $nsm @('numPr', 'outlineLvl', 'pStyle') }
            $pPr = $p.SelectSingleNode('w:pPr', $nsm); if ($pPr) { Sort-Kids $pPr $PPR_ORDER }
            # the tool had turned a typed "A." / "1." into a real list number: a heading or plain text keeps the typed text as it was
            if ($o.Length -gt $sugText.Length -and $o.EndsWith($sugText)) { Restore-TypedStart $p $nsm $o.Substring(0, $o.Length - $sugText.Length) }
        }
        Write-Entry $zip 'word/document.xml' $doc.OuterXml
        Write-Entry $zip 'word/styles.xml' $sty.OuterXml
    } finally { $zip.Dispose() }
    Repair-ZipFlags $outPath
    $chk = [IO.Compression.ZipFile]::OpenRead($outPath); $chk.Dispose()
    return ,$skipped
}
function Start-WordEditor([string[]]$files) {
    $token = [guid]::NewGuid().ToString('N')
    $listener = $null; $port = 0
    foreach ($try in 1..40) {
        $port = Get-Random -Minimum 49200 -Maximum 49900
        $l = New-Object System.Net.HttpListener; $l.Prefixes.Add("http://localhost:$port/")
        try { $l.Start(); $listener = $l; break } catch { $l.Close() }
    }
    if (-not $listener) { throw 'Could not start the local page server.' }
    $url = "http://localhost:$port/"
    $names = @($files | ForEach-Object { [IO.Path]::GetFileName($_) })
    $plans = @{}; $saved = @{}
    $html = $WE_HTML.Replace('__TOKEN__', $token)
    if ($env:WF_PORTFILE) { Set-Content -LiteralPath $env:WF_PORTFILE -Value "$port|$token" -Encoding ASCII } else { Start-Process $url }
    Write-Host ''
    Write-Host ('The review page is open at ' + $url)
    Write-Host 'Choose the headings and list levels in the page, then press Save. Close this window when you are finished.'
    $quit = $false; $doneAt = $null
    while ($listener.IsListening -and -not $quit) {
        $ar = $listener.BeginGetContext($null, $null)
        while (-not $ar.AsyncWaitHandle.WaitOne(500)) { if ($doneAt -and ((Get-Date) - $doneAt).TotalSeconds -gt 60) { $quit = $true; break } }
        if ($quit) { break }
        $ctx = $listener.EndGetContext($ar); $req = $ctx.Request; $res = $ctx.Response
        $status = 200; $ctype = 'application/json; charset=utf-8'; $body = ''
        try {
            $path = $req.Url.AbsolutePath; $q = $req.QueryString
            if ($req.HttpMethod -eq 'GET' -and $path -eq '/') { $ctype = 'text/html; charset=utf-8'; $body = $html }
            elseif ($req.Headers['X-Token'] -ne $token) { $status = 403; $body = '{"error":"Not allowed"}' }
            elseif ($req.HttpMethod -eq 'GET' -and $path -eq '/api/state') { $body = (@{ files = $names; saved = @($saved.Keys | ForEach-Object { [int]$_ }) } | ConvertTo-Json -Compress -Depth 3) }
            elseif ($req.HttpMethod -eq 'GET' -and $path -eq '/api/plan') {
                $i = [int]$q['i']; $f = $files[$i]
                if (-not $plans.ContainsKey($i)) {
                    Write-Host ('Fixing: ' + [IO.Path]::GetFileName($f))
                    $sug = Join-Path ([IO.Path]::GetTempPath()) ('wf_sug_' + [guid]::NewGuid().ToString('N').Substring(0, 8) + '.docx')
                    $pl = $null; $err = ''
                    try { $pl = Get-WordPlan $f $sug } catch { $err = $_.Exception.Message }
                    if ($pl) { $plans[$i] = @{ Plan = $pl; Sug = $sug } } else { $plans[$i] = @{ Plan = $null; Sug = $sug; Err = $err } }
                }
                $pp = $plans[$i]
                if (-not $pp.Plan -and -not $pp.Err -and (Test-Path -LiteralPath $pp.Sug)) {
                    # the page cannot show this file paragraph by paragraph: the automatic result is saved instead
                    $out = [IO.Path]::Combine([IO.Path]::GetDirectoryName($f), [IO.Path]::GetFileNameWithoutExtension($f) + ' Remediated.docx')
                    Copy-Item -LiteralPath $pp.Sug -Destination $out -Force
                    Write-Host '  This file cannot be shown in the page, so the tool saved its automatic fix.'
                    Write-Host ('  Saved: ' + $out) -ForegroundColor Green
                    Add-WorkLog 'Word Fixer' $f $out
                    $saved[[string]$i] = $out; if ($saved.Count -ge $files.Count) { $doneAt = Get-Date }
                    $nx = -1; for ($j = 0; $j -lt $files.Count; $j++) { if (-not $saved.ContainsKey([string]$j)) { $nx = $j; break } }
                    $body = (@{ auto = $true; name = $names[$i]; out = (Split-Path $out -Leaf); next = $nx } | ConvertTo-Json -Compress)
                }
                elseif (-not $pp.Plan) { $body = (@{ error = $(if ($pp.Err) { $pp.Err } else { 'This file could not be shown in the page.' }) } | ConvertTo-Json -Compress) }
                else { $body = (@{ name = $names[$i]; paras = $pp.Plan.Items } | ConvertTo-Json -Compress -Depth 5) }
            }
            elseif ($req.HttpMethod -eq 'POST') {
                $sr = New-Object IO.StreamReader($req.InputStream, [Text.Encoding]::UTF8); $raw = $sr.ReadToEnd(); $sr.Close()
                if ($path -eq '/api/save') {
                    $data = $raw | ConvertFrom-Json; $i = [int]$data.i; $f = $files[$i]; $pp = $plans[$i]
                    if (-not $pp -or -not $pp.Plan) { throw 'Open the file in the page first.' }
                    $choices = @{}
                    foreach ($pr in $data.choices.PSObject.Properties) { $choices[[string]$pr.Name] = @{ k = [string]$pr.Value.k; n = [int]$pr.Value.n } }
                    $out = [IO.Path]::Combine([IO.Path]::GetDirectoryName($f), [IO.Path]::GetFileNameWithoutExtension($f) + ' Remediated.docx')
                    $skipped = Save-WordEdit $pp.Sug $out $choices $pp.Plan.Orig
                    Write-Host ('  ' + $choices.Count + ' paragraph(s) changed by you on the page')
                    try { Invoke-LookCheck $f $out -NoPageCheck } catch { Write-Host ('  CHECK: the look check could not run: ' + $_.Exception.Message) -ForegroundColor Yellow }
                    foreach ($s in $skipped) { Write-Host ('  CHECK: ' + $s) -ForegroundColor Yellow }
                    Write-Host ('  Saved: ' + $out) -ForegroundColor Green
                    Add-WorkLog 'Word Fixer' $f $out
                    $saved[[string]$i] = $out
                    if ($saved.Count -ge $files.Count) { $doneAt = Get-Date }
                    $nx = -1; for ($j = 0; $j -lt $files.Count; $j++) { if (-not $saved.ContainsKey([string]$j)) { $nx = $j; break } }
                    $body = (@{ ok = $true; out = (Split-Path $out -Leaf); next = $nx; skipped = @($skipped) } | ConvertTo-Json -Compress -Depth 3)
                }
                elseif ($path -eq '/api/open') {
                    $d = $raw | ConvertFrom-Json; $o = $saved[[string][int]$d.i]
                    if ($o -and (Test-Path -LiteralPath $o)) { Start-Process -FilePath 'explorer.exe' -ArgumentList ('/select,"' + $o + '"') }
                    $body = '{"ok":true}'
                }
                elseif ($path -eq '/api/quit') { $body = '{"ok":true}'; $quit = $true }
                else { $status = 404; $body = '{"error":"Not found"}' }
            }
            else { $status = 404; $body = '{"error":"Not found"}' }
        } catch {
            $status = 500; $body = (@{ error = $_.Exception.Message } | ConvertTo-Json -Compress)
            Write-Host ('  FAILED: ' + $_.Exception.Message) -ForegroundColor Red
        }
        $bytes = [Text.Encoding]::UTF8.GetBytes($body)
        $res.StatusCode = $status; $res.ContentType = $ctype; $res.ContentLength64 = $bytes.Length
        $res.OutputStream.Write($bytes, 0, $bytes.Length); $res.OutputStream.Close()
    }
    $listener.Stop()
    foreach ($k in $plans.Keys) { try { Remove-Item -LiteralPath $plans[$k].Sug -Force -ErrorAction SilentlyContinue } catch { } }
    Write-Host 'Page closed.'
}

# ----------------------------------------------------------------- look check
# After the fix the remediated file is compared with the original, paragraph by paragraph: text, spaces, tabs, punctuation,
# fonts, sizes, bold / italic, colours, indents, spacing, alignment, tab stops, borders, page flow settings, the list numbers the
# reader sees and their look. Anything that changed (other than the heading styles and the list levels) is put back, then the
# file is checked again, up to 5 rounds.
$script:RenumTexts = @()
function Get-LookEngine {
    if ('S4CLook.Engine' -as [type]) { return $true }
    try {
        if ($PSVersionTable.PSEdition -eq 'Core') { Add-Type -TypeDefinition $script:LookSrc -IgnoreWarnings -ErrorAction Stop }
        else { Add-Type -TypeDefinition $script:LookSrc -ReferencedAssemblies @('System.Xml', 'System.Core', 'System.IO.Compression') -IgnoreWarnings -ErrorAction Stop }
    } catch { $script:LookLoadError = $_.Exception.Message; return $false }
    return [bool]('S4CLook.Engine' -as [type])
}
function Get-LookSidecar([string]$fixedPath) {
    $base = if ($env:LOCALAPPDATA) { $env:LOCALAPPDATA } else { [IO.Path]::GetTempPath() }
    $dir = Join-Path (Join-Path $base 'S4C_Tools') 'LookCheck'
    $sha = [Security.Cryptography.SHA1]::Create()
    $h = [BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes(([IO.Path]::GetFullPath($fixedPath)).ToLowerInvariant()))).Replace('-', '')
    return @{ Dir = $dir; Path = (Join-Path $dir ($h + '.tsv')) }
}


# ---- list review (version 5.7): where in the document (page, heading, first words) the lists still need a look.
# Page numbers come from the page breaks Word saved in the original file (no Word is opened).
function Read-MainParas([string]$path) {
    $res = @{ paras = (New-Object System.Collections.Generic.List[object]); hasPages = $false }
    try {
        $W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
        $zip = [IO.Compression.ZipFile]::OpenRead($path)
        try {
            $xml = $null; $stx = $null
            foreach ($en in $zip.Entries) {
                if ($en.FullName -eq 'word/document.xml' -or $en.FullName -eq 'word/styles.xml') {
                    $sr = New-Object IO.StreamReader($en.Open(), [Text.Encoding]::UTF8); $txt = $sr.ReadToEnd(); $sr.Close()
                    $dd = New-Object Xml.XmlDocument; $dd.XmlResolver = $null; $dd.LoadXml($txt)
                    if ($en.FullName -eq 'word/document.xml') { $xml = $dd } else { $stx = $dd }
                }
            }
        } finally { $zip.Dispose() }
        if (-not $xml) { return $res }
        $styName = @{}; $styNum = @{}
        if ($stx) { foreach ($st in $stx.GetElementsByTagName('style', $W)) { $id = $st.GetAttribute('styleId', $W); $nn = $st.GetElementsByTagName('name', $W); if ($nn.Count -gt 0) { $styName[$id] = $nn[0].GetAttribute('val', $W) }; if ($st.GetElementsByTagName('numId', $W).Count -gt 0) { $styNum[$id] = $true } } }
        $hasLR = ($xml.GetElementsByTagName('lastRenderedPageBreak', $W).Count -gt 0)
        $res.hasPages = $hasLR
        $page = 1; $main = 0
        foreach ($p in $xml.GetElementsByTagName('p', $W)) {
            $skip = $false; $inTx = $false; $inTbl = $false
            for ($x = $p.ParentNode; $x -ne $null; $x = $x.ParentNode) { $ln = $x.LocalName; if ($ln -eq 'txbxContent') { $inTx = $true } elseif ($ln -eq 'Fallback' -or $ln -eq 'del' -or $ln -eq 'moveFrom') { $skip = $true } elseif ($ln -eq 'tbl') { $inTbl = $true } }
            if ($skip) { continue }
            if ($inTx) { continue }
            $sid = ''; $hasNum = $false; $pbb = $false
            $ppr = $null; foreach ($c in $p.ChildNodes) { if ($c.LocalName -eq 'pPr') { $ppr = $c; break } }
            if ($ppr) {
                foreach ($c in $ppr.ChildNodes) { if ($c.LocalName -eq 'pStyle') { $sid = $c.GetAttribute('val', $W) } elseif ($c.LocalName -eq 'numPr') { $hasNum = $true } elseif ($c.LocalName -eq 'pageBreakBefore') { $pbb = $true } }
            }
            if (-not $hasNum -and $sid -and $styNum.ContainsKey($sid)) { $hasNum = $true }
            if ((-not $hasLR) -and $pbb) { $page++ }
            $seenText = $false; $pend = 0; $sb = New-Object Text.StringBuilder
            foreach ($n in $p.GetElementsByTagName('*')) {
                $ln = $n.LocalName
                if ($ln -eq 't') { $seenText = $true; [void]$sb.Append($n.InnerText) }
                elseif ($ln -eq 'lastRenderedPageBreak') { if (-not $seenText) { $page++ } else { $pend++ } }
                elseif ($ln -eq 'br' -and (-not $hasLR) -and $n.GetAttribute('type', $W) -eq 'page') { $pend++ }
            }
            $nm = if ($sid -and $styName.ContainsKey($sid)) { [string]$styName[$sid] } else { $sid }
            $res.paras.Add([pscustomobject]@{ Main = $main; Page = $page; Style = $nm; Text = $sb.ToString(); HasNum = $hasNum; InTbl = $inTbl; Id = $p.GetAttribute('paraId', 'http://schemas.microsoft.com/office/word/2010/wordml') })
            $page += $pend; $main++
        }
    } catch { }
    return $res
}
function Get-ListReview($lk, [string]$orig, [string]$fixed) {
    $out = New-Object System.Collections.Generic.List[object]
    $OP = Read-MainParas $orig; $RP = Read-MainParas $fixed
    if ($OP.paras.Count -eq 0 -or $RP.paras.Count -eq 0) { return $out }
    $isHead = { param($q) ([string]$q.Style) -match '^(?i)(heading\s*\d|title)$' }
    $nearHead = @{}; $lastHead = ''
    foreach ($q in $RP.paras) { if ((& $isHead $q) -and $q.Text.Trim()) { $lastHead = $q.Text.Trim() }; $nearHead[[int]$q.Main] = $lastHead }
    $rById = @{}; foreach ($q in $RP.paras) { if ($q.Id) { $rById[[string]$q.Id] = $q } }
    $add = {
        param($om, $rm, [string]$kind, [string]$why, [string]$txt)
        $pg = $null; if ($om -ge 0 -and $om -lt $OP.paras.Count -and $OP.hasPages) { $pg = $OP.paras[$om].Page }
        $hd = ''; if ($rm -ge 0 -and $nearHead.ContainsKey([int]$rm)) { $hd = $nearHead[[int]$rm] }
        $short = ($txt.Trim() -replace '\s+', ' '); if ($short.Length -gt 60) { $short = $short.Substring(0, 57) + '...' }
        $hd2 = ($hd -replace '\s+', ' '); if ($hd2.Length -gt 40) { $hd2 = $hd2.Substring(0, 37) + '...' }
        $out.Add([pscustomobject]@{ Page = $pg; Heading = $hd2; Kind = $kind; Why = $why; Text = $short; Order = $out.Count; Main = [int]$rm })
    }
    $ladder = { param([string]$lb)
        if ($lb -cmatch '^[IVXLC]{2,}\.$') { return @(0) }
        if ($lb -cmatch '^[IVXLC]\.$') { return @(0, 1) }
        if ($lb -cmatch '^[A-Z]\.$') { return @(1) }
        if ($lb -cmatch '^\d+\.$') { return @(2) }
        if ($lb -cmatch '^[ivxlc]{2,}\.$') { return @(4) }
        if ($lb -cmatch '^[ivxlc]\.$') { return @(3, 4) }
        if ($lb -cmatch '^[a-z]\.$') { return @(3) }
        return $null }
    $inOutline = $false
    $maps = @($lk.Map | Sort-Object { [int]$_.RMain })
    $seenUnsure = @{}
    foreach ($m in $maps) {
        $om = [int]$m.OMain; $rm = [int]$m.RMain
        if ($rm -lt 0 -or $rm -ge $RP.paras.Count) { continue }
        $rpar = $RP.paras[$rm]; $opar = $(if ($om -ge 0 -and $om -lt $OP.paras.Count) { $OP.paras[$om] } else { $null })
        if ($rpar.InTbl) { continue }
        if (& $isHead $rpar) { $inOutline = $false; continue }
        $rt = $rpar.Text
        # 1. a number or letter typed by hand that did not become a real list
        if (-not $m.RList -and $rt.Trim() -and $rt -match '^\s*\(?(\d{1,3}|[A-Za-z]{1,2}|[ivxlcIVXLC]{2,6})[\.\)]\s*\S' -and $rt.Trim().Length -le 400) {
            & $add $om $rm 'List not defined' 'still typed by hand, not a real list' $rt; continue
        }
        # 2. a list in the original that is no longer a list
        if ($m.OList -and -not $m.RList -and $rt.Trim() -and ([string]$m.OLabel).Trim() -match '[\w]') { & $add $om $rm 'List not defined' 'was a list in the original, no longer one' $rt; continue }
        if (-not $m.RList) { continue }
        # 3. the number shown differs from the original
        $rl = ([string]$m.RLabel).Trim(); $ol = ''
        if ($m.OList) { $ol = ([string]$m.OLabel).Trim() }
        elseif ($opar -and $opar.Text -match '^\s*(\(?(?:\d{1,3}|[A-Za-z]{1,6})[\.\)])') { $ol = $Matches[1] }
        if ($ol -and $rl -and $ol -ne $rl -and $ol -notmatch '^[^\w]+$') { & $add $om $rm 'Numbering differs' ("shows '" + $rl + "', the original showed '" + $ol + "'") $rt }
        # 4. the level does not fit the ladder (checked inside the lecture outline only)
        if ($rl -cmatch '^[IVXLC]+\.$' -and [int]$m.RLvl -eq 0) { $inOutline = $true }
        if ($inOutline) {
            $exp = & $ladder $rl
            if ($exp -and [int]$m.RLvl -le 4 -and ($exp -notcontains [int]$m.RLvl)) { & $add $om $rm 'List level' ("'" + $rl + "' is on level " + ([int]$m.RLvl + 1) + ", the ladder puts it on level " + ($exp[0] + 1)) $rt }
        }
        # 5. lines the tool had to guess
        if ($rpar.Id -and $script:UnsureIds.ContainsKey([string]$rpar.Id) -and -not $seenUnsure.ContainsKey([string]$rpar.Id)) { $seenUnsure[[string]$rpar.Id] = $true; & $add $om $rm 'Please check' ([string]$script:UnsureIds[[string]$rpar.Id]) $rt }
    }
    return $out
}

function Invoke-LookCheck([string]$orig, [string]$fixed, [switch]$NoPageCheck) {
    $t0 = Get-Date
    if (-not (Get-LookEngine)) {
        Write-Host ('  CHECK: the look check could not run on this PC (' + $script:LookLoadError + '). Compare the file with the original by eye.') -ForegroundColor Yellow
        Write-Host 'Result: Document|Look check could not run|Needs review|Compare the remediated file with the original by eye'
        return
    }
    $r = [S4CLook.Engine]::Run($orig, $fixed, [string[]]@($script:RenumTexts), 5, $true)
    if ($r.Error) {
        Write-Host ('  CHECK: the look check stopped: ' + $r.Error + ' (the file is saved as fixed; compare it with the original by eye)') -ForegroundColor Yellow
        Write-Host ('Result: Document|Look check stopped|Needs review|' + ($r.Error -replace '[|\r\n]', ' '))
        return
    }
    $put = @($r.Log | Where-Object { $_.Status -eq 'Put back' }).Count
    $rounds = @($r.Rounds)
    $nRounds = @($rounds | Where-Object { $_.Fixed -gt 0 }).Count
    if ($put -gt 0) { Write-Host ('  Look check: ' + $put + ' difference(s) from the original put back in ' + $nRounds + ' round(s) (text, spacing, fonts, indents, list numbers)') }
    else { Write-Host '  Look check: the remediated file already matched the original (only headings and list levels differ)' }
    $pc = $null   # (the page check in Word was removed in version 5.4)
    $pageOf = @{}
    $origPages = $null
    try { $origPages = Read-MainParas $orig; if ($origPages.hasPages) { foreach ($q in $origPages.paras) { $pageOf[[int]$q.Main] = $q.Page } } } catch { }
    $whereOf = { param($d) if ($d.OMain -ge 0 -and $pageOf.ContainsKey([int]$d.OMain)) { 'Page ' + $pageOf[[int]$d.OMain] } elseif ($d.Part -and $d.Part -ne 'word/document.xml') { ($d.Part -replace '^word/', '' -replace '\.xml$', '' -replace '\d+$', '') } elseif ($d.OIndex -ge 0) { 'Paragraph ' + ($d.OIndex + 1) } else { 'Paragraph' } }
    # ---- what is still different
    $left = New-Object System.Collections.Generic.List[object]
    foreach ($d in @($r.Left)) { $left.Add([pscustomobject]@{ Where = (& $whereOf $d); What = ($d.Kind + ': ' + $d.Where) }) }
    if ($pc -and $pc.ran) { foreach ($b in $pc.bad) { $left.Add([pscustomobject]@{ Where = ('Page ' + $b.Page); What = ('"' + $b.Text + '" ' + $b.Why) }) } }
    foreach ($l in ($left | Select-Object -First 40)) { Write-Host ('  CHECK: still different from the original - ' + $l.Where + ': ' + $l.What) -ForegroundColor Yellow }
    # ---- results for the S4C Tools page
    $allowed = @()
    if ($r.Headings) { $allowed += ([string]$r.Headings + ' heading style(s) applied (the text keeps its look)') }
    if ($r.ListItems) { $allowed += ([string]$r.ListItems + ' list item(s) on real list levels') }
    if ($r.Labels) { $allowed += ([string]$r.Labels + ' typed number(s) / bullet(s) made Word numbering (the same numbers are shown)') }
    # what the tool itself did to the lists (its own record), so every list change is shown even when the comparison counted none
    $listLines = @(@($script:ToolReport) | Where-Object { $_ -and ([string]$_).StartsWith('Lists:') } | ForEach-Object { ([string]$_).Substring(6).Trim() })
    if ($listLines.Count -gt 0) {
        $allowed = @($allowed | Where-Object { $_ -notlike '*list item(s) on real list levels*' })
        foreach ($ll in $listLines) { $allowed += ('List: ' + $ll); Write-Host ('Result: Document|List change|Fixed|' + ($ll -replace '[|\r\n]', ' ')) }
    }
    if ($listLines.Count -eq 0 -and -not $r.ListItems -and -not $r.Labels) { $allowed += 'List: no list level needed changing in this file' }
    if ($r.Headings) { Write-Host ('Result: Document|Heading styles applied|Fixed|' + $r.Headings + ' heading(s), look kept as in the original') }
    if ($r.ListItems) { Write-Host ('Result: Document|List levels set|Fixed|' + $r.ListItems + ' list item(s), the numbers shown stay the same') }
    if ($put -gt 0) { Write-Host ('Result: Document|Look check: put back to match the original|Fixed|' + $put + ' difference(s) in text, spacing, fonts, indents or list numbers put back in ' + $nRounds + ' round(s)') }
    else { Write-Host 'Result: Document|Look check: matches the original|Fixed|Only headings and list levels differ' }
    foreach ($l in ($left | Select-Object -First 60)) { Write-Host ('Result: ' + $l.Where + '|Still different from the original|Needs review|' + (($l.What + ' - kept as is; check by hand') -replace '[|\r\n]', ' ')) }
    # ---- list review: every list problem left in the file, with the page of the original, the heading above it and the first words
    $review = @(); try { $review = @(Get-ListReview $r $orig $fixed) } catch { $review = @() }
    # lines of the same kind on the same page and under the same heading are one entry ("first words ... and N more line(s)")
    $grouped = New-Object System.Collections.Generic.List[object]; $gl = $null
    foreach ($v in @($review | Sort-Object -Property Order)) {
        $canGroup = ($v.Kind -eq 'List not defined' -or $v.Kind -eq 'List level')
        if ($gl -and $canGroup -and $gl.Kind -eq $v.Kind -and [string]$gl.Page -eq [string]$v.Page -and $gl.Heading -eq $v.Heading) { $gl.More++ ; continue }
        $gl = [pscustomobject]@{ Page = $v.Page; Heading = $v.Heading; Kind = $v.Kind; Why = $v.Why; Text = $v.Text; Order = $grouped.Count; More = 0; Main = $v.Main }
        $grouped.Add($gl)
    }
    foreach ($v in $grouped) { if ($v.More -gt 0) { $v.Why = ($v.Why + ' - and ' + $v.More + ' more line(s) like it on this page') } }
    $review = $grouped.ToArray()
    $noPages = ($origPages -and -not $origPages.hasPages)
    if ($review.Count -gt 0) {
        $kinds = @($review | Group-Object Kind | ForEach-Object { [string]$_.Count + ' ' + $_.Name.ToLowerInvariant() })
        Write-Host ('  CHECK: list review - ' + $review.Count + ' spot(s) to look at (' + ($kinds -join ', ') + '):') -ForegroundColor Yellow
        foreach ($v in ($review | Sort-Object @{ Expression = { if ($null -eq $_.Page) { 99999 } else { [int]$_.Page } } }, Order | Select-Object -First 150)) {
            $pg = if ($null -ne $v.Page) { 'Page ' + $v.Page } else { 'Page unknown' }
            $hd = if ($v.Heading) { ' (under "' + $v.Heading + '")' } else { '' }
            Write-Host ('  CHECK: ' + $pg + $hd + ' - ' + $v.Kind + ': "' + $v.Text + '" ' + $v.Why) -ForegroundColor Yellow
            Write-Host ('Result: ' + $pg + $hd + '|' + $v.Kind + '|Needs review|"' + (($v.Text + '" - ' + $v.Why) -replace '[|\r\n]', ' '))
        }
        if ($review.Count -gt 150) { Write-Host ('Result: Document|List review|Needs review|' + ($review.Count - 150) + ' more spot(s) not listed') }
        if ($noPages) { Write-Host 'Result: Document|List review: page numbers|Needs review|This file has no saved page breaks (open it in Word and save it once to get page numbers); the headings above are shown instead' }
    } else { Write-Host 'Result: Document|List review|Fixed|No list problem found: every list is real, numbers match the original and levels follow the ladder' }
    $look = [ordered]@{
        secs = [math]::Round(((Get-Date) - $t0).TotalSeconds, 0)
        file = $fixed
        rounds = @($rounds | ForEach-Object { [ordered]@{ found = $_.Found; fixed = $_.Fixed } })
        pages = $(if ($pc -and $pc.ran) { [ordered]@{ ran = $true; total = $pc.pagesR; orig = $pc.pagesO; diff = @($pc.diff); view = $pc.view } } else { [ordered]@{ ran = $false; why = 'removed' } })
        left = @($left | Select-Object -First 60 | ForEach-Object { [ordered]@{ where = $_.Where; what = $_.What } })
        review = @($review | Sort-Object @{ Expression = { if ($null -eq $_.Page) { 99999 } else { [int]$_.Page } } }, Order | Select-Object -First 150 | ForEach-Object { [ordered]@{ page = $_.Page; heading = $_.Heading; kind = $_.Kind; text = $_.Text; why = $_.Why; main = $_.Main } })
        allowed = $allowed
    }
    Write-Host ('Look: ' + (ConvertTo-Json -InputObject $look -Depth 9 -Compress))
    # ---- rows for the "Look check" sheet of the Excel report (read by the integrity check, then deleted)
    if ($env:WF_NOLOG -ne '1') { try {
        $sc = Get-LookSidecar $fixed
        if (-not (Test-Path -LiteralPath $sc.Dir)) { [void](New-Item -ItemType Directory -Path $sc.Dir -Force) }
        $sb = New-Object Text.StringBuilder
        $cl = { param($s) return ([string]$s -replace "[`t`r`n]", ' ') }
        [void]$sb.AppendLine((@('#', 'Where', 'What changed', 'Original', 'Remediated (before put back)', 'Round', 'Status', 'Paragraph') -join "`t"))
        $n = 0
        foreach ($d in @($r.Log)) { $n++; if ($n -gt 3000) { break }; [void]$sb.AppendLine((@($n, (& $whereOf $d), (& $cl $d.Kind), (& $cl $d.Orig), (& $cl $d.Rem), $d.Round, $d.Status, (& $cl $d.Where)) -join "`t")) }
        foreach ($d in @($r.Left)) { $n++; [void]$sb.AppendLine((@($n, (& $whereOf $d), (& $cl $d.Kind), (& $cl $d.Orig), (& $cl $d.Rem), '-', 'Still different - check by hand', (& $cl $d.Where)) -join "`t")) }
        $sum = @('#summary', ('Rounds: ' + (@($rounds | ForEach-Object { [string]$_.Found + ' found / ' + [string]$_.Fixed + ' put back' }) -join ', ')), ('Still different: ' + $left.Count)) -join "`t"
        [void]$sb.AppendLine($sum)
        [IO.File]::WriteAllText($sc.Path, $sb.ToString(), (New-Object Text.UTF8Encoding($false)))
    } catch { } }
}

# ----------------------------------------------------------------- edit list levels (5.9)
# OUTLINE: lists the headings and list lines of a remediated file (page, level, number shown, number style) for the S4C Tools page.
# APPLY: sets the list level / number style / typed number / plain text and (optionally) the text of chosen lines, keeping a backup.
$script:StyDefs = @(@('upperRoman', '%L.'), @('upperLetter', '%L.'), @('decimal', '%L.'), @('lowerLetter', '%L.'), @('lowerRoman', '%L.'), @('lowerLetter', '(%L)'), @('lowerRoman', '(%L)'), @('decimal', '(%L)'))
function Get-MainNodes($doc) {
    $res = New-Object System.Collections.Generic.List[object]
    foreach ($p in $doc.GetElementsByTagName('p', $NS_W)) {
        $skip = $false
        for ($x = $p.ParentNode; $x -ne $null; $x = $x.ParentNode) { $ln = $x.LocalName; if ($ln -eq 'txbxContent' -or $ln -eq 'Fallback' -or $ln -eq 'del' -or $ln -eq 'moveFrom') { $skip = $true; break } }
        if (-not $skip) { $res.Add($p) }
    }
    return ,$res.ToArray()
}
function Get-LvlStyleIdx($lvNode, $nnsm) {
    if (-not $lvNode) { return -1 }
    $f = WAttr (SSN $lvNode 'w:numFmt' $nnsm) 'val'; $t = [string](WAttr (SSN $lvNode 'w:lvlText' $nnsm) 'val'); $par = $t.StartsWith('(')
    switch ($f) { 'upperRoman' { return 0 } 'upperLetter' { return 1 } 'decimal' { if ($par) { return 7 } else { return 2 } } 'lowerLetter' { if ($par) { return 5 } else { return 3 } } 'lowerRoman' { if ($par) { return 6 } else { return 4 } } default { return -1 } }
}
function Read-NumMaps($num, $nnsm) {
    $m = @{ numToAbs = @{}; abs = @{} }
    if (-not $num) { return $m }
    foreach ($n in $num.SelectNodes('/w:numbering/w:num', $nnsm)) { $m.numToAbs[(WAttr $n 'numId')] = WAttr (SSN $n 'w:abstractNumId' $nnsm) 'val' }
    foreach ($a in $num.SelectNodes('/w:numbering/w:abstractNum', $nnsm)) { $m.abs[(WAttr $a 'abstractNumId')] = $a }
    return $m
}
function Get-ParaNumInfo($p, $nsm, $info, [string]$defStyle) {
    $pPr = $p.SelectSingleNode('w:pPr', $nsm); $sid = $null; $pn = $null
    if ($pPr) { $sid = WAttr (SSN $pPr 'w:pStyle' $nsm) 'val'; $pn = SSN $pPr 'w:numPr' $nsm }
    if (-not $sid) { $sid = $defStyle }
    $sn = Get-StyleChainValue $info $sid 'numPr'
    $nid = $null; $il = $null
    if ($pn) { $nid = WAttr (SSN $pn 'w:numId' $nsm) 'val'; $il = WAttr (SSN $pn 'w:ilvl' $nsm) 'val' }
    if (-not $nid -and $sn) { $nid = WAttr (SSN $sn 'w:numId' $nsm) 'val' }
    if (-not $il -and $sn -and -not $nid) { $il = WAttr (SSN $sn 'w:ilvl' $nsm) 'val' }
    if (-not $il -and $sn) { $il = WAttr (SSN $sn 'w:ilvl' $nsm) 'val' }
    if (-not $il) { $il = '0' }
    return @{ nid = $nid; il = [int]$il }
}
function Get-TypedMarker([string]$text) {
    $m = [regex]::Match($text, '^\s*(\(([ivxlc]+|[a-z]|\d{1,3})\)|([IVXLC]+|[ivxlc]+|[A-Za-z]|\d{1,3})\.)\s*')
    if (-not $m.Success) { return $null }
    $core = if ($m.Groups[2].Success) { $m.Groups[2].Value } else { $m.Groups[3].Value }
    $par = $m.Groups[2].Success
    $sty = 2
    if ($core -match '^\d+$') { $sty = $(if ($par) { 7 } else { 2 }) }
    elseif ($par) { $sty = $(if ($core -cmatch '^[ivx]+$') { 6 } else { 5 }) }
    elseif ($core -cmatch '^[IVX]+$') { $sty = 0 }
    elseif ($core -cmatch '^[A-Z]$') { $sty = 1 }
    elseif ($core -cmatch '^[ivx]+$') { $sty = 4 }
    elseif ($core -cmatch '^[a-z]$') { $sty = 3 }
    else { return $null }
    $val = 1
    if ($core -match '^\d+$') { $val = [int]$core }
    elseif ($sty -eq 0 -or $sty -eq 4 -or $sty -eq 6) { $val = ConvertFrom-Roman $core }
    else { $val = [int][char]$core.ToUpperInvariant()[0] - 64 }
    if ($val -lt 1) { $val = 1 }
    return @{ len = $m.Length; text = $m.Value.Trim(); sty = $sty; val = $val }
}
function Get-OutlineData([string]$path) {
    $mp = Read-MainParas $path
    $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        $doc = New-XmlDoc (Read-Entry $zip 'word/document.xml'); $nsm = New-Ns $doc
        $sty = New-XmlDoc (Read-Entry $zip 'word/styles.xml'); $snsm = New-Ns $sty
        $nx = Read-Entry $zip 'word/numbering.xml'
    } finally { $zip.Dispose() }
    $num = $null; $nnsm = $null; if ($nx) { $num = New-XmlDoc $nx; $nnsm = New-Ns $num }
    $info = Get-StyleInfo $sty $snsm; $defStyle = Get-DefaultParaStyle $sty $snsm
    $paras = Get-MainNodes $doc
    $labels = Get-ListLabels $paras $nsm $sty $snsm $num $nnsm $defStyle $info
    $maps = Read-NumMaps $num $nnsm
    $lines = New-Object System.Collections.Generic.List[object]; $seq = 0
    $extra = @{}; foreach ($x in ([string]$env:WF_EXTRA -split ',')) { if ($x -match '^\d+$') { $extra[[int]$x] = $true } }
    for ($i = 0; $i -lt $paras.Count; $i++) {
        $p = $paras[$i]
        $txt = Get-ParaText $p $nsm
        if ($txt.Trim() -eq '') { continue }
        $k = Get-ParaKind $p $nsm $info $defStyle
        $pg = $null; if ($mp.hasPages -and $i -lt $mp.paras.Count) { $pg = $mp.paras[$i].Page }
        $short = $txt; $cut = $false; if ($short.Length -gt 400) { $short = $short.Substring(0, 400); $cut = $true }
        if ($k.k -eq 'head' -or $k.k -eq 'title') {
            $lines.Add([ordered]@{ m = $i; h = $(if ($k.k -eq 'title') { 0 } else { [int]$k.n }); t = $short; pg = $pg }); continue
        }
        if ($k.k -ne 'list') {
            $mk = Get-TypedMarker $txt
            if (($mk -and $k.k -eq 'normal' -and $txt.Length -lt 500) -or $extra.ContainsKey($i)) {
                if (-not $mk) { $mk = @{ len = 0; text = ''; sty = -1 } }
                $lines.Add([ordered]@{ m = $i; q = $seq; t = $short; cut = $cut; pg = $pg; lvl = -1; lab = $mk.text; ml = [int]$mk.len; mv = $(if ($mk.val) { [int]$mk.val } else { 1 }); sty = $mk.sty; num = ''; typed = $true; tbl = [bool]$p.SelectSingleNode('ancestor::w:tbl', $nsm) }); $seq++
            }
            continue
        }
        $ni = Get-ParaNumInfo $p $nsm $info $defStyle
        $lb = [string]$labels[$p]
        $sIdx = -1
        if ($ni.nid -and $maps.numToAbs.ContainsKey($ni.nid)) { $an = $maps.abs[$maps.numToAbs[$ni.nid]]; if ($an) { $sIdx = Get-LvlStyleIdx (SSN $an ("w:lvl[@w:ilvl='" + $ni.il + "']") $nnsm) $nnsm } }
        $inTbl = [bool]$p.SelectSingleNode('ancestor::w:tbl', $nsm)
        $lines.Add([ordered]@{ m = $i; q = $seq; t = $short; cut = $cut; pg = $pg; lvl = $ni.il; lab = $lb; sty = $sIdx; num = [string]$ni.nid; tbl = $inTbl }); $seq++
    }
    $us = [ordered]@{}
    foreach ($ln in $lines) { if ($ln.Contains('num') -and $ln.num -and -not $us.Contains([string]$ln.num) -and $maps.numToAbs.ContainsKey([string]$ln.num)) { $an = $maps.abs[$maps.numToAbs[[string]$ln.num]]; $arr = @(); for ($k = 0; $k -le 8; $k++) { $arr += (Get-LvlStyleIdx (SSN $an ("w:lvl[@w:ilvl='" + $k + "']") $nnsm) $nnsm) }; $us[[string]$ln.num] = $arr } }
    return [ordered]@{ file = $path; name = [IO.Path]::GetFileName($path); pages = [bool]$mp.hasPages; lines = $lines.ToArray(); us = $us }
}
function Set-ParaNumPrDirect($doc, $p, $nsm, [string]$il, [string]$nid) {
    $pPr = $p.SelectSingleNode('w:pPr', $nsm); if (-not $pPr) { $pPr = New-W $doc 'pPr'; [void]$p.PrependChild($pPr) }
    foreach ($x in @($pPr.SelectNodes('w:numPr', $nsm))) { [void]$pPr.RemoveChild($x) }
    $np = New-W $doc 'numPr'; $i1 = New-W $doc 'ilvl'; Set-WAttr $i1 'val' $il; $n1 = New-W $doc 'numId'; Set-WAttr $n1 'val' $nid
    [void]$np.AppendChild($i1); [void]$np.AppendChild($n1); [void]$pPr.AppendChild($np); Sort-Kids $pPr $PPR_ORDER
}
function Add-TypedLabelRun($doc, $p, $nsm, [string]$label) {
    $first = $null; foreach ($r in $p.SelectNodes('w:r', $nsm)) { if ($r.SelectSingleNode('w:t', $nsm)) { $first = $r; break } }
    $nr = New-W $doc 'r'
    if ($first) { $rp = $first.SelectSingleNode('w:rPr', $nsm); if ($rp) { [void]$nr.AppendChild($rp.CloneNode($true)) } }
    $t = New-W $doc 't'; $t.InnerText = $label
    $a = $doc.CreateAttribute('xml', 'space', 'http://www.w3.org/XML/1998/namespace'); $a.Value = 'preserve'; [void]$t.Attributes.Append($a)
    [void]$nr.AppendChild($t); [void]$nr.AppendChild((New-W $doc 'tab'))
    if ($first) { [void]$first.ParentNode.InsertBefore($nr, $first) } else { [void]$p.AppendChild($nr) }
}
function Set-ParaTextOnly($p, $nsm, [string]$newText) {
    $ts = @($p.SelectNodes('.//w:t', $nsm)); if ($ts.Count -eq 0) { return $false }
    $ts[0].InnerText = $newText
    $a = $ts[0].Attributes['xml:space']; if (-not $a) { $a = $ts[0].OwnerDocument.CreateAttribute('xml', 'space', 'http://www.w3.org/XML/1998/namespace'); $a.Value = 'preserve'; [void]$ts[0].Attributes.Append($a) } else { $a.Value = 'preserve' }
    for ($k = 1; $k -lt $ts.Count; $k++) { $ts[$k].InnerText = '' }
    return $true
}
# ----------------------------------------------------------------- the tool learns from the person's changes (version 6.2)
# Every time changes are saved from "Edit list levels", the tool remembers what was wrong and what the person chose, in
# S4C_Learned.local.json next to this script (this PC only). On the next run it applies a correction only when the same kind of
# line was changed the same way again and again (at least 3 times, and at least 3 of every 4 times that kind of line was seen).
function Get-LearnPath { return (Join-Path $PSScriptRoot 'S4C_Learned.local.json') }
function Read-Learned {
    $lp = Get-LearnPath
    $o = [ordered]@{ version = 1; off = $false; rules = [ordered]@{}; saves = 0; updated = '' }
    if (Test-Path -LiteralPath $lp) {
        try {
            $j = (Get-Content -LiteralPath $lp -Raw -Encoding UTF8) | ConvertFrom-Json
            if ($j.off) { $o.off = $true }
            if ($j.saves) { $o.saves = [int]$j.saves }
            foreach ($pr in $j.rules.PSObject.Properties) { $h = [ordered]@{}; foreach ($q in $pr.Value.PSObject.Properties) { $h[$q.Name] = [int]$q.Value }; $o.rules[$pr.Name] = $h }
        } catch { }
    }
    return $o
}
function Save-Learned($o) {
    $o.updated = (Get-Date).ToString('yyyy-MM-dd HH:mm')
    [IO.File]::WriteAllText((Get-LearnPath), (ConvertTo-Json -InputObject $o -Depth 5), (New-Object Text.UTF8Encoding($false)))
}
# what a line looks like to the learner: its number style, its level now, and the level of the list line just above it
function Get-LearnKeys($ol, [string]$fmt) {
    $res = @{}; $prev = -1
    foreach ($ln in $ol.lines) {
        if (-not $ln.Contains('q')) { continue }
        $typed = ($ln.Contains('typed') -and $ln.typed)
        if ($typed) { $res[[int]$ln.m] = ($fmt + '|T|' + $ln.sty + '|' + $prev) }
        else { $res[[int]$ln.m] = ($fmt + '|L|' + $ln.sty + '|' + $ln.lvl + '|' + $prev); $prev = [int]$ln.lvl }
    }
    return $res
}
function Add-LearnedFromEdits($ol, $edits, [string]$fmt) {
    $keys = Get-LearnKeys $ol $fmt
    $L = Read-Learned; $em = @{}
    foreach ($e in $edits) { $em[[int]$e.m] = $e }
    $n = 0
    foreach ($ln in $ol.lines) {
        if (-not $ln.Contains('q')) { continue }
        $m = [int]$ln.m; if (-not $keys.ContainsKey($m)) { continue }
        $k = $keys[$m]; if (-not $L.rules.Contains($k)) { $L.rules[$k] = [ordered]@{} }
        $typed = ($ln.Contains('typed') -and $ln.typed)
        $out = 'K'
        if ($em.ContainsKey($m)) {
            $e = $em[$m]; $lv = [string]$e.lvl
            if ($lv -match '^[0-8]$') {
                $s = 'u'
                if ($null -ne $e.sty -and [string]$e.sty -ne '') {
                    $usual = -2; if ($ln.Contains('num') -and $ln.num -and $ol.us.Contains([string]$ln.num)) { $usual = [int]@($ol.us[[string]$ln.num])[[int]$lv] }
                    if ([int]$e.sty -ne $usual) { $s = 's' + [int]$e.sty }
                }
                $out = 'n' + $lv + ':' + $s
                if (-not $typed -and [int]$lv -eq [int]$ln.lvl -and $s -eq 'u') { $out = 'K' }
            } elseif ($lv -eq 'none' -and -not $typed) { $out = 'none' }
            elseif ($lv -eq 'typed' -and -not $typed) { $out = 'typed' }
            if ($out -ne 'K') { $n++ }
        }
        if (-not $L.rules[$k].Contains($out)) { $L.rules[$k][$out] = 0 }
        $L.rules[$k][$out] = [int]$L.rules[$k][$out] + 1
    }
    if ($n -gt 0) { $L.saves = [int]$L.saves + 1; Save-Learned $L }
    return $n
}
# the corrections the tool is sure about: key -> outcome
function Get-LearnedSure($L) {
    $sure = @{}
    foreach ($k in $L.rules.Keys) {
        $h = $L.rules[$k]; $tot = 0; foreach ($q in $h.Keys) { $tot += [int]$h[$q] }
        $best = ''; $bc = 0; foreach ($q in $h.Keys) { if ($q -ne 'K' -and [int]$h[$q] -gt $bc) { $best = $q; $bc = [int]$h[$q] } }
        if ($best -and $bc -ge 3 -and ($bc * 4) -ge ($tot * 3)) { $sure[$k] = $best }
    }
    return $sure
}
function Invoke-LearnedRules([string]$path) {
    $L = Read-Learned
    if ($L.off -or $L.rules.Count -eq 0) { return }
    $sure = Get-LearnedSure $L
    if ($sure.Count -eq 0) { return }
    $fmt = Get-WfFormat $path
    $ol = Get-OutlineData $path
    $keys = Get-LearnKeys $ol $fmt
    $edits = New-Object System.Collections.Generic.List[object]; $prevE = $null
    foreach ($ln in $ol.lines) {
        if (-not $ln.Contains('q')) { continue }
        $m = [int]$ln.m; if (-not $keys.ContainsKey($m) -or -not $sure.ContainsKey($keys[$m])) { $prevE = $null; continue }
        $o = [string]$sure[$keys[$m]]; $typed = ($ln.Contains('typed') -and $ln.typed)
        $t0 = [string]$ln.t; if ($t0.Length -gt 30) { $t0 = $t0.Substring(0, 30) }
        $e = [ordered]@{ m = $m; q = [int]$ln.q; t0 = $t0 }
        if ($o -match '^n([0-8]):(u|s([0-7]))$') {
            $nl = [int]$Matches[1]
            if (-not $typed -and $nl -eq [int]$ln.lvl -and $Matches[2] -eq 'u') { $prevE = $null; continue }
            $e.lvl = [string]$nl
            if ($Matches[3]) { $e.sty = [int]$Matches[3] }
            if ($typed) {
                $adj = ($prevE -and [string]$prevE.lvl -eq [string]$nl -and [int]$prevE.q -eq ([int]$ln.q - 1) -and $prevE.typed)
                if (-not $adj -and $ln.Contains('mv') -and [int]$ln.mv -gt 1) { $e.start = [int]$ln.mv }
            }
        } elseif ($o -eq 'none' -and -not $typed) { $e.lvl = 'none' }
        elseif ($o -eq 'typed' -and -not $typed) { $e.lvl = 'typed'; $e.label = [string]$ln.lab }
        else { $prevE = $null; continue }
        $e.typed = $typed
        $edits.Add($e); $prevE = $e
    }
    if ($edits.Count -eq 0) { return }
    $tf = Join-Path ([IO.Path]::GetTempPath()) ('s4c_learn_' + [guid]::NewGuid().ToString('N') + '.json')
    try {
        [IO.File]::WriteAllText($tf, (ConvertTo-Json -InputObject ([ordered]@{ edits = @($edits.ToArray()) }) -Depth 5 -Compress), (New-Object Text.UTF8Encoding($false)))
        $r = Invoke-ApplyEdits $path $tf -NoBackup -NoLearn
        if ($r.ok) { Write-Host ('Result: Document|Learned from your earlier changes|Fixed|' + $r.changed + ' line(s) set the way you set them before. Open Edit list levels to change any of them') }
        else { Write-Host ('  CHECK: the learned corrections were not applied: ' + $r.error) -ForegroundColor Yellow }
    } finally { Remove-Item -LiteralPath $tf -Force -ErrorAction SilentlyContinue }
}
function Invoke-ApplyEdits([string]$path, [string]$editsPath, [switch]$NoBackup, [switch]$NoLearn) {
    $spec = (Get-Content -LiteralPath $editsPath -Raw -Encoding UTF8) | ConvertFrom-Json
    $edits = @($spec.edits | Sort-Object { [int]$_.q })
    if ($edits.Count -eq 0) { return [ordered]@{ ok = $false; error = 'No changes were sent.' } }
    $dir = [IO.Path]::GetDirectoryName($path); $base = [IO.Path]::GetFileNameWithoutExtension($path)
    $bk = Join-Path $dir ($base + ' (before level edits).docx'); $bn = 2
    while (Test-Path -LiteralPath $bk) { $bk = Join-Path $dir ($base + ' (before level edits ' + $bn + ').docx'); $bn++ }
    $olBefore = $null; if (-not $NoLearn) { try { $olBefore = Get-OutlineData $path } catch { $olBefore = $null } }
    Copy-Item -LiteralPath $path -Destination $bk
    $skipped = New-Object System.Collections.Generic.List[string]; $done = 0
    $before = $null
    try {
        $zip = [IO.Compression.ZipFile]::Open($path, 'Update')
        try {
            $doc = New-XmlDoc (Read-Entry $zip 'word/document.xml'); $nsm = New-Ns $doc
            $sty = New-XmlDoc (Read-Entry $zip 'word/styles.xml'); $snsm = New-Ns $sty
            $nx = Read-Entry $zip 'word/numbering.xml'; if (-not $nx) { throw 'The file has no list definitions.' }
            $num = New-XmlDoc $nx; $nnsm = New-Ns $num
            $info = Get-StyleInfo $sty $snsm; $defStyle = Get-DefaultParaStyle $sty $snsm
            $paras = Get-MainNodes $doc
            $before = @($paras | ForEach-Object { Get-ParaText $_ $nsm })
            $maps = Read-NumMaps $num $nnsm
            $numRoot = $num.DocumentElement
            $maxA = 0; foreach ($k in $maps.abs.Keys) { if ([int]$k -gt $maxA) { $maxA = [int]$k } }
            $maxN = 0; foreach ($k in $maps.numToAbs.Keys) { if ([int]$k -gt $maxN) { $maxN = [int]$k } }
            $lastAbs = @($num.SelectNodes('/w:numbering/w:abstractNum', $nnsm)) | Select-Object -Last 1
            $grp = $null; $prevQ = -99
            $expect = @{}
            foreach ($e in $edits) {
                $i = [int]$e.m
                if ($i -lt 0 -or $i -ge $paras.Count) { $skipped.Add('A line number was outside the file'); $grp = $null; continue }
                $p = $paras[$i]; $cur = Get-ParaText $p $nsm
                $t0 = [string]$e.t0
                if ($t0 -and -not $cur.Trim().StartsWith($t0.Trim(), [StringComparison]::Ordinal)) { $skipped.Add('"' + $t0 + '": the file changed since it was listed, line left as it was'); $grp = $null; continue }
                $lv = [string]$e.lvl
                $newTxt = $null; if ($null -ne $e.text -and [string]$e.text -ne $cur) { $newTxt = [string]$e.text }
                $prefix = ''
                if ($lv -eq 'none' -or $lv -eq 'typed') {
                    Set-ParaNumPrDirect $doc $p $nsm '0' '0'
                    if ($null -ne $newTxt) { if (Set-ParaTextOnly $p $nsm $newTxt) { $cur = $newTxt } }
                    if ($lv -eq 'typed' -and [string]$e.label) { Add-TypedLabelRun $doc $p $nsm ([string]$e.label); $prefix = [string]$e.label }
                    $grp = $null; $prevQ = [int]$e.q; $expect[$i] = $prefix + $cur; $done++; continue
                }
                $L = [int]$lv; if ($L -lt 0 -or $L -gt 8) { $skipped.Add('"' + $t0 + '": level out of range'); $grp = $null; continue }
                $ni = Get-ParaNumInfo $p $nsm $info $defStyle
                $joined = $false; $mkLen = 0; $startNew = $false
                if (-not $ni.nid -or $ni.nid -eq '0' -or -not $maps.numToAbs.ContainsKey($ni.nid)) {
                    # typed by hand: it joins the list just above it (or, when there is none, a new list of the nearest list before it) and its typed number is removed
                    $prev = $null; $prevNi = $null
                    for ($j = $i - 1; $j -ge [math]::Max(0, $i - 8); $j--) { if ((Get-ParaText $paras[$j] $nsm).Trim()) { $prev = $paras[$j]; break } }
                    if ($prev) { $pn2 = Get-ParaNumInfo $prev $nsm $info $defStyle; if ($pn2.nid -and $pn2.nid -ne '0' -and $maps.numToAbs.ContainsKey($pn2.nid)) { $prevNi = $pn2 } else { $prev = $null } }
                    $startNew = $false
                    if (-not $prev) {
                        for ($j = $i - 1; $j -ge 0; $j--) { $pn2 = Get-ParaNumInfo $paras[$j] $nsm $info $defStyle; if ($pn2.nid -and $pn2.nid -ne '0' -and $maps.numToAbs.ContainsKey($pn2.nid)) { $prev = $paras[$j]; $prevNi = $pn2; break } }
                        $startNew = $true
                    }
                    if (-not $prev) { $skipped.Add('"' + $t0 + '": there is no list before this line to join, so it keeps its place'); $grp = $null; continue }
                    $mk = Get-TypedMarker $cur
                    if ($mk) { $mkLen = $mk.len }
                    $useId = [string]$prevNi.nid
                    $psid = WAttr (SSN $prev 'w:pPr/w:pStyle' $nsm) 'val'
                    Remove-ParaDirect $p $nsm @('numPr', 'outlineLvl')
                    if ($psid) { Set-ParaStyle $p $nsm $psid } else { Remove-ParaDirect $p $nsm @('pStyle') }
                    $ni = @{ nid = $useId; il = [int]$lv }; $joined = $true
                }
                $aid = $maps.numToAbs[$ni.nid]; $an = $maps.abs[$aid]
                $usual = Get-LvlStyleIdx (SSN $an ("w:lvl[@w:ilvl='" + $L + "']") $nnsm) $nnsm
                $want = -1; if ($null -ne $e.sty -and [string]$e.sty -ne '') { $want = [int]$e.sty }
                $useNid = [string]$ni.nid
                $hasStart = ($null -ne $e.start -and [string]$e.start -ne '')
                $stv = 1; if ($hasStart) { $stv = [int]$e.start }
                $wantOv = ($want -ge 0 -and $want -ne $usual)
                $key = $useNid + '|' + $L + '|' + $want
                if ($grp -and $grp.key -eq $key -and [int]$e.q -eq ($prevQ + 1) -and -not $hasStart -and -not $startNew) { $useNid = $grp.nid }
                elseif ($wantOv -or $hasStart -or $startNew) {
                    $absId = [string]$aid; $maxN++
                    if ($wantOv) {
                        $clone = $an.CloneNode($true); $maxA++; $absId = [string]$maxA
                        Set-WAttr $clone 'abstractNumId' $absId
                        $ns1 = SSN $clone 'w:nsid' $nnsm; if ($ns1) { Set-WAttr $ns1 'val' ('{0:X8}' -f (Get-Random -Minimum 268435456 -Maximum 2147483647)) }
                        foreach ($x in @($clone.SelectNodes('w:styleLink|w:numStyleLink|w:lvl/w:pStyle', $nnsm))) { [void]$x.ParentNode.RemoveChild($x) }
                        $lv2 = SSN $clone ("w:lvl[@w:ilvl='" + $L + "']") $nnsm
                        $nf = SSN $lv2 'w:numFmt' $nnsm; $lt = SSN $lv2 'w:lvlText' $nnsm
                        $def = $script:StyDefs[$want]
                        if ($nf) { Set-WAttr $nf 'val' $def[0] }
                        if ($lt) { Set-WAttr $lt 'val' ($def[1] -replace '%L', ('%' + ($L + 1))) }
                        [void]$numRoot.InsertAfter($clone, $lastAbs); $lastAbs = $clone; $maps.abs[$absId] = $clone
                    }
                    $nn = New-W $num 'num'; Set-WAttr $nn 'numId' ([string]$maxN)
                    $ai = New-W $num 'abstractNumId'; Set-WAttr $ai 'val' $absId; [void]$nn.AppendChild($ai)
                    $ov = New-W $num 'lvlOverride'; Set-WAttr $ov 'ilvl' ([string]$L); $so = New-W $num 'startOverride'; Set-WAttr $so 'val' ([string]$stv); [void]$ov.AppendChild($so); [void]$nn.AppendChild($ov)
                    [void]$numRoot.AppendChild($nn); $maps.numToAbs[[string]$maxN] = $absId
                    $grp = @{ key = $key; nid = [string]$maxN }; $useNid = [string]$maxN
                } else { $grp = $null }
                Set-ParaNumPrDirect $doc $p $nsm ([string]$L) $useNid
                if ($joined -and $mkLen -gt 0) { Remove-LeadingChars $p $nsm $mkLen; $cur = $cur.Substring($mkLen) }
                if ($null -ne $newTxt) { if (Set-ParaTextOnly $p $nsm $newTxt) { $cur = $newTxt } }
                $prevQ = [int]$e.q; $expect[$i] = $cur; $done++
            }
            Write-Entry $zip 'word/document.xml' $doc.OuterXml
            Write-Entry $zip 'word/numbering.xml' $num.OuterXml
        } finally { $zip.Dispose() }
        Repair-ZipFlags $path
        # text check: nothing may differ except the renamed lines and the typed numbers that were added
        $zc = [IO.Compression.ZipFile]::OpenRead($path)
        try { $d2 = New-XmlDoc (Read-Entry $zc 'word/document.xml'); $n2 = New-Ns $d2; $null = New-XmlDoc (Read-Entry $zc 'word/numbering.xml') } finally { $zc.Dispose() }
        $nodes2 = Get-MainNodes $d2; $after = @($nodes2 | ForEach-Object { Get-ParaText $_ $n2 })
        $bad = 0; $cntNote = ''
        if ($after.Count -ne $before.Count) { $bad = 999; $cntNote = ' (' + $after.Count + ' lines after, ' + $before.Count + ' before)' } else { for ($i = 0; $i -lt $after.Count; $i++) { $want2 = if ($expect.ContainsKey($i)) { $expect[$i] } else { $before[$i] }; if ($after[$i] -ne $want2) { $bad++ } } }
        if ($bad -gt 0) { Copy-Item -LiteralPath $bk -Destination $path -Force; return [ordered]@{ ok = $false; error = ('The text check found ' + $bad + ' difference(s)' + $cntNote + ', so nothing was changed. The file is as it was.') } }
        $learnedN = 0
        if ($olBefore) { try { $learnedN = Add-LearnedFromEdits $olBefore $edits (Get-WfFormat $path) } catch { $learnedN = 0 } }
        if ($NoBackup) { Remove-Item -LiteralPath $bk -Force -ErrorAction SilentlyContinue; $bk = '' }
        return [ordered]@{ ok = $true; changed = $done; skipped = @($skipped.ToArray()); backup = $bk; learned = $learnedN; text = 'The text check passed: no words changed except the ones you renamed.' }
    } catch {
        try { Copy-Item -LiteralPath $bk -Destination $path -Force } catch { }
        return [ordered]@{ ok = $false; error = ($_.Exception.Message + ' The file is as it was.') }
    }
}

# the look check engine (C#, compiled by PowerShell when the tool starts; about a second)
$script:LookSrc = @'
// S4C Look check engine (Word Tool). C# 5 only (Windows PowerShell 5.1 compiles it with the .NET Framework compiler).
// Compares every paragraph of the original and the remediated .docx (text, spaces, tabs, punctuation, fonts, sizes,
// bold/italic, colours, indents, spacing, alignment, tabs, borders, page flow settings, visible list numbers and their
// look) and puts back anything that changed, except the paragraph style (headings) and the list structure (list levels).
using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Xml;

namespace S4CLook
{
    public class Diff
    {
        public string Part; public int OIndex; public int RIndex; public int OMain = -1; public string Where; public string Kind; public string Orig; public string Rem; public string Status; public int Round;
    }
    public class RoundInfo { public int Found; public int Fixed; }
    public class ParaMap { public int OMain; public int RMain; public int OSkip; public int RSkip; public string Text; public string OKey; public string RKey; public bool Allowed; public bool OList; public bool RList; public int OLvl = -1; public int RLvl = -1; public string OLabel = ""; public string RLabel = ""; }
    public class Result
    {
        public List<RoundInfo> Rounds = new List<RoundInfo>();
        public List<Diff> Log = new List<Diff>();      // every difference found and what happened to it
        public List<Diff> Left = new List<Diff>();     // still different at the end
        public int Headings, ListItems, Labels, ParasO, ParasR;
        public List<ParaMap> Map = new List<ParaMap>();
        public bool Saved; public string Error = "";
        public double Seconds;
    }

    // ------------------------------------------------------------------ package
    class Pkg
    {
        public const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        public List<string> Order = new List<string>();
        public Dictionary<string, byte[]> Raw = new Dictionary<string, byte[]>();
        public Dictionary<string, XmlDocument> Xml = new Dictionary<string, XmlDocument>();
        public HashSet<string> Dirty = new HashSet<string>();
        public XmlNamespaceManager Ns;
        public XmlDocument Styles, Numbering;
        public Dictionary<string, XmlElement> StyleById = new Dictionary<string, XmlElement>();
        public string DefPara = "", DefChar = "";
        public XmlElement PPrDef, RPrDef;
        public Dictionary<string, XmlElement> Abs = new Dictionary<string, XmlElement>();
        public Dictionary<string, XmlElement> Nums = new Dictionary<string, XmlElement>();
        public int DefaultTab = 720;

        public static Pkg Load(string path)
        {
            var p = new Pkg();
            using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var z = new ZipArchive(fs, ZipArchiveMode.Read))
            {
                foreach (var e in z.Entries)
                {
                    using (var s = e.Open()) using (var ms = new MemoryStream()) { s.CopyTo(ms); p.Raw[e.FullName] = ms.ToArray(); }
                    p.Order.Add(e.FullName);
                }
            }
            p.Index();
            return p;
        }
        public XmlDocument Get(string name)
        {
            XmlDocument d;
            if (Xml.TryGetValue(name, out d)) return d;
            byte[] b; if (!Raw.TryGetValue(name, out b)) return null;
            d = new XmlDocument(); d.PreserveWhitespace = true; d.XmlResolver = null;
            using (var ms = new MemoryStream(b)) { var rs = new XmlReaderSettings(); rs.DtdProcessing = DtdProcessing.Prohibit; rs.XmlResolver = null; using (var xr = XmlReader.Create(ms, rs)) d.Load(xr); }
            Xml[name] = d; return d;
        }
        public void Index()
        {
            var doc = Get("word/document.xml");
            Ns = new XmlNamespaceManager(doc.NameTable); Ns.AddNamespace("w", W);
            Styles = Get("word/styles.xml"); Numbering = Get("word/numbering.xml");
            Reindex();
            var st = Get("word/settings.xml");
            if (st != null)
            {
                var dt = st.SelectSingleNode("//w:defaultTabStop", NsFor(st)) as XmlElement;
                int v; if (dt != null && int.TryParse(A(dt, "val"), out v) && v > 0) DefaultTab = v;
            }
        }
        public XmlNamespaceManager NsFor(XmlDocument d) { var n = new XmlNamespaceManager(d.NameTable); n.AddNamespace("w", W); return n; }
        public void Reindex()
        {
            StyleById.Clear(); Abs.Clear(); Nums.Clear(); DefPara = ""; DefChar = ""; PPrDef = null; RPrDef = null;
            if (Styles != null)
            {
                foreach (XmlElement s in Styles.DocumentElement.ChildNodes.OfType<XmlElement>())
                {
                    if (s.LocalName == "docDefaults")
                    {
                        foreach (XmlElement c in s.ChildNodes.OfType<XmlElement>())
                        {
                            if (c.LocalName == "pPrDefault") PPrDef = Kid(c, "pPr");
                            if (c.LocalName == "rPrDefault") RPrDef = Kid(c, "rPr");
                        }
                    }
                    if (s.LocalName != "style") continue;
                    var id = A(s, "styleId"); if (id == null) continue;
                    StyleById[id] = s;
                    var def = A(s, "default");
                    if (def == "1" || def == "true" || def == "on")
                    {
                        var ty = A(s, "type");
                        if (ty == "paragraph" && DefPara == "") DefPara = id;
                        if (ty == "character" && DefChar == "") DefChar = id;
                    }
                }
            }
            if (Numbering != null)
            {
                foreach (XmlElement c in Numbering.DocumentElement.ChildNodes.OfType<XmlElement>())
                {
                    if (c.LocalName == "abstractNum") { var id = A(c, "abstractNumId"); if (id != null) Abs[id] = c; }
                    if (c.LocalName == "num") { var id = A(c, "numId"); if (id != null) Nums[id] = c; }
                }
            }
        }
        public void Save(string path)
        {
            string tmp = path + ".s4ctmp";
            using (var fs = new FileStream(tmp, FileMode.Create, FileAccess.Write))
            using (var z = new ZipArchive(fs, ZipArchiveMode.Create))
            {
                foreach (var n in Order)
                {
                    var e = z.CreateEntry(n, CompressionLevel.Optimal);
                    using (var s = e.Open())
                    {
                        if (Dirty.Contains(n))
                        {
                            var xs = new XmlWriterSettings(); xs.Encoding = new UTF8Encoding(false); xs.Indent = false;
                            using (var xw = XmlWriter.Create(s, xs)) Xml[n].Save(xw);
                        }
                        else { var b = Raw[n]; s.Write(b, 0, b.Length); }
                    }
                }
            }
            File.Copy(tmp, path, true); File.Delete(tmp);
        }
        // ---- helpers
        public static string A(XmlElement e, string name) { if (e == null) return null; var a = e.GetAttributeNode(name, W); return a == null ? null : a.Value; }
        public static XmlElement Kid(XmlElement e, string name) { if (e == null) return null; foreach (XmlNode n in e.ChildNodes) { var x = n as XmlElement; if (x != null && x.LocalName == name && x.NamespaceURI == W) return x; } return null; }
        public static IEnumerable<XmlElement> Kids(XmlElement e) { if (e == null) yield break; foreach (XmlNode n in e.ChildNodes) { var x = n as XmlElement; if (x != null) yield return x; } }

        public List<XmlElement> StyleChain(string id)
        {
            var list = new List<XmlElement>(); var seen = new HashSet<string>();
            XmlElement s;
            while (id != null && !seen.Contains(id) && StyleById.TryGetValue(id, out s))
            {
                seen.Add(id); list.Insert(0, s);
                var b = Kid(s, "basedOn"); id = b == null ? null : A(b, "val");
            }
            return list;
        }
        // abstract level definition (with lvlOverride/lvl and numStyleLink followed)
        public XmlElement Lvl(string numId, int ilvl)
        {
            XmlElement num; if (numId == null || !Nums.TryGetValue(numId, out num)) return null;
            foreach (var o in Kids(num)) if (o.LocalName == "lvlOverride" && A(o, "ilvl") == ilvl.ToString()) { var l = Kid(o, "lvl"); if (l != null) return l; }
            var ab = AbsOf(numId); if (ab == null) return null;
            foreach (var l in Kids(ab)) if (l.LocalName == "lvl" && A(l, "ilvl") == ilvl.ToString()) return l;
            return null;
        }
        public XmlElement AbsOf(string numId)
        {
            XmlElement num; if (numId == null || !Nums.TryGetValue(numId, out num)) return null;
            var a = Kid(num, "abstractNumId"); if (a == null) return null;
            XmlElement ab; if (!Abs.TryGetValue(A(a, "val") ?? "", out ab)) return null;
            for (int guard = 0; guard < 5; guard++)
            {
                var link = Kid(ab, "numStyleLink"); if (link == null) break;
                XmlElement st; if (!StyleById.TryGetValue(A(link, "val") ?? "", out st)) break;
                var np = Kid(Kid(st, "pPr"), "numPr"); var ni = Kid(np, "numId"); if (ni == null) break;
                XmlElement n2; if (!Nums.TryGetValue(A(ni, "val") ?? "", out n2)) break;
                var a2 = Kid(n2, "abstractNumId"); XmlElement ab2; if (a2 == null || !Abs.TryGetValue(A(a2, "val") ?? "", out ab2) || ab2 == ab) break;
                ab = ab2;
            }
            return ab;
        }
        public string AbsId(string numId) { var ab = AbsOf(numId); return ab == null ? null : A(ab, "abstractNumId"); }
    }

    // ------------------------------------------------------------------ one paragraph, as the reader sees it
    class VChar { public char C; public string Sig; public XmlElement Run; public XmlNode Src; public int Off; }
    class PInfo
    {
        public XmlElement P; public int Main = -1;
        public string Style; public string NumId; public int Ilvl; public bool NumFromStyle;
        public Dictionary<string, string> PP; public Dictionary<string, string> PPInherited; public SortedDictionary<int, string> TabsInherited;
        public string Label = ""; public string LabelSig = ""; public char Suff = '\0'; public Dictionary<string, string> LabelR;
        public List<VChar> Chars = new List<VChar>();
        public string Text = "";      // text only (no label)
        public string Vis = "";       // label + suffix + text
        public string MarkSig = ""; public Dictionary<string, string> MarkR;
        public bool HasSect; public string SectXml = "";
    }

    class DeferException : Exception { }
    public static class Engine
    {
        static HashSet<XmlElement> Touched = new HashSet<XmlElement>();
        static void Claim(XmlElement p) { if (Touched.Contains(p)) throw new DeferException(); Touched.Add(p); }
        const string W = Pkg.W;
        static readonly string[] PKeys = { "jc", "ind.l", "ind.r", "ind.fl", "ind.lc", "ind.rc", "ind.flc", "sp.b", "sp.a", "sp.l", "sp.lr", "sp.ba", "sp.aa", "sp.bl", "sp.al",
            "keepNext", "keepLines", "pageBreakBefore", "widowControl", "contextualSpacing", "suppressAutoHyphens", "snapToGrid", "bidi", "adjustRightInd", "mirrorIndents",
            "wordWrap", "kinsoku", "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "suppressLineNumbers", "suppressOverlap", "textAlignment", "textDirection", "textboxTightWrap",
            "framePr", "pBdr.top", "pBdr.left", "pBdr.bottom", "pBdr.right", "pBdr.between", "pBdr.bar", "shd", "tabs" };
        static readonly Dictionary<string, string> PDefault = new Dictionary<string, string> {
            {"jc","left"},{"ind.l","0"},{"ind.r","0"},{"ind.fl","0"},{"ind.lc","0"},{"ind.rc","0"},{"ind.flc","0"},{"sp.b","0"},{"sp.a","0"},{"sp.l","240"},{"sp.lr","auto"},{"sp.ba","0"},{"sp.aa","0"},{"sp.bl","0"},{"sp.al","0"},
            {"keepNext","0"},{"keepLines","0"},{"pageBreakBefore","0"},{"widowControl","1"},{"contextualSpacing","0"},{"suppressAutoHyphens","0"},{"snapToGrid","1"},{"bidi","0"},{"adjustRightInd","1"},{"mirrorIndents","0"},
            {"wordWrap","1"},{"kinsoku","1"},{"overflowPunct","1"},{"topLinePunct","0"},{"autoSpaceDE","1"},{"autoSpaceDN","1"},{"suppressLineNumbers","0"},{"suppressOverlap","0"},{"textAlignment","auto"},{"textDirection","lrTb"},{"textboxTightWrap","none"},
            {"framePr",""},{"pBdr.top",""},{"pBdr.left",""},{"pBdr.bottom",""},{"pBdr.right",""},{"pBdr.between",""},{"pBdr.bar",""},{"shd",""},{"tabs",""} };
        static readonly HashSet<string> POnOff = new HashSet<string> { "keepNext", "keepLines", "pageBreakBefore", "widowControl", "contextualSpacing", "suppressAutoHyphens", "snapToGrid", "bidi", "adjustRightInd", "mirrorIndents", "wordWrap", "kinsoku", "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "suppressLineNumbers", "suppressOverlap" };
        static readonly string[] Toggles = { "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss", "imprint", "vanish" };
        static readonly HashSet<string> ToggleSet = new HashSet<string>(Toggles);
        static readonly string[] ROnOffOther = { "rtl", "cs", "specVanish", "webHidden", "snapToGrid", "noProof" };
        static readonly string[] RKeys = { "f.a", "f.h", "f.e", "f.c", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss", "imprint", "vanish",
            "color", "spacing", "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "specVanish" };
        static readonly Dictionary<string, string> RDefault = new Dictionary<string, string> {
            {"f.a",""},{"f.h",""},{"f.e",""},{"f.c",""},{"color","auto"},{"spacing","0"},{"w","100"},{"kern","0"},{"position","0"},{"sz","20"},{"szCs","20"},{"highlight","none"},{"u","none"},{"effect","none"},{"bdr",""},{"shd",""},{"fitText",""},{"vertAlign","baseline"},{"em","none"},{"rtl","0"},{"cs","0"},{"specVanish","0"} };
        // keys that change how the text looks (compared); the rest are kept but not compared
        static readonly string[] RCompare = { "f.a", "f.h", "f.e", "f.c", "b", "i", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss", "imprint", "vanish", "color", "spacing", "w", "kern", "position", "sz", "highlight", "u", "effect", "bdr", "shd", "vertAlign", "em" };

        static readonly string[] PPrOrder = { "ins", "del", "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange" };
        static readonly string[] RPrOrder = { "ins", "del", "moveFrom", "moveTo", "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath", "rPrChange" };
        static readonly string[] LvlOrder = { "start", "numFmt", "lvlRestart", "pStyle", "isLgl", "suff", "lvlText", "lvlPicBulletId", "legacy", "lvlJc", "pPr", "rPr" };

        static string A(XmlElement e, string n) { return Pkg.A(e, n); }
        static XmlElement Kid(XmlElement e, string n) { return Pkg.Kid(e, n); }
        static IEnumerable<XmlElement> Kids(XmlElement e) { return Pkg.Kids(e); }
        static string OnOff(XmlElement e) { var v = A(e, "val"); if (v == null) return "1"; v = v.ToLowerInvariant(); return (v == "0" || v == "false" || v == "off" || v == "none") ? "0" : "1"; }
        static string Canon(XmlElement e)
        {
            if (e == null) return "";
            var at = new List<string>();
            foreach (XmlAttribute a in e.Attributes) { if (a.Prefix == "xmlns" || a.Name == "xmlns") continue; at.Add(a.LocalName + "=" + a.Value); }
            at.Sort(StringComparer.Ordinal);
            var sb = new StringBuilder(e.LocalName + "[" + string.Join(",", at.ToArray()) + "]");
            foreach (var k in Kids(e)) sb.Append("{" + Canon(k) + "}");
            return sb.ToString();
        }

        // ---------------------------------------------------------- paragraph properties
        static void ApplyPPr(Dictionary<string, string> d, SortedDictionary<int, string> tabs, XmlElement pPr, Dictionary<string, XmlElement> raw)
        {
            if (pPr == null) return;
            foreach (var c in Kids(pPr))
            {
                if (c.NamespaceURI != W) continue;
                var n = c.LocalName;
                if (n == "jc") { var v = A(c, "val") ?? "left"; if (v == "start") v = "left"; if (v == "end") v = "right"; if (v == "both") v = "both"; d["jc"] = v; }
                else if (n == "ind")
                {
                    var l = A(c, "left") ?? A(c, "start"); var r = A(c, "right") ?? A(c, "end");
                    if (l != null) d["ind.l"] = Num(l); if (r != null) d["ind.r"] = Num(r);
                    var h = A(c, "hanging"); var f = A(c, "firstLine");
                    if (h != null) d["ind.fl"] = (-Int(h)).ToString(); else if (f != null) d["ind.fl"] = Int(f).ToString();
                    var lc = A(c, "leftChars") ?? A(c, "startChars"); var rc = A(c, "rightChars") ?? A(c, "endChars");
                    if (lc != null) d["ind.lc"] = Num(lc); if (rc != null) d["ind.rc"] = Num(rc);
                    var hc = A(c, "hangingChars"); var fc = A(c, "firstLineChars");
                    if (hc != null) d["ind.flc"] = (-Int(hc)).ToString(); else if (fc != null) d["ind.flc"] = Int(fc).ToString();
                }
                else if (n == "spacing")
                {
                    string v;
                    if ((v = A(c, "before")) != null) d["sp.b"] = Num(v); if ((v = A(c, "after")) != null) d["sp.a"] = Num(v);
                    if ((v = A(c, "line")) != null) d["sp.l"] = Num(v); if ((v = A(c, "lineRule")) != null) d["sp.lr"] = v;
                    if ((v = A(c, "beforeAutospacing")) != null) d["sp.ba"] = OnOffVal(v); if ((v = A(c, "afterAutospacing")) != null) d["sp.aa"] = OnOffVal(v);
                    if ((v = A(c, "beforeLines")) != null) d["sp.bl"] = Num(v); if ((v = A(c, "afterLines")) != null) d["sp.al"] = Num(v);
                }
                else if (POnOff.Contains(n)) d[n] = OnOff(c);
                else if (n == "textAlignment" || n == "textDirection" || n == "textboxTightWrap") d[n] = A(c, "val") ?? "";
                else if (n == "framePr") { d[n] = Canon(c); if (raw != null) raw[n] = c; }
                else if (n == "shd") { d[n] = ShdKey(c); if (raw != null) raw[n] = c; }
                else if (n == "pBdr") { foreach (var s in Kids(c)) { var side = s.LocalName == "start" ? "left" : s.LocalName == "end" ? "right" : s.LocalName; d["pBdr." + side] = BdrKey(s); if (raw != null) raw["pBdr." + side] = s; } }
                else if (n == "tabs")
                {
                    foreach (var t in Kids(c))
                    {
                        if (t.LocalName != "tab") continue;
                        int pos = Int(A(t, "pos") ?? "0"); var v = A(t, "val") ?? "left";
                        if (v == "clear") tabs.Remove(pos); else tabs[pos] = (v == "start" ? "left" : v == "end" ? "right" : v) + ":" + (A(t, "leader") ?? "none");
                    }
                }
            }
        }
        static string OnOffVal(string v) { v = v.ToLowerInvariant(); return (v == "0" || v == "false" || v == "off") ? "0" : "1"; }
        static int Int(string s) { int v; double dv; if (int.TryParse(s, out v)) return v; if (double.TryParse(s, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out dv)) return (int)Math.Round(dv); return 0; }
        static string Num(string s) { return Int(s).ToString(); }
        static string TabsKey(SortedDictionary<int, string> t) { return string.Join(";", t.Select(kv => kv.Key + ":" + kv.Value).ToArray()); }

        static void NumOf(Pkg pk, XmlElement p, PInfo pi)
        {
            var pPr = Kid(p, "pPr");
            var ps = Kid(pPr, "pStyle"); pi.Style = ps != null ? A(ps, "val") : null;
            if (pi.Style == null || !pk.StyleById.ContainsKey(pi.Style)) pi.Style = pk.DefPara;
            string numId = null; string ilvl = null; bool direct = false;
            var np = Kid(pPr, "numPr");
            if (np != null)
            {
                var ni = Kid(np, "numId"); var il = Kid(np, "ilvl");
                if (ni != null) { numId = A(ni, "val"); direct = true; }
                if (il != null) { ilvl = A(il, "val"); direct = true; }
            }
            if (numId == null || ilvl == null)
            {
                var chain = pk.StyleChain(pi.Style);
                for (int i = chain.Count - 1; i >= 0; i--)
                {
                    var snp = Kid(Kid(chain[i], "pPr"), "numPr"); if (snp == null) continue;
                    var ni = Kid(snp, "numId"); var il = Kid(snp, "ilvl");
                    if (numId == null && ni != null) numId = A(ni, "val");
                    if (ilvl == null && il != null) ilvl = A(il, "val");
                }
                if (np == null || Kid(np, "numId") == null) direct = false;
            }
            if (numId == null || numId == "0" || !pk.Nums.ContainsKey(numId)) { pi.NumId = null; return; }
            pi.NumId = numId; pi.Ilvl = Math.Max(0, Math.Min(8, Int(ilvl ?? "0"))); pi.NumFromStyle = !direct;
        }

        static void ResolveP(Pkg pk, PInfo pi, Dictionary<string, XmlElement> raw)
        {
            var d = new Dictionary<string, string>(); var tabs = new SortedDictionary<int, string>();
            ApplyPPr(d, tabs, pk.PPrDef, raw);
            var chain = pk.StyleChain(pi.Style);
            XmlElement lvl = pi.NumId != null ? pk.Lvl(pi.NumId, pi.Ilvl) : null;
            if (lvl != null && pi.NumFromStyle) ApplyPPr(d, tabs, Kid(lvl, "pPr"), raw);
            foreach (var s in chain) ApplyPPr(d, tabs, Kid(s, "pPr"), raw);
            if (lvl != null && !pi.NumFromStyle) ApplyPPr(d, tabs, Kid(lvl, "pPr"), raw);
            pi.PPInherited = new Dictionary<string, string>(d); pi.TabsInherited = new SortedDictionary<int, string>(tabs);
            pi.PPInherited["tabs"] = TabsKey(tabs);
            ApplyPPr(d, tabs, Kid(pi.P, "pPr"), raw);
            d["tabs"] = TabsKey(tabs);
            foreach (var k in PKeys) if (!d.ContainsKey(k)) d[k] = PDefault[k];
            foreach (var k in PKeys) if (!pi.PPInherited.ContainsKey(k)) pi.PPInherited[k] = PDefault[k];
            pi.PP = d;
        }

        // ---------------------------------------------------------- run properties
        static void ApplyRPr(Dictionary<string, string> d, XmlElement rPr, Dictionary<string, string> tog, bool styleLayer)
        {
            if (rPr == null) return;
            foreach (var c in Kids(rPr))
            {
                var n = c.LocalName;
                if (c.NamespaceURI != W)
                {
                    // Word 2010 text effects (fill, outline, glow ...): kept as they are written
                    if (c.NamespaceURI.IndexOf("wordml", StringComparison.Ordinal) >= 0) d["x:" + n] = Canon(c);
                    continue;
                }
                if (n == "rFonts")
                {
                    string[,] pairs = { { "f.a", "ascii", "asciiTheme" }, { "f.h", "hAnsi", "hAnsiTheme" }, { "f.e", "eastAsia", "eastAsiaTheme" }, { "f.c", "cs", "cstheme" } };
                    for (int i = 0; i < 4; i++)
                    {
                        var th = A(c, pairs[i, 2]); var nm = A(c, pairs[i, 1]);
                        if (th != null) d[pairs[i, 0]] = "t:" + th; else if (nm != null) d[pairs[i, 0]] = nm;
                    }
                }
                else if (ToggleSet.Contains(n)) { if (styleLayer && tog != null) tog[n] = OnOff(c); else d[n] = OnOff(c); }
                else if (n == "rtl" || n == "cs" || n == "specVanish") d[n] = OnOff(c);
                else if (n == "color") d["color"] = (A(c, "val") ?? "auto") + "|" + (A(c, "themeColor") ?? "") + "|" + (A(c, "themeTint") ?? "") + "|" + (A(c, "themeShade") ?? "");
                else if (n == "u") d["u"] = (A(c, "val") ?? "single") + ((A(c, "val") ?? "single") == "none" ? "" : "|" + (A(c, "color") ?? "") + "|" + (A(c, "themeColor") ?? ""));
                else if (n == "sz" || n == "szCs" || n == "spacing" || n == "w" || n == "kern" || n == "position") d[n] = Num(A(c, "val") ?? "0");
                else if (n == "highlight" || n == "effect" || n == "vertAlign" || n == "em") d[n] = A(c, "val") ?? "";
                else if (n == "shd") d[n] = ShdKey(c);
                else if (n == "bdr") d[n] = BdrKey(c);
                else if (n == "fitText") d[n] = Canon(c);
            }
        }
        // "no border" and "no shading" written in different ways are the same thing
        static string BdrKey(XmlElement e) { var v = A(e, "val") ?? ""; return (v == "" || v == "none" || v == "nil") ? "" : Canon(e); }
        static string ShdKey(XmlElement e)
        {
            var v = A(e, "val") ?? ""; var f = A(e, "fill") ?? "auto";
            if ((v == "clear" || v == "nil" || v == "") && (f == "auto" || f == "")) return "";
            return Canon(e);
        }
        static Dictionary<string, string> NormColor(Dictionary<string, string> d)
        {
            string c; if (d.TryGetValue("color", out c) && c.EndsWith("|||")) d["color"] = c.Substring(0, c.Length - 3);
            return d;
        }
        // effective look of a run (rStyle = character style of the run, rPr = its direct formatting)
        static Dictionary<string, string> ResolveR(Pkg pk, string pStyle, XmlElement rPr, XmlElement extraAbsolute)
        {
            var d = new Dictionary<string, string>();
            ApplyRPr(d, pk.RPrDef, null, false);
            var ptog = new Dictionary<string, string>(); var ctog = new Dictionary<string, string>();
            foreach (var s in pk.StyleChain(pStyle)) ApplyRPr(d, Kid(s, "rPr"), ptog, true);
            var rs = Kid(rPr, "rStyle"); var cid = rs != null ? A(rs, "val") : null;
            if (cid != null) foreach (var s in pk.StyleChain(cid)) ApplyRPr(d, Kid(s, "rPr"), ctog, true);
            foreach (var t in Toggles)
            {
                string a, b; bool ha = ptog.TryGetValue(t, out a), hb = ctog.TryGetValue(t, out b);
                if (ha || hb) d[t] = ((ha && a == "1") ^ (hb && b == "1")) ? "1" : "0";
            }
            ApplyRPr(d, rPr, null, false);
            ApplyRPr(d, extraAbsolute, null, false);
            foreach (var k in RKeys) if (!d.ContainsKey(k)) d[k] = RDefault.ContainsKey(k) ? RDefault[k] : "0";
            if (d["szCs"] == "20" && rPr != null && Kid(rPr, "szCs") == null) { }
            return NormColor(d);
        }
        // which of the four fonts Word uses for a character (Latin basic = ascii, East Asian = eastAsia, right-to-left / complex = cs, the rest = hAnsi)
        static int Script(char ch)
        {
            if (ch < 0x80) return 0;
            if ((ch >= 0x0590 && ch <= 0x08FF) || (ch >= 0xFB1D && ch <= 0xFDFF) || (ch >= 0xFE70 && ch <= 0xFEFF) || (ch >= 0x0900 && ch <= 0x0DFF) || (ch >= 0x0E00 && ch <= 0x0EFF)) return 3;
            if ((ch >= 0x1100 && ch <= 0x11FF) || (ch >= 0x2E80 && ch <= 0x9FFF) || (ch >= 0xAC00 && ch <= 0xD7AF) || (ch >= 0xF900 && ch <= 0xFAFF) || (ch >= 0xFF00 && ch <= 0xFFEF)) return 2;
            return 1;
        }
        static readonly string[] SigKeysLatin = { "b", "i", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss", "imprint", "vanish", "color", "spacing", "w", "kern", "position", "sz", "highlight", "u", "effect", "bdr", "shd", "vertAlign", "em" };
        static string Sig(Dictionary<string, string> r) { return Sig(r, 'a'); }
        static string Sig(Dictionary<string, string> r, char ch)
        {
            int sc = r["cs"] == "1" || r["rtl"] == "1" ? 3 : Script(ch);
            var sb = new StringBuilder();
            sb.Append("font=").Append(sc == 0 ? r["f.a"] : sc == 1 ? r["f.h"] : sc == 2 ? r["f.e"] : r["f.c"]).Append(';');
            foreach (var k in SigKeysLatin)
            {
                string key = k;
                if (sc == 3) { if (k == "b") key = "bCs"; else if (k == "i") key = "iCs"; else if (k == "sz") key = "szCs"; }
                sb.Append(k).Append('=').Append(r[key]).Append(';');
            }
            foreach (var kv in r.Where(q => q.Key.StartsWith("x:")).OrderBy(q => q.Key, StringComparer.Ordinal)) sb.Append(kv.Key).Append('=').Append(kv.Value).Append(';');
            return sb.ToString();
        }
        // the keys that make two looks differ for the given characters
        static List<string> DiffKeys(Dictionary<string, string> a, Dictionary<string, string> b, string chars)
        {
            var set = new HashSet<string>();
            foreach (char ch in (chars.Length == 0 ? "a" : chars))
            {
                int sc = (a["cs"] == "1" || a["rtl"] == "1" || b["cs"] == "1" || b["rtl"] == "1") ? 3 : Script(ch);
                string fk = sc == 0 ? "f.a" : sc == 1 ? "f.h" : sc == 2 ? "f.e" : "f.c";
                if (a[fk] != b[fk]) set.Add(fk);
                foreach (var k in SigKeysLatin)
                {
                    string key = k; if (sc == 3) { if (k == "b") key = "bCs"; else if (k == "i") key = "iCs"; else if (k == "sz") key = "szCs"; }
                    if (a[key] != b[key]) set.Add(key);
                }
                if (a["cs"] != b["cs"]) set.Add("cs"); if (a["rtl"] != b["rtl"]) set.Add("rtl");
            }
            foreach (var k in a.Keys.Concat(b.Keys).Where(q => q.StartsWith("x:")).Distinct()) { string x, y; a.TryGetValue(k, out x); b.TryGetValue(k, out y); if ((x ?? "") != (y ?? "")) set.Add(k); }
            return set.ToList();
        }

        // ---------------------------------------------------------- list numbers
        static string Roman(int n) { if (n <= 0) return n.ToString(); var v = new[] { 1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1 }; var s = new[] { "M", "CM", "D", "CD", "C", "XC", "L", "XL", "X", "IX", "V", "IV", "I" }; var sb = new StringBuilder(); for (int i = 0; i < v.Length; i++) while (n >= v[i]) { sb.Append(s[i]); n -= v[i]; } return sb.ToString(); }
        static string Letter(int n) { if (n <= 0) return ""; int k = (n - 1) % 26; int rep = (n - 1) / 26 + 1; return new string((char)('A' + k), rep); }
        static string Fmt(string f, int n)
        {
            switch (f)
            {
                case "upperRoman": return Roman(n);
                case "lowerRoman": return Roman(n).ToLowerInvariant();
                case "upperLetter": return Letter(n);
                case "lowerLetter": return Letter(n).ToLowerInvariant();
                case "decimalZero": return n < 10 ? "0" + n : n.ToString();
                case "none": return "";
                case "bullet": return "";
                case "ordinal": return n + (n % 100 >= 11 && n % 100 <= 13 ? "th" : n % 10 == 1 ? "st" : n % 10 == 2 ? "nd" : n % 10 == 3 ? "rd" : "th");
                default: return n.ToString();
            }
        }
        class NumState { public Dictionary<string, int[]> Cnt = new Dictionary<string, int[]>(); public HashSet<string> Seen = new HashSet<string>(); }
        static void Labels(Pkg pk, List<PInfo> paras)
        {
            var st = new NumState();
            foreach (var pi in paras)
            {
                if (pi.NumId == null) continue;
                var ab = pk.AbsOf(pi.NumId); if (ab == null) { pi.NumId = null; continue; }
                var key = A(ab, "abstractNumId") ?? "";
                int[] c; if (!st.Cnt.TryGetValue(key, out c)) { c = new int[9]; for (int i = 0; i < 9; i++) c[i] = int.MinValue; st.Cnt[key] = c; }
                var lvls = new XmlElement[9]; for (int i = 0; i < 9; i++) lvls[i] = pk.Lvl(pi.NumId, i);
                if (!st.Seen.Contains(pi.NumId))
                {
                    st.Seen.Add(pi.NumId);
                    XmlElement num = pk.Nums[pi.NumId];
                    foreach (var o in Kids(num))
                    {
                        if (o.LocalName != "lvlOverride") continue;
                        int ol = Int(A(o, "ilvl") ?? "0"); var so = Kid(o, "startOverride");
                        var ovl = Kid(o, "lvl");
                        if (so == null && ovl != null) so = Kid(ovl, "start");
                        if (so != null && ol >= 0 && ol < 9) { c[ol] = Int(A(so, "val") ?? "1") - 1; for (int j = ol + 1; j < 9; j++) c[j] = int.MinValue; }
                    }
                }
                int L = pi.Ilvl;
                var lv = lvls[L];
                int start = 1; var se = Kid(lv, "start"); if (se != null) start = Int(A(se, "val") ?? "1");
                c[L] = (c[L] == int.MinValue ? start - 1 : c[L]) + 1;
                for (int j = L + 1; j < 9; j++)
                {
                    // a deeper level restarts after this level unless lvlRestart says otherwise
                    var lr = Kid(lvls[j], "lvlRestart");
                    if (lr == null || Int(A(lr, "val") ?? "1") != 0 && Int(A(lr, "val")) - 1 <= L) c[j] = int.MinValue;
                }
                var fmtE = Kid(lv, "numFmt"); var fmt = fmtE != null ? (A(fmtE, "val") ?? "decimal") : "decimal";
                var txE = Kid(lv, "lvlText"); var tx = txE != null ? (A(txE, "val") ?? "") : "";
                bool lgl = Kid(lv, "isLgl") != null && OnOff(Kid(lv, "isLgl")) == "1";
                var sb = new StringBuilder();
                for (int i = 0; i < tx.Length; i++)
                {
                    if (tx[i] == '%' && i + 1 < tx.Length && tx[i + 1] >= '1' && tx[i + 1] <= '9')
                    {
                        int k = tx[i + 1] - '1'; i++;
                        var lk = lvls[k]; int sk = 1; var sek = Kid(lk, "start"); if (sek != null) sk = Int(A(sek, "val") ?? "1");
                        int v = c[k] == int.MinValue ? sk : c[k];
                        var fk = Kid(lk, "numFmt"); var ff = fk != null ? (A(fk, "val") ?? "decimal") : "decimal";
                        if (lgl && k < L) ff = "decimal";
                        sb.Append(Fmt(ff, v));
                    }
                    else sb.Append(tx[i]);
                }
                pi.Label = fmt == "none" && tx.IndexOf('%') >= 0 ? "" : sb.ToString();
                var sf = Kid(lv, "suff"); var sv = sf != null ? (A(sf, "val") ?? "tab") : "tab";
                pi.Suff = pi.Label.Length == 0 ? '\0' : sv == "space" ? ' ' : sv == "nothing" ? '\0' : '\t';
                pi.LabelR = ResolveR(pk, pi.Style, Kid(Kid(pi.P, "pPr"), "rPr"), Kid(lv, "rPr"));
                { var lsb = new StringBuilder(); foreach (var ch in pi.Label) lsb.Append(Sig(pi.LabelR, ch)); pi.LabelSig = lsb.ToString(); }
            }
        }

        // ---------------------------------------------------------- reading a part
        static bool InSkipped(XmlNode n, XmlNode stopAt)
        {
            for (var x = n.ParentNode; x != null && x != stopAt; x = x.ParentNode)
            {
                if (x.LocalName == "Fallback") return true;
                if (x.NamespaceURI == W && (x.LocalName == "del" || x.LocalName == "moveFrom")) return true;
            }
            return false;
        }
        static List<PInfo> ReadPart(Pkg pk, XmlDocument d)
        {
            var list = new List<PInfo>();
            int main = 0;
            foreach (XmlElement p in d.GetElementsByTagName("p", W))
            {
                if (InSkipped(p, null)) continue;
                var pi = new PInfo(); pi.P = p;
                bool inTx = false; for (var x = p.ParentNode; x != null; x = x.ParentNode) if (x.LocalName == "txbxContent") { inTx = true; break; }
                if (!inTx) pi.Main = main++;
                NumOf(pk, p, pi);
                list.Add(pi);
            }
            return list;
        }
        static void Fill(Pkg pk, List<PInfo> paras)
        {
            Labels(pk, paras);
            foreach (var pi in paras)
            {
                ResolveP(pk, pi, null);
                pi.Chars.Clear();
                var mark = Kid(Kid(pi.P, "pPr"), "rPr");
                pi.MarkR = ResolveR(pk, pi.Style, mark, null); pi.MarkSig = Sig(pi.MarkR);
                var sect = Kid(Kid(pi.P, "pPr"), "sectPr"); pi.HasSect = sect != null; pi.SectXml = sect != null ? Canon(sect) : "";
                ReadRuns(pk, pi);
                var sb = new StringBuilder(); foreach (var c in pi.Chars) sb.Append(c.C); pi.Text = sb.ToString();
                pi.Vis = (pi.NumId != null ? pi.Label + (pi.Suff == '\0' ? "" : pi.Suff.ToString()) : "") + pi.Text;
            }
            Contextual(paras);
        }
        // space before / after each paragraph as Word applies it: "don't add space between paragraphs of the same style"
        // (contextual spacing) takes the space away next to a paragraph of the same style
        static void Contextual(List<PInfo> paras)
        {
            for (int i = 0; i < paras.Count; i++)
            {
                var p = paras[i];
                string b = p.PP["sp.ba"] == "1" ? "auto" : p.PP["sp.bl"] != "0" ? "L" + p.PP["sp.bl"] : p.PP["sp.b"];
                string a = p.PP["sp.aa"] == "1" ? "auto" : p.PP["sp.al"] != "0" ? "L" + p.PP["sp.al"] : p.PP["sp.a"];
                if (p.PP["contextualSpacing"] == "1")
                {
                    var prev = i > 0 && paras[i - 1].P.ParentNode == p.P.ParentNode && Adjacent(paras[i - 1].P, p.P) ? paras[i - 1] : null;
                    var next = i + 1 < paras.Count && paras[i + 1].P.ParentNode == p.P.ParentNode && Adjacent(p.P, paras[i + 1].P) ? paras[i + 1] : null;
                    if (prev != null && prev.Style == p.Style) b = "0";
                    if (next != null && next.Style == p.Style) a = "0";
                }
                p.PP["eff.b"] = b; p.PP["eff.a"] = a;
            }
        }
        static bool Adjacent(XmlElement a, XmlElement b)
        {
            for (var n = a.NextSibling; n != null; n = n.NextSibling) { if (n == b) return true; var e = n as XmlElement; if (e != null && (e.LocalName == "p" || e.LocalName == "tbl")) return false; }
            return false;
        }
        static void ReadRuns(Pkg pk, PInfo pi)
        {
            var fld = new List<bool>();   // true = in the code part of a field
            var cache = new Dictionary<XmlElement, string>();
            Walk(pk, pi, pi.P, fld, cache);
        }
        static void Walk(Pkg pk, PInfo pi, XmlElement e, List<bool> fld, Dictionary<XmlElement, string> cache)
        {
            foreach (var c in Kids(e))
            {
                var n = c.LocalName;
                if (n == "pPr" || n == "p" || n == "txbxContent" || n == "Fallback" || n == "del" || n == "moveFrom" || n == "rPrChange" || n == "pPrChange") continue;
                if (n == "r") { Run(pk, pi, c, fld); continue; }
                Walk(pk, pi, c, fld, cache);
            }
        }
        static void Run(Pkg pk, PInfo pi, XmlElement r, List<bool> fld)
        {
            Dictionary<string, string> look = null; var sigs = new Dictionary<int, string>();
            Func<char, string> S1 = ch => { if (look == null) look = ResolveR(pk, pi.Style, Kid(r, "rPr"), null); int sc = Script(ch); string v; if (!sigs.TryGetValue(sc, out v)) { v = Sig(look, ch); sigs[sc] = v; } return v; };
            Func<string> S = () => S1('a');
            foreach (var c in Kids(r))
            {
                var n = c.LocalName;
                if (n == "fldChar")
                {
                    var t = A(c, "fldCharType");
                    if (t == "begin") fld.Add(true); else if (t == "separate") { if (fld.Count > 0) fld[fld.Count - 1] = false; } else if (t == "end") { if (fld.Count > 0) fld.RemoveAt(fld.Count - 1); }
                    continue;
                }
                bool hidden = fld.Any(x => x);
                if (hidden) continue;
                if (n == "t") { var s = c.InnerText; for (int i = 0; i < s.Length; i++) pi.Chars.Add(new VChar { C = s[i], Sig = S1(s[i]), Run = r, Src = c, Off = i }); }
                else if (n == "tab" || n == "ptab") pi.Chars.Add(new VChar { C = '\t', Sig = S(), Run = r, Src = c });
                else if (n == "br") { var ty = A(c, "type"); pi.Chars.Add(new VChar { C = ty == "page" ? '\f' : ty == "column" ? '\v' : '\n', Sig = S(), Run = r, Src = c }); }
                else if (n == "cr") pi.Chars.Add(new VChar { C = '\n', Sig = S(), Run = r, Src = c });
                else if (n == "noBreakHyphen") pi.Chars.Add(new VChar { C = '\u2011', Sig = S(), Run = r, Src = c });
                else if (n == "sym") { int code = 0; try { code = Convert.ToInt32(A(c, "char") ?? "0", 16); } catch { } pi.Chars.Add(new VChar { C = (char)code, Sig = S1((char)code) + "sym=" + (A(c, "font") ?? ""), Run = r, Src = c }); }
                else if (n == "drawing" || n == "pict" || n == "object" || n == "AlternateContent") pi.Chars.Add(new VChar { C = '\ufffc', Sig = S(), Run = r, Src = c });
                else if (n == "footnoteReference" || n == "endnoteReference") pi.Chars.Add(new VChar { C = '\u2020', Sig = S(), Run = r, Src = c });
            }
        }

        // ---------------------------------------------------------- pairing paragraphs
        // letters and digits only (to find the same paragraph in Word's own list of paragraphs)
        static string WKey(string s) { var sb = new StringBuilder(); foreach (var ch in s) { if (char.IsLetterOrDigit(ch)) { sb.Append(ch); if (sb.Length >= 60) break; } } return sb.ToString(); }
        static string Key(string s) { var sb = new StringBuilder(); foreach (var ch in s) if (!char.IsWhiteSpace(ch)) sb.Append(ch); return sb.ToString(); }
        static readonly System.Text.RegularExpressions.Regex LabelRx = new System.Text.RegularExpressions.Regex(@"^\(?(?:[IVXLCDM]+|[ivxlcdm]+|[A-Za-z]{1,2}|\d{1,3})[.)]\s*|^[\u2022\u25cf\u25aa\u25a0\u2013\u2014\-\*\u00b7\uf0b7\uf0a7o]\s*");
        static string Key2(string s) { return Key(LabelRx.Replace(s.TrimStart(), "")); }
        static List<int[]> Pair(List<PInfo> O, List<PInfo> R)
        {
            var res = new List<int[]>();
            int i = 0, j = 0;
            Func<int, int, bool> eq = (a, b) => Key(O[a].Vis) == Key(R[b].Vis) || Key2(O[a].Vis) == Key2(R[b].Vis);
            while (i < O.Count && j < R.Count)
            {
                if (eq(i, j)) { res.Add(new[] { i, j }); i++; j++; continue; }
                int best = -1, bi = 0, bj = 0;
                for (int d = 1; d <= 40 && best < 0; d++)
                {
                    if (j + d < R.Count && eq(i, j + d)) { best = d; bi = 0; bj = d; }
                    else if (i + d < O.Count && eq(i + d, j)) { best = d; bi = d; bj = 0; }
                }
                if (best < 0) { res.Add(new[] { i, j }); i++; j++; continue; }   // same place, different text
                for (int k = 0; k < bi; k++) res.Add(new[] { i + k, -1 });
                for (int k = 0; k < bj; k++) res.Add(new[] { -1, j + k });
                i += bi; j += bj;
            }
            for (; i < O.Count; i++) res.Add(new[] { i, -1 });
            for (; j < R.Count; j++) res.Add(new[] { -1, j });
            return res;
        }

        // ---------------------------------------------------------- comparing one pair
        class Problem { public string Kind; public Action Fix; public string Orig = ""; public string Rem = ""; }

        static string Short(string s) { s = s.Replace("\t", "<tab>").Replace("\n", " ").Replace("\f", " "); return s.Length > 90 ? s.Substring(0, 87) + "..." : s; }
        static string PName(string k)
        {
            if (k.StartsWith("ind")) return "Indent"; if (k.StartsWith("sp.") || k == "eff") return "Paragraph spacing"; if (k == "jc") return "Alignment"; if (k == "tabs") return "Tab stops";
            if (k.StartsWith("pBdr") || k == "shd") return "Border / shading"; if (k == "keepNext" || k == "keepLines" || k == "pageBreakBefore" || k == "widowControl") return "Page flow"; return "Paragraph setting";
        }
        static string RName(string k)
        {
            if (k.StartsWith("f.")) return "Font"; if (k == "sz") return "Font size"; if (k == "b") return "Bold"; if (k == "i") return "Italic"; if (k == "color") return "Text colour"; if (k == "u") return "Underline";
            if (k == "caps" || k == "smallCaps") return "Capitals"; if (k == "spacing" || k == "w" || k == "kern" || k == "position") return "Character spacing"; if (k == "vertAlign") return "Superscript / subscript"; if (k == "vanish") return "Hidden text"; return "Text look";
        }

        // ---------------------------------------------------------- writing
        static XmlElement NewW(XmlDocument d, string n) { return d.CreateElement("w", n, W); }
        static void SetA(XmlElement e, string n, string v) { e.SetAttribute(n, W, v); }
        static XmlElement Ensure(XmlElement parent, string name, string[] order)
        {
            var k = Kid(parent, name); if (k != null) return k;
            k = NewW(parent.OwnerDocument, name); Insert(parent, k, order); return k;
        }
        static void Insert(XmlElement parent, XmlElement child, string[] order)
        {
            int my = Array.IndexOf(order, child.LocalName); if (my < 0) my = order.Length;
            XmlNode before = null;
            foreach (XmlNode n in parent.ChildNodes)
            {
                var x = n as XmlElement; if (x == null) continue;
                int o = Array.IndexOf(order, x.LocalName); if (o < 0) o = order.Length;
                if (o > my) { before = x; break; }
            }
            if (before != null) parent.InsertBefore(child, before); else parent.AppendChild(child);
        }
        static XmlElement PPrOf(XmlElement p)
        {
            var pPr = Kid(p, "pPr");
            if (pPr == null) { pPr = NewW(p.OwnerDocument, "pPr"); p.PrependChild(pPr); }
            return pPr;
        }
        static XmlElement RPrOf(XmlElement r)
        {
            var rPr = Kid(r, "rPr");
            if (rPr == null) { rPr = NewW(r.OwnerDocument, "rPr"); r.PrependChild(rPr); }
            return rPr;
        }
        // writes paragraph settings on the paragraph itself so they win over the style and the list
        static void WriteP(PInfo r, Dictionary<string, string> want, IEnumerable<string> keys, Dictionary<string, XmlElement> rawO)
        {
            var pPr = PPrOf(r.P); var d = r.P.OwnerDocument;
            var ks = new HashSet<string>(keys);
            if (ks.Any(k => k.StartsWith("ind.")))
            {
                var ind = Kid(pPr, "ind"); if (ind != null) pPr.RemoveChild(ind);
                ind = NewW(d, "ind");
                SetA(ind, "left", want["ind.l"]); SetA(ind, "right", want["ind.r"]);
                int fl = Int(want["ind.fl"]); if (fl < 0) SetA(ind, "hanging", (-fl).ToString()); else SetA(ind, "firstLine", fl.ToString());
                if (want["ind.lc"] != "0" || r.PP["ind.lc"] != "0") SetA(ind, "leftChars", want["ind.lc"]);
                if (want["ind.rc"] != "0" || r.PP["ind.rc"] != "0") SetA(ind, "rightChars", want["ind.rc"]);
                int flc = Int(want["ind.flc"]); if (flc != 0 || r.PP["ind.flc"] != "0") { if (flc < 0) SetA(ind, "hangingChars", (-flc).ToString()); else SetA(ind, "firstLineChars", flc.ToString()); }
                Insert(pPr, ind, PPrOrder);
            }
            if (ks.Contains("eff"))
            {
                var sp = Kid(pPr, "spacing"); if (sp != null) pPr.RemoveChild(sp);
                sp = NewW(d, "spacing");
                string b = want["eff.b"], a = want["eff.a"];
                // "lines" spacing is only written when it is used, or when the style has it and it must be switched off
                bool inhBL = r.PPInherited["sp.bl"] != "0", inhAL = r.PPInherited["sp.al"] != "0";
                if (b == "auto") { SetA(sp, "before", "0"); SetA(sp, "beforeAutospacing", "1"); } else if (b.StartsWith("L")) { SetA(sp, "beforeLines", b.Substring(1)); SetA(sp, "before", "0"); if (r.PPInherited["sp.ba"] != "0") SetA(sp, "beforeAutospacing", "0"); } else { SetA(sp, "before", b); if (inhBL) SetA(sp, "beforeLines", "0"); if (r.PPInherited["sp.ba"] != "0") SetA(sp, "beforeAutospacing", "0"); }
                if (a == "auto") { SetA(sp, "after", "0"); SetA(sp, "afterAutospacing", "1"); } else if (a.StartsWith("L")) { SetA(sp, "afterLines", a.Substring(1)); SetA(sp, "after", "0"); if (r.PPInherited["sp.aa"] != "0") SetA(sp, "afterAutospacing", "0"); } else { SetA(sp, "after", a); if (inhAL) SetA(sp, "afterLines", "0"); if (r.PPInherited["sp.aa"] != "0") SetA(sp, "afterAutospacing", "0"); }
                SetA(sp, "line", want["sp.l"]); SetA(sp, "lineRule", want["sp.lr"]);
                Insert(pPr, sp, PPrOrder);
                var cs = Ensure(pPr, "contextualSpacing", PPrOrder); cs.RemoveAllAttributes(); SetA(cs, "val", "0");
                ks.RemoveWhere(k => k.StartsWith("sp."));
            }
            if (ks.Any(k => k.StartsWith("sp.")))
            {
                var sp = Kid(pPr, "spacing"); if (sp != null) pPr.RemoveChild(sp);
                sp = NewW(d, "spacing");
                if (want["sp.bl"] != "0" || r.PPInherited["sp.bl"] != "0") SetA(sp, "beforeLines", want["sp.bl"]);
                SetA(sp, "before", want["sp.b"]); if (want["sp.ba"] != "0" || r.PPInherited["sp.ba"] != "0") SetA(sp, "beforeAutospacing", want["sp.ba"]);
                if (want["sp.al"] != "0" || r.PPInherited["sp.al"] != "0") SetA(sp, "afterLines", want["sp.al"]);
                SetA(sp, "after", want["sp.a"]); if (want["sp.aa"] != "0" || r.PPInherited["sp.aa"] != "0") SetA(sp, "afterAutospacing", want["sp.aa"]);
                SetA(sp, "line", want["sp.l"]); SetA(sp, "lineRule", want["sp.lr"]);
                Insert(pPr, sp, PPrOrder);
            }
            foreach (var k in ks)
            {
                if (POnOff.Contains(k)) { var e = Ensure(pPr, k, PPrOrder); e.RemoveAllAttributes(); SetA(e, "val", want[k] == "1" ? "1" : "0"); }
                else if (k == "jc") { var e = Ensure(pPr, "jc", PPrOrder); e.RemoveAllAttributes(); SetA(e, "val", want[k]); }
                else if (k == "textAlignment" || k == "textDirection" || k == "textboxTightWrap") { var e = Ensure(pPr, k, PPrOrder); e.RemoveAllAttributes(); SetA(e, "val", want[k]); }
                else if (k == "framePr" || k == "shd")
                {
                    var e = Kid(pPr, k); if (e != null) pPr.RemoveChild(e);
                    XmlElement src; if (rawO.TryGetValue(k, out src) && want[k] != "") { var c = (XmlElement)d.ImportNode(src, true); Insert(pPr, c, PPrOrder); }
                    else if (k == "shd") { var c = NewW(d, "shd"); SetA(c, "val", "clear"); SetA(c, "color", "auto"); SetA(c, "fill", "auto"); Insert(pPr, c, PPrOrder); }
                }
                else if (k.StartsWith("pBdr."))
                {
                    var side = k.Substring(5);
                    var b = Ensure(pPr, "pBdr", PPrOrder);
                    var old = Kid(b, side); if (old != null) b.RemoveChild(old);
                    XmlElement src; XmlElement ne;
                    if (rawO.TryGetValue(k, out src) && want[k] != "") ne = (XmlElement)d.ImportNode(src, true);
                    else { ne = NewW(d, side); SetA(ne, "val", "nil"); }
                    Insert(b, ne, new[] { "top", "left", "start", "bottom", "right", "end", "between", "bar" });
                }
                else if (k == "tabs")
                {
                    var e = Kid(pPr, "tabs"); if (e != null) pPr.RemoveChild(e);
                    var target = ParseTabs(want["tabs"]); var inh = r.TabsInherited;
                    var t = NewW(d, "tabs"); int n = 0;
                    var all = new SortedSet<int>(target.Keys.Concat(inh.Keys));
                    foreach (var pos in all)
                    {
                        string tv, iv; bool inT = target.TryGetValue(pos, out tv), inI = inh.TryGetValue(pos, out iv);
                        if (inT && inI && tv == iv) continue;
                        var te = NewW(d, "tab");
                        if (inT) { var parts = tv.Split(':'); SetA(te, "val", parts[0]); if (parts.Length > 1 && parts[1] != "none") SetA(te, "leader", parts[1]); }
                        else SetA(te, "val", "clear");
                        SetA(te, "pos", pos.ToString()); t.AppendChild(te); n++;
                    }
                    if (n > 0) Insert(pPr, t, PPrOrder);
                }
            }
        }
        static SortedDictionary<int, string> ParseTabs(string s)
        {
            var t = new SortedDictionary<int, string>();
            if (string.IsNullOrEmpty(s)) return t;
            foreach (var part in s.Split(';')) { var a = part.Split(new[] { ':' }, 2); if (a.Length == 2) t[Int(a[0])] = a[1]; }
            return t;
        }
        // writes run look keys on an rPr so they win over the styles
        static void WriteR(XmlElement rPr, Dictionary<string, string> want, IEnumerable<string> keys)
        {
            var d = rPr.OwnerDocument;
            foreach (var k in keys) if (k.StartsWith("x:")) throw new Exception("text effect");
            foreach (var k in keys)
            {
                if (k.StartsWith("f."))
                {
                    var e = Ensure(rPr, "rFonts", RPrOrder);
                    string[] a = k == "f.a" ? new[] { "ascii", "asciiTheme" } : k == "f.h" ? new[] { "hAnsi", "hAnsiTheme" } : k == "f.e" ? new[] { "eastAsia", "eastAsiaTheme" } : new[] { "cs", "cstheme" };
                    var v = want[k];
                    e.RemoveAttribute(a[0], W); e.RemoveAttribute(a[1], W);
                    if (v.StartsWith("t:")) SetA(e, a[1], v.Substring(2)); else if (v != "") SetA(e, a[0], v);
                }
                else if (ToggleSet.Contains(k) || k == "rtl" || k == "cs" || k == "specVanish") { var e = Ensure(rPr, k, RPrOrder); e.RemoveAllAttributes(); SetA(e, "val", want[k] == "1" ? "1" : "0"); }
                else if (k == "color")
                {
                    var e = Ensure(rPr, "color", RPrOrder); e.RemoveAllAttributes(); var p = (want[k] + "|||").Split('|');
                    SetA(e, "val", p[0]); if (p[1] != "") SetA(e, "themeColor", p[1]); if (p[2] != "") SetA(e, "themeTint", p[2]); if (p[3] != "") SetA(e, "themeShade", p[3]);
                }
                else if (k == "u")
                {
                    var e = Ensure(rPr, "u", RPrOrder); e.RemoveAllAttributes(); var p = (want[k] + "||").Split('|');
                    SetA(e, "val", p[0]); if (p[1] != "") SetA(e, "color", p[1]); if (p[2] != "") SetA(e, "themeColor", p[2]);
                }
                else if (k == "sz" || k == "szCs" || k == "spacing" || k == "w" || k == "kern" || k == "position" || k == "highlight" || k == "effect" || k == "vertAlign" || k == "em")
                { var e = Ensure(rPr, k, RPrOrder); e.RemoveAllAttributes(); SetA(e, "val", want[k]); }
                else if (k == "shd" || k == "bdr" || k == "fitText")
                {
                    var old = Kid(rPr, k); if (old != null) rPr.RemoveChild(old);
                    var e = NewW(d, k);
                    if (want[k] == "") { if (k == "shd") { SetA(e, "val", "clear"); SetA(e, "color", "auto"); SetA(e, "fill", "auto"); } else if (k == "bdr") SetA(e, "val", "nil"); else continue; }
                    else
                    {   // Canon form: name[a=v,...]
                        var inner = want[k]; int s = inner.IndexOf('['), en = inner.IndexOf(']');
                        if (s >= 0 && en > s) foreach (var kv in inner.Substring(s + 1, en - s - 1).Split(',')) { var q = kv.Split(new[] { '=' }, 2); if (q.Length == 2 && q[0] != "") SetA(e, q[0], q[1]); }
                    }
                    Insert(rPr, e, RPrOrder);
                }
            }
        }

        // ---------------------------------------------------------- the check
        public static Result Run(string origPath, string remPath, string[] allowedLabelTexts, int maxRounds, bool fix)
        {
            var t0 = DateTime.Now;
            var res = new Result();
            try
            {
                var O = Pkg.Load(origPath); var R = Pkg.Load(remPath);
                var allowed = new HashSet<string>((allowedLabelTexts ?? new string[0]).Select(t => Key(t)));
                var origAbs = new HashSet<string>(O.Abs.Keys);
                var parts = O.Order.Where(n => System.Text.RegularExpressions.Regex.IsMatch(n, @"^word/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$") && R.Raw.ContainsKey(n)).ToList();
                parts.Sort((a, b) => (a == "word/document.xml" ? 0 : 1).CompareTo(b == "word/document.xml" ? 0 : 1));
                // the original, read once
                var oParas = new Dictionary<string, List<PInfo>>();
                foreach (var n in parts) { var l = ReadPart(O, O.Get(n)); Fill(O, l); oParas[n] = l; }
                List<Diff> last = new List<Diff>();
                bool changed = false;
                for (int round = 1; round <= maxRounds; round++)
                {
                    R.Reindex();
                    var found = new List<KeyValuePair<Diff, Problem>>();
                    foreach (var n in parts)
                    {
                        var rl = ReadPart(R, R.Get(n)); Fill(R, rl);
                        var ol = oParas[n];
                        var pairs = Pair(ol, rl);
                        if (round == 1 && n == "word/document.xml")
                        {
                            res.ParasO = ol.Count; res.ParasR = rl.Count;
                            foreach (var pr in pairs)
                            {
                                if (pr[0] < 0 || pr[1] < 0) continue;
                                var o = ol[pr[0]]; var r = rl[pr[1]];
                                if (o.Style != r.Style && r.Style != null && R.StyleById.ContainsKey(r.Style))
                                {
                                    var nm = Kid(R.StyleById[r.Style], "name"); var sn = nm != null ? (A(nm, "val") ?? "") : "";
                                    if (System.Text.RegularExpressions.Regex.IsMatch(sn, "^(?i)(heading [1-9]|title)$")) res.Headings++;
                                }
                                if (r.NumId != null && (o.NumId == null || o.Ilvl != r.Ilvl || O.AbsId(o.NumId) != R.AbsId(r.NumId))) res.ListItems++;
                                if (r.NumId != null && o.NumId == null) res.Labels++;
                            }
                        }
                        foreach (var pr in pairs)
                        {
                            if (pr[0] < 0)
                            {
                                var r = rl[pr[1]];
                                found.Add(new KeyValuePair<Diff, Problem>(new Diff { Part = n, OIndex = -1, RIndex = pr[1], Kind = "Extra paragraph", Orig = "", Rem = Short(r.Vis) }, null));
                                continue;
                            }
                            if (pr[1] < 0)
                            {
                                var o = ol[pr[0]];
                                found.Add(new KeyValuePair<Diff, Problem>(new Diff { Part = n, OIndex = pr[0], RIndex = -1, OMain = n == "word/document.xml" ? o.Main : -1, Kind = "Missing paragraph", Orig = Short(o.Vis), Rem = "", Where = Short(o.Vis) }, null));
                                continue;
                            }
                            foreach (var pb in Compare(O, R, ol[pr[0]], rl[pr[1]], allowed.Contains(Key(rl[pr[1]].Text)), origAbs, rl, ol))
                                found.Add(new KeyValuePair<Diff, Problem>(new Diff { Part = n, OIndex = pr[0], RIndex = pr[1], OMain = n == "word/document.xml" ? ol[pr[0]].Main : -1, Kind = pb.Kind, Orig = pb.Orig, Rem = pb.Rem, Where = Short(ol[pr[0]].Vis) }, pb));
                        }
                        if (n == "word/document.xml")
                        {
                            res.Map.Clear();
                            foreach (var pr in pairs)
                            {
                                if (pr[0] < 0 || pr[1] < 0) continue;
                                var o = ol[pr[0]]; var r = rl[pr[1]];
                                if (o.Main < 0 || r.Main < 0) continue;
                                // where the text starts: after the typed number in the original, after the leading spaces / tabs in the fixed file
                                // where the text starts: after a typed number in the original, and after any spaces / tabs on both sides
                                // (a tab written as text after the number must not be measured as the start of the text)
                                int oskip = 0, rskip = 0;
                                if (r.NumId != null && o.NumId == null && r.Label.Length > 0)
                                {
                                    int lead0 = 0; while (lead0 < o.Text.Length && (o.Text[lead0] == ' ' || o.Text[lead0] == '\t')) lead0++;
                                    if (string.CompareOrdinal(o.Text, lead0, r.Label, 0, r.Label.Length) == 0) oskip = lead0 + r.Label.Length;
                                    else { var ln = LeadNumber(o.Text.Substring(lead0)); if (ln != null) oskip = lead0 + ln.Length; }
                                }
                                while (oskip < o.Text.Length && (o.Text[oskip] == ' ' || o.Text[oskip] == '\t')) oskip++;
                                while (rskip < r.Text.Length && (r.Text[rskip] == ' ' || r.Text[rskip] == '\t')) rskip++;
                                res.Map.Add(new ParaMap { OMain = o.Main, RMain = r.Main, OSkip = oskip, RSkip = rskip, Text = Short(r.Text.TrimStart(' ', '\t')), OKey = WKey(o.Text), RKey = WKey(r.Text), Allowed = allowed.Contains(Key(r.Text)) && r.NumId != null, OList = o.NumId != null, RList = r.NumId != null, OLvl = o.NumId != null ? o.Ilvl : -1, RLvl = r.NumId != null ? r.Ilvl : -1, OLabel = (o.NumId != null ? o.Label : (LeadNumber(o.Text) ?? "")).Trim(), RLabel = (r.NumId != null ? r.Label : (LeadNumber(r.Text) ?? "")).Trim() });
                            }
                        }
                    }
                    var info = new RoundInfo { Found = found.Count };
                    int fixedN = 0; Touched.Clear();
                    foreach (var kv in found)
                    {
                        var d = kv.Key; d.Round = round;
                        bool ok = false;
                        if (fix && kv.Value != null && kv.Value.Fix != null)
                        {
                            try { kv.Value.Fix(); ok = true; } catch (DeferException) { ok = true; } catch { ok = false; }
                        }
                        d.Status = ok ? "Put back" : "Still different";
                        if (ok) { fixedN++; changed = true; R.Dirty.Add(d.Part); }
                        res.Log.Add(d);
                    }
                    info.Fixed = fixedN;
                    res.Rounds.Add(info);
                    last = found.Select(k => k.Key).ToList();
                    if (found.Count == 0 || fixedN == 0 || !fix) break;
                    if (R.Numbering != null) R.Dirty.Add("word/numbering.xml");
                }
                // whatever is still different after the last round
                if (res.Rounds.Count > 0 && res.Rounds[res.Rounds.Count - 1].Found > 0)
                {
                    var lastRound = res.Rounds.Count;
                    if (res.Rounds[lastRound - 1].Fixed > 0)
                    {
                        // the last round fixed things: check once more without fixing, to know what is really left
                        R.Reindex();
                        foreach (var n in parts)
                        {
                            var rl = ReadPart(R, R.Get(n)); Fill(R, rl);
                            var ol = oParas[n];
                            foreach (var pr in Pair(ol, rl))
                            {
                                if (pr[0] < 0) { res.Left.Add(new Diff { Part = n, OIndex = -1, RIndex = pr[1], Kind = "Extra paragraph", Rem = Short(rl[pr[1]].Vis), Status = "Still different" }); continue; }
                                if (pr[1] < 0) { res.Left.Add(new Diff { Part = n, OIndex = pr[0], RIndex = -1, Kind = "Missing paragraph", Orig = Short(ol[pr[0]].Vis), Status = "Still different" }); continue; }
                                foreach (var pb in Compare(O, R, ol[pr[0]], rl[pr[1]], allowed.Contains(Key(rl[pr[1]].Text)), origAbs, rl, ol))
                                    res.Left.Add(new Diff { Part = n, OIndex = pr[0], RIndex = pr[1], OMain = n == "word/document.xml" ? ol[pr[0]].Main : -1, Kind = pb.Kind, Orig = pb.Orig, Rem = pb.Rem, Where = Short(ol[pr[0]].Vis), Status = "Still different" });
                            }
                        }
                        res.Rounds.Add(new RoundInfo { Found = res.Left.Count, Fixed = 0 });
                    }
                    else res.Left = last.Where(d => d.Status != "Put back").ToList();
                }
                if (changed) { foreach (var n in parts) R.Dirty.Add(n); R.Save(remPath); res.Saved = true; }
            }
            catch (Exception ex) { res.Error = ex.GetType().Name + ": " + ex.Message; }
            res.Seconds = (DateTime.Now - t0).TotalSeconds;
            return res;
        }

        // all differences of one paragraph pair, each with the way to put it back
        static List<Problem> Compare(Pkg O, Pkg R, PInfo o, PInfo r, bool labelAllowed, HashSet<string> origAbs, List<PInfo> rAll, List<PInfo> oAll)
        {
            var list = new List<Problem>();
            // ---- section breaks (page size, margins, columns) travel with the paragraph
            if (o.SectXml != r.SectXml)
            {
                var oo = o; var rr = r;
                list.Add(new Problem { Kind = "Page setup", Orig = "section settings", Rem = "changed", Fix = () => {
                    var src = Kid(Kid(oo.P, "pPr"), "sectPr"); var pPr = PPrOf(rr.P); var old = Kid(pPr, "sectPr"); if (old != null) pPr.RemoveChild(old);
                    if (src != null) Insert(pPr, (XmlElement)rr.P.OwnerDocument.ImportNode(src, true), PPrOrder);
                } });
            }
            // ---- what the reader sees (number + text)
            bool textSame = o.Vis == r.Vis || (o.NumId == null && r.NumId != null && o.Vis.TrimStart(' ', '\t') == r.Vis);   // spaces typed before a typed number are only its indent
            if (!textSame)
            {
                var pb = TextProblem(O, R, o, r, labelAllowed, origAbs, rAll);
                if (pb != null) list.Add(pb);
            }
            // ---- paragraph settings
            var oPP = o.PP;
            if (o.NumId == null && r.NumId != null)
            {
                var adj = TypedTabInd(O, o);
                if (adj != null) { oPP = new Dictionary<string, string>(o.PP); oPP["ind.l"] = adj[0]; oPP["ind.fl"] = adj[1]; }
            }
            var bad = new List<string>();
            foreach (var k in PKeys) if (k != "sp.b" && k != "sp.a" && k != "contextualSpacing" && k != "sp.ba" && k != "sp.aa" && k != "sp.bl" && k != "sp.al" && oPP[k] != r.PP[k]) bad.Add(k);
            if (o.PP["eff.b"] != r.PP["eff.b"] || o.PP["eff.a"] != r.PP["eff.a"]) bad.Add("eff");
            // ind: when the list number moved to Word numbering, the numbers' own indent is replaced by the paragraph's: write it on the paragraph always
            if (bad.Count > 0)
            {
                var oo = o; var rr = r; var want = oPP; var keys = bad.ToList();
                var rawO = new Dictionary<string, XmlElement>();
                ResolveP(O, new PInfo { P = o.P, Style = o.Style, NumId = o.NumId, Ilvl = o.Ilvl, NumFromStyle = o.NumFromStyle }, rawO);
                var groups = keys.Select(PName).Distinct().ToList();
                list.Add(new Problem { Kind = string.Join(", ", groups.ToArray()), Orig = string.Join("; ", keys.Select(k => k == "eff" ? "space before " + SpaceText(want["eff.b"]) + ", after " + SpaceText(want["eff.a"]) : Human(k, G(want, k))).ToArray()), Rem = string.Join("; ", keys.Select(k => k == "eff" ? "space before " + SpaceText(rr.PP["eff.b"]) + ", after " + SpaceText(rr.PP["eff.a"]) : Human(k, G(rr.PP, k))).ToArray()), Fix = () => WriteP(rr, want, keys, rawO) });
            }
            // ---- the look of the text, character by character (only when the text itself matches)
            if (o.Text.Length > 0)
            {
                int rStart;
                int oStart = AlignStart(o, r, out rStart);
                if (oStart >= 0)
                {
                    var runs = new HashSet<XmlElement>();
                    for (int i = 0; i < r.Text.Length - rStart; i++)
                    {
                        var oc = o.Chars[oStart + i]; var rc = r.Chars[rStart + i];
                        if (oc.Sig != rc.Sig) runs.Add(rc.Run);
                    }
                    if (runs.Count > 0)
                    {
                        var oo = o; var rr = r; int os = oStart, rs = rStart;
                        int firstI = 0; for (int i = 0; i < r.Text.Length - rs; i++) if (o.Chars[os + i].Sig != r.Chars[rs + i].Sig) { firstI = i; break; }
                        var od = ResolveR(O, o.Style, Kid(o.Chars[os + firstI].Run, "rPr"), null);
                        var rd = ResolveR(R, r.Style, Kid(r.Chars[rs + firstI].Run, "rPr"), null);
                        var dk = DiffKeys(od, rd, r.Text.Substring(rs + firstI, 1));
                        list.Add(new Problem { Kind = dk.Count > 0 ? string.Join(", ", dk.Select(RName).Distinct().ToArray()) : "Text look", Orig = string.Join("; ", dk.Select(k => Human(k, G(od, k))).ToArray()), Rem = string.Join("; ", dk.Select(k => Human(k, G(rd, k))).ToArray()),
                            Fix = () => FixRuns(O, R, oo, rr, os, rs) });
                    }
                }
            }
            // ---- the look of the list number
            if (r.NumId != null && r.Label.Length > 0)
            {
                Dictionary<string, string> wantR = null; XmlElement src = null; bool srcIsMark = false;
                if (o.NumId != null && o.Label.Length > 0) { wantR = o.LabelR; src = Kid(Kid(o.P, "pPr"), "rPr"); srcIsMark = true; }
                else if (o.NumId == null && o.Chars.Count > 0)
                {
                    // the number was typed: its look is the look of the typed characters
                    var lead = LabelRx.Match(o.Text.TrimStart(' ', '\t'));
                    if (lead.Success && lead.Length > 0) { int ws0 = 0; while (ws0 < o.Text.Length - 1 && (o.Text[ws0] == ' ' || o.Text[ws0] == '\t')) ws0++; src = Kid(o.Chars[Math.Min(ws0, o.Chars.Count - 1)].Run, "rPr"); wantR = ResolveR(O, o.Style, src, null); }
                }
                if (wantR != null)
                {
                    var oo = o; var rr = r; var w = wantR; var dk = DiffKeys(w, rr.LabelR, rr.Label); var sr = src; var sm = srcIsMark;
                    if (dk.Count > 0)
                        list.Add(new Problem { Kind = "List number look", Orig = string.Join("; ", dk.Select(k => Human(k, G(w, k))).ToArray()), Rem = string.Join("; ", dk.Select(k => Human(k, G(rr.LabelR, k))).ToArray()), Fix = MakeLabelLookFix(O, R, oo, rr, w, sr, sm, origAbs, rAll) });
                }
            }
            // ---- the paragraph mark: its size counts in the height of the (last) line, and a hidden mark joins the paragraph to the next one
            {
                bool numbered = r.NumId != null && r.Label.Length > 0;
                var dk = DiffKeys(o.MarkR, r.MarkR, "a").Where(k => k == "vanish" || k == "specVanish" || (!numbered && (k == "sz" || k == "szCs" || k.StartsWith("f.") || k == "position"))).ToList();
                if (dk.Count > 0)
                {
                    var rr = r; var w = o.MarkR;
                    list.Add(new Problem { Kind = o.Text.Length == 0 ? "Empty line height" : "Paragraph mark", Orig = string.Join("; ", dk.Select(k => Human(k, G(w, k))).ToArray()), Rem = string.Join("; ", dk.Select(k => Human(k, G(rr.MarkR, k))).ToArray()), Fix = () => { var pPr = PPrOf(rr.P); var m = Ensure(pPr, "rPr", PPrOrder); WriteR(m, w, dk); } });
                }
            }
            return list;
        }
        static string Show(string v) { return string.IsNullOrEmpty(v) ? "(none)" : v; }
        // a setting in words, for the report ("left indent 0.5 in", "size 11 pt", "bold")
        static string In(int tw) { return Math.Round(tw / 1440.0, 2).ToString(System.Globalization.CultureInfo.InvariantCulture) + " in"; }
        static string Pt(int tw) { return Math.Round(tw / 20.0, 1).ToString(System.Globalization.CultureInfo.InvariantCulture) + " pt"; }
        static string Human(string k, string v)
        {
            if (v == null) v = "";
            switch (k)
            {
                case "f.a": case "f.h": case "f.e": case "f.c": return "font " + (v == "" ? "(default)" : v.StartsWith("t:") ? (v.Contains("major") ? "theme heading font" : "theme body font") : v);
                case "sz": case "szCs": return "size " + Math.Round(Int(v) / 2.0, 1).ToString(System.Globalization.CultureInfo.InvariantCulture) + " pt";
                case "b": case "bCs": return v == "1" ? "bold" : "not bold";
                case "i": case "iCs": return v == "1" ? "italic" : "not italic";
                case "caps": return v == "1" ? "all capitals" : "no all capitals";
                case "smallCaps": return v == "1" ? "small capitals" : "no small capitals";
                case "strike": case "dstrike": return v == "1" ? "strikethrough" : "no strikethrough";
                case "vanish": return v == "1" ? "hidden" : "not hidden";
                case "color": return "colour " + v.Split('|')[0];
                case "u": return v.StartsWith("none") ? "no underline" : "underline " + v.Split('|')[0];
                case "highlight": return v == "none" ? "no highlight" : "highlight " + v;
                case "vertAlign": return v == "baseline" ? "normal position" : v;
                case "spacing": return "character spacing " + Pt(Int(v));
                case "position": return "raised / lowered " + Math.Round(Int(v) / 2.0, 1) + " pt";
                case "shd": return v == "" ? "no shading" : "shading";
                case "bdr": return v == "" ? "no border" : "border";
                case "ind.l": return "left indent " + In(Int(v));
                case "ind.r": return "right indent " + In(Int(v));
                case "ind.fl": { int x = Int(v); return x < 0 ? "hanging " + In(-x) : x > 0 ? "first line " + In(x) : "no first line / hanging indent"; }
                case "sp.l": return "line spacing " + v;
                case "sp.lr": return "line rule " + v;
                case "jc": return "aligned " + (v == "both" ? "justified" : v);
                case "keepNext": return v == "1" ? "keep with next" : "no keep with next";
                case "keepLines": return v == "1" ? "keep lines together" : "lines may split";
                case "pageBreakBefore": return v == "1" ? "page break before" : "no page break before";
                case "widowControl": return v == "1" ? "widow control on" : "widow control off";
                case "tabs": return v == "" ? "no tab stops" : "tab stops at " + string.Join(", ", v.Split(';').Select(t => In(Int(t.Split(':')[0]))).ToArray());
            }
            if (k.StartsWith("pBdr.")) return v == "" ? "no " + k.Substring(5) + " border" : k.Substring(5) + " border";
            if (k.StartsWith("x:")) return v == "" ? "no " + k.Substring(2) + " effect" : k.Substring(2) + " effect";
            return k + " " + Show(v);
        }
        static string SpaceText(string v) { return v == "auto" ? "auto" : v.StartsWith("L") ? (Int(v.Substring(1)) / 100.0) + " lines" : Pt(Int(v)); }
        static string G(Dictionary<string, string> d, string k) { string v; return d.TryGetValue(k, out v) ? v : ""; }

        // index in o.Text where the text that r.Text holds begins (after a typed number + its tab / space that became a Word number);
        // -1 when the rest of the text is not exactly the same
        static int AlignStart(PInfo o, PInfo r) { int rs; return AlignStart(o, r, out rs); }
        static int AlignStart(PInfo o, PInfo r, out int rStart)
        {
            int st = 0; rStart = 0;
            if (o.NumId == null && r.NumId != null && r.Label.Length > 0)
            {
                if (o.Text.StartsWith(r.Label)) st = r.Label.Length;
                else { var ln = LeadNumber(o.Text); if (ln == null) return -1; st = ln.Length; }   // a number made continuous on purpose
                if (r.Suff != '\0') { if (st < o.Text.Length && o.Text[st] == r.Suff) st++; else return -1; }
            }
            else if (o.NumId != null && o.Label.Length > 0 && r.NumId != null && r.Label.Length > 0 && o.Suff != r.Suff)
            {
                // the number's own tab / space written as text in the fixed file
                if (r.Suff == '\0' && o.Suff != '\0' && r.Text.Length > 0 && r.Text[0] == o.Suff) rStart = 1; else return -1;
            }
            else if (o.NumId != null && o.Label.Length > 0 && (r.NumId == null || r.Label.Length == 0)) return -1;
            if (o.Text.Length - st != r.Text.Length - rStart) return -1;
            if (string.CompareOrdinal(o.Text, st, r.Text, rStart, r.Text.Length - rStart) != 0) return -1;
            return st;
        }

        // ---- the text the reader sees differs
        static Problem TextProblem(Pkg O, Pkg R, PInfo o, PInfo r, bool labelAllowed, HashSet<string> origAbs, List<PInfo> rAll)
        {
            // number and text both as a string, with the list number's tab / space
            string ov = o.Vis, rv = r.Vis;
            if (Key(ov) == Key(rv))
            {
                // only spaces / tabs differ
                string ot = (r.NumId != null && o.NumId == null) ? o.Text.TrimStart(' ', '\t') : o.Text;
                if (r.NumId != null && o.NumId == null && r.Label.Length > 0 && ot.StartsWith(r.Label) && ot.Substring(r.Label.Length) .TrimStart(' ', '\t') == r.Text.TrimStart(' ', '\t'))
                {
                    // the spaces / tabs right after a typed number: make the fixed file show exactly the same ones
                    var oo = o; var rr = r;
                    string want = TakeWs(ot.Substring(r.Label.Length));
                    string have = (r.Suff == '\0' ? "" : r.Suff.ToString()) + TakeWs(r.Text);
                    return new Problem { Kind = "Spacing after the list number", Orig = Short(ot.Substring(0, Math.Min(ot.Length, r.Label.Length + want.Length + 12))), Rem = Short(rv.Substring(0, Math.Min(rv.Length, r.Label.Length + have.Length + 12))), Fix = MakeWsFix(R, oo, rr, want, origAbs, rAll) };
                }
                if (o.NumId != null && r.NumId != null && o.Label == r.Label && o.Label.Length > 0)
                {
                    // a number Word made: the tab / space after it, written the same way
                    var oo = o; var rr = r;
                    string want = (o.Suff == '\0' ? "" : o.Suff.ToString()) + TakeWs(o.Text);
                    return new Problem { Kind = "Spacing after the list number", Orig = Short(ov), Rem = Short(rv), Fix = MakeWsFix(R, oo, rr, want, origAbs, rAll) };
                }
                return new Problem { Kind = "Spaces / tabs", Orig = Short(ov), Rem = Short(rv), Fix = null };
            }
            // the list number differs
            string oNum = o.NumId != null ? o.Label : LeadNumber(o.Text);
            if (r.NumId != null && oNum != null && Key(oNum) != Key(r.Label) && Key(ov).EndsWith(Key(r.Text)) && Key(ov.Substring(0, Math.Min(ov.Length, oNum.Length))) == Key(oNum))
            {
                if (labelAllowed)
                {
                    // numbering made continuous on purpose (a number that jumped ahead): the new number stays, the spaces / tabs after it must match
                    if (o.NumId != null) return null;
                    string want = TakeWs(o.Text.Substring(oNum.Length));
                    string have = (r.Suff == '\0' ? "" : r.Suff.ToString()) + TakeWs(r.Text);
                    if (want == have) return null;
                    var oo2 = o; var rr2 = r;
                    return new Problem { Kind = "Spacing after the list number", Orig = Short(o.Text.Substring(0, Math.Min(o.Text.Length, oNum.Length + want.Length + 12))), Rem = Short(rv.Substring(0, Math.Min(rv.Length, r.Label.Length + have.Length + 12))), Fix = MakeWsFix(R, oo2, rr2, want, origAbs, rAll) };
                }
                var rr = r; var wantLabel = oNum;
                return new Problem { Kind = "List number", Orig = oNum, Rem = r.Label, Fix = MakeNumberFix(R, rr, wantLabel, rAll) };
            }
            return new Problem { Kind = HasPunct(ov, rv) ? "Punctuation" : "Text", Orig = Short(ov), Rem = Short(rv), Fix = null };
        }
        static string TakeWs(string s) { int i = 0; while (i < s.Length && (s[i] == ' ' || s[i] == '\t')) i++; return s.Substring(0, i); }
        // approximate width (twips, 12 pt serif) of a typed number such as "viii." - only used to find the next tab stop after it
        static int LabelWidth(string s) { int w = 0; foreach (char c in s) { if (c == 'i' || c == 'l' || c == 'j') w += 67; else if (c == '.' || c == ',') w += 60; else if (c == '(' || c == ')') w += 80; else if (c >= 'A' && c <= 'Z') w += 160; else w += 120; } return w; }
        // LOUT Format 2: a typed line can start with a tab ("<tab>i.<tab>Thorax"): the tab moves the number one tab stop to the right. When the number becomes a list
        // number, that position is the paragraph's indent: returns { left, firstLine } for it, or null when the line has no such tab
        static string[] TypedTabInd(Pkg O, PInfo o)
        {
            string tx = o.Text; int i = 0, lead = 0;
            while (i < tx.Length && (tx[i] == ' ' || tx[i] == '\t')) { if (tx[i] == '\t') lead++; i++; }
            if (lead == 0) return null;
            string ln = LeadNumber(tx.Substring(i)); if (ln == null) return null;
            int after = i + ln.Length; if (after >= tx.Length || tx[after] != '\t') return null;
            int L = Int(o.PP["ind.l"]), fl = Int(o.PP["ind.fl"]);
            var custom = new List<int>(); foreach (var kv in o.TabsInherited) if (kv.Value.StartsWith("left") || kv.Value.StartsWith("start")) custom.Add(kv.Key);
            int dt = O.DefaultTab > 0 ? O.DefaultTab : 720; int maxC = custom.Count > 0 ? custom.Max() : 0;
            Func<int, int> next = pos =>
            {
                int best = int.MaxValue;
                foreach (int c in custom) if (c > pos && c < best) best = c;
                if (fl < 0 && L > pos && L < best) best = L;
                int d = (Math.Max(pos, maxC) / dt + 1) * dt; if (d < best) best = d;
                return best;
            };
            int p0 = L + fl;
            for (int k = 0; k < lead; k++) p0 = next(p0);
            int tp = next(p0 + LabelWidth(ln));
            return new string[] { tp.ToString(), (-(tp - p0)).ToString() };
        }
        static string LeadNumber(string s) { var m = System.Text.RegularExpressions.Regex.Match(s, @"^\(?(?:[IVXLCDM]+|[ivxlcdm]+|[A-Za-z]{1,2}|\d{1,3})[.)]"); return m.Success ? m.Value : null; }
        static bool HasPunct(string a, string b)
        {
            Func<string, string> np = s => new string(s.Where(ch => char.IsLetterOrDigit(ch)).ToArray());
            return np(a) == np(b);
        }

        // ---- spaces / tabs after a typed number. The list level's own tab / space (suff) is kept when it matches;
        //      otherwise the level shows nothing after the number and the spaces / tabs are kept in the text, exactly as typed.
        static Action MakeWsFix(Pkg R, PInfo o, PInfo r, string want, HashSet<string> origAbs, List<PInfo> rAll)
        {
            return () =>
            {
                Claim(r.P);
                // the look of the typed spaces / tabs in the original (the first one after the typed number)
                XmlElement srcRPr = null;
                if (o.NumId == null) { int at = o.Text.StartsWith(r.Label) ? r.Label.Length : (LeadNumber(o.Text) ?? r.Label).Length; if (at < o.Chars.Count) srcRPr = Kid(o.Chars[at].Run, "rPr"); }
                else srcRPr = Kid(Kid(o.P, "pPr"), "rPr");
                var lvl = R.Lvl(r.NumId, r.Ilvl); if (lvl == null) throw new Exception("no level");
                var sfe = Kid(lvl, "suff"); var sv = sfe != null ? (A(sfe, "val") ?? "tab") : "tab";
                char suff = sv == "space" ? ' ' : sv == "nothing" ? '\0' : '\t';
                string rest;
                if (suff != '\0' && want.Length > 0 && want[0] == suff) rest = want.Substring(1);
                else if (suff == '\0') rest = want;
                else
                {
                    // the level's tab / space does not fit: the level shows nothing after the number and the spaces / tabs are kept
                    // in the text (the other paragraphs on this level get theirs written in the next round)
                    if (!CanChangeLevel(R, r, origAbs, rAll)) { Isolate(R, r); lvl = R.Lvl(r.NumId, r.Ilvl); }
                    var sf = Ensure(lvl, "suff", LvlOrder); sf.RemoveAllAttributes(); SetA(sf, "val", "nothing");
                    rest = want;
                }
                SetLeadingWs(R, r, rest, srcRPr);
            };
        }
        // a list level may be changed when every paragraph that uses it is a converted typed number, or when the level was made by the tool
        static bool CanChangeLevel(Pkg R, PInfo r, HashSet<string> origAbs, List<PInfo> rAll)
        {
            var ab = R.AbsId(r.NumId); if (ab == null) return false;
            return !origAbs.Contains(ab);
        }
        static void SetLeadingWs(Pkg pk, PInfo r, string ws, XmlElement srcRPr)
        {
            // read the paragraph again (an earlier fix in this round may have changed it)
            r.Chars.Clear(); ReadRuns(pk, r);
            // remove the leading spaces / tabs of the text, then put `ws` in front of the first character, in a run of its own
            int n = 0; while (n < r.Chars.Count && (r.Chars[n].C == ' ' || r.Chars[n].C == '\t')) n++;
            XmlElement firstRun = n < r.Chars.Count ? r.Chars[n].Run : (r.Chars.Count > 0 ? r.Chars[0].Run : null);
            XmlElement lookRPr = srcRPr ?? (n > 0 ? Kid(r.Chars[0].Run, "rPr") : (firstRun != null ? Kid(firstRun, "rPr") : null));
            for (int i = n - 1; i >= 0; i--)
            {
                var c = r.Chars[i];
                if (c.Src.LocalName == "t") { var t = (XmlElement)c.Src; var s = t.InnerText; t.InnerText = s.Remove(c.Off, 1); }
                else if (c.Src.ParentNode != null) c.Src.ParentNode.RemoveChild(c.Src);
            }
            if (ws.Length == 0) return;
            var d = r.P.OwnerDocument;
            var run = NewW(d, "r");
            if (lookRPr != null) run.AppendChild(d.ImportNode(lookRPr, true));
            var sb = new StringBuilder();
            Action flush = () => { if (sb.Length > 0) { var t = NewW(d, "t"); t.SetAttribute("xml:space", "preserve"); t.InnerText = sb.ToString(); run.AppendChild(t); sb.Clear(); } };
            foreach (var ch in ws) { if (ch == '\t') { flush(); run.AppendChild(NewW(d, "tab")); } else sb.Append(ch); }
            flush();
            if (firstRun != null && firstRun.ParentNode != null) firstRun.ParentNode.InsertBefore(run, firstRun);
            else r.P.AppendChild(run);
        }
        static XmlNode FirstContent(XmlElement run) { foreach (var k in Kids(run)) if (k.LocalName != "rPr") return k; return null; }

        // this paragraph gets a copy of its list (same look, same number) that only it uses, so its level can be changed
        // without touching the other paragraphs of the original list
        static void AppendNum(XmlDocument nd, XmlElement nn)
        {
            var cl = Kids(nd.DocumentElement).FirstOrDefault(q => q.LocalName == "numIdMacAtCleanup");
            if (cl != null) nd.DocumentElement.InsertBefore(nn, cl); else nd.DocumentElement.AppendChild(nn);
        }
        static void Isolate(Pkg R, PInfo r)
        {
            var ab = R.AbsOf(r.NumId); if (ab == null) throw new Exception("no list");
            var lvl = R.Lvl(r.NumId, r.Ilvl); if (lvl == null) throw new Exception("no level");
            var tx = Kid(lvl, "lvlText"); var t = tx != null ? (A(tx, "val") ?? "") : "";
            var fe = Kid(lvl, "numFmt"); var fmt = fe != null ? (A(fe, "val") ?? "decimal") : "decimal";
            string own = "%" + (r.Ilvl + 1);
            if (System.Text.RegularExpressions.Regex.Replace(t, System.Text.RegularExpressions.Regex.Escape(own), "").Contains("%")) throw new Exception("number uses other levels");
            int value = 1;
            if (t.Contains(own)) { value = -1; for (int v = 1; v <= 400; v++) if (t.Replace(own, Fmt(fmt, v)) == r.Label) { value = v; break; } if (value < 0) throw new Exception("number not found"); }
            var nd = R.Numbering;
            var copy = (XmlElement)ab.CloneNode(true);
            int newAbs = R.Abs.Keys.Select(k => Int(k)).DefaultIfEmpty(0).Max() + 1;
            SetA(copy, "abstractNumId", newAbs.ToString());
            foreach (var k in Kids(copy).Where(q => q.LocalName == "numStyleLink" || q.LocalName == "styleLink" || q.LocalName == "nsid" || q.LocalName == "tmpl").ToList()) copy.RemoveChild(k);
            var ns = NewW(nd, "nsid"); SetA(ns, "val", (0x5C400000 + newAbs).ToString("X8")); copy.PrependChild(ns);
            // a lvlOverride/lvl of the num wins over the abstract's level: copy it in
            foreach (var o in Kids(R.Nums[r.NumId]).Where(q => q.LocalName == "lvlOverride"))
            {
                var ol = Kid(o, "lvl"); if (ol == null) continue;
                foreach (var l in Kids(copy).Where(q => q.LocalName == "lvl" && A(q, "ilvl") == A(o, "ilvl")).ToList()) { var nl = (XmlElement)nd.ImportNode(ol, true); SetA(nl, "ilvl", A(o, "ilvl")); copy.ReplaceChild(nl, l); }
            }
            // abstractNum elements come before the num elements
            var firstNum = Kids(nd.DocumentElement).FirstOrDefault(q => q.LocalName == "num");
            if (firstNum != null) nd.DocumentElement.InsertBefore(copy, firstNum); else nd.DocumentElement.AppendChild(copy);
            int newNum = R.Nums.Keys.Select(k => Int(k)).DefaultIfEmpty(0).Max() + 1;
            var nn = NewW(nd, "num"); SetA(nn, "numId", newNum.ToString());
            var an = NewW(nd, "abstractNumId"); SetA(an, "val", newAbs.ToString()); nn.AppendChild(an);
            var lo = NewW(nd, "lvlOverride"); SetA(lo, "ilvl", r.Ilvl.ToString());
            var so = NewW(nd, "startOverride"); SetA(so, "val", value.ToString()); lo.AppendChild(so); nn.AppendChild(lo);
            AppendNum(nd, nn);
            R.Abs[newAbs.ToString()] = copy; R.Nums[newNum.ToString()] = nn;
            var pPr = PPrOf(r.P); var np = Kid(pPr, "numPr");
            if (np == null) { np = NewW(r.P.OwnerDocument, "numPr"); Insert(pPr, np, PPrOrder); }
            np.RemoveAll();
            var il = NewW(r.P.OwnerDocument, "ilvl"); SetA(il, "val", r.Ilvl.ToString()); np.AppendChild(il);
            var ni = NewW(r.P.OwnerDocument, "numId"); SetA(ni, "val", newNum.ToString()); np.AppendChild(ni);
            r.NumId = newNum.ToString(); r.NumFromStyle = false;
        }

        static Action MakeSuffFix(Pkg R, PInfo r, char want, List<PInfo> rAll)
        {
            return () =>
            {
                // only when every paragraph on this list level wants the same
                var lvl = R.Lvl(r.NumId, r.Ilvl); if (lvl == null) throw new Exception("no level");
                var sf = Ensure(lvl, "suff", LvlOrder); sf.RemoveAllAttributes(); SetA(sf, "val", want == '\t' ? "tab" : want == ' ' ? "space" : "nothing");
            };
        }
        static Action MakeNumberFix(Pkg R, PInfo r, string wantLabel, List<PInfo> rAll)
        {
            return () =>
            {
                // start a new copy of the list here with the number the reader saw (lvlOverride / startOverride)
                var lvl = R.Lvl(r.NumId, r.Ilvl); if (lvl == null) throw new Exception("no level");
                var fe = Kid(lvl, "numFmt"); var fmt = fe != null ? (A(fe, "val") ?? "decimal") : "decimal";
                var tx = Kid(lvl, "lvlText"); var t = tx != null ? (A(tx, "val") ?? "") : "";
                int want = -1;
                for (int v = 1; v <= 400; v++) if (Key(t.Replace("%" + (r.Ilvl + 1), Fmt(fmt, v))) == Key(wantLabel)) { want = v; break; }
                if (want < 0 || t.Replace("%" + (r.Ilvl + 1), "").Contains("%")) throw new Exception("cannot set");
                var num = R.Nums[r.NumId]; var absId = A(Kid(num, "abstractNumId"), "val");
                int max = R.Nums.Keys.Select(k => Int(k)).DefaultIfEmpty(0).Max() + 1;
                var nn = NewW(R.Numbering, "num"); SetA(nn, "numId", max.ToString());
                var an = NewW(R.Numbering, "abstractNumId"); SetA(an, "val", absId); nn.AppendChild(an);
                var lo = NewW(R.Numbering, "lvlOverride"); SetA(lo, "ilvl", r.Ilvl.ToString());
                var so = NewW(R.Numbering, "startOverride"); SetA(so, "val", want.ToString()); lo.AppendChild(so); nn.AppendChild(lo);
                AppendNum(R.Numbering, nn);
                R.Nums[max.ToString()] = nn;
                // this paragraph and the ones after it on the same list
                string old = r.NumId; bool on = false;
                foreach (var q in rAll)
                {
                    if (q == r) on = true;
                    if (!on || q.NumId != old) continue;
                    var np = Kid(Kid(q.P, "pPr"), "numPr"); if (np == null) continue;
                    var ni = Kid(np, "numId"); if (ni == null) continue;
                    SetA(ni, "val", max.ToString());
                }
            };
        }
        static Action MakeLabelLookFix(Pkg O, Pkg R, PInfo o, PInfo r, Dictionary<string, string> want, XmlElement src, bool srcIsMark, HashSet<string> origAbs, List<PInfo> rAll)
        {
            return () =>
            {
                var lvl = R.Lvl(r.NumId, r.Ilvl);
                var lrPr = Kid(lvl, "rPr");
                // the number takes the look of the paragraph mark, with the list level's own look on top:
                // the mark gets the original's formatting, and the level's settings that disagree are taken off (levels the tool made)
                var pPr = PPrOf(r.P);
                var old = Kid(pPr, "rPr");
                var keep = new List<XmlElement>();
                if (old != null) { foreach (var k in Kids(old)) if (k.LocalName == "ins" || k.LocalName == "del" || k.LocalName == "moveFrom" || k.LocalName == "moveTo" || k.LocalName == "rPrChange") keep.Add(k); pPr.RemoveChild(old); }
                var m = src != null ? (XmlElement)r.P.OwnerDocument.ImportNode(src, true) : NewW(r.P.OwnerDocument, "rPr");
                var ch = Kid(m, "rPrChange"); if (ch != null) m.RemoveChild(ch);
                foreach (var k in keep) { var ex = Kid(m, k.LocalName); if (ex != null) m.RemoveChild(ex); Insert(m, k, RPrOrder); }
                Insert(pPr, m, PPrOrder);
                var have = ResolveR(R, r.Style, m, lrPr);
                var dk = DiffKeys(want, have, r.Label);
                if (dk.Count == 0) return;
                var levelKeys = new List<string>();
                if (lrPr != null)
                {
                    var lv = new Dictionary<string, string>(); ApplyRPr(lv, lrPr, null, false);
                    foreach (var k in dk) if (lv.ContainsKey(k)) levelKeys.Add(k);
                }
                if (levelKeys.Count > 0)
                {
                    if (!CanChangeLevel(R, r, origAbs, rAll)) { Isolate(R, r); lvl = R.Lvl(r.NumId, r.Ilvl); lrPr = Kid(lvl, "rPr"); }
                    foreach (var k in levelKeys) RemoveRKey(lrPr, k);
                }
                have = ResolveR(R, r.Style, m, lrPr);
                dk = DiffKeys(want, have, r.Label);
                if (dk.Count > 0) WriteR(m, want, dk);
            };
        }
        static void RemoveRKey(XmlElement rPr, string k)
        {
            if (k.StartsWith("x:")) { foreach (var e in Kids(rPr).Where(q => q.NamespaceURI != W && q.LocalName == k.Substring(2)).ToList()) rPr.RemoveChild(e); return; }
            if (k.StartsWith("f."))
            {
                var e = Kid(rPr, "rFonts"); if (e == null) return;
                string[] a = k == "f.a" ? new[] { "ascii", "asciiTheme" } : k == "f.h" ? new[] { "hAnsi", "hAnsiTheme" } : k == "f.e" ? new[] { "eastAsia", "eastAsiaTheme" } : new[] { "cs", "cstheme" };
                e.RemoveAttribute(a[0], W); e.RemoveAttribute(a[1], W);
                if (e.Attributes.Count == 0) rPr.RemoveChild(e);
                return;
            }
            var x = Kid(rPr, k); if (x != null) rPr.RemoveChild(x);
        }

        // the run gets the original run's own formatting (character style included), then whatever still differs because the
        // paragraph style changed (a heading) is written on top
        static void CopyLook(Pkg O, Pkg R, PInfo o, PInfo r, XmlElement oRPr, XmlElement run)
        {
            var want = ResolveR(O, o.Style, oRPr, null);
            var old = Kid(run, "rPr");
            var keep = new List<XmlElement>();
            if (old != null) { foreach (var k in Kids(old)) if (k.LocalName == "ins" || k.LocalName == "del" || k.LocalName == "rPrChange" || k.LocalName == "lang" || k.LocalName == "noProof") keep.Add(k); run.RemoveChild(old); }
            var nr = oRPr != null ? (XmlElement)run.OwnerDocument.ImportNode(oRPr, true) : NewW(run.OwnerDocument, "rPr");
            foreach (var k in keep) { var ex = Kid(nr, k.LocalName); if (ex != null) nr.RemoveChild(ex); Insert(nr, k, RPrOrder); }
            run.PrependChild(nr);
            var have = ResolveR(R, r.Style, nr, null);
            var dk = RKeys.Where(k => want[k] != have[k]).ToList();
            if (dk.Count > 0) WriteR(nr, want, dk);
            if (nr.ChildNodes.Count == 0) run.RemoveChild(nr);
        }

        // ---- the look of the text: every run gets the look of the same characters in the original (runs are split where needed)
        static void FixRuns(Pkg O, Pkg R, PInfo o, PInfo r, int os, int rs)
        {
            Claim(r.P);
            int n = r.Text.Length - rs;
            // group the fixed file's characters by run, in order
            var byRun = new List<KeyValuePair<XmlElement, List<int>>>();
            for (int i = 0; i < n; i++)
            {
                var rc = r.Chars[rs + i];
                if (byRun.Count == 0 || byRun[byRun.Count - 1].Key != rc.Run) byRun.Add(new KeyValuePair<XmlElement, List<int>>(rc.Run, new List<int>()));
                byRun[byRun.Count - 1].Value.Add(i);
            }
            foreach (var kv in byRun)
            {
                var run = kv.Key; var idx = kv.Value;
                // pieces of this run with one wanted look each
                var segs = new List<List<int>>();
                foreach (var i in idx)
                {
                    if (segs.Count == 0 || o.Chars[os + segs[segs.Count - 1][0]].Sig != o.Chars[os + i].Sig) segs.Add(new List<int>());
                    segs[segs.Count - 1].Add(i);
                }
                bool allOk = idx.All(i => o.Chars[os + i].Sig == r.Chars[rs + i].Sig);
                if (allOk) continue;
                if (segs.Count == 1)
                {
                    CopyLook(O, R, o, r, Kid(o.Chars[os + segs[0][0]].Run, "rPr"), run);
                    continue;
                }
                // split: only runs made of plain text / tabs / breaks
                if (Kids(run).Any(k => k.LocalName != "rPr" && k.LocalName != "t" && k.LocalName != "tab" && k.LocalName != "br" && k.LocalName != "lastRenderedPageBreak" && k.LocalName != "noBreakHyphen" && k.LocalName != "softHyphen")) throw new Exception("complex run");
                // the run may hold characters outside idx (before rs): keep those in the first piece
                var parent = run.ParentNode; var d = run.OwnerDocument;
                var allChars = r.Chars.Where(c => c.Run == run).ToList();
                var rPr0 = Kid(run, "rPr");
                var newRuns = new List<XmlElement>();
                var pieceOf = new Dictionary<VChar, int>();
                int ri = 0;
                foreach (var c in allChars)
                {
                    int pos = r.Chars.IndexOf(c) - rs;
                    int sg = 0; for (int s = 0; s < segs.Count; s++) if (segs[s].Contains(pos)) { sg = s; break; }
                    pieceOf[c] = sg; ri++;
                }
                for (int s = 0; s < segs.Count; s++)
                {
                    var nr = NewW(d, "r");
                    foreach (XmlAttribute at in run.Attributes) nr.SetAttribute(at.Name, at.NamespaceURI, at.Value);
                    if (rPr0 != null) nr.AppendChild(rPr0.CloneNode(true));
                    var sb = new StringBuilder();
                    Action flush = () => { if (sb.Length > 0) { var t = NewW(d, "t"); t.SetAttribute("xml:space", "preserve"); t.InnerText = sb.ToString(); nr.AppendChild(t); sb.Clear(); } };
                    foreach (var c in allChars)
                    {
                        if (pieceOf[c] != s) continue;
                        if (c.Src.LocalName == "t") sb.Append(c.C);
                        else { flush(); nr.AppendChild(c.Src.CloneNode(true)); }
                    }
                    flush();
                    CopyLook(O, R, o, r, Kid(o.Chars[os + segs[s][0]].Run, "rPr"), nr);
                    newRuns.Add(nr);
                }
                foreach (var nr in newRuns) parent.InsertBefore(nr, run);
                parent.RemoveChild(run);
            }
        }
    }
}

'@

# ----------------------------------------------------------------- main
Write-Host ('Word Fixer - running version ' + $WF_VERSION) -ForegroundColor Cyan
Write-Host ''
try {
    $files = @()
    if ($env:WF_FILES) { $files = @($env:WF_FILES.Split(';') | Where-Object { $_ }) }
    elseif ($args.Count -gt 0) { $files = @($args) }
    else {
        try {
            Add-Type -AssemblyName System.Windows.Forms
            Add-Type -AssemblyName System.Drawing
            $owner = New-Object System.Windows.Forms.Form; $owner.TopMost = $true
            $dlg = New-Object System.Windows.Forms.OpenFileDialog
            $dlg.Title = 'Select the Word file(s) to fix'; $dlg.Filter = 'Word documents (*.docx)|*.docx'; $dlg.Multiselect = $true
            # a tiny invisible window in front of everything, so the file window opens on top (not behind other windows)
            $owner.ShowInTaskbar = $false; $owner.StartPosition = 'Manual'; $owner.Location = New-Object Drawing.Point(-2000, -2000); $owner.Size = New-Object Drawing.Size(1, 1)
            $owner.Show(); $owner.Activate()
            if ($dlg.ShowDialog($owner) -eq 'OK') { $files = $dlg.FileNames }
            $owner.Close()
        } catch { }
    }
    if ($files.Count -eq 0 -and -not $env:WF_FILES) {
        # no file window, or it was closed: the files can also be dragged into this window
        Write-Host 'The file window did not give a file.' -ForegroundColor Yellow
        Write-Host 'Drag one or more Word files into this window (or type the full path) and press Enter.'
        Write-Host 'Leave it empty and press Enter to stop.'
        $line = Read-Host 'Files'
        if ($line) { $files = @([regex]::Matches($line, '"([^"]+)"|(\S+\.docx)') | ForEach-Object { if ($_.Groups[1].Success) { $_.Groups[1].Value } else { $_.Groups[2].Value } } | Where-Object { Test-Path -LiteralPath $_ }) }
    }
    if ($files.Count -eq 0) { Write-Host 'No file selected.' }
    # "Edit list levels" / "Fix" (chosen on the page): list the lines of a remediated file, or apply the person's changes to it
    $wfMode = ([string]$env:WF_FORMAT).ToUpperInvariant()
    if ($wfMode -eq 'OUTLINE' -or $wfMode -eq 'APPLY') {
        try {
            $tf = [IO.Path]::GetFullPath([string]@($files)[0])
            if ($wfMode -eq 'OUTLINE') { $js = ConvertTo-Json -InputObject (Get-OutlineData $tf) -Depth 6 -Compress; $tag = 'Outline: ' }
            else { $js = ConvertTo-Json -InputObject (Invoke-ApplyEdits $tf ([string]$env:WF_EDITS)) -Depth 6 -Compress; $tag = 'Applied: ' }
            # the answer goes to a file (UTF-8) so long lines and special characters cannot be cut or changed on the way to the page
            if ($env:WF_OUT_JSON) { [IO.File]::WriteAllText([string]$env:WF_OUT_JSON, $js, (New-Object Text.UTF8Encoding($false))); Write-Host ($tag + 'file') }
            else { Write-Host ($tag + $js) }
        } catch { Write-Host ('Failed: ' + ($_.Exception.Message -replace '[\r\n]', ' ')) }
        $files = @()
    }
    # "Learn from a corrected file" (chosen on the page): two files = the original and the team's corrected file
    if (@('LEARN', 'LEARNSAVE') -contains ([string]$env:WF_FORMAT).ToUpperInvariant()) {
        $docs = @($files | ForEach-Object { [IO.Path]::GetFullPath($_) })
        if ($docs.Count -ne 2) { Write-Host 'Learning needs exactly two files: the original and the corrected file.' -ForegroundColor Yellow }
        else {
            $corr = @($docs | Where-Object { [IO.Path]::GetFileName($_) -match '(?i)remediat|correct|fixed|final|draft' })
            if ($corr.Count -eq 1) { $cf = $corr[0]; $of = @($docs | Where-Object { $_ -ne $cf })[0] } else { $of = $docs[0]; $cf = $docs[1] }
            Write-Host ('Original: ' + [IO.Path]::GetFileName($of))
            try { Invoke-Learn $of $cf (([string]$env:WF_FORMAT).ToUpperInvariant() -eq 'LEARNSAVE') } catch { Write-Host ('  FAILED: ' + $_.Exception.Message) -ForegroundColor Red }
        }
        $files = @()
    }
    # started from the S4C Tools page (S4C_AUTO=1): the tool fixes and saves by itself, no review page
    $autoRun = ($env:WF_AUTO -eq '1' -or $env:S4C_AUTO -eq '1')
    if ($files.Count -gt 0 -and -not $autoRun) {
        # the page opens in the browser: choose the headings and list levels, then Save
        Start-WordEditor ([string[]]@($files | ForEach-Object { [IO.Path]::GetFullPath($_) }))
        $files = @()
    }
    foreach ($f in $files) {
        $f = [IO.Path]::GetFullPath($f)
        Write-Host ('Fixing: ' + [IO.Path]::GetFileName($f))
        Write-Host 'Step: 1/5'
        try {
            $out = [IO.Path]::Combine([IO.Path]::GetDirectoryName($f), [IO.Path]::GetFileNameWithoutExtension($f) + $(if ($env:S4C_AUTO -eq '1') { ' Remediated.docx' } else { ' Fixed.docx' }))
            $rep = Repair-Docx $f $out
            foreach ($l in $rep) { if ($l.StartsWith('CHECK')) { Write-Host ('  ' + $l) -ForegroundColor Yellow } else { Write-Host ('  ' + $l) } }
            # the remediated file must look exactly like the original (only headings and list levels differ): compare, put back, check again
            Write-Host 'Step: 5/5'
            $script:ToolReport = @($rep)
            try { Invoke-LearnedRules $out } catch { Write-Host ('  CHECK: learned corrections could not run: ' + $_.Exception.Message) -ForegroundColor Yellow }
            Invoke-LookCheck $f $out
            Write-Host ('  Saved: ' + $out) -ForegroundColor Green
            Add-WorkLog 'Word Fixer' $f $out
        } catch {
            Write-Host ('  FAILED: ' + $_.Exception.Message) -ForegroundColor Red
            Write-Host ('  (version ' + $WF_VERSION + ', at line ' + $_.InvocationInfo.ScriptLineNumber + ': ' + ($_.InvocationInfo.Line + '').Trim() + ')') -ForegroundColor DarkGray
        }
        Write-Host ''
    }
} catch {
    Write-Host ('FAILED: ' + $_.Exception.Message) -ForegroundColor Red
}
