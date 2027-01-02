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
$WF_VERSION = '8.0'   # shown at the start of the window; the updater compares this number with GitHub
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

#
# Version 6.6: a small model trained on the team's finished LOUT files decides the headings and list levels the rules get wrong (typed
# questions no longer become headings, typed A. / 1. / - lines become real lists, title lines get Title). It is built into this file, runs
# on this PC only, and only for the formats it was trained on. See "the trained model" below.
#
# Version 6.7: "Edit list levels" is now a page that looks like Word. The save sets exactly the levels and numbers shown on that page, keeps the
# look of every line, and checks words, levels and numbers in the saved file (before, the numbers after a change could differ from the page).
#
# Version 6.8: the page also changes paragraphs (indents, spacing, alignment) and format (font, size, bold, colour ...). Those changes are written on
# the chosen lines only; the save checks that they are there and that no other line changed. Exceptions set with "Numbers and levels" are not learned.
#
# Version 6.9: "Remediate manually" on the S4C Tools page. The page opens the original as it is; the first save makes "<name> Remediated.docx" from it
# (WF_MANUAL_SRC for reading, WF_MANUAL_OUT for the first save). Lines can also become Title, Heading 1-6 or normal text; the line keeps its look.
#
# Version 7.0: a second model, trained on 20 finished LPLN lesson plans, decides their headings and title. In lesson plans the list level comes from the
# order of the bullets inside each list (first bullet = level 1, the next kind of bullet = level 2 ...), without gaps. LOUT works exactly as before.
#
# Version 7.1: "Edit document" / "Remediate manually" show tables side by side as in Word (column widths, merged cells, shading), with the right page
# number for every cell. "Copy format" on that page also gives a line the bullet of the line it was copied from.
# Words that only carry an underline colour (no underline in Word) are no longer shown, or copied, as underlined.
#
# Version 7.2: bullets never change to another sign. A line moved by "Learned from your earlier changes" takes its own bullet or number style
# along, and at the end every bullet is compared with the original and put back if it differs.
#
# Version 7.3: the "Edit document" page also shows and saves the Info title, the header row of each table and the alt text of each picture. When a
# chapter is finished, what each line became (heading, list level or normal text) is kept in a small file on this PC (Local AppData, "S4C Tools"),
# with a copy of the original and the finished file as a training pair; the page makes its suggestions from it. Nothing is sent anywhere.
#
# Version 7.4: numbers are counted exactly as Word does. A list that goes on at b. (or 2.) has its own start number, and Word uses that number again
# each time the level starts again, so the next sub-list began at b. in Word while the page showed a. Such a sub-list now gets its own start.
# Levels learned from earlier changes never change the kind of number: a typed A. stays A. (it could become a bullet).
#
# Version 7.5: a small o typed by hand in front of a line (also a typed circle or diamond) is read as a bullet, so it becomes a real bullet and never gets a number.
#
# Version 7.6: a typed i. after h. (v. after u., x. after w.) is read as the letter and gets the level of h., not the level of the Roman numbers.
#
# Version 7.7: saving many changes at once (500 and more) is much faster.
# A bullet can be changed to another bullet of the file on the page; it is checked after saving.
#
# Version 7.8: "Edit words" also works on lines with tabs: only the words that differ are changed, and a tab or sign the user removed is removed.
#
# Version 7.9: list levels in outlines (LOUT, lesson plans) follow the position when the I / A / 1 / a / i order is broken: a missing step leaves no gap
# (C. then a. = level 2, 3) and a 1. under iv. goes one level below iv. A bold line without a number inside a running list is no longer made a heading.
#
# Version 8.0: some publisher files give the Normal style (the base of all styles) an outline level, so Word and every screen reader take each line for a heading.
# The outline level is taken off Normal and the other body styles; the real Heading 1-9 styles keep theirs. The look does not change.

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
$script:BodyOutline = $false
# Normal (or another body style) with an outline level makes every line a level 1 heading: take it off, and give Heading 1-9 their own level if they only had it from Normal
function Repair-BodyOutline($stylesDoc, $nsm) {
    $all = @($stylesDoc.SelectNodes('/w:styles/w:style[@w:type="paragraph"]', $nsm)); $hit = $false
    foreach ($s in $all) {
        $ol = $s.SelectSingleNode('w:pPr/w:outlineLvl', $nsm); if (-not $ol) { continue }
        $v = WAttr $ol 'val'; if ($v -notmatch '^[0-8]$') { continue }
        if ((WAttr $s 'default') -match '^(1|true|on)$' -or (WAttr (SSN $s 'w:name' $nsm) 'val') -match '^(?i)(normal|normal \(web\)|normal indent|list paragraph|no spacing|plain text|body text( .*)?)$') { [void]$ol.ParentNode.RemoveChild($ol); $hit = $true }
    }
    if (-not $hit) { return }
    $script:BodyOutline = $true
    foreach ($s in $all) {
        $m = [regex]::Match([string](WAttr (SSN $s 'w:name' $nsm) 'val'), '^(?i)heading ([1-9])$'); if (-not $m.Success -or $s.SelectSingleNode('w:pPr/w:outlineLvl', $nsm)) { continue }
        $pPr = $s.SelectSingleNode('w:pPr', $nsm); if (-not $pPr) { $pPr = New-W $stylesDoc 'pPr'; $rp = $s.SelectSingleNode('w:rPr', $nsm); if ($rp) { [void]$s.InsertBefore($pPr, $rp) } else { [void]$s.AppendChild($pPr) } }
        $x = New-W $stylesDoc 'outlineLvl'; Set-WAttr $x 'val' ([string]([int]$m.Groups[1].Value - 1))
        $after = $pPr.SelectSingleNode('w:divId|w:cnfStyle|w:rPr|w:sectPr|w:pPrChange', $nsm); if ($after) { [void]$pPr.InsertBefore($x, $after) } else { [void]$pPr.AppendChild($x) }
    }
}
function Get-StyleInfo($stylesDoc, $nsm) {
    $info = @{}
    Repair-BodyOutline $stylesDoc $nsm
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
        $st = $lvI.start; if (-not $st) { $st = '0' }; if ($starts[$nid].ContainsKey($L)) { $st = $starts[$nid][$L] }   # Word uses the list's own start number every time the level starts again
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
        $inRunningList = {
            param($z)
            if ($z -lt 1 -or $z -ge $nonEmpty.Count - 1) { return $false }
            $q = @($nonEmpty[$z - 1], $nonEmpty[$z + 1]); $v = @(foreach ($y in $q) { (WAttr (SSN $y 'w:pPr/w:numPr/w:numId' $nsm) 'val') + '|' + (WAttr (SSN $y 'w:pPr/w:numPr/w:ilvl' $nsm) 'val') })
            if ($v[0] -match '^(0?)\|' -or $v[0] -cne $v[1]) { return $false }
            $a = $v[0].Split('|'); $lf = WAttr (SSN $nonEmpty[$z] 'w:pPr/w:ind' $nsm) 'left'; if (-not $lf) { return $false }
            $g = $null; if ($num) { $g = Get-ListLevelNode $num $nnsm $sty $snsm $a[0] ([int]$(if ($a[1]) { $a[1] } else { 0 })) }
            if (-not $g) { return $false }
            $i9 = SSN $g.lvl 'w:pPr/w:ind' $nnsm; $gl = [int]('0' + (WAttr $i9 'left')); $gh = [int]('0' + (WAttr $i9 'hanging'))
            return ([int]$lf -gt 0 -and [int]$lf -ge $gl - $gh)
        }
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
            if (& $inRunningList $ix) { continue }   # a line without a number between b. and c. of one list, as far in as the list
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
            $curNum = $null; $curStart = @{}; $lastAtLevel = @{}; $segCount = 0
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
                # Word uses the start number of a list again each time its level starts again: a list that began at b. would give b. for the next sub-list too
                elseif ($parentSince[$lv] -and $curStart.ContainsKey($lv) -and [int]$curStart[$lv] -ne [int]$first.value) { $needNew = $true; $startAt[$lv] = [int]$first.value }
                if ($needNew) { $curNum = & $newNum $startAt; $curStart = $startAt; $segCount++ }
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
                # an indent that only comes from the style is written on the line too, so every program shows it in the same place
                $ci = (Get-ChainProps $info $snsm (& $pStyleOf $q) 'pPr')['ind']
                if ($ci) {
                    $di = $pPr.SelectSingleNode('w:ind', $nsm); if (-not $di) { $di = New-W $doc 'ind'; [void]$pPr.AppendChild($di) }
                    foreach ($g in @(@('left', 'start'), @('right', 'end'), @('hanging', 'firstLine'))) { if (-not (WAttr $di $g[0]) -and -not (WAttr $di $g[1])) { foreach ($k in $g) { $v = WAttr $ci $k; if ($v) { Set-WAttr $di $k $v; break } } } }
                }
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
        if (-not $cnt[$a].ContainsKey($d)) { $s0 = WAttr (SSN $lvN 'w:start' $nnsm) 'val'; $cnt[$a][$d] = $(if ($ovr[$nid].ContainsKey($d)) { $ovr[$nid][$d] } elseif ($s0) { [int]$s0 } else { 1 }) - 1 }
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
    try { Invoke-ModelStep $inPath $sugPath } catch { Write-Host ('  CHECK: the trained model could not run: ' + $_.Exception.Message) -ForegroundColor Yellow }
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
        if ($PSVersionTable.PSEdition -eq 'Core') { Add-Type -TypeDefinition ($script:LookSrc + "`n" + $script:ModelSrc) -IgnoreWarnings -ErrorAction Stop }
        else { Add-Type -TypeDefinition ($script:LookSrc + "`n" + $script:ModelSrc) -ReferencedAssemblies @('System.Xml', 'System.Core', 'System.IO.Compression') -IgnoreWarnings -ErrorAction Stop }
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
        $page = 1; $main = 0; $open = New-Object System.Collections.Generic.List[object]     # the table cells this line is in, outside to inside
        foreach ($p in $xml.GetElementsByTagName('p', $W)) {
            $skip = $false; $inTx = $false; $inTbl = $false; $in = New-Object System.Collections.Generic.List[object]; $tc = $null
            for ($x = $p.ParentNode; $x -ne $null; $x = $x.ParentNode) { $ln = $x.LocalName; if ($ln -eq 'txbxContent') { $inTx = $true } elseif ($ln -eq 'Fallback' -or $ln -eq 'del' -or $ln -eq 'moveFrom') { $skip = $true } elseif ($ln -eq 'tbl') { $inTbl = $true } elseif ($ln -eq 'tc') { $tc = $x } elseif ($ln -eq 'tr' -and $tc) { $in.Insert(0, @($x, $tc)); $tc = $null } }
            if ($skip) { continue }
            if ($inTx) { continue }
            # the cells of a row stand side by side: every cell starts on the page where the row starts, and the next row starts where the longest cell ends
            $sm = 0; while ($sm -lt $open.Count -and $sm -lt $in.Count -and $open[$sm].tc -eq $in[$sm][1]) { $sm++ }
            for ($q = $open.Count - 1; $q -ge $sm; $q--) {
                $lv = $open[$q]; if ($page -gt $lv.max) { $lv.max = $page }
                if ($q -eq $sm -and $q -lt $in.Count -and $lv.tr -eq $in[$q][0]) { $page = $lv.from; $lv.tc = $in[$q][1] } else { $page = $lv.max; $open.RemoveAt($q) }
            }
            for ($q = $open.Count; $q -lt $in.Count; $q++) { $open.Add(@{ tr = $in[$q][0]; tc = $in[$q][1]; from = $page; max = $page }) }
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
            if ($exp -and [int]$m.RLvl -le 4 -and ($exp -notcontains [int]$m.RLvl) -and -not $script:PosLines.ContainsKey($rm)) { & $add $om $rm 'List level' ("'" + $rl + "' is on level " + ([int]$m.RLvl + 1) + ", the ladder puts it on level " + ($exp[0] + 1)) $rt }
        }
        # 5. lines the tool had to guess
        if ($rpar.Id -and $script:UnsureIds.ContainsKey([string]$rpar.Id) -and -not $seenUnsure.ContainsKey([string]$rpar.Id)) { $seenUnsure[[string]$rpar.Id] = $true; & $add $om $rm 'Please check' ([string]$script:UnsureIds[[string]$rpar.Id]) $rt }
    }
    return $out
}

# a line whose level so far only had deeper lines under it is numbered differently by different programs: it gets its own list start, so the number shown is certain
function Set-SureNumbers([string]$path) {
    try { if ((Get-LookEngine) -and @([S4CLook.Engine]::UnsureNumbers($path)).Count -gt 0) { [void][S4CLook.Engine]::SetNumbers($path, [S4CLook.Engine]::ShownNumbers($path)) } } catch { Write-Host ('  CHECK: the list starts could not be checked: ' + $_.Exception.Message) -ForegroundColor Yellow }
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

# ----------------------------------------------------------------- the trained model (version 6.6)
# A small model trained on the team's finished files decides, line by line, what each line is (Title, Heading 1-6, list level, plain text).
# It runs after the rules and changes only the lines it is sure about; the look check after it puts back every number, indent and font.
# It runs only for the book formats it was trained on; every other format works exactly as in version 6.5.
# WF_MODEL=0 switches it off. WF_MODEL_FILE = another model file (for testing).
$script:Forests = @{}
function Get-ModelForest([string]$fmt) {
    if ($script:Forests.ContainsKey($fmt)) { return $script:Forests[$fmt] }
    $txt = if ($fmt -eq 'LPLN') { $script:ModelTextPlan } else { $script:ModelText }
    if ($env:WF_MODEL_FILE -and (Test-Path -LiteralPath $env:WF_MODEL_FILE)) { $txt = [IO.File]::ReadAllText($env:WF_MODEL_FILE) }
    if (-not $txt) { return $null }
    $script:Forests[$fmt] = [S4CLook.Engine]::LoadForest($txt)
    return $script:Forests[$fmt]
}
# the level definition Word uses for a list paragraph (level overrides and list styles followed): the w:abstractNum and its w:lvl
function Get-ListLevelNode($num, $nnsm, $sty, $snsm, [string]$nid, [int]$il) {
    $n = SSN $num ("/w:numbering/w:num[@w:numId='" + $nid + "']") $nnsm; if (-not $n) { return $null }
    $ov = SSN $n ("w:lvlOverride[@w:ilvl='" + $il + "']/w:lvl") $nnsm
    $a = SSN $num ("/w:numbering/w:abstractNum[@w:abstractNumId='" + (WAttr (SSN $n 'w:abstractNumId' $nnsm) 'val') + "']") $nnsm
    for ($g = 0; $g -lt 4 -and $a; $g++) {
        $lk = WAttr (SSN $a 'w:numStyleLink' $nnsm) 'val'; if (-not $lk) { break }
        $sn = WAttr (SSN $sty ("/w:styles/w:style[@w:styleId='" + $lk + "']/w:pPr/w:numPr/w:numId") $snsm) 'val'; if (-not $sn) { break }
        $n2 = SSN $num ("/w:numbering/w:num[@w:numId='" + $sn + "']") $nnsm; if (-not $n2) { break }
        $a = SSN $num ("/w:numbering/w:abstractNum[@w:abstractNumId='" + (WAttr (SSN $n2 'w:abstractNumId' $nnsm) 'val') + "']") $nnsm
    }
    if (-not $a) { return $null }
    $lv = $ov; if (-not $lv) { $lv = SSN $a ("w:lvl[@w:ilvl='" + $il + "']") $nnsm }
    return @{ abs = $a; aid = [string](WAttr $a 'abstractNumId'); lvl = $lv; over = [bool]$ov }
}
# what a level shows: number format and text around the number ("%L." / "(%L)" / the bullet)
function Get-LevelShape($lvl, [int]$il, $nnsm) {
    if (-not $lvl) { return $null }
    $f = WAttr (SSN $lvl 'w:numFmt' $nnsm) 'val'; if (-not $f) { $f = 'decimal' }
    $t = [string](WAttr (SSN $lvl 'w:lvlText' $nnsm) 'val')
    if ($f -ne 'bullet') { $t = $t.Replace('%' + ($il + 1), '%L'); if ($t -match '%\d') { return $null } }
    $jc = WAttr (SSN $lvl 'w:lvlJc' $nnsm) 'val'; if (-not $jc -or $jc -eq 'start') { $jc = 'left' }; if ($jc -eq 'end') { $jc = 'right' }
    $fo = ''; if ($f -eq 'bullet' -and $t -match '[\uF000-\uF0FF]') { $fo = ([string](WAttr (SSN $lvl 'w:rPr/w:rFonts' $nnsm) 'ascii')).ToLowerInvariant() }     # the same sign code is another picture in another symbol font
    return @{ fmt = $f; txt = $t; jc = $jc; fo = $fo }
}
$script:KindFmt = New-Object 'System.Collections.Generic.Dictionary[string,string]'
foreach ($kf in @(@('I', 'upperRoman'), @('A', 'upperLetter'), @('1', 'decimal'), @('a', 'lowerLetter'), @('i', 'lowerRoman'))) { $script:KindFmt[$kf[0]] = $kf[1] }
function Get-TypedShape($m) {
    if ($m.Mk -ceq 'bul') { return @{ fmt = 'bullet'; txt = ([string]$m.MkText).Trim() } }
    $k = ([string]$m.Mk).TrimStart('('); if (-not $script:KindFmt.ContainsKey($k)) { return $null }
    return @{ fmt = $script:KindFmt[$k]; txt = ([regex]::new('[A-Za-z]+|\d+')).Replace([string]$m.MkText, '%L', 1) }
}
# writes a level: the shape asked for, the look (indent, font) of $like when there is one
function Set-LevelShape($num, $nnsm, $abs, [int]$il, $shape, $like) {
    $old = SSN $abs ("w:lvl[@w:ilvl='" + $il + "']") $nnsm
    if ($like) { $lv = $like.CloneNode($true) } elseif ($old) { $lv = $old.CloneNode($true) } else { $lv = New-W $num 'lvl' }
    Set-WAttr $lv 'ilvl' ([string]$il)
    foreach ($x in @($lv.SelectNodes('w:pStyle|w:lvlRestart|w:isLgl|w:lvlPicBulletId|w:legacy', $nnsm))) { [void]$lv.RemoveChild($x) }
    if (-not $like) { foreach ($x in @($lv.SelectNodes('w:rPr', $nnsm))) { [void]$lv.RemoveChild($x) } }
    foreach ($q in @(@('start', '1'), @('numFmt', $shape.fmt), @('lvlText', $(if ($shape.fmt -eq 'bullet') { $shape.txt } else { $shape.txt.Replace('%L', '%' + ($il + 1)) })))) {
        $e = SSN $lv ('w:' + $q[0]) $nnsm; if (-not $e) { $e = New-W $num $q[0]; [void]$lv.AppendChild($e) }
        Set-WAttr $e 'val' ([string]$q[1])
    }
    if (-not (SSN $lv 'w:lvlJc' $nnsm)) { $e = New-W $num 'lvlJc'; Set-WAttr $e 'val' 'left'; [void]$lv.AppendChild($e) }
    if (-not (SSN $lv 'w:pPr' $nnsm)) { $e = New-W $num 'pPr'; $ind = New-W $num 'ind'; Set-WAttr $ind 'left' ([string](360 * ($il + 1))); Set-WAttr $ind 'hanging' '360'; [void]$e.AppendChild($ind); [void]$lv.AppendChild($e) }
    Sort-Kids $lv @('start', 'numFmt', 'lvlRestart', 'pStyle', 'isLgl', 'suff', 'lvlText', 'lvlPicBulletId', 'legacy', 'lvlJc', 'pPr', 'rPr')
    if ($old) { [void]$abs.ReplaceChild($lv, $old) }
    else {
        $after = $null; foreach ($x in $abs.SelectNodes('w:lvl', $nnsm)) { if ([int](WAttr $x 'ilvl') -lt $il) { $after = $x } }
        if ($after) { [void]$abs.InsertAfter($lv, $after) } else { $f1 = SSN $abs 'w:lvl' $nnsm; if ($f1) { [void]$abs.InsertBefore($lv, $f1) } else { [void]$abs.AppendChild($lv) } }
    }
}
# ---- giving a line its list level (used by the trained model and by "Edit list levels")
# which list level is used where, and the free numbers for new lists
function New-ListContext($doc, $nsm, $sty, $snsm, $num, $nnsm, $info, [string]$defStyle, $paras) {
    $cx = @{ doc = $doc; nsm = $nsm; sty = $sty; snsm = $snsm; num = $num; nnsm = $nnsm; info = $info; def = $defStyle; use = @{}; mA = 0; mN = 0 }
    if ($num) {
        foreach ($x in $num.SelectNodes('/w:numbering/w:abstractNum', $nnsm)) { $v = [int](WAttr $x 'abstractNumId'); if ($v -gt $cx.mA) { $cx.mA = $v } }
        foreach ($x in $num.SelectNodes('/w:numbering/w:num', $nnsm)) { $v = [int](WAttr $x 'numId'); if ($v -gt $cx.mN) { $cx.mN = $v } }
        foreach ($p in $paras) { $ni = Get-ParaNumInfo $p $nsm $info $defStyle; if ($ni.nid -and $ni.nid -ne '0') { $g = Get-ListLevelNode $num $nnsm $sty $snsm $ni.nid $ni.il; if ($g) { $cx.use[$g.aid + '|' + $ni.il] = $true } } }
    }
    return $cx
}
# a new list: a copy of $base, or the usual I. / A. / 1. / a. / i. levels when there is none
function Add-NewList($cx, $base) {
    $num = $cx.num; $nnsm = $cx.nnsm; $cx.mA++
    if ($base) { $c = $base.CloneNode($true); foreach ($x in @($c.SelectNodes('w:styleLink|w:numStyleLink|w:tmpl|w:nsid|w:name', $nnsm))) { [void]$c.RemoveChild($x) }; foreach ($x in @($c.SelectNodes('w:lvl/w:pStyle', $nnsm))) { [void]$x.ParentNode.RemoveChild($x) } }
    else { $c = New-W $num 'abstractNum'; $ml = New-W $num 'multiLevelType'; Set-WAttr $ml 'val' 'multilevel'; [void]$c.AppendChild($ml) }
    Set-WAttr $c 'abstractNumId' ([string]$cx.mA)
    $ns = New-W $num 'nsid'; Set-WAttr $ns 'val' ('{0:X8}' -f (0x5D400000 + $cx.mA)); [void]$c.PrependChild($ns)
    if (-not $base) { for ($z = 0; $z -le 8; $z++) { $d = $script:StyDefs[$(if ($z -le 7) { $z } else { 2 })]; Set-LevelShape $num $nnsm $c $z @{ fmt = $d[0]; txt = $d[1] } $null } }
    $fn = SSN $num '/w:numbering/w:num' $nnsm; if ($fn) { [void]$num.DocumentElement.InsertBefore($c, $fn) } else { [void]$num.DocumentElement.AppendChild($c) }
    $cx.mN++; $nn = New-W $num 'num'; Set-WAttr $nn 'numId' ([string]$cx.mN); $ai = New-W $num 'abstractNumId'; Set-WAttr $ai 'val' ([string]$cx.mA); [void]$nn.AppendChild($ai)
    $cl = SSN $num '/w:numbering/w:numIdMacAtCleanup' $nnsm; if ($cl) { [void]$num.DocumentElement.InsertBefore($nn, $cl) } else { [void]$num.DocumentElement.AppendChild($nn) }
    return @{ abs = $c; aid = [string]$cx.mA; nid = [string]$cx.mN }
}
# puts $p on list level $lvN (0 = level 1) showing $shape. $cand = the lists it may join, nearest first; $own = the list it is in now ('' = none)
function Set-ListLevel($cx, $p, [int]$lvN, $shape, $like, $cand, [string]$own) {
    $num = $cx.num; $nnsm = $cx.nnsm; $sty = $cx.sty; $snsm = $cx.snsm; $useNid = $null; $host1 = $null
    foreach ($c in $cand) {
        $g = Get-ListLevelNode $num $nnsm $sty $snsm $c $lvN; if (-not $g) { continue }
        if (-not $host1) { $host1 = @{ nid = $c; g = $g } }
        $s2 = Get-LevelShape $g.lvl $lvN $nnsm
        if ($s2 -and $s2.fmt -ceq $shape.fmt -and $s2.txt -ceq $shape.txt -and (-not $shape.fo -or $shape.fo -ceq $s2.fo) -and (-not $shape.jc -or $shape.jc -ceq $s2.jc)) { $useNid = $c; break }
    }
    if (-not $useNid -and $host1) {
        # the list above has no such level in use: give it one, so parent and child stay ONE list
        foreach ($c in $cand) {
            if ($own -and $c -eq $own) { continue }
            $g = Get-ListLevelNode $num $nnsm $sty $snsm $c $lvN
            if ($g -and -not $g.over -and -not $cx.use.ContainsKey($g.aid + '|' + $lvN)) { Set-LevelShape $num $nnsm $g.abs $lvN $shape $like; $useNid = $c; break }
        }
        if (-not $useNid) { $n1 = Add-NewList $cx $host1.g.abs; Set-LevelShape $num $nnsm $n1.abs $lvN $shape $like; $useNid = $n1.nid }
    }
    if (-not $useNid) { $n1 = Add-NewList $cx $null; Set-LevelShape $num $nnsm $n1.abs $lvN $shape $like; $useNid = $n1.nid }
    Set-ParaNumPrDirect $cx.doc $p $cx.nsm ([string]$lvN) $useNid
    $g = Get-ListLevelNode $num $nnsm $sty $snsm $useNid $lvN; if ($g) { $cx.use[$g.aid + '|' + $lvN] = $true }
}
# every bullet must be the sign the original shows: a line that got another one gets its own sign back, on the level it has now
function Restore-Bullets([string]$orig, [string]$fixed) {
    $bk = $null
    try {
        $zo = [IO.Compression.ZipFile]::OpenRead($orig)
        try { $dO = New-XmlDoc (Read-Entry $zo 'word/document.xml'); $sO = New-XmlDoc (Read-Entry $zo 'word/styles.xml'); $xO = Read-Entry $zo 'word/numbering.xml' } finally { $zo.Dispose() }
        if (-not $xO) { return }
        $mO = New-XmlDoc $xO; $nO = New-Ns $dO; $nsO = New-Ns $sO; $nnO = New-Ns $mO; $iO = Get-StyleInfo $sO $nsO; $fO = Get-DefaultParaStyle $sO $nsO
        $zf = [IO.Compression.ZipFile]::OpenRead($fixed)
        try { $doc = New-XmlDoc (Read-Entry $zf 'word/document.xml'); $sty = New-XmlDoc (Read-Entry $zf 'word/styles.xml'); $nx = Read-Entry $zf 'word/numbering.xml' } finally { $zf.Dispose() }
        if (-not $nx) { return }
        $num = New-XmlDoc $nx; $nsm = New-Ns $doc; $snsm = New-Ns $sty; $nnsm = New-Ns $num; $info = Get-StyleInfo $sty $snsm; $def = Get-DefaultParaStyle $sty $snsm
        $po = Get-MainNodes $dO; $pf = Get-MainNodes $doc
        $to = @($po | ForEach-Object { (Get-ParaText $_ $nO).Trim() }); $at = 0; $cx = $null; $n = 0
        for ($i = 0; $i -lt $pf.Count; $i++) {
            $p = $pf[$i]; $t = (Get-ParaText $p $nsm).Trim(); if (-not $t) { continue }
            # the same line in the original (empty lines may have gone; a typed number may have become a real one)
            $j = -1; for ($k = $at; $k -lt [math]::Min($to.Count, $at + 60); $k++) { if ($to[$k] -ceq $t -or ($to[$k].Length -gt $t.Length -and $to[$k].Length -le $t.Length + 14 -and $to[$k].EndsWith($t, [StringComparison]::Ordinal))) { $j = $k; break } }
            if ($j -lt 0) { continue }; $at = $j + 1
            $qo = Get-ParaNumInfo $po[$j] $nO $iO $fO; if (-not $qo.nid -or $qo.nid -eq '0') { continue }
            $go = Get-ListLevelNode $mO $nnO $sO $nsO ([string]$qo.nid) ([int]$qo.il); if (-not $go) { continue }
            $so = Get-LevelShape $go.lvl ([int]$qo.il) $nnO; if (-not $so -or $so.fmt -ne 'bullet' -or -not $so.txt -or (SSN $go.lvl 'w:lvlPicBulletId' $nnO)) { continue }
            $qf = Get-ParaNumInfo $p $nsm $info $def; if (-not $qf.nid -or $qf.nid -eq '0') { continue }
            $gf = Get-ListLevelNode $num $nnsm $sty $snsm ([string]$qf.nid) ([int]$qf.il); if (-not $gf) { continue }
            $sf = Get-LevelShape $gf.lvl ([int]$qf.il) $nnsm
            if ($sf -and $sf.fmt -eq 'bullet' -and $sf.txt -ceq $so.txt -and $sf.fo -ceq $so.fo) { continue }
            if (-not $cx) { $cx = New-ListContext $doc $nsm $sty $snsm $num $nnsm $info $def $pf }
            $cand = New-Object System.Collections.Generic.List[string]; $cand.Add([string]$qf.nid)
            for ($k = $i - 1; $k -ge [math]::Max(0, $i - 60); $k--) { if ($pf[$k].ParentNode -ne $p.ParentNode) { continue }; $qk = Get-ParaNumInfo $pf[$k] $nsm $info $def; if ($qk.nid -and $qk.nid -ne '0' -and -not $cand.Contains([string]$qk.nid)) { $cand.Add([string]$qk.nid) } }
            Set-ListLevel $cx $p ([int]$qf.il) $so ($num.ImportNode($go.lvl, $true)) $cand ([string]$qf.nid); $n++
        }
        if ($n -eq 0) { return }
        $bk = Join-Path ([IO.Path]::GetTempPath()) ('s4c_bul_' + [guid]::NewGuid().ToString('N') + '.docx'); Copy-Item -LiteralPath $fixed -Destination $bk -Force
        $zip = [IO.Compression.ZipFile]::Open($fixed, 'Update')
        try { Write-Entry $zip 'word/document.xml' $doc.OuterXml; Write-Entry $zip 'word/numbering.xml' $num.OuterXml } finally { $zip.Dispose() }
        Repair-ZipFlags $fixed
        Write-Host ('Result: Document|Bullets kept as in the original|Fixed|' + $n + ' bullet(s) had changed to another sign and were put back')
    } catch {
        if ($bk) { try { Copy-Item -LiteralPath $bk -Destination $fixed -Force } catch { } }
        Write-Host ('  CHECK: the bullets could not be compared with the original: ' + $_.Exception.Message) -ForegroundColor Yellow
    } finally { if ($bk) { Remove-Item -LiteralPath $bk -Force -ErrorAction SilentlyContinue } }
}
function Invoke-ModelStep([string]$orig, [string]$fixed) {
    if ([string]$env:WF_MODEL -eq '0') { return }
    $fmt = Get-WfFormat $orig
    if (-not (Get-LookEngine)) { return }
    $forest = Get-ModelForest $fmt
    if (-not $forest) { return }
    if (-not $forest.Formats.Contains($fmt)) { Write-Host ('  Trained model: not trained on ' + $fmt + ' files yet, so the rules decide (as in version 6.5)'); return }
    $L = [S4CLook.Engine]::ReadLines($orig, $fixed)
    if ($null -eq $L -or $L.Count -eq 0) { Write-Host '  Trained model: the paragraphs could not be matched with the original, so the rules decide'; return }
    [S4CLook.Engine]::Predict($forest, $L); [S4CLook.Engine]::Decide($forest, $L)
    if (-not $forest.Fits) { Write-Host '  Trained model: this lesson plan uses another template than the ones it was trained on, so the rules decide its table headings' }
    $todo = @($L | Where-Object { $_.Want -cne $_.Rule })
    $unsure = @($L | Where-Object { $_.Why -and -not ($_.Why -cne 'join' -and $_.Want -cne $_.Rule -and $_.Want -ceq $_.Orig) })
    if ($todo.Count -eq 0) { Write-Host '  Trained model: agrees with the rules on every line'; return }
    $bk = Join-Path ([IO.Path]::GetTempPath()) ('s4c_model_' + [guid]::NewGuid().ToString('N') + '.docx')
    Copy-Item -LiteralPath $fixed -Destination $bk -Force
    $nHead = 0; $nTitle = 0; $nLevel = 0; $nList = 0; $nPlain = 0; $notDone = New-Object System.Collections.Generic.List[string]
    try {
        $zo = [IO.Compression.ZipFile]::OpenRead($orig)
        try { $dO = New-XmlDoc (Read-Entry $zo 'word/document.xml'); $nO = New-Ns $dO } finally { $zo.Dispose() }
        $oNodes = Get-MainNodes $dO
        $zip = [IO.Compression.ZipFile]::Open($fixed, 'Update')
        try {
            $doc = New-XmlDoc (Read-Entry $zip 'word/document.xml'); $nsm = New-Ns $doc
            $sty = New-XmlDoc (Read-Entry $zip 'word/styles.xml'); $snsm = New-Ns $sty
            $nx = Read-Entry $zip 'word/numbering.xml'; $num = $null; $nnsm = $null
            if ($nx) { $num = New-XmlDoc $nx; $nnsm = New-Ns $num }
            $info = Get-StyleInfo $sty $snsm; $defStyle = Get-DefaultParaStyle $sty $snsm
            $paras = Get-MainNodes $doc
            if ($paras.Count -ne $oNodes.Count) { throw 'the paragraphs could not be matched' }
            $usedIds = @{}; foreach ($p in $paras) { $s0 = WAttr (SSN $p 'w:pPr/w:pStyle' $nsm) 'val'; if (-not $s0) { $s0 = $defStyle }; $usedIds[$s0] = $true }
            $cx = New-ListContext $doc $nsm $sty $snsm $num $nnsm $info $defStyle $paras
            $bySec = @{}; foreach ($m in $L) { if (-not $bySec.ContainsKey($m.Section)) { $bySec[$m.Section] = New-Object System.Collections.Generic.List[object] }; $bySec[$m.Section].Add($m) }
            foreach ($m in $todo) {
                $p = $paras[$m.Main]; $w = [string]$m.Want
                $lab = (([string]$m.Text).Trim() -replace '\s+', ' '); if ($lab.Length -gt 50) { $lab = $lab.Substring(0, 47) + '...' }
                $curSid = WAttr (SSN $p 'w:pPr/w:pStyle' $nsm) 'val'; if (-not $curSid) { $curSid = $defStyle }
                if ($w -ceq 'T' -or $w[0] -ceq 'H') {
                    if ($w -ceq 'T') { $sid = Use-BuiltinStyle $sty $snsm $info 'Title' 'Title' $curSid $usedIds; $nTitle++ }
                    else { $h = [int]$w.Substring(1); $sid = Use-BuiltinStyle $sty $snsm $info ('heading ' + $h) ('Heading' + $h) $curSid $usedIds ($h - 1); $nHead++ }
                    $usedIds[$sid] = $true
                    Remove-ParaDirect $p $nsm @('numPr', 'outlineLvl'); Set-ParaStyle $p $nsm $sid
                    if (Get-StyleChainValue $info $sid 'numPr') { Set-ParaNumPrDirect $doc $p $nsm '0' '0' }
                    Sort-Kids (SSN $p 'w:pPr' $nsm) $PPR_ORDER; continue
                }
                # plain text or a list item: a heading style goes, the style the line had in the original comes back
                if ($m.Rule[0] -ceq 'H' -or $m.Rule -ceq 'T') {
                    $os = WAttr (SSN $oNodes[$m.Main] 'w:pPr/w:pStyle' $nO) 'val'
                    Remove-ParaDirect $p $nsm @('outlineLvl', 'pStyle')
                    if ($os -and $info.ContainsKey($os)) { $on = Get-StyleChainValue $info $os 'outline'; if (($null -eq $on -or "$on" -eq '' -or [int]$on -gt 8) -and -not ([string]$info[$os].name -match '^(?i)(heading \d|title)$')) { Set-ParaStyle $p $nsm $os } }
                }
                if ($w -ceq 'P') { Set-ParaNumPrDirect $doc $p $nsm '0' '0'; $nPlain++; continue }
                if (-not $num) { $notDone.Add($lab); continue }
                $lvN = [int]$w.Substring(1) - 1
                $ni = Get-ParaNumInfo $p $nsm $info $defStyle; $isList = ($ni.nid -and $ni.nid -ne '0'); $like = $null; $mkLen = 0
                if ($isList) { $cur = Get-ListLevelNode $num $nnsm $sty $snsm $ni.nid $ni.il; if (-not $cur) { $isList = $false } }
                if ($isList) { $shape = Get-LevelShape $cur.lvl $ni.il $nnsm; $like = $cur.lvl }
                else {
                    $shape = Get-TypedShape $m
                    $pt = Get-ParaText $p $nsm; $mm = [regex]::Match($pt, '^\s*' + [regex]::Escape([string]$m.MkText) + '\s*'); if ($mm.Success) { $mkLen = $mm.Length } else { $shape = $null }
                }
                if (-not $shape) { $notDone.Add($lab); continue }
                # the lists this section already uses, nearest line first (its own list first)
                $cand = New-Object System.Collections.Generic.List[string]
                if ($isList) { $cand.Add([string]$ni.nid) }
                $sec = $bySec[$m.Section]; $at = $sec.IndexOf($m)
                for ($k = $at - 1; $k -ge 0; $k--) { $q = $paras[$sec[$k].Main]; if ($q.ParentNode -ne $p.ParentNode) { continue }; $qi = Get-ParaNumInfo $q $nsm $info $defStyle; if ($qi.nid -and $qi.nid -ne '0' -and -not $cand.Contains([string]$qi.nid)) { $cand.Add([string]$qi.nid) } }
                Set-ListLevel $cx $p $lvN $shape $like $cand $(if ($isList) { [string]$ni.nid } else { '' })
                if ($mkLen -gt 0) { Remove-LeadingChars $p $nsm $mkLen; $nList++ } elseif ($isList) { $nLevel++ } else { $nList++ }
            }
            Write-Entry $zip 'word/document.xml' $doc.OuterXml
            Write-Entry $zip 'word/styles.xml' $sty.OuterXml
            if ($num) { Write-Entry $zip 'word/numbering.xml' $num.OuterXml }
        } finally { $zip.Dispose() }
        Repair-ZipFlags $fixed
        # lines that changed between heading and text keep the look they had in the original, line breaks and spaces included
        $hl = New-Object 'System.Collections.Generic.Dictionary[int,string]'; foreach ($m in $todo) { if ($m.Want[0] -cne 'L' -and -not $m.Typed) { $hl[[int]$m.Main] = '' } }
        if ($hl.Count -gt 0 -and $forest.Mode -eq 'plan') { try { [void][S4CLook.Engine]::HeadLook($orig, $fixed, $hl, $true) } catch { } }
        $d = [S4CLook.Engine]::WordsDiffer($orig, $fixed)
        if ($d -ge 0) { throw ('the text check found a difference at paragraph ' + ($d + 1)) }
        $parts = @()
        if ($nTitle) { $parts += ('' + $nTitle + ' title line(s)') }; if ($nHead) { $parts += ('' + $nHead + ' heading(s) set or moved to the right level') }
        if ($nList) { $parts += ('' + $nList + ' typed list line(s) made real list items') }; if ($nLevel) { $parts += ('' + $nLevel + ' list line(s) moved to the right level') }; if ($nPlain) { $parts += ('' + $nPlain + ' line(s) back to plain text') }
        Write-Host ('  Trained model (' + $forest.Version + '): ' + ($parts -join ', '))
        Write-Host ('Result: Document|Trained model|Fixed|' + ($parts -join ', '))
        $kindName = { param([string]$k) if ($k -ceq 'T') { 'Title' } elseif ($k -ceq 'P') { 'plain text' } elseif ($k[0] -ceq 'H') { 'Heading ' + $k.Substring(1) } else { 'list level ' + $k.Substring(1) } }
        if ($unsure.Count -gt 0) {
            # the few lines the model was not sure about, with the page they are on
            $op = Read-MainParas $orig
            Write-Host ('  CHECK: ' + $unsure.Count + ' line(s) the model was not fully sure about:') -ForegroundColor Yellow
            foreach ($m in $unsure) {
                $pg = 'Page unknown'; if ($op.hasPages -and $m.Main -lt $op.paras.Count) { $pg = 'Page ' + $op.paras[$m.Main].Page }
                $lab = (([string]$m.Text).Trim() -replace '\s+', ' '); if ($lab.Length -gt 60) { $lab = $lab.Substring(0, 57) + '...' }
                $why = if ($m.Why -ceq 'join') { 'belongs to the heading above it. In Word, put the cursor at the end of that heading and press Delete to join them (then check that it is still Heading 2)' } elseif ($m.Why -ceq '?') { 'set to ' + (& $kindName $m.Want) } else { 'kept as ' + (& $kindName $m.Want) + ', could be ' + (& $kindName $m.Why) }
                Write-Host ('  CHECK: ' + $pg + ' - "' + $lab + '": ' + $why) -ForegroundColor Yellow
                Write-Host ('Result: ' + $pg + '|Please check the heading or level|Needs review|"' + (($lab + '" - ' + $why) -replace '[|\r\n]', ' '))
            }
        }
        foreach ($x in $notDone) { Write-Host ('  CHECK: the model wanted another list level for "' + $x + '" but it could not be set safely; left as it was') -ForegroundColor Yellow }
    } catch {
        Copy-Item -LiteralPath $bk -Destination $fixed -Force
        Write-Host ('  CHECK: the trained model step was undone (' + $_.Exception.Message + '); the file has the result of the rules') -ForegroundColor Yellow
    } finally { Remove-Item -LiteralPath $bk -Force -ErrorAction SilentlyContinue }
}

# the levels by position (version 7.9), see Positions in the engine. Only list lines move, only their level changes; the look check after this keeps number and look
$script:PosLines = @{}
function Invoke-PositionStep([string]$orig, [string]$fixed) {
    $script:PosLines = @{}
    $pf = Get-WfFormat $orig; if ([string]$env:WF_POSITION -eq '0' -or @('LOUT', 'LOUT2', 'LPxx', 'LPLN', 'STD') -notcontains $pf) { return }
    if (-not (Get-LookEngine)) { return }
    $L = [S4CLook.Engine]::ReadLines($orig, $fixed); if ($null -eq $L -or $L.Count -eq 0) { return }
    if ($pf -eq 'STD' -and -not [S4CLook.Engine]::IsOutline($L)) { return }   # other files: only when they are an outline (I. with A. under it)
    $n = [S4CLook.Engine]::Positions($L); $todo = @($L | Where-Object { $_.Want -cne $_.Rule }); $ask = @($L | Where-Object { $_.Why -ceq 'ask' })
    if ($todo.Count -gt 0) {
        $bk = Join-Path ([IO.Path]::GetTempPath()) ('s4c_pos_' + [guid]::NewGuid().ToString('N') + '.docx'); Copy-Item -LiteralPath $fixed -Destination $bk -Force
        try {
            $zip = [IO.Compression.ZipFile]::Open($fixed, 'Update'); $done = 0
            try {
                $doc = New-XmlDoc (Read-Entry $zip 'word/document.xml'); $nsm = New-Ns $doc; $sty = New-XmlDoc (Read-Entry $zip 'word/styles.xml'); $snsm = New-Ns $sty
                $num = New-XmlDoc (Read-Entry $zip 'word/numbering.xml'); $nnsm = New-Ns $num; $info = Get-StyleInfo $sty $snsm; $defStyle = Get-DefaultParaStyle $sty $snsm; $paras = Get-MainNodes $doc
                $cx = New-ListContext $doc $nsm $sty $snsm $num $nnsm $info $defStyle $paras; $sec = -1; $near = New-Object System.Collections.Generic.List[string]
                foreach ($m in $L) {
                    if ($m.Rule[0] -ceq 'H' -or $m.Rule -ceq 'T') { $near.Clear(); continue }
                    if ($m.Rule[0] -cne 'L' -or $m.Table) { continue }
                    $p = $paras[$m.Main]; $ni = Get-ParaNumInfo $p $nsm $info $defStyle; if (-not $ni.nid -or $ni.nid -eq '0') { continue }
                    if ($m.Want -cne $m.Rule) {
                        $cur = Get-ListLevelNode $num $nnsm $sty $snsm $ni.nid $ni.il; $shape = $null; if ($cur) { $shape = Get-LevelShape $cur.lvl $ni.il $nnsm }
                        if ($shape) {
                            # its own list first, then the lists of this section, nearest line first
                            $cand = New-Object System.Collections.Generic.List[string]; $cand.Add([string]$ni.nid); for ($k = $near.Count - 1; $k -ge 0; $k--) { if (-not $cand.Contains($near[$k])) { $cand.Add($near[$k]) } }
                            Set-ListLevel $cx $p ([int]$m.Want.Substring(1) - 1) $shape $cur.lvl $cand ([string]$ni.nid); $script:PosLines[[int]$m.Main] = $true; $done++
                            $ni = Get-ParaNumInfo $p $nsm $info $defStyle
                        }
                    }
                    [void]$near.Remove([string]$ni.nid); $near.Add([string]$ni.nid)
                }
                Write-Entry $zip 'word/document.xml' $doc.OuterXml; Write-Entry $zip 'word/numbering.xml' $num.OuterXml
            } finally { $zip.Dispose() }
            Repair-ZipFlags $fixed
            $d = [S4CLook.Engine]::WordsDiffer($orig, $fixed); if ($d -ge 0) { throw ('the text check found a difference at paragraph ' + ($d + 1)) }
            Write-Host ('Result: Document|List levels by position|Fixed|' + $done + ' line(s) where the I / A / 1 / a / i order is broken got the level of their place in the list (no level skipped); numbers and look stay as in the original')
        } catch {
            Copy-Item -LiteralPath $bk -Destination $fixed -Force; $script:PosLines = @{}
            Write-Host ('  CHECK: the levels by position were undone (' + $_.Exception.Message + '); the file has the levels of the ladder') -ForegroundColor Yellow
        } finally { Remove-Item -LiteralPath $bk -Force -ErrorAction SilentlyContinue }
    }
    foreach ($m in $ask) {
        $lab = (([string]$m.Text).Trim() -replace '\s+', ' '); if ($lab.Length -gt 60) { $lab = $lab.Substring(0, 57) + '...' }
        Write-Host ('Result: Document|Please check the list level|Needs review|"' + ($lab -replace '[|]', ' ') + '" - the numbers start again at 1 after a line that ends with a colon. If they belong under that line, make them one level deeper')
    }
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
# i. v. x. typed by hand: a letter after h. u. w., or a Roman number. The number that comes next settles it, then the one before, then the indent
function Set-LetterOrRoman($lines, $paras, $nsm) {
    $rom = @('', 'i', 'ii', 'iii', 'iv', 'v', 'vi', 'vii', 'viii', 'ix', 'x', 'xi'); $last = @{}
    $rx = [regex]'^(\(?)([A-Za-z]+|\d+)[.)]$'
    $look = { param($l) $pp = $paras[[int]$l.m].SelectSingleNode('w:pPr', $nsm); if (-not $pp) { return '' }; return ((WAttr (SSN $pp 'w:pStyle' $nsm) 'val') + '|' + $(foreach ($a in 'left', 'start', 'hanging', 'firstLine') { [string](WAttr (SSN $pp 'w:ind' $nsm) $a) + ',' })) }
    for ($i = 0; $i -lt $lines.Count; $i++) {
        $l = $lines[$i]; if (-not $l.Contains('lab')) { $last = @{}; continue }
        $m = $rx.Match(([string]$l.lab).Trim()); if (-not $m.Success) { continue }
        $c = $m.Groups[2].Value; $par = $m.Groups[1].Value; if ($c -match '^\d') { continue }
        $up = [char]::IsUpper($c[0]); $lw = $c.ToLowerInvariant(); $rv = [array]::IndexOf($rom, $lw); $lv = $(if ($c.Length -eq 1) { [int]$lw[0] - 96 } else { -1 })
        $rk = $par + $(if ($up) { 'I' } else { 'i' }); $lk = $par + $(if ($up) { 'A' } else { 'a' }); $isL = @(1, 3, 5) -contains [int]$l.sty
        if ($l.Contains('typed') -and $l.typed -and $rv -gt 0 -and $lv -gt 0) {
            $isL = $null; $nr = $(if ($rv + 1 -lt $rom.Count) { $rom[$rv + 1] } else { '' }); $nl = [string][char]($lv + 97)
            for ($k = $i + 1; $k -lt $lines.Count -and $k -le $i + 25; $k++) {
                if (-not $lines[$k].Contains('lab')) { break }
                $n = $rx.Match(([string]$lines[$k].lab).Trim()); if (-not $n.Success -or $n.Groups[1].Value -cne $par -or [char]::IsUpper($n.Groups[2].Value[0]) -ne $up) { continue }
                $nc = $n.Groups[2].Value.ToLowerInvariant(); if ($nc -ceq $nr) { $isL = $false; break }; if ($nc -ceq $lw) { break }; if ($nc -ceq $nl) { $isL = $true; break }
            }
            $la = $last.ContainsKey($lk) -and $last[$lk].v -eq $lv - 1; $lr = $rv -gt 1 -and $last.ContainsKey($rk) -and $last[$rk].v -eq $rv - 1
            if (-not $la) { $isL = $false }                                        # no h. before it: it cannot be the letter i
            elseif ($null -eq $isL) { $isL = $(if ($lr) { $false } else { (& $look $l) -ceq $last[$lk].k }) }
            if ($isL) { $l.sty = $(if ($par) { 5 } elseif ($up) { 1 } else { 3 }); $l.mv = $lv }
        }
        if ($isL) { if ($lv -gt 0) { $last[$lk] = @{ v = $lv; k = (& $look $l) } } } elseif ($rv -gt 0) { $last[$rk] = @{ v = $rv; k = '' } }
    }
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
    Set-LetterOrRoman $lines $paras $nsm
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
# the kind of number typed in front of a line (I. A. 1. a. i.), or nothing when the list level $have already shows that kind
function Get-TypedShapeFor([string]$typed, [int]$L, $have) {
    $m = [regex]::Match($typed.Trim(), '^(\(?)([A-Za-z]+|\d+)([.)])$'); if (-not $m.Success) { return $null }
    $b = $m.Groups[2].Value; $txt = $m.Groups[1].Value + '%L' + $m.Groups[3].Value; $can = @()
    if ($b -match '^\d+$') { $can = @('decimal') }
    elseif ($b -cmatch '^[A-Z]+$') { if ($b -cmatch '^[IVXLC]+$') { $can += 'upperRoman' }; if ($b.Length -eq 1) { $can += 'upperLetter' } }
    elseif ($b -cmatch '^[a-z]+$') { if ($b -cmatch '^[ivxlc]+$') { $can += 'lowerRoman' }; if ($b.Length -eq 1) { $can += 'lowerLetter' } }
    if ($can.Count -eq 0) { return $null }
    if ($have -and $can -contains $have.fmt -and $have.txt -ceq $txt) { return $null }
    $usual = @('upperRoman', 'upperLetter', 'decimal', 'lowerLetter', 'lowerRoman', 'lowerLetter', 'lowerRoman', 'decimal', 'decimal')[$L]
    $f = $can[0]; if ($can -contains $usual) { $f = $usual } elseif ($can.Count -gt 1 -and 'IVXivx'.IndexOf($b[0]) -lt 0) { $f = $can[1] }
    return @{ fmt = $f; txt = $txt }
}
function Invoke-ApplyEdits([string]$path, [string]$editsPath, [switch]$NoBackup, [switch]$NoLearn) {
    $spec = (Get-Content -LiteralPath $editsPath -Raw -Encoding UTF8) | ConvertFrom-Json
    $pg1 = @($spec.edits)[0]; if ($pg1 -and [string]$pg1.v -eq '2') { if ($pg1.json) { $pg1 = [string]$pg1.json | ConvertFrom-Json }; return (Invoke-PageSave $path $pg1) }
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
                # a line that only moves to another level takes its own bullet or number style along (the new level may show another one)
                $shp = $null; $gc = $null
                if ($want -lt 0 -and -not $joined -and -not $hasStart -and [int]$ni.il -ne $L) { $gc = Get-ListLevelNode $num $nnsm $sty $snsm ([string]$ni.nid) ([int]$ni.il); if ($gc) { $shp = Get-LevelShape $gc.lvl ([int]$ni.il) $nnsm } }
                # a typed number that joins a list keeps its own kind: a typed A. never becomes a bullet or 1. because that level of the list shows one
                $tyLike = $null
                if ($joined -and $mkLen -gt 0 -and $want -lt 0) { $shp = Get-TypedShapeFor $cur.Substring(0, $mkLen) $L (Get-LevelShape (SSN $an ("w:lvl[@w:ilvl='" + $L + "']") $nnsm) $L $nnsm) } else { $tyLike = $(if ($gc) { $gc.lvl }) }
                if ($shp -and ($joined -or $NoLearn -or $shp.fmt -eq 'bullet')) {
                    $cx1 = New-ListContext $doc $nsm $sty $snsm $num $nnsm $info $defStyle $paras
                    $cd = New-Object System.Collections.Generic.List[string]; $cd.Add([string]$ni.nid)
                    for ($j = $i - 1; $j -ge [math]::Max(0, $i - 60); $j--) { if ($paras[$j].ParentNode -ne $p.ParentNode) { continue }; $pn3 = Get-ParaNumInfo $paras[$j] $nsm $info $defStyle; if ($pn3.nid -and $pn3.nid -ne '0' -and -not $cd.Contains([string]$pn3.nid)) { $cd.Add([string]$pn3.nid) } }
                    Set-ListLevel $cx1 $p $L $shp $tyLike $cd $(if ($joined) { '' } else { [string]$ni.nid })
                    $maps = Read-NumMaps $num $nnsm; $maxA = [math]::Max($maxA, [int]$cx1.mA); $maxN = [math]::Max($maxN, [int]$cx1.mN); $grp = $null
                    $lastAbs = @($num.SelectNodes('/w:numbering/w:abstractNum', $nnsm)) | Select-Object -Last 1
                } else { Set-ParaNumPrDirect $doc $p $nsm ([string]$L) $useNid }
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

# ----------------------------------------------------------------- "Edit list levels" as a page (version 6.7; paragraph and format changes 6.8; headings, title and manual work 6.9)
# The S4C Tools page shows the whole document like Word. OUTLINE also sends every paragraph (words, bold / italic, headings, list level, number,
# page, and what the original showed); APPLY with v = 2 sets exactly the levels and numbers the page showed, then checks the saved file.
# the original this file was made from: "<name>.docx" next to "<name> Remediated.docx" ('' when it is not there)
function Get-OriginalOf([string]$path) {
    $m = [regex]::Match([IO.Path]::GetFileNameWithoutExtension($path), '^(.+?) (?:Remediated|Fixed)(?: \(\d+\))?$', 'IgnoreCase')
    if (-not $m.Success) { return '' }
    $o = Join-Path ([IO.Path]::GetDirectoryName($path)) ($m.Groups[1].Value + '.docx')
    if (Test-Path -LiteralPath $o -PathType Leaf) { return $o }
    return ''
}
function Get-PageView([string]$path) {
    if (-not (Get-LookEngine)) { throw ('The page view could not start on this PC (' + $script:LookLoadError + ')') }
    $mp = Read-MainParas $path; $pages = [int[]]@()
    if ($mp.hasPages) { $pages = [int[]]@($mp.paras | ForEach-Object { [int]$_.Page }) }
    $o = if ($env:WF_MANUAL_SRC) { $path } else { Get-OriginalOf $path }     # manual work, nothing saved yet: the file is its own original
    # hd = this version can also save headings, title and normal text (the page asks for an update when it is missing)
    try { $v = [S4CLook.Engine]::View($(if ($o) { $o } else { [NullString]::Value }), $path, $pages) }
    catch { if ($o) { $v = [S4CLook.Engine]::View([NullString]::Value, $path, $pages) } else { throw } }
    return ('{"hd":1,' + (Get-PageFile $path) + ([string]$v).Substring(1))
}
# the number of a line that is no longer a list, written as text in front of everything else, with the same tab / space after it as the list had
function Add-TypedNumber($doc, $p, $nsm, [string]$label, [string]$suff) {
    $nr = New-W $doc 'r'
    foreach ($r in $p.SelectNodes('.//w:r', $nsm)) { if ($r.SelectSingleNode('w:t', $nsm)) { $rp = $r.SelectSingleNode('w:rPr', $nsm); if ($rp) { [void]$nr.AppendChild($rp.CloneNode($true)) }; break } }
    $t = New-W $doc 't'; $t.InnerText = $label + $(if ($suff -eq 'space') { ' ' } else { '' })
    $a = $doc.CreateAttribute('xml', 'space', 'http://www.w3.org/XML/1998/namespace'); $a.Value = 'preserve'; [void]$t.Attributes.Append($a)
    [void]$nr.AppendChild($t); if ($suff -ne 'space' -and $suff -ne 'nothing') { [void]$nr.AppendChild((New-W $doc 'tab')) }
    $pp = $p.SelectSingleNode('w:pPr', $nsm)
    if ($pp) { [void]$p.InsertAfter($nr, $pp) } elseif ($p.FirstChild) { [void]$p.InsertBefore($nr, $p.FirstChild) } else { [void]$p.AppendChild($nr) }
}
# a document that had no lists at all: the new numbering part is registered
function Add-NumberingPart($zip) {
    $ct = New-XmlDoc (Read-Entry $zip '[Content_Types].xml')
    if (-not ($ct.DocumentElement.ChildNodes | Where-Object { $_.LocalName -eq 'Override' -and $_.GetAttribute('PartName') -eq '/word/numbering.xml' })) {
        $o = $ct.CreateElement('Override', $ct.DocumentElement.NamespaceURI); [void]$o.SetAttribute('PartName', '/word/numbering.xml'); [void]$o.SetAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml'); [void]$ct.DocumentElement.AppendChild($o)
        Write-Entry $zip '[Content_Types].xml' $ct.OuterXml
    }
    $rl = New-XmlDoc (Read-Entry $zip 'word/_rels/document.xml.rels')
    if (-not ($rl.DocumentElement.ChildNodes | Where-Object { $_.LocalName -eq 'Relationship' -and $_.GetAttribute('Type') -match '/numbering$' })) {
        $ids = @($rl.DocumentElement.ChildNodes | Where-Object { $_.LocalName -eq 'Relationship' } | ForEach-Object { $_.GetAttribute('Id') }); $k = 1; while ($ids -contains ('rId' + $k)) { $k++ }
        $r0 = $rl.CreateElement('Relationship', $rl.DocumentElement.NamespaceURI); [void]$r0.SetAttribute('Id', 'rId' + $k); [void]$r0.SetAttribute('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering'); [void]$r0.SetAttribute('Target', 'numbering.xml'); [void]$rl.DocumentElement.AppendChild($r0)
        Write-Entry $zip 'word/_rels/document.xml.rels' $rl.OuterXml
    }
}
# the styles in use anywhere in the file, and the styles they are based on: their look is never changed
function Get-UsedStyles($zip, $info, [string]$defStyle) {
    $u = @{}; $u[$defStyle] = $true
    foreach ($e in @($zip.Entries | Where-Object { $_.FullName -match '^word/(document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$' } | ForEach-Object { $_.FullName })) { foreach ($m in [regex]::Matches((Read-Entry $zip $e), '<w:pStyle w:val="([^"]+)"')) { $u[$m.Groups[1].Value] = $true } }
    foreach ($id in @($u.Keys)) { $q = $id; $n = 0; while ($q -and $info.ContainsKey($q) -and $n -lt 20) { $u[$q] = $true; $q = [string]$info[$q].basedOn; $n++ } }
    return $u
}
# the font a paragraph style gives, for each kind of letter on its own (a style may set only one of them)
$script:FontParts = @(@('ascii', 'asciiTheme'), @('hAnsi', 'hAnsiTheme'), @('cs', 'cstheme'), @('eastAsia', 'eastAsiaTheme'))
function Get-StyleFonts($info, $snsm, $sty, [string]$sid) {
    $out = @{}; $seen = 0; $list = New-Object System.Collections.Generic.List[object]
    while ($sid -and $info.ContainsKey($sid) -and $seen -lt 20) { $seen++; $x = $info[$sid].node.SelectSingleNode('w:rPr/w:rFonts', $snsm); if ($x) { $list.Add($x) }; $sid = [string]$info[$sid].basedOn }
    $x = $sty.SelectSingleNode('/w:styles/w:docDefaults/w:rPrDefault/w:rPr/w:rFonts', $snsm); if ($x) { $list.Add($x) }
    foreach ($x in $list) { foreach ($pt in $script:FontParts) { if (-not $out.ContainsKey($pt[0])) { $t = WAttr $x $pt[1]; $v = WAttr $x $pt[0]; if ($t) { $out[$pt[0]] = @($pt[1], $t) } elseif ($v) { $out[$pt[0]] = @($pt[0], $v) } } } }
    foreach ($pt in $script:FontParts) { if (-not $out.ContainsKey($pt[0])) { $out[$pt[0]] = @($pt[0], 'Times New Roman') } }
    return $out
}
# a line that moves to another style: each run keeps the font it had
function Set-RunFontsKept($p, $nsm, $info, $snsm, $sty, [string]$from, [string]$to) {
    $a = Get-StyleFonts $info $snsm $sty $from; $b = Get-StyleFonts $info $snsm $sty $to
    $diff = @($script:FontParts | Where-Object { $a[$_[0]][0] -cne $b[$_[0]][0] -or $a[$_[0]][1] -cne $b[$_[0]][1] }); if ($diff.Count -eq 0) { return }
    foreach ($r in $p.SelectNodes('.//w:r', $nsm)) {
        $rPr = $r.SelectSingleNode('w:rPr', $nsm); if (-not $rPr) { $rPr = New-W $p.OwnerDocument 'rPr'; [void]$r.PrependChild($rPr) }
        $cf = $null; $rs = WAttr (SSN $rPr 'w:rStyle' $nsm) 'val'; $cn = 0
        $has = @{}
        while ($rs -and $cn -lt 10) { $cn++; $cs = $sty.SelectSingleNode('/w:styles/w:style[@w:styleId="' + $rs + '"]', $snsm); if (-not $cs) { break }; $cf = $cs.SelectSingleNode('w:rPr/w:rFonts', $snsm); if ($cf) { foreach ($pt in $script:FontParts) { if ((WAttr $cf $pt[0]) -or (WAttr $cf $pt[1])) { $has[$pt[0]] = $true } } }; $rs = WAttr (SSN $cs 'w:basedOn' $snsm) 'val' }
        $rf = $rPr.SelectSingleNode('w:rFonts', $nsm); $new = $false
        foreach ($pt in $diff) {
            if ($has.ContainsKey($pt[0]) -or ($rf -and ((WAttr $rf $pt[0]) -or (WAttr $rf $pt[1])))) { continue }
            if (-not $rf) { $rf = New-W $p.OwnerDocument 'rFonts'; [void]$rPr.AppendChild($rf); $new = $true }
            Set-WAttr $rf $a[$pt[0]][0] $a[$pt[0]][1]
        }
        if ($new) { Sort-Kids $rPr $RPR_ORDER }
    }
}
# what a line is: 1-6 = heading, 0 = title, -1 = normal text. The line keeps its look, only its type changes
function Set-PageHeading($doc, $p, $nsm, $sty, $snsm, $info, [string]$defStyle, $used, [int]$h) {
    $cur = WAttr (SSN $p 'w:pPr/w:pStyle' $nsm) 'val'; if (-not $cur) { $cur = $defStyle }
    if ($h -lt 0) {
        if ($cur -ne $defStyle) { Set-StyleKeepLook $p $nsm $info $snsm $sty $cur $defStyle $defStyle; Set-RunFontsKept $p $nsm $info $snsm $sty $cur $defStyle }
        Remove-ParaDirect $p $nsm @('outlineLvl'); return
    }
    $tgt = if ($h -eq 0) { Use-BuiltinStyle $sty $snsm $info 'Title' 'Title' $cur $used } else { Use-BuiltinStyle $sty $snsm $info ('heading ' + $h) ('Heading' + $h) $cur $used ($h - 1) }
    $used[$tgt] = $true
    if ($cur -ne $tgt) { Set-StyleKeepLook $p $nsm $info $snsm $sty $cur $tgt $defStyle; Set-RunFontsKept $p $nsm $info $snsm $sty $cur $tgt }
    Remove-ParaDirect $p $nsm @('numPr', 'outlineLvl')
    if (Get-StyleChainValue $info $tgt 'numPr') { Set-ParaNumPrDirect $doc $p $nsm '0' '0' }
    $pPr = $p.SelectSingleNode('w:pPr', $nsm)
    if ($h -eq 0) { $ol = Get-StyleChainValue $info $tgt 'outline'; if ($null -ne $ol -and "$ol" -ne '') { $x = New-W $doc 'outlineLvl'; Set-WAttr $x 'val' '9'; [void]$pPr.AppendChild($x) } }   # a title is not a heading
    Sort-Kids $pPr $PPR_ORDER
}
# copies a file also while Word has it open
function Copy-Shared([string]$from, [string]$to) {
    $a = [IO.File]::Open($from, 'Open', 'Read', 'ReadWrite'); try { $b = [IO.File]::Open($to, 'Create', 'Write', 'None'); try { $a.CopyTo($b) } finally { $b.Close() } } finally { $a.Close() }
}
# manual work: the file as it was given, copied so that it can be read while Word has it open
function Get-ManualOutline([string]$src) {
    $td = Join-Path ([IO.Path]::GetTempPath()) ('s4c_man_' + [guid]::NewGuid().ToString('N')); [void][IO.Directory]::CreateDirectory($td); $tf = Join-Path $td ([IO.Path]::GetFileName($src))
    try { Copy-Shared $src $tf; $js = ConvertTo-Json -InputObject (Get-OutlineData $tf) -Depth 6 -Compress; return ($js.Substring(0, $js.Length - 1) + ',"view":' + (Get-PageView $tf) + '}') }
    finally { Remove-Item -LiteralPath $td -Recurse -Force -ErrorAction SilentlyContinue }
}
# manual work, first save: "<name> Remediated.docx" is made from the original now, with the person's changes in it. The original is only read.
function Invoke-ManualEdits([string]$src, [string]$out, [string]$editsPath) {
    $had = ''
    if (Test-Path -LiteralPath $out -PathType Leaf) {
        try { $tst = [IO.File]::Open($out, 'Open', 'ReadWrite', 'None'); $tst.Close() } catch { return [ordered]@{ ok = $false; error = 'The remediated copy is open in Word. Close it there, then save again. Your changes are still on this page.' } }
        $b0 = Join-Path ([IO.Path]::GetDirectoryName($out)) ([IO.Path]::GetFileNameWithoutExtension($out)); $had = $b0 + ' (before level edits).docx'; $n = 2
        while (Test-Path -LiteralPath $had) { $had = $b0 + ' (before level edits ' + $n + ').docx'; $n++ }
        Copy-Item -LiteralPath $out -Destination $had
    }
    $r = $null
    try { Copy-Shared $src $out }
    catch {
        if ($had) { Remove-Item -LiteralPath $had -Force -ErrorAction SilentlyContinue }
        return [ordered]@{ ok = $false; error = ('The copy "' + [IO.Path]::GetFileName($out) + '" could not be saved next to the original. The folder may be read-only, or the copy is open in Word. Your changes are still on this page.') }
    }
    try { $r = Invoke-ApplyEdits $out $editsPath } catch { $r = [ordered]@{ ok = $false; error = $_.Exception.Message } }
    if (-not $r.ok) { try { if ($had) { Copy-Item -LiteralPath $had -Destination $out -Force; Remove-Item -LiteralPath $had -Force } else { Remove-Item -LiteralPath $out -Force -ErrorAction SilentlyContinue } } catch { }; return $r }
    if ($r.backup) { Remove-Item -LiteralPath ([string]$r.backup) -Force -ErrorAction SilentlyContinue }      # the same as the original
    $r.backup = $(if ($had) { $had } else { '*original' })
    try { Add-WorkLog 'Word Fixer' $src $out } catch { }
    return $r
}
function Invoke-PageEdits([string]$path, $spec) {
    $edits = @($spec.edits | Sort-Object { [int]$_.m })
    if ($edits.Count -eq 0) { return [ordered]@{ ok = $false; error = 'No changes were sent.' } }
    if (-not (Get-LookEngine)) { return [ordered]@{ ok = $false; error = ('The changes could not be checked on this PC (' + $script:LookLoadError + '), so nothing was changed.') } }
    $dir = [IO.Path]::GetDirectoryName($path); $base = [IO.Path]::GetFileNameWithoutExtension($path)
    try { $tst = [IO.File]::Open($path, 'Open', 'ReadWrite', 'None'); $tst.Close() } catch { return [ordered]@{ ok = $false; error = 'The file is open in Word. Close it there, then save again. Your changes are still on this page.' } }
    $bk = Join-Path $dir ($base + ' (before level edits).docx'); $bn = 2
    while (Test-Path -LiteralPath $bk) { $bk = Join-Path $dir ($base + ' (before level edits ' + $bn + ').docx'); $bn++ }
    $olBefore = $null; try { $olBefore = Get-OutlineData $path } catch { $olBefore = $null }
    Copy-Item -LiteralPath $path -Destination $bk
    $skipped = New-Object System.Collections.Generic.List[string]; $done = 0
    $newText = New-Object 'System.Collections.Generic.Dictionary[int,string]'; $level = @{}; $typedLab = @{}; $looks = New-Object 'System.Collections.Generic.List[S4CLook.LookEdit]'
    $squash = { param([string]$s) return ($s -replace '[\s\u00a0]+', '') }
    try {
        $zip = [IO.Compression.ZipFile]::Open($path, 'Update')
        try {
            $doc = New-XmlDoc (Read-Entry $zip 'word/document.xml'); $nsm = New-Ns $doc
            $sty = New-XmlDoc (Read-Entry $zip 'word/styles.xml'); $snsm = New-Ns $sty
            $nx = Read-Entry $zip 'word/numbering.xml'; if (-not $nx) { $nx = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="' + $NS_W + '"/>'; Add-NumberingPart $zip }
            $num = New-XmlDoc $nx; $nnsm = New-Ns $num
            $info = Get-StyleInfo $sty $snsm; $defStyle = Get-DefaultParaStyle $sty $snsm
            $paras = Get-MainNodes $doc
            $cx = New-ListContext $doc $nsm $sty $snsm $num $nnsm $info $defStyle $paras
            $isHead = @{}; for ($i = 0; $i -lt $paras.Count; $i++) { $k = (Get-ParaKind $paras[$i] $nsm $info $defStyle).k; if ($k -eq 'head' -or $k -eq 'title') { $isHead[$i] = $true } }
            # lines that become a heading, the title or normal text
            $nidOf = New-Object object[] ($paras.Count + 1)      # the list each line is in, looked up once (a long chapter asked for it hundreds of thousands of times)
            $headW = @{}; $used = $null; $script:LookOf = @{}; $wasHead = @{}; foreach ($k in $isHead.Keys) { $wasHead[$k] = $true }; $shown0 = $null
            foreach ($e in $edits) { if ($null -ne $e.hd -and [int]$e.m -lt $paras.Count) { if ([int]$e.hd -ge 0) { $isHead[[int]$e.m] = $true } else { [void]$isHead.Remove([int]$e.m) } } }
            foreach ($e in $edits) {
                $i = [int]$e.m; $t0 = [string]$e.t0; $lab0 = ($t0.Trim() -replace '\s+', ' '); if ($lab0.Length -gt 40) { $lab0 = $lab0.Substring(0, 37) + '...' }
                if ($i -lt 0 -or $i -ge $paras.Count -or ($isHead.ContainsKey($i) -and [string]$e.lvl -ne '')) { $skipped.Add('"' + $lab0 + '": this line was not found in the file'); continue }
                $p = $paras[$i]; $nidOf[$i] = $null
                if ($t0 -and -not (& $squash (Get-ParaText $p $nsm)).StartsWith((& $squash $t0), [StringComparison]::Ordinal)) { $skipped.Add('"' + $lab0 + '": the file changed since the page was opened, line left as it was'); continue }
                if ($null -ne $e.text) { $newText[$i] = [string]$e.text }
                if ($e.p -or $e.segs -or $e.num) {
                    $le = New-Object S4CLook.LookEdit; $le.Main = $i
                    if ($e.p) { foreach ($pr in $e.p.PSObject.Properties) { $le.P[$pr.Name] = [string]$pr.Value } }
                    if ($e.segs) { $le.Text = [string]$e.now; foreach ($sg in @($e.segs)) { $le.Segs.Add([string]$sg) } }
                    if ($e.num) { $le.Num = [string]$e.num }
                    $looks.Add($le)
                }
                $ni = Get-ParaNumInfo $p $nsm $info $defStyle; $cur = $null
                if ($ni.nid -and $ni.nid -ne '0') { $cur = Get-ListLevelNode $num $nnsm $sty $snsm $ni.nid $ni.il }
                $isList = [bool]$cur; $lv = [string]$e.lvl
                if ($null -ne $e.hd) {
                    if ($null -eq $used) { $used = Get-UsedStyles $zip $info $defStyle }
                    $h = [int]$e.hd; if ($h -gt 6) { $h = 6 }
                    $sf = if ($isList) { SSN $cur.lvl 'w:suff' $nnsm } else { $null }; $wh = $wasHead.ContainsKey($i); $lab1 = [string]$e.label
                    if ($h -ge 0 -or $wh) { Set-PageHeading $doc $p $nsm $sty $snsm $info $defStyle $used $h; $headW[$i] = $h }
                    if ($isList -and $wh) {
                        # a heading with an automatic number or bullet: another heading keeps it; as normal text the number is kept as text
                        if ($h -ge 0) { Set-ParaNumPrDirect $doc $p $nsm ([string]$ni.il) ([string]$ni.nid) }
                        else {
                            Set-ParaNumPrDirect $doc $p $nsm '0' '0'; $lab1 = ''
                            if ($lv -notmatch '^\d$' -and (WAttr (SSN $cur.lvl 'w:numFmt' $nnsm) 'val') -ne 'bullet') { if ($null -eq $shown0) { $shown0 = [S4CLook.Engine]::ShownNumbers($bk) }; if ($shown0.ContainsKey($i)) { $lab1 = ([string]$shown0[$i]).Trim() } }
                            if ($lab1) { Add-TypedNumber $doc $p $nsm $lab1 $(if ($sf) { WAttr $sf 'val' } else { 'tab' }); $typedLab[$i] = $lab1 }
                            if ($lv -notmatch '^\d$') { $level[$i] = -1 } else { $isList = $false; $cur = $null }
                        }
                    }
                    elseif ($isList -and $h -ge 0) { if ($lab1) { Add-TypedNumber $doc $p $nsm $lab1 $(if ($sf) { WAttr $sf 'val' } else { 'tab' }); $typedLab[$i] = $lab1 }; $level[$i] = -1 }
                    if ($h -ge 0) { $done++; continue }
                }
                if ($lv -eq '') { $done++; continue }
                if ($lv -eq 'none' -or $lv -eq 'typed') {
                    if ($isList) { Set-ParaNumPrDirect $doc $p $nsm '0' '0'; if ($lv -eq 'typed' -and [string]$e.label) { $sf = SSN $cur.lvl 'w:suff' $nnsm; Add-TypedNumber $doc $p $nsm ([string]$e.label) $(if ($sf) { WAttr $sf 'val' } else { 'tab' }); $typedLab[$i] = [string]$e.label } }
                    $level[$i] = -1; $done++; continue
                }
                $L = [int]$lv; if ($L -lt 0 -or $L -gt 8) { $skipped.Add('"' + $lab0 + '": level out of range'); continue }
                # the lists it can join: its own, then the ones above it up to the heading (same table cell only)
                $cand = New-Object System.Collections.Generic.List[string]; if ($isList) { $cand.Add([string]$ni.nid) }
                for ($j = $i - 1; $j -ge 0 -and -not $isHead.ContainsKey($j); $j--) { if ($null -eq ($q9 = $nidOf[$j])) { $qi = Get-ParaNumInfo $paras[$j] $nsm $info $defStyle; $q9 = [string]$qi.nid; $nidOf[$j] = $q9 }; if ($q9 -eq '' -or $q9 -eq '0' -or $cand.Contains($q9)) { continue }; if ([object]::ReferenceEquals($paras[$j].ParentNode, $p.ParentNode)) { $cand.Add($q9) } }
                # what it shows: the number style chosen on the page
                $f = [string]$e.f; $shape = $null; $like = $null
                if ($isList) { $shape = Get-LevelShape $cur.lvl $ni.il $nnsm; $like = $cur.lvl }
                if ($f -ceq 'bul') {
                    if (-not $shape -or $shape.fmt -ne 'bullet' -or ([string]$e.like -match '^\d+$' -and [string]$e.pat -and $shape.txt -cne [string]$e.pat)) {
                        $shape = $null; $like = $null; $src = [string]$e.like -match '^\d+$' -and [int]$e.like -lt $paras.Count     # "Copy format" from a list line: the same bullet as that line
                        if ($src) { $q1 = Get-ParaNumInfo $paras[[int]$e.like] $nsm $info $defStyle; if ($q1.nid -and $q1.nid -ne '0') { $g = Get-ListLevelNode $num $nnsm $sty $snsm ([string]$q1.nid) ([int]$q1.il); if ($g) { $s2 = Get-LevelShape $g.lvl ([int]$q1.il) $nnsm; if ($s2 -and $s2.fmt -eq 'bullet' -and $s2.txt -ceq [string]$e.pat) { $shape = $s2; $like = $g.lvl } } } }
                        if (-not $shape -and $src) { foreach ($g in $num.SelectNodes('/w:numbering/w:abstractNum/w:lvl[w:numFmt/@w:val="bullet"]', $nnsm)) { if ((WAttr (SSN $g 'w:lvlText' $nnsm) 'val') -ceq [string]$e.pat) { $shape = Get-LevelShape $g ([int](WAttr $g 'ilvl')) $nnsm; $like = $g; break } } }
                        if (-not $shape) { foreach ($c in $cand) { $g = Get-ListLevelNode $num $nnsm $sty $snsm $c $L; if ($g) { $s2 = Get-LevelShape $g.lvl $L $nnsm; if ($s2 -and $s2.fmt -eq 'bullet' -and (-not [string]$e.pat -or -not [string]$e.mk -or $s2.txt -ceq [string]$e.pat)) { $shape = $s2; $like = $g.lvl; break } } } }
                        if (-not $shape) { $shape = @{ fmt = 'bullet'; txt = $(if ([string]$e.pat) { [string]$e.pat } else { [string][char]0x2022 }) } }
                    }
                } elseif ($f) {
                    $k0 = $f.TrimStart('('); if (-not $script:KindFmt.ContainsKey($k0)) { $skipped.Add('"' + $lab0 + '": number style not known'); continue }
                    $want = @{ fmt = $script:KindFmt[$k0]; txt = [string]$e.pat }
                    if (-not $shape -or $shape.fmt -cne $want.fmt -or $shape.txt -cne $want.txt) { $shape = $want; if ($like -and (WAttr (SSN $like 'w:numFmt' $nnsm) 'val') -eq 'bullet') { $like = $null } }
                }
                if (-not $shape) { $skipped.Add('"' + $lab0 + '": this kind of number cannot be moved to another level'); continue }
                $mkLen = 0
                if ([string]$e.mk -or -not $isList) {
                    if ([string]$e.mk) { $mm = [regex]::Match((Get-ParaText $p $nsm), '^\s*' + [regex]::Escape([string]$e.mk) + '\s*'); if ($mm.Success) { $mkLen = $mm.Length } }
                    if (-not $isList) { Remove-ParaDirect $p $nsm @('outlineLvl') }
                }
                Set-ListLevel $cx $p $L $shape $like $cand $(if ($isList) { [string]$ni.nid } else { '' })
                if ($mkLen -gt 0) { Remove-LeadingChars $p $nsm $mkLen }
                $level[$i] = $L; $done++
            }
            Write-Entry $zip 'word/document.xml' $doc.OuterXml
            Write-Entry $zip 'word/numbering.xml' $num.OuterXml
            if ($headW.Count -gt 0 -or $script:BodyOutline) { Write-Entry $zip 'word/styles.xml' $sty.OuterXml }
        } finally { $zip.Dispose() }
        Repair-ZipFlags $path
        $headL = New-Object 'System.Collections.Generic.Dictionary[int,string]'; foreach ($k in $headW.Keys) { $headL[[int]$k] = [string]$typedLab[$k] }
        if ($headL.Count -gt 0) { [void][S4CLook.Engine]::HeadLook($bk, $path, $headL, $true) }
        $noT = @(); foreach ($i in @($newText.Keys)) { if (-not [S4CLook.Engine]::SetText($path, $i, $newText[$i], [string]$typedLab[$i])) { $noT += ('"' + $newText[$i].Substring(0, [math]::Min(40, $newText[$i].Length)) + '"'); [void]$newText.Remove($i) } }
        if ($noT.Count -gt 0) { $skipped.Add($(if ($noT.Count -eq 1) { 'The words of 1 line stayed' } else { 'The words of ' + $noT.Count + ' lines stayed' }) + ' as they were, because a picture, note mark or page break would be lost: ' + ($noT -join ', ')) }
        # the numbers: every list line keeps the number it had, except the ones the page changed
        $wantN = [S4CLook.Engine]::ShownNumbers($bk); $touched = @{}; foreach ($k in $level.Keys) { $touched[$k] = $true }
        if ($spec.want) { foreach ($pr in $spec.want.PSObject.Properties) { $wantN[[int]$pr.Name] = [string]$pr.Value; $touched[[int]$pr.Name] = $true } }
        [void][S4CLook.Engine]::SetNumbers($path, $wantN)
        # the look: indents, fonts and spacing stay as they were before these edits; only level and number may differ
        $zr = [IO.Compression.ZipFile]::OpenRead($path); try { $d2 = New-XmlDoc (Read-Entry $zr 'word/document.xml'); $n2 = New-Ns $d2 } finally { $zr.Dispose() }
        $pn = Get-MainNodes $d2; $allow = @($touched.Keys | Where-Object { $_ -lt $pn.Count } | ForEach-Object { Get-ParaText $pn[$_] $n2 })
        [S4CLook.Engine]::SameOrder = $true
        try { $lk = [S4CLook.Engine]::Run($bk, $path, [string[]]$allow, 5, $true) } finally { [S4CLook.Engine]::SameOrder = $false }
        if ($lk.Error) { $skipped.Add('The look check stopped (' + $lk.Error + '): compare the file with the original by eye') }
        else { $odd = @($lk.Log | Where-Object { $_.Status -eq 'Still different' -and [string]$_.Kind -notmatch '^(?i)(text|punctuation|list number$)' }); if ($newText.Count -gt 0) { $nwk = @($newText.Keys | ForEach-Object { (Get-ParaText $paras[$_] $nsm) -replace '[^\p{L}\p{Nd}]', '' }); $odd = @($odd | Where-Object { $o2 = $_; $ow = ([string]$o2.Where -replace '<tab>', '') -replace '[^\p{L}\p{Nd}]', ''; -not ([string]$o2.Kind -match '^(?i)spaces' -and $ow -and @($nwk | Where-Object { $_.StartsWith($ow, [StringComparison]::Ordinal) -or $_.EndsWith($ow, [StringComparison]::Ordinal) }).Count -gt 0) }) } foreach ($o1 in @($odd | Select-Object -First 5)) { $skipped.Add('"' + $o1.Where + '" may look slightly different (' + ([string]$o1.Kind).ToLowerInvariant() + ')') }; if ($odd.Count -gt 5) { $skipped.Add('and ' + ($odd.Count - 5) + ' more') } }
        $bad = [S4CLook.Engine]::SetNumbers($path, $wantN)
        # the paragraph and format changes made on the page: written last, on the line itself, and no other line may change
        if ($looks.Count -gt 0) {
            $was = [S4CLook.Engine]::LookKeys($path)
            [void][S4CLook.Engine]::SetLooks($path, $looks)
            $bad = [S4CLook.Engine]::SetNumbers($path, $wantN)
            $now = [S4CLook.Engine]::LookKeys($path); $mine = @{}; foreach ($le in $looks) { $mine[$le.Main] = $true }
            if ($was.Length -ne $now.Length) { throw 'The check found a different number of lines, so nothing was changed.' }
            for ($i = 0; $i -lt $was.Length; $i++) { if (-not $mine.ContainsKey($i) -and $was[$i] -cne $now[$i]) { throw ('The check found that line ' + ($i + 1) + ' would change too, so nothing was changed.') } }
            $wrong = @([S4CLook.Engine]::LooksWrong($path, $looks)); $wn = 0
            foreach ($x in $wrong) { $a = ([string]$x).Split('|'); $wn++; if ($wn -le 5) { $lt = @($looks | Where-Object { $_.Main -eq [int]$a[0] })[0].Text; if ($lt.Length -gt 40) { $lt = $lt.Substring(0, 37) + '...' }; $skipped.Add($(if ($lt) { '"' + $lt + '"' } else { 'Line ' + ([int]$a[0] + 1) }) + ': the ' + $a[1] + ' could not be set exactly') } }
            if ($wn -gt 5) { $skipped.Add('and ' + ($wn - 5) + ' more') }
        }
        # lines that became a heading, the title or normal text must look as before (lines with new words or a new format are not compared)
        if ($headL.Count -gt 0) {
            foreach ($k in @($newText.Keys) + @($looks | ForEach-Object { $_.Main })) { [void]$headL.Remove([int]$k) }
            $hn = 0; foreach ($x in @([S4CLook.Engine]::HeadLook($bk, $path, $headL, $false))) { $a = ([string]$x).Split('|'); $hn++; if ($hn -le 5) { $lt = (Get-ParaText $paras[[int]$a[0]] $nsm).Trim(); if ($lt.Length -gt 40) { $lt = $lt.Substring(0, 37) + '...' }; $skipped.Add('"' + $lt + '" may look slightly different (' + $a[1] + ')') } }
            if ($hn -gt 5) { $skipped.Add('and ' + ($hn - 5) + ' more') }
        }
        # check the saved file: words, levels, numbers
        $w = [S4CLook.Engine]::WordsKept($bk, $path, $newText)
        if ($w -ge 0) { throw ('The text check found a difference at line ' + ($w + 1) + ', so nothing was changed.') }
        $shown = [S4CLook.Engine]::ShownNumbers($path)
        $zr = [IO.Compression.ZipFile]::OpenRead($path); try { $d3 = New-XmlDoc (Read-Entry $zr 'word/document.xml'); $n3 = New-Ns $d3; $s3 = New-XmlDoc (Read-Entry $zr 'word/styles.xml'); $m3 = New-Ns $s3 } finally { $zr.Dispose() }
        $i3 = Get-StyleInfo $s3 $m3; $f3 = Get-DefaultParaStyle $s3 $m3; $p3 = Get-MainNodes $d3; $offL = 0
        foreach ($k in $level.Keys) { $kd = Get-ParaKind $p3[$k] $n3 $i3 $f3; $have = if ($kd.k -eq 'list') { [int]$kd.n - 1 } else { -1 }; if ($have -ne [int]$level[$k]) { $offL++ } }
        foreach ($k in $headW.Keys) { $kd = Get-ParaKind $p3[$k] $n3 $i3 $f3; $h = [int]$headW[$k]; $okH = if ($h -gt 0) { $kd.k -eq 'head' -and [int]$kd.n -eq $h } elseif ($h -eq 0) { $kd.k -eq 'title' } else { $kd.k -ne 'head' -and $kd.k -ne 'title' }; if (-not $okH) { throw ('Line ' + ($k + 1) + ' did not become the heading chosen on the page, so nothing was changed.') } }
        # another bullet chosen on the page must be in the file
        $nxb = $null; foreach ($e in $edits) { if ([string]$e.f -cne 'bul' -or [string]$e.like -notmatch '^\d+$' -or -not [string]$e.pat -or -not $level.ContainsKey([int]$e.m) -or $level[[int]$e.m] -lt 0) { continue }
            if (-not $nxb) { $zr = [IO.Compression.ZipFile]::OpenRead($path); try { $nxb = New-XmlDoc (Read-Entry $zr 'word/numbering.xml') } finally { $zr.Dispose() }; $nnb = New-Ns $nxb }
            $qb = Get-ParaNumInfo $p3[[int]$e.m] $n3 $i3 $f3; $gb = $null; if ($qb.nid -and $qb.nid -ne '0') { $gb = Get-ListLevelNode $nxb $nnb $s3 $m3 ([string]$qb.nid) ([int]$qb.il) }
            if (-not $gb -or (WAttr (SSN $gb.lvl 'w:lvlText' $nnb) 'val') -cne [string]$e.pat) { $skipped.Add('Line ' + ([int]$e.m + 1) + ' did not get the bullet chosen on the page') } }
        if ($offL -gt 0) { throw ('' + $offL + ' line(s) did not get the level chosen on the page, so nothing was changed.') }
        $offN = 0; foreach ($k in $wantN.Keys) { if ($shown.ContainsKey($k) -and (& $squash $shown[$k]) -cne (& $squash $wantN[$k]) -and $wantN[$k] -match '[A-Za-z0-9]') { $offN++; if ($offN -le 3) { $skipped.Add('Line ' + ($k + 1) + ' shows "' + $shown[$k] + '" and not "' + $wantN[$k] + '"') } } }
        # an exception set for this file only ("Numbers and levels") is not something to learn from
        $learnedN = 0; $own = @{}; foreach ($e in $edits) { if ($e.nolearn) { $own[[int]$e.m] = $true } }
        if ($olBefore -and @($edits | Where-Object { [string]$_.lvl -ne '' -and -not $_.nolearn }).Count -gt 0) {
            if ($own.Count -gt 0) { $olBefore.lines = @($olBefore.lines | Where-Object { -not $own.ContainsKey([int]$_.m) }) }
            try { $learnedN = Add-LearnedFromEdits $olBefore @($edits | Where-Object { -not $_.nolearn }) (Get-WfFormat $path) } catch { $learnedN = 0 }
        }
        return [ordered]@{ ok = $true; changed = $done; skipped = @($skipped.ToArray()); backup = $bk; learned = $learnedN; text = ('Checked after saving: the words' + $(if ($headW.Count -gt 0) { ', headings' } else { '' }) + ', levels' + $(if ($offN -gt 0) { '' } else { ', numbers' }) + $(if ($looks.Count -gt 0) { ', indents and format' } else { '' }) + ' in the file are the ones shown on the page.' + $(if ($offN -gt 0) { ' ' + $offN + ' number(s) are not.' } else { '' })) }
    } catch {
        try { Copy-Item -LiteralPath $bk -Destination $path -Force; Remove-Item -LiteralPath $bk -Force -ErrorAction SilentlyContinue } catch { }
        return [ordered]@{ ok = $false; error = ($_.Exception.Message + ' The file is as it was.') }
    }
}
# ----------------------------------------------------------------- the file itself on the "Edit document" page (version 7.3): Info title, header rows, alt text, and the memory
# the title in File > Info ('' when there is none)
function Get-InfoTitle($zip) {
    $x = Read-Entry $zip 'docProps/core.xml'; if (-not $x) { return '' }
    $n = (New-XmlDoc $x).SelectSingleNode("//*[local-name()='title']"); if ($n) { return $n.InnerText } else { return '' }
}
# the pictures and charts of the document, in reading order: the line they stand in, and the element that holds the alt text
function Get-DocPictures($doc, $paras) {
    $ix = New-Object 'System.Collections.Generic.Dictionary[System.Xml.XmlNode,int]'; for ($i = 0; $i -lt $paras.Count; $i++) { $ix[$paras[$i]] = $i }
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($e in $doc.SelectNodes("//*[local-name()='docPr' or local-name()='imagedata']")) {
        $m = -1; $skip = $false; $sh = $null
        for ($x = $e.ParentNode; $x -ne $null; $x = $x.ParentNode) { $ln = $x.LocalName; if ($ln -eq 'Fallback' -or $ln -eq 'del' -or $ln -eq 'moveFrom' -or $ln -eq 'object') { $skip = $true; break }; if (-not $sh -and $ln -eq 'shape') { $sh = $x }; if ($x.NodeType -eq 'Element' -and $ix.ContainsKey($x)) { $m = $ix[$x] } }
        if ($skip -or $m -lt 0) { continue }
        $rid = ''; $w = 0; $kind = 'picture'; $el = $e; $alt = ''; $dec = $false
        if ($e.LocalName -eq 'docPr') {
            $box = $e.ParentNode; $bl = $box.SelectSingleNode(".//*[local-name()='blip']"); $gd = $box.SelectSingleNode(".//*[local-name()='graphicData']"); $uri = if ($gd) { [string]$gd.GetAttribute('uri') } else { '' }
            if ($uri -match '/chart') { $kind = 'chart' } elseif ($uri -match '/diagram') { $kind = 'diagram' } elseif (-not $bl) { continue }     # a plain shape or text box is not a picture
            if ($bl -and $kind -eq 'picture') { $rid = [string]$bl.GetAttribute('embed', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships') }
            $ex = $box.SelectSingleNode("*[local-name()='extent']"); if ($ex) { $w = [int]([double]$ex.GetAttribute('cx') / 9525) }
            $alt = [string]$e.GetAttribute('descr'); $dn = $e.SelectSingleNode(".//*[local-name()='decorative']"); $dec = [bool]($dn -and @('1', 'true') -contains [string]$dn.GetAttribute('val'))
        } else {
            if (-not $sh) { continue }
            $el = $sh; $rid = [string]$e.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'); $alt = [string]$sh.GetAttribute('alt')
            $mw = [regex]::Match([string]$sh.GetAttribute('style'), '(?:^|;)\s*width:\s*([\d.]+)(pt|in)'); if ($mw.Success) { $w = [int]([double]::Parse($mw.Groups[1].Value, [Globalization.CultureInfo]::InvariantCulture) * $(if ($mw.Groups[2].Value -eq 'in') { 96 } else { 96 / 72 })) }
        }
        $out.Add(@{ m = $m; el = $el; rid = $rid; w = $w; kind = $kind; alt = $alt; dec = $dec; old = ($e.LocalName -ne 'docPr') })
    }
    return , $out
}
# (on its own, so that a PC without Windows drawing still shows the usual picture formats)
function ConvertTo-SmallPicture($ms) {
    $img = $null; $bmp = $null; $gr = $null
    try {
        $ms.Position = 0; $img = [Drawing.Image]::FromStream($ms); $k = [math]::Min(1.0, 900.0 / [math]::Max(1, [math]::Max($img.Width, $img.Height)))
        $bmp = New-Object Drawing.Bitmap ([int][math]::Max(1, $img.Width * $k)), ([int][math]::Max(1, $img.Height * $k)); $gr = [Drawing.Graphics]::FromImage($bmp); $gr.Clear([Drawing.Color]::White); $gr.InterpolationMode = 'HighQualityBicubic'; $gr.DrawImage($img, 0, 0, $bmp.Width, $bmp.Height)
        $o = New-Object IO.MemoryStream; $bmp.Save($o, [Drawing.Imaging.ImageFormat]::Jpeg); return ('data:image/jpeg;base64,' + [Convert]::ToBase64String($o.ToArray()))
    } finally { if ($gr) { $gr.Dispose() }; if ($bmp) { $bmp.Dispose() }; if ($img) { $img.Dispose() } }
}
# a small copy of a picture for the page ('' when this PC cannot show the format)
function Get-PictureData($zip, [string]$part) {
    $e = $zip.GetEntry($part); if (-not $e -or $e.Length -gt 60MB) { return '' }
    $st = $e.Open(); $ms = New-Object IO.MemoryStream; try { $st.CopyTo($ms) } finally { $st.Dispose() }
    $ext = [IO.Path]::GetExtension($part).ToLowerInvariant(); $web = @{ '.png' = 'png'; '.jpg' = 'jpeg'; '.jpeg' = 'jpeg'; '.gif' = 'gif' }
    if ($web.ContainsKey($ext) -and $ms.Length -le 200KB) { return ('data:image/' + $web[$ext] + ';base64,' + [Convert]::ToBase64String($ms.ToArray())) }
    try { Add-Type -AssemblyName System.Drawing -ErrorAction Stop; return (ConvertTo-SmallPicture $ms) }
    catch { if ($web.ContainsKey($ext) -and $ms.Length -le 4MB) { return ('data:image/' + $web[$ext] + ';base64,' + [Convert]::ToBase64String($ms.ToArray())) }; return '' }
}
# what the page needs to know about the file: "fx":1,"title":...,"im":[...],"mem":[...]
function Get-PageFile([string]$path) {
    $j = { param($s) return (ConvertTo-Json -InputObject ([string]$s) -Compress) }
    $sb = New-Object Text.StringBuilder; $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        [void]$sb.Append('"fx":1,"title":' + (& $j (Get-InfoTitle $zip)) + ',"im":['); $doc = New-XmlDoc (Read-Entry $zip 'word/document.xml'); $rel = @{}
        $rx = Read-Entry $zip 'word/_rels/document.xml.rels'; if ($rx) { foreach ($r in (New-XmlDoc $rx).DocumentElement.ChildNodes) { if ($r.LocalName -eq 'Relationship' -and $r.GetAttribute('TargetMode') -ne 'External') { $t = [string]$r.GetAttribute('Target'); $rel[[string]$r.GetAttribute('Id')] = $(if ($t.StartsWith('/')) { $t.Substring(1) } else { 'word/' + $t }) } } }
        $n = 0; $sum = 0; $seen = @{}
        foreach ($p in (Get-DocPictures $doc (Get-MainNodes $doc))) {
            $src = ''; if ($p.rid -and $rel.ContainsKey($p.rid) -and $sum -lt 24MB) { $pt = $rel[$p.rid]; if (-not $seen.ContainsKey($pt)) { try { $seen[$pt] = Get-PictureData $zip $pt } catch { $seen[$pt] = '' } }; $src = $seen[$pt]; $sum += $src.Length }
            if ($n -gt 0) { [void]$sb.Append(',') }; $n++
            [void]$sb.Append('{"m":' + $p.m + ',"w":' + $p.w + ',"kind":"' + $p.kind + '","old":' + $(if ($p.old) { '1' } else { '0' }) + ',"dec":' + $(if ($p.dec) { '1' } else { '0' }) + ',"alt":' + (& $j $p.alt) + ',"src":"' + $src + '"}')
        }
        [void]$sb.Append('],"mem":['); $n = 0; $me = Get-ChapterName $path
        foreach ($f in (Get-MemoryFiles)) { if ($f.BaseName -eq $me) { continue }; try { $t = [IO.File]::ReadAllText($f.FullName, [Text.Encoding]::UTF8).Trim() } catch { continue }; if (-not $t.StartsWith('{"v":1,') -or -not $t.EndsWith('}')) { continue }; if ($n -gt 0) { [void]$sb.Append(',') }; $n++; [void]$sb.Append($t) }
        [void]$sb.Append('],')
    } finally { $zip.Dispose() }
    return $sb.ToString()
}
# the tables that stand in the document itself, in the order the page counts them
function Get-KidsOf($e, [string]$name, $to) {
    foreach ($c in $e.ChildNodes) { if ($c.NodeType -ne 'Element') { continue }; if ($c.LocalName -eq $name) { $to.Add($c) } elseif (@('sdt', 'sdtContent', 'customXml', 'ins', 'moveTo') -contains $c.LocalName) { Get-KidsOf $c $name $to } }
}
# writes the title, the header rows and the alt text chosen on the page. Nothing else in the file is touched. Gives back the number of changes
function Set-PageFile([string]$path, $d, $skipped) {
    $n = 0; $zip = [IO.Compression.ZipFile]::Open($path, 'Update')
    try {
        if ($null -ne $d.title) {
            $cx = Read-Entry $zip 'docProps/core.xml'
            if (-not $cx) {
                $cx = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"/>'
                $ct = New-XmlDoc (Read-Entry $zip '[Content_Types].xml'); $o = $ct.CreateElement('Override', $ct.DocumentElement.NamespaceURI); [void]$o.SetAttribute('PartName', '/docProps/core.xml'); [void]$o.SetAttribute('ContentType', 'application/vnd.openxmlformats-package.core-properties+xml'); [void]$ct.DocumentElement.AppendChild($o); Write-Entry $zip '[Content_Types].xml' $ct.OuterXml
                $rl = New-XmlDoc (Read-Entry $zip '_rels/.rels'); $r0 = $rl.CreateElement('Relationship', $rl.DocumentElement.NamespaceURI); [void]$r0.SetAttribute('Id', 'rIdS4CTitle'); [void]$r0.SetAttribute('Type', 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties'); [void]$r0.SetAttribute('Target', 'docProps/core.xml'); [void]$rl.DocumentElement.AppendChild($r0); Write-Entry $zip '_rels/.rels' $rl.OuterXml
            }
            $core = New-XmlDoc $cx; $t = $core.SelectSingleNode("//*[local-name()='title']")
            if (-not $t) { $t = $core.CreateElement('dc', 'title', 'http://purl.org/dc/elements/1.1/'); [void]$core.DocumentElement.PrependChild($t) }
            $t.InnerText = [string]$d.title; Write-Entry $zip 'docProps/core.xml' $core.OuterXml; $n++
        }
        $tw = @($d.tb | Where-Object { $_ }); $iw = @($d.im | Where-Object { $_ })
        if ($tw.Count -gt 0 -or $iw.Count -gt 0) {
            $doc = New-XmlDoc (Read-Entry $zip 'word/document.xml'); $nsm = New-Ns $doc
            if ($tw.Count -gt 0) {
                $tl = New-Object System.Collections.Generic.List[object]; Get-KidsOf ($doc.SelectSingleNode('/w:document/w:body', $nsm)) 'tbl' $tl
                foreach ($x in $tw) {
                    $a = [int]$x.t; $trs = New-Object System.Collections.Generic.List[object]; if ($a -ge 0 -and $a -lt $tl.Count) { Get-KidsOf $tl[$a] 'tr' $trs }
                    if ($trs.Count -eq 0) { $skipped.Add('Table ' + ($a + 1) + ' was not found in the file'); continue }
                    $tr = $trs[0]; $pr = $tr.SelectSingleNode('w:trPr', $nsm)
                    if (-not $pr) { $pr = New-W $doc 'trPr'; $ex = $tr.SelectSingleNode('w:tblPrEx', $nsm); if ($ex) { [void]$tr.InsertAfter($pr, $ex) } else { [void]$tr.PrependChild($pr) } }
                    foreach ($h in @($pr.SelectNodes('w:tblHeader', $nsm))) { [void]$pr.RemoveChild($h) }
                    if ([int]$x.hd -eq 1) { $h = New-W $doc 'tblHeader'; $bf = $pr.SelectSingleNode('w:ins | w:del | w:trPrChange', $nsm); if ($bf) { [void]$pr.InsertBefore($h, $bf) } else { [void]$pr.AppendChild($h) } }
                    $n++
                }
            }
            if ($iw.Count -gt 0) {
                $pl = Get-DocPictures $doc (Get-MainNodes $doc)
                foreach ($x in $iw) {
                    $k = [int]$x.n; if ($k -lt 0 -or $k -ge $pl.Count -or $pl[$k].alt -cne [string]$x.t0) { $skipped.Add('Picture ' + ($k + 1) + ' changed since the page was opened, its alt text was left as it was'); continue }
                    $p = $pl[$k]; $e = $p.el; $dec = [int]$x.dec -eq 1
                    if ($p.old) { [void]$e.SetAttribute('alt', [string]$x.alt) }
                    else {
                        $NA = 'http://schemas.openxmlformats.org/drawingml/2006/main'; $ND = 'http://schemas.microsoft.com/office/drawing/2017/decorative'
                        foreach ($q in @($e.SelectNodes(".//*[local-name()='decorative']"))) { $xt = $q.ParentNode; $xl = $xt.ParentNode; [void]$xl.RemoveChild($xt); if (-not $xl.SelectSingleNode("*[local-name()='ext']")) { [void]$xl.ParentNode.RemoveChild($xl) } }
                        if ($dec) {
                            [void]$e.SetAttribute('descr', ''); $xl = $e.SelectSingleNode("*[local-name()='extLst']"); if (-not $xl) { $xl = $doc.CreateElement('a', 'extLst', $NA); [void]$e.AppendChild($xl) }
                            $xt = $doc.CreateElement('a', 'ext', $NA); [void]$xt.SetAttribute('uri', '{C183D7F6-B498-43B3-948B-1728B52AA6E4}'); $q = $doc.CreateElement('adec', 'decorative', $ND); [void]$q.SetAttribute('val', '1'); [void]$xt.AppendChild($q); [void]$xl.AppendChild($xt)
                        } else { [void]$e.SetAttribute('descr', [string]$x.alt) }
                    }
                    $n++
                }
            }
            Write-Entry $zip 'word/document.xml' $doc.OuterXml
        }
    } finally { $zip.Dispose() }
    Repair-ZipFlags $path
    # read it back
    $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        if ($null -ne $d.title -and (Get-InfoTitle $zip) -cne [string]$d.title) { throw 'The Info title could not be written.' }
        if ($iw.Count -gt 0) { $d2 = New-XmlDoc (Read-Entry $zip 'word/document.xml'); $pl = Get-DocPictures $d2 (Get-MainNodes $d2); foreach ($x in $iw) { $k = [int]$x.n; if ($k -lt $pl.Count -and [int]$x.dec -ne 1 -and $pl[$k].alt -cne [string]$x.alt -and $pl[$k].alt -cne [string]$x.t0) { throw 'The alt text could not be written.' } } }
    } finally { $zip.Dispose() }
    return $n
}
# ---- the memory: one small file for every finished chapter, on this PC only (never sent anywhere)
function Get-MemoryDir { if ($env:S4C_MEMORY) { return [string]$env:S4C_MEMORY }; $b = [Environment]::GetFolderPath('LocalApplicationData'); if (-not $b) { $b = [IO.Path]::GetTempPath() }; return (Join-Path (Join-Path $b 'S4C Tools') 'Memory') }
function Get-MemoryFiles { $d = Get-MemoryDir; if (-not (Test-Path -LiteralPath $d)) { return @() }; return @(Get-ChildItem -LiteralPath $d -Filter '*.json' -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 60) }
function Get-ChapterName([string]$path) { return ([IO.Path]::GetFileNameWithoutExtension($path) -replace '(?i) (Remediated|Fixed)( \(\d+\))?$', '') }
# learn from a finished chapter, or forget. null = this is not a call for the memory
function Invoke-Memory($mem, [string]$path) {
    $d = Get-MemoryDir; $nm = Get-ChapterName $path; $file = Join-Path $d ($nm + '.json'); $pairs = Join-Path (Split-Path -Parent $d) 'Training pairs'; $pd = Join-Path $pairs $nm; $pair = $false
    if ($mem.forget) {
        if ([string]$mem.forget -eq 'all') { foreach ($f in @(Get-ChildItem -LiteralPath $d -Filter '*.json' -File -ErrorAction SilentlyContinue)) { Remove-Item -LiteralPath $f.FullName -Force -ErrorAction SilentlyContinue } }
        else { foreach ($f in @($file, (Join-Path $pd ($nm + '.docx')), (Join-Path $pd ($nm + ' Remediated.docx')))) { if (Test-Path -LiteralPath $f) { Remove-Item -LiteralPath $f -Force -ErrorAction SilentlyContinue } } }
    }
    elseif ($mem.learn) {
        $t = [string]$mem.learn; if (-not $t.StartsWith('{"v":1,')) { throw 'The page sent something the memory cannot read.' }
        [void][IO.Directory]::CreateDirectory($d); $tmp = $file + '.tmp'; [IO.File]::WriteAllText($tmp, $t, (New-Object Text.UTF8Encoding($false))); Copy-Item -LiteralPath $tmp -Destination $file -Force; Remove-Item -LiteralPath $tmp -Force
        $o = Get-OriginalOf $path
        if ($o) { try { [void][IO.Directory]::CreateDirectory($pd); Copy-Shared $o (Join-Path $pd ($nm + '.docx')); Copy-Shared $path (Join-Path $pd ($nm + ' Remediated.docx')); $pair = $true } catch { } }
    }
    return [ordered]@{ mem = @(Get-MemoryFiles).Count; pair = $pair; pairs = $pairs; ok = $true }
}
# everything the page saves: the lines first, then the file itself, then (when the chapter is finished) the memory
function Invoke-PageSave([string]$path, $spec) {
    $has = $false; if ($spec.doc) { $has = ($null -ne $spec.doc.title) -or @($spec.doc.tb | Where-Object { $_ }).Count -gt 0 -or @($spec.doc.im | Where-Object { $_ }).Count -gt 0 }
    $r = $null; $ln = @($spec.edits | Where-Object { $_ }).Count
    if ($ln -gt 0) { $r = Invoke-PageEdits $path $spec; if (-not $r.ok) { return $r } }
    if ($has) {
        $sk = New-Object System.Collections.Generic.List[string]; $bk = ''
        if (-not $r) {
            try { $tst = [IO.File]::Open($path, 'Open', 'ReadWrite', 'None'); $tst.Close() } catch { return [ordered]@{ ok = $false; error = 'The file is open in Word. Close it there, then save again. Your changes are still on this page.' } }
            $b0 = Join-Path ([IO.Path]::GetDirectoryName($path)) ([IO.Path]::GetFileNameWithoutExtension($path)); $bk = $b0 + ' (before level edits).docx'; $bn = 2; while (Test-Path -LiteralPath $bk) { $bk = $b0 + ' (before level edits ' + $bn + ').docx'; $bn++ }
            Copy-Item -LiteralPath $path -Destination $bk
        } else { $bk = [string]$r.backup }
        try { $n = Set-PageFile $path $spec.doc $sk }
        catch { $m = $_.Exception.Message; try { Copy-Item -LiteralPath $bk -Destination $path -Force; Remove-Item -LiteralPath $bk -Force -ErrorAction SilentlyContinue } catch { }; return [ordered]@{ ok = $false; error = ($m + ' The file is as it was.') } }
        if ($r) { $r.skipped = @($r.skipped) + @($sk.ToArray()); $r.files = $n; $r.text = [string]$r.text }
        else { $r = [ordered]@{ ok = $true; changed = 0; skipped = @($sk.ToArray()); backup = $bk; learned = 0; text = ''; files = $n } }
    }
    if (-not $r) { return [ordered]@{ ok = $false; error = 'No changes were sent.' } }
    if ($spec.mem) { try { $mm = Invoke-Memory $spec.mem $path; $r.mem = $mm.mem; $r.pair = $mm.pair; $r.pairs = $mm.pairs } catch { $r.memError = $_.Exception.Message } }
    return $r
}
# a call that is only for the memory never touches the document
function Get-MemoryCall([string]$editsPath, [string]$path) {
    $e = @(((Get-Content -LiteralPath $editsPath -Raw -Encoding UTF8) | ConvertFrom-Json).edits)[0]; if (-not $e -or -not $e.memonly) { return $null }
    return (Invoke-Memory ([string]$e.json | ConvertFrom-Json) $path)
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
        public XmlElement P; public int Main = -1; public List<XmlElement> TabS;
        public string Style; public string NumId; public int Ilvl; public bool NumFromStyle;
        public Dictionary<string, string> PP; public Dictionary<string, string> PPInherited; public SortedDictionary<int, string> TabsInherited;
        public string Label = ""; public bool Unsure; public string LabelSig = ""; public char Suff = '\0'; public Dictionary<string, string> LabelR;
        public List<VChar> Chars = new List<VChar>();
        public string Text = "";      // text only (no label)
        public string Vis = "";       // label + suffix + text
        public string MarkSig = ""; public Dictionary<string, string> MarkR;
        public bool HasSect; public string SectXml = "";
    }

    class DeferException : Exception { }
    public static partial class Engine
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
            foreach (var t in TableParts(pk, pi)) ApplyPPr(d, tabs, Kid(t, "pPr"), raw);
            var chain = pk.StyleChain(pi.Style);
            XmlElement lvl = pi.NumId != null ? pk.Lvl(pi.NumId, pi.Ilvl) : null;
            int at = -1; if (lvl != null && pi.NumFromStyle) { at = 0; for (int i = 0; i < chain.Count; i++) if (Kid(Kid(chain[i], "pPr"), "numPr") != null) at = i; }
            for (int i = 0; i < chain.Count; i++) { if (i == at) ApplyPPr(d, tabs, Kid(lvl, "pPr"), raw); ApplyPPr(d, tabs, Kid(chain[i], "pPr"), raw); }
            if (at == 0 && chain.Count == 0) ApplyPPr(d, tabs, Kid(lvl, "pPr"), raw);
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
                else if (n == "u") d["u"] = (A(c, "val") ?? "none") + ((A(c, "val") ?? "none") == "none" ? "" : "|" + (A(c, "color") ?? "") + "|" + (A(c, "themeColor") ?? ""));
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
        static Dictionary<string, string> ResolveR(Pkg pk, PInfo pi, XmlElement rPr, XmlElement extraAbsolute)
        {
            var d = new Dictionary<string, string>();
            ApplyRPr(d, pk.RPrDef, null, false);
            var ptog = new Dictionary<string, string>(); var ctog = new Dictionary<string, string>();
            var ttog = new Dictionary<string, string>(); foreach (var t in TableParts(pk, pi)) ApplyRPr(d, Kid(t, "rPr"), ttog, true);
            foreach (var s in pk.StyleChain(pi.Style)) ApplyRPr(d, Kid(s, "rPr"), ptog, true);
            var rs = Kid(rPr, "rStyle"); var cid = rs != null ? A(rs, "val") : null;
            if (cid != null) foreach (var s in pk.StyleChain(cid)) ApplyRPr(d, Kid(s, "rPr"), ctog, true);
            foreach (var t in Toggles)
            {
                string a, b, c; bool ha = ptog.TryGetValue(t, out a), hb = ctog.TryGetValue(t, out b), hc = ttog.TryGetValue(t, out c);
                if (ha || hb || hc) d[t] = ((ha && a == "1") ^ (hb && b == "1") ^ (hc && c == "1")) ? "1" : "0";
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
        class NumState { public Dictionary<string, int[]> Cnt = new Dictionary<string, int[]>(); public HashSet<string> Seen = new HashSet<string>(); public Dictionary<string, bool[]> Imp = new Dictionary<string, bool[]>(); public Dictionary<string, bool[]> Soft = new Dictionary<string, bool[]>(); }
        static void Labels(Pkg pk, List<PInfo> paras)
        {
            var st = new NumState();
            foreach (var pi in paras)
            {
                if (pi.NumId == null) continue;
                var ab = pk.AbsOf(pi.NumId); if (ab == null) { pi.NumId = null; continue; }
                var key = A(ab, "abstractNumId") ?? "";
                int[] c; if (!st.Cnt.TryGetValue(key, out c)) { c = new int[9]; for (int i = 0; i < 9; i++) c[i] = int.MinValue; st.Cnt[key] = c; st.Imp[key] = new bool[9]; st.Soft[key] = new bool[9]; }
                var imp = st.Imp[key]; var soft = st.Soft[key];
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
                        if (so != null && ol >= 0 && ol < 9) { c[ol] = Int(A(so, "val") ?? "1") - 1; soft[ol] = false; for (int j = ol + 1; j < 9; j++) { if (c[j] != int.MinValue) soft[j] = true; c[j] = int.MinValue; } for (int j = ol; j < 9; j++) imp[j] = false; }
                    }
                }
                int L = pi.Ilvl;
                var lv = lvls[L];
                int start = 1; var se = Kid(lv, "start"); if (se != null) start = Int(A(se, "val") ?? "1");
                // Word uses the start number of the list itself (startOverride) every time the level starts again, not only the first time
                bool again = false; foreach (var o in Kids(pk.Nums[pi.NumId])) if (o.LocalName == "lvlOverride" && A(o, "ilvl") == L.ToString() && Kid(o, "startOverride") != null) { int s2 = Int(A(Kid(o, "startOverride"), "val") ?? "1"); again = s2 != start && c[L] == int.MinValue; start = s2; }
                pi.Unsure = again || c[L] == int.MinValue && (imp[L] || soft[L]);   // soft: only the start of a higher level restarted it
                for (int j = L; j < 9; j++) soft[j] = false;
                for (int j = 0; j < 9; j++) { if (j < L) { if (c[j] == int.MinValue) imp[j] = true; } else imp[j] = false; }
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
                pi.LabelR = ResolveR(pk, pi, Kid(Kid(pi.P, "pPr"), "rPr"), Kid(lv, "rPr"));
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
                pi.MarkR = ResolveR(pk, pi, mark, null); pi.MarkSig = Sig(pi.MarkR);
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
            Func<char, string> S1 = ch => { if (look == null) look = ResolveR(pk, pi, Kid(r, "rPr"), null); int sc = Script(ch); string v; if (!sigs.TryGetValue(sc, out v)) { v = Sig(look, ch); sigs[sc] = v; } return v; };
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
        public static bool SameOrder;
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
                        var pairs = SameOrder && ol.Count == rl.Count ? Enumerable.Range(0, ol.Count).Select(i => new[] { i, i }).ToList() : Pair(ol, rl);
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
                        var od = ResolveR(O, o, Kid(o.Chars[os + firstI].Run, "rPr"), null);
                        var rd = ResolveR(R, r, Kid(r.Chars[rs + firstI].Run, "rPr"), null);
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
                    if (lead.Success && lead.Length > 0) { int ws0 = 0; while (ws0 < o.Text.Length - 1 && (o.Text[ws0] == ' ' || o.Text[ws0] == '\t')) ws0++; src = Kid(o.Chars[Math.Min(ws0, o.Chars.Count - 1)].Run, "rPr"); wantR = ResolveR(O, o, src, null); }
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
                bool oPlain = o.NumId == null || o.Label.Length == 0;
                string ot = (r.NumId != null && oPlain) ? o.Text.TrimStart(' ', '\t') : o.Text;
                if (r.NumId != null && oPlain && r.Label.Length > 0 && ot.StartsWith(r.Label) && ot.Substring(r.Label.Length) .TrimStart(' ', '\t') == r.Text.TrimStart(' ', '\t'))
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
            if (oNum == null && !labelAllowed && r.NumId != null) { var lead = LeadNumber(o.Text.TrimStart(' ', '\t')); if (lead != null) { oNum = lead; ov = ov.TrimStart(' ', '\t'); } }      // a tab typed in front of the number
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
                if (o.NumId == null || o.Label.Length == 0) { int at = o.Text.StartsWith(r.Label) ? r.Label.Length : (LeadNumber(o.Text) ?? r.Label).Length; if (at < o.Chars.Count) srcRPr = Kid(o.Chars[at].Run, "rPr"); }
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
                var have = ResolveR(R, r, m, lrPr);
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
                have = ResolveR(R, r, m, lrPr);
                dk = DiffKeys(want, have, r.Label);
                if (dk.Any(k => k.StartsWith("x:")) && o.NumId != null && O.Lvl(o.NumId, o.Ilvl) != null)
                {
                    if (!CanChangeLevel(R, r, origAbs, rAll)) { Isolate(R, r); lvl = R.Lvl(r.NumId, r.Ilvl); }
                    var on = Kid(O.Lvl(o.NumId, o.Ilvl), "rPr"); var cu = Kid(lvl, "rPr"); if (cu != null) lvl.RemoveChild(cu);
                    var op = Kid(O.Lvl(o.NumId, o.Ilvl), "pPr"); var cp = Kid(lvl, "pPr"); if (cp != null) lvl.RemoveChild(cp); if (op != null) lvl.AppendChild((XmlElement)lvl.OwnerDocument.ImportNode(op, true));
                    if (on != null) lvl.AppendChild((XmlElement)lvl.OwnerDocument.ImportNode(on, true)); R.Dirty.Add("word/numbering.xml");
                    lrPr = Kid(lvl, "rPr"); have = ResolveR(R, r, m, lrPr); dk = DiffKeys(want, have, r.Label);
                }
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
            var want = ResolveR(O, o, oRPr, null);
            var old = Kid(run, "rPr");
            var keep = new List<XmlElement>();
            if (old != null) { foreach (var k in Kids(old)) if (k.LocalName == "ins" || k.LocalName == "del" || k.LocalName == "rPrChange" || k.LocalName == "lang" || k.LocalName == "noProof") keep.Add(k); run.RemoveChild(old); }
            var nr = oRPr != null ? (XmlElement)run.OwnerDocument.ImportNode(oRPr, true) : NewW(run.OwnerDocument, "rPr");
            foreach (var k in keep) { var ex = Kid(nr, k.LocalName); if (ex != null) nr.RemoveChild(ex); Insert(nr, k, RPrOrder); }
            run.PrependChild(nr);
            var have = ResolveR(R, r, nr, null);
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

# the trained model's reader (C#, compiled together with the look check engine)
$script:ModelSrc = @'
namespace S4CLook
{
    // ---------------------------------------------------------------- the trained model (version 6.6)
    // One line of the document as the model sees it: what it looks like in the original, and what the rules (Repair-Docx) made of it.
    public class MLine
    { public int Rung;
        public int Main; public string Text = ""; public string Style = ""; public string Orig = "P"; public string Rule = "P";
        public string Mk = ""; public int Val; public bool Typed; public string MkText = ""; public bool Outline; public int Section; public int Depth = -1;
        public bool Table; public double X; public string Lab = ""; public string Team = "";
        public Dictionary<string, string> Cat = new Dictionary<string, string>();
        public Dictionary<string, double> Num = new Dictionary<string, double>();
        public string Want = ""; public string Why = ""; public string Best = ""; public double Conf; public bool Known = true;
    }
    public class LookEdit { public int Main; public Dictionary<string, string> P = new Dictionary<string, string>(); public string Text = ""; public List<string> Segs = new List<string>(); public string Num = ""; }
    public static partial class Engine
    {
        static string StyleName(Pkg pk, string sid) { XmlElement s; if (sid == null || !pk.StyleById.TryGetValue(sid, out s)) return ""; return A(Kid(s, "name"), "val") ?? ""; }
        // an outline level on Normal or another body style is not a heading
        static bool BodyStyle(XmlElement s) { var d = A(s, "default"); if (d == "1" || d == "true" || d == "on") return true; var n = (A(Kid(s, "name"), "val") ?? "").ToLowerInvariant(); return n == "normal" || n == "normal (web)" || n == "normal indent" || n == "list paragraph" || n == "no spacing" || n == "plain text" || n == "body text" || n.StartsWith("body text "); }
        // Title / H1..H9 / L1..L9 / P
        static string KindOf(Pkg pk, PInfo pi)
        {
            var chain = pk.StyleChain(pi.Style);
            for (int i = chain.Count - 1; i >= 0; i--)
            {
                var n = (A(Kid(chain[i], "name"), "val") ?? "").ToLowerInvariant();
                if (n == "title") return "T";
                if (n.Length == 9 && n.StartsWith("heading ") && n[8] >= '1' && n[8] <= '9') return "H" + n[8];
            }
            var ol = Kid(Kid(pi.P, "pPr"), "outlineLvl");
            for (int i = chain.Count - 1; i >= 0 && ol == null; i--) if (!BodyStyle(chain[i])) ol = Kid(Kid(chain[i], "pPr"), "outlineLvl");
            if (ol != null) { int v = Int(A(ol, "val") ?? "9"); if (v >= 0 && v < 9) return "H" + (v + 1); }
            if (pi.NumId != null && pi.Label.Length > 0) return "L" + (pi.Ilvl + 1);
            return "P";
        }
        static readonly System.Text.RegularExpressions.Regex MkRx = new System.Text.RegularExpressions.Regex(@"^\s*(?:(\()([ivxlc]+|[a-z]|\d{1,3})\)|([IVXLC]+|[ivxlc]+|[A-Za-z]|\d{1,3})[.)](?!\d)|([\u2022\u25cf\u25aa\u25a0\u2023\u2043\u00b7\uf0b7\uf0a7\u25cb\u25e6\u2756\u25c6\u2666\u27a2]|[-\u2013](?=\s*[A-Za-z(])|o(?=\s+\S)))\s*");
        static int RomanVal(string s)
        {
            int t = 0, p = 0; s = s.ToUpperInvariant();
            for (int i = s.Length - 1; i >= 0; i--) { int v = s[i] == 'I' ? 1 : s[i] == 'V' ? 5 : s[i] == 'X' ? 10 : s[i] == 'L' ? 50 : 100; if (v < p) t -= v; else { t += v; p = v; } }
            return Roman(t) == s ? t : -1;
        }
        // kind of a number typed by hand or shown by Word. last = the last value seen of each kind in this section (to tell "i." the letter from "i." the numeral)
        static string MarkKind(string par, string core, Dictionary<string, int> last, List<MLine> all, int at, out int val)
        {
            val = 1; string pre = par.Length > 0 ? "(" : "";
            if (char.IsDigit(core[0])) { val = Int(core); return pre + "1"; }
            bool up = char.IsUpper(core[0]); string rk = pre + (up ? "I" : "i"), lk = pre + (up ? "A" : "a");
            int rv = RomanVal(core); int lv = core.Length == 1 ? char.ToUpperInvariant(core[0]) - 64 : -1;
            if (rv > 0 && lv > 0)
            {
                // the marker that comes next settles it: "ii." after "i." is a numeral, "j." is a letter
                string nr = (up ? Roman(rv + 1) : Roman(rv + 1).ToLowerInvariant()), nl = lv < 26 ? ((char)(core[0] + 1)).ToString() : "";
                for (int k = at + 1; k < all.Count && k <= at + 25; k++)
                {
                    var nm = MkRx.Match(all[k].Text); if (!nm.Success || nm.Groups[4].Success || nm.Groups[1].Success != (par.Length > 0)) continue;
                    string nc = nm.Groups[1].Success ? nm.Groups[2].Value : nm.Groups[3].Value;
                    if (nc == nr) { val = rv; return rk; }
                    if (nc == nl) { val = lv; return lk; }
                    if (nc == core) break;
                }
                int a, b; bool la = last.TryGetValue(lk, out a) && a == lv - 1, lr = last.TryGetValue(rk, out b) && b == rv - 1;
                if (la && !lr) { val = lv; return lk; }
                if (lr && !la) { val = rv; return rk; }
                if (la && lr) { val = lv; return lk; }
                if (rv == 1) { val = 1; return rk; }
                val = lv; return lk;
            }
            if (rv > 0) { val = rv; return rk; }
            if (lv > 0) { val = lv; return lk; }
            return "";
        }
        static readonly string[] Ladder = { "I", "A", "1", "a", "i", "(a", "(i", "(1" };
        static string FmtKind(XmlElement lvl)
        {
            var f = A(Kid(lvl, "numFmt"), "val") ?? "decimal"; var t = A(Kid(lvl, "lvlText"), "val") ?? ""; string p = t.StartsWith("(") ? "(" : "";
            switch (f) { case "upperRoman": return p + "I"; case "upperLetter": return p + "A"; case "decimal": return p + "1"; case "lowerLetter": return p + "a"; case "lowerRoman": return p + "i"; case "bullet": return "bul"; default: return "oth"; }
        }
        static string Words(string s) { return System.Text.RegularExpressions.Regex.Replace(System.Text.RegularExpressions.Regex.Replace(s.ToLowerInvariant(), "[0-9]+", "#"), @"\s+", " ").Trim(' ', ':', '.'); }
        static bool Starts(string s, char c) { return s.Length > 0 && s[0] == c; }

        // the lines with text, described. fixedPath = the file as the rules left it (null: the original only)
        public static List<MLine> ReadLines(string origPath, string fixedPath)
        {
            var O = Pkg.Load(origPath); var ol = ReadPart(O, O.Get("word/document.xml")); Fill(O, ol); ol = ol.Where(q => q.Main >= 0).ToList();
            List<PInfo> rl = null; Pkg R = null;
            if (fixedPath != null)
            {
                R = Pkg.Load(fixedPath); rl = ReadPart(R, R.Get("word/document.xml")); Fill(R, rl); rl = rl.Where(q => q.Main >= 0).ToList();
                if (rl.Count != ol.Count) return null;
            }
            var res = new List<MLine>(); var info = new List<PInfo>();
            for (int i = 0; i < ol.Count; i++)
            {
                var o = ol[i]; var tx = o.Text.Replace('\ufffc', ' ').Replace('\u00a0', ' ');
                if (tx.Trim().Length == 0) continue;
                var m = new MLine { Main = i, Text = tx, Style = StyleName(O, o.Style), Orig = KindOf(O, o), Rule = rl != null ? KindOf(R, rl[i]) : "" };
                for (var x = o.P.ParentNode; x != null; x = x.ParentNode) if (x.LocalName == "tbl") { m.Table = true; break; }
                res.Add(m); info.Add(o);
            }
            if (res.Count == 0) return res;
            // sizes / looks
            var sz = new double[res.Count]; var bold = new double[res.Count]; var ital = new double[res.Count]; var caps = new double[res.Count]; var bar = new double[res.Count];
            for (int i = 0; i < res.Count; i++)
            {
                var o = info[i]; int n = 0, b = 0, it = 0, cp = 0; double mx = 0; var rc = new Dictionary<XmlElement, Dictionary<string, string>>();
                foreach (var c in o.Chars)
                {
                    if (char.IsWhiteSpace(c.C)) continue;
                    Dictionary<string, string> r; if (!rc.TryGetValue(c.Run, out r)) { r = ResolveR(O, o, Kid(c.Run, "rPr"), null); rc[c.Run] = r; }
                    n++; if (r["b"] == "1") b++; if (r["i"] == "1") it++; if (r["caps"] == "1" || r["smallCaps"] == "1") cp++;
                    double z = Int(r["sz"]) / 2.0; if (z > mx) mx = z;
                }
                if (n == 0) n = 1; sz[i] = mx; bold[i] = (double)b / n; ital[i] = (double)it / n; caps[i] = (double)cp / n;
                string shd; bar[i] = (o.PP.TryGetValue("shd", out shd) && !string.IsNullOrEmpty(shd)) ? 1 : 0;
                foreach (var k in o.PP.Keys) if (k.StartsWith("pBdr") && !string.IsNullOrEmpty(o.PP[k])) bar[i] = 1;
            }
            var ss = sz.OrderBy(q => q).ToArray(); double med = ss[ss.Length / 2];
            var cnt = new Dictionary<string, int>(); var wsum = new Dictionary<string, double>();
            var words = new int[res.Count];
            for (int i = 0; i < res.Count; i++)
            {
                words[i] = res[i].Text.Split(new[] { ' ', '\t', '\n' }, StringSplitOptions.RemoveEmptyEntries).Length;
                int c; cnt.TryGetValue(res[i].Style, out c); cnt[res[i].Style] = c + 1; double w; wsum.TryGetValue(res[i].Style, out w); wsum[res[i].Style] = w + words[i];
            }
            // markers, sections (from one heading-like line to the next), outline depth
            var last = new Dictionary<string, int>(); int sec = 0; bool outline = false; var stack = new List<string>();
            for (int i = 0; i < res.Count; i++)
            {
                var m = res[i]; var o = info[i];
                var mm = MkRx.Match(m.Text); bool real = o.NumId != null && o.Label.Length > 0;
                bool headLike = !real && !mm.Success && (Starts(m.Rule, 'H') || m.Rule == "T" || Starts(m.Orig, 'H') || m.Orig == "T" || (words[i] <= 12 && (bar[i] > 0 || bold[i] > 0.95 && !m.Text.TrimEnd().EndsWith("."))));
                if (headLike) { sec++; last.Clear(); outline = false; stack.Clear(); }
                m.Section = sec;
                if (real)
                {
                    m.Mk = FmtKind(O.Lvl(o.NumId, o.Ilvl)); m.MkText = o.Label.Trim();
                    if (m.Mk != "bul" && m.Mk != "oth") { var lm = System.Text.RegularExpressions.Regex.Match(o.Label, "[A-Za-z]+|[0-9]+"); if (lm.Success) { string core = lm.Value; m.Val = char.IsDigit(core[0]) ? Int(core) : m.Mk.EndsWith("I") || m.Mk.EndsWith("i") ? RomanVal(core) : char.ToUpperInvariant(core[0]) - 64; } }
                }
                else if (mm.Success)
                {
                    m.Typed = true; m.MkText = mm.Value.Trim();
                    if (mm.Groups[4].Success) m.Mk = "bul";
                    else { int v; m.Mk = MarkKind(mm.Groups[1].Value, mm.Groups[1].Success ? mm.Groups[2].Value : mm.Groups[3].Value, last, res, i, out v); m.Val = v; if (m.Mk == "") { m.Typed = false; m.MkText = ""; } }
                }
                if (m.Mk != "" && m.Mk != "bul" && m.Mk != "oth")
                {
                    if (m.Mk == "I" && (m.Val == 1 || outline)) outline = true;
                    int at = stack.IndexOf(m.Mk);
                    if (at >= 0) { for (int k = stack.Count - 1; k > at; k--) { last.Remove(stack[k]); stack.RemoveAt(k); } } else stack.Add(m.Mk);
                    last[m.Mk] = m.Val; m.Depth = stack.IndexOf(m.Mk);
                }
                m.Outline = outline;
            }
            // rank of the indent among the list lines of the section
            var left = info.Select(q => (double)(Int(q.PP["ind.l"]) + Int(q.PP["ind.fl"]))).ToArray();
            for (int i = 0; i < res.Count; i++) { res[i].X = left[i]; res[i].Lab = info[i].NumId != null && info[i].Label.Length > 0 ? info[i].Label.Trim() : res[i].MkText; }
            var bySec = new Dictionary<int, List<double>>();
            for (int i = 0; i < res.Count; i++) if (res[i].Mk != "") { List<double> l; if (!bySec.TryGetValue(res[i].Section, out l)) { l = new List<double>(); bySec[res[i].Section] = l; } if (!l.Contains(left[i])) l.Add(left[i]); }
            foreach (var l in bySec.Values) l.Sort();
            for (int i = 0; i < res.Count; i++)
            {
                var m = res[i]; var p = i > 0 ? res[i - 1] : null; var n = i + 1 < res.Count ? res[i + 1] : null; var o = info[i];
                var core = m.Text.Substring(m.Typed ? MkRx.Match(m.Text).Length : 0).Trim();
                m.Cat["style"] = m.Style; m.Cat["orig"] = m.Orig; m.Cat["rule"] = m.Rule; m.Cat["mk"] = m.Mk;
                m.Cat["pstyle"] = p != null ? p.Style : "-"; m.Cat["nstyle"] = n != null ? n.Style : "-";
                m.Cat["prule"] = p != null ? p.Rule : "-"; m.Cat["nrule"] = n != null ? n.Rule : "-";
                m.Cat["pmk"] = p != null ? p.Mk : "-"; m.Cat["nmk"] = n != null ? n.Mk : "-";
                string ph = "-", pt = "-", po = "-";
                for (int k = i - 1; k >= 0; k--) if (Starts(res[k].Rule, 'H') || res[k].Rule == "T") { ph = res[k].Rule; pt = Words(res[k].Text); po = res[k].Orig; break; }
                m.Cat["ph"] = ph; m.Cat["pt"] = pt; m.Cat["po"] = po; m.Num["dorig"] = Starts(m.Orig, 'H') && Starts(po, 'H') ? m.Orig[1] - po[1] : -9;
                string pg = "-"; for (int k = i - 1; k >= 0 && res[k].Section == m.Section; k--) if (res[k].Mk != "" && res[k].Mk != m.Mk) { pg = res[k].Mk; break; } m.Cat["parent"] = pg;
                m.Cat["words"] = words[i] <= 8 && m.Mk == "" ? Words(core) : "";
                m.Num["bold"] = bold[i]; m.Num["ital"] = ital[i]; m.Num["caps"] = caps[i]; m.Num["size"] = sz[i]; m.Num["rel"] = sz[i] - med; m.Num["bar"] = bar[i];
                m.Num["center"] = o.PP["jc"] == "center" ? 1 : 0; m.Num["left"] = left[i]; m.Num["leftrank"] = m.Mk != "" ? bySec[m.Section].IndexOf(left[i]) : -1;
                m.Num["tbl"] = m.Table ? 1 : 0; m.Num["words"] = words[i]; m.Num["colon"] = m.Text.TrimEnd().EndsWith(":") ? 1 : 0; m.Num["period"] = m.Text.TrimEnd().EndsWith(".") ? 1 : 0;
                int al = 0, up = 0; foreach (char ch in core) if (char.IsLetter(ch)) { al++; if (char.IsUpper(ch)) up++; } m.Num["upper"] = al > 0 ? (double)up / al : 0;
                m.Num["pos"] = i < 3 ? i : 3; m.Num["scount"] = cnt[m.Style]; m.Num["swords"] = wsum[m.Style] / cnt[m.Style];
                m.Num["dl"] = p != null ? left[i] - left[i - 1] : 0; m.Num["dn"] = n != null ? left[i + 1] - left[i] : 0;
                m.Num["typed"] = m.Typed ? 1 : 0; m.Num["val"] = m.Val; m.Num["outline"] = m.Outline ? 1 : 0; m.Num["depth"] = m.Depth;
                m.Num["plist"] = p != null && p.Mk != "" ? 1 : 0; m.Num["nlist"] = n != null && n.Mk != "" ? 1 : 0;
                int sib = 0; if (m.Mk != "" && m.Mk != "bul") for (int k = 0; k < res.Count; k++) if (k != i && res[k].Section == m.Section && res[k].Mk == m.Mk) { sib = 1; break; } m.Num["sib"] = sib;
            }
            Rungs(res, info);
            return res;
        }

        // ---- lists that show their level by the marker (version 7.0): the first marker of a list is level 1, a new marker below it one deeper, a marker used before goes back to its level
        static string GlyphKey(MLine m)
        {
            if (m.Mk != "bul" && m.Mk != "oth") return m.Mk;
            var t = m.MkText.Trim(); if (t.Length != 1) return System.Text.RegularExpressions.Regex.Replace(t, "[0-9]+", "1");
            switch (t[0])
            {
                case '\uf076': case '\u2756': return "V";                                        // four small diamonds
                case '\uf0a8': case '\u2666': case '\uf075': case '\u25c6': return "D";          // diamond (two fonts)
                case 'o': case '\u25cb': case '\u25e6': return "o";
                case '\uf0b7': case '\u2022': case '\u00b7': case '\u25cf': return ".";
                case '\uf0a7': case '\u25aa': case '\u25a0': return "#";
                default: return t;
            }
        }
        static int GlyphRank(string g) { return g == "V" ? 0 : g == "D" ? 1 : g == "o" ? 2 : g == "#" ? 3 : g == "." ? 4 : -1; }
        static void Rungs(List<MLine> L, List<PInfo> info)
        {
            var st = new List<KeyValuePair<string, double>>(); XmlNode cell = null; int sec = -1;
            for (int i = 0; i < L.Count; i++)
            {
                var m = L[i]; XmlNode tc = null, tr = null; for (var x = info[i].P.ParentNode; x != null; x = x.ParentNode) { if (x.LocalName == "tc" && tc == null) tc = x; else if (x.LocalName == "tr" && tr == null) tr = x; if (x.LocalName == "tbl") break; }
                int col = -1, row = -1; if (tc != null) { col = 0; for (var x = tc.PreviousSibling; x != null; x = x.PreviousSibling) if (x.LocalName == "tc") col++; }
                if (tr != null) { row = 0; for (var x = tr.PreviousSibling; x != null; x = x.PreviousSibling) if (x.LocalName == "tr") row++; }
                m.Num["tcol"] = col; m.Num["trow"] = row > 3 ? 3 : row; m.Cat["glyph"] = "";
                if (tc != cell || m.Section != sec) { st.Clear(); cell = tc; sec = m.Section; }
                if (m.Mk == "") { m.Num["rung"] = 0; continue; }
                string g = GlyphKey(m); double at = m.Num["left"]; int k = st.FindIndex(q => q.Key == g), rk = GlyphRank(g); m.Cat["glyph"] = g;
                // the usual bullets of Word come round again further in (dot, circle, square, dot ...)
                if (k >= 0 && k < st.Count - 1 && rk >= 2 && at > st.Skip(k).Max(q => q.Value) + 100) k = -1;
                else if (k < 0) while (st.Count > 0 && st[st.Count - 1].Value > at + 100 && !(rk >= 0 && GlyphRank(st[st.Count - 1].Key) >= 0 && GlyphRank(st[st.Count - 1].Key) < rk)) st.RemoveAt(st.Count - 1);
                if (k >= 0) st.RemoveRange(k + 1, st.Count - k - 1); else st.Add(new KeyValuePair<string, double>(g, at));
                m.Rung = Math.Min(st.Count, 9); m.Num["rung"] = m.Rung;
            }
        }

        // the words of every paragraph (typed numbers left out), to prove nothing but numbering and styles changed. -1 = same, else the first paragraph that differs
        public static int WordsDiffer(string origPath, string fixedPath)
        {
            var O = Pkg.Load(origPath); var ol = ReadPart(O, O.Get("word/document.xml")); Fill(O, ol);
            var R = Pkg.Load(fixedPath); var rl = ReadPart(R, R.Get("word/document.xml")); Fill(R, rl);
            if (ol.Count != rl.Count) return 0;
            for (int i = 0; i < ol.Count; i++)
            {
                string a = Key(ol[i].Vis), b = Key(rl[i].Vis);
                if (a == b) continue;
                if (Key(MkRx.Replace(ol[i].Text, "", 1)) == Key(rl[i].Text) || Key(ol[i].Text) == Key(rl[i].Text)) continue;   // the number differs only: the look check puts it back
                return i;
            }
            return -1;
        }
        // ---- the forest: many small decision trees, each votes for what the line is
        public class Node { public int C = -1; public double T; public int L, R; public int[] K; public double[] P; }
        public class Forest
        {
            public string Version = "", Mode = ""; public bool Fits = true; public Dictionary<string, double> Template = new Dictionary<string, double>(); public string[] Classes, Cols; public HashSet<string> Styles = new HashSet<string>(), Formats = new HashSet<string>();
            internal List<Node[]> Trees = new List<Node[]>(); internal Dictionary<string, int> Ix = new Dictionary<string, int>();
        }
        static string Unesc(string s) { return System.Text.RegularExpressions.Regex.Replace(s, @"\\u([0-9a-f]{4})", q => ((char)Convert.ToInt32(q.Groups[1].Value, 16)).ToString()); }
        public static Forest LoadForest(string text)
        {
            var f = new Forest(); var ci = System.Globalization.CultureInfo.InvariantCulture;
            foreach (var raw in text.Split('\n'))
            {
                var ln = raw.TrimEnd('\r'); if (ln.Length == 0) continue;
                var a = ln.Split('|');
                if (a[0] == "S4CMODEL") { if (a[1] != "1") return null; f.Version = a[2]; }
                else if (a[0] == "mode") f.Mode = a[1];
                else if (a[0] == "template") foreach (var q in a.Skip(1)) { int z = q.LastIndexOf(':'); f.Template[Unesc(q.Substring(0, z)).ToLowerInvariant()] = double.Parse(q.Substring(z + 1), ci); }
                else if (a[0] == "classes") f.Classes = a.Skip(1).ToArray();
                else if (a[0] == "cols") { f.Cols = a.Skip(1).Select(Unesc).ToArray(); for (int i = 0; i < f.Cols.Length; i++) f.Ix[f.Cols[i]] = i; }
                else if (a[0] == "styles") foreach (var q in a.Skip(1)) f.Styles.Add(Unesc(q));
                else if (a[0] == "formats") foreach (var q in a.Skip(1)) f.Formats.Add(q);
                else if (a[0] == "t")
                {
                    var tk = a[1].Split(' '); var ns = new Node[tk.Length]; int at = 0;
                    Func<int> rec = null;
                    rec = () =>
                    {
                        int me = at++; var n = new Node(); ns[me] = n; var t = tk[me];
                        if (t[0] == '=')
                        {
                            var pr = t.Substring(1).Split(','); n.K = new int[pr.Length]; n.P = new double[pr.Length];
                            for (int i = 0; i < pr.Length; i++) { var kv = pr[i].Split(':'); n.K[i] = int.Parse(kv[0], ci); n.P[i] = kv.Length > 1 ? int.Parse(kv[1], ci) / 100.0 : 1.0; }
                            return me;
                        }
                        int lt = t.IndexOf('<'); n.C = int.Parse(lt < 0 ? t : t.Substring(0, lt), ci); n.T = lt < 0 ? 0.5 : double.Parse(t.Substring(lt + 1), ci);
                        n.L = rec(); n.R = rec(); return me;
                    };
                    rec(); if (at != tk.Length) return null; f.Trees.Add(ns);
                }
            }
            return f.Trees.Count > 0 && f.Classes != null && f.Cols != null ? f : null;
        }
        public static void Predict(Forest f, List<MLine> lines)
        {
            foreach (var m in lines)
            {
                var x = new double[f.Cols.Length]; int j;
                foreach (var kv in m.Cat) if (f.Ix.TryGetValue(kv.Key + "=" + kv.Value, out j)) x[j] = 1;
                foreach (var kv in m.Num) if (f.Ix.TryGetValue(kv.Key, out j)) x[j] = (float)kv.Value;
                var p = new double[f.Classes.Length];
                foreach (var t in f.Trees) { int n = 0; while (t[n].C >= 0) n = x[t[n].C] <= t[n].T ? t[n].L : t[n].R; var q = t[n]; for (int i = 0; i < q.K.Length; i++) p[q.K[i]] += q.P[i]; }
                int b = 0; double s = 0; for (int i = 0; i < p.Length; i++) { s += p[i]; if (p[i] > p[b]) b = i; }
                m.Best = f.Classes[b]; m.Conf = p[b] / s; m.Known = f.Styles.Contains(m.Style);
            }
        }
        // ---- lesson plans (LPLN, version 7.0): everything is inside tables. The order of the bullets says the list level, the model says the headings and the title
        // The model only speaks when the file is made with the template it was trained on (the same mix of paragraph styles); the standard all finished lesson plans share is set in every one.
        static readonly System.Text.RegularExpressions.Regex ObjRx = new System.Text.RegularExpressions.Regex(@"^\s*Objectives?\s+\d+\s*[-\u2013.]\s*\d+", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
        static readonly System.Text.RegularExpressions.Regex PartRx = new System.Text.RegularExpressions.Regex(@"^\s*(Goals of the Lesson|Selected Key Terms|Learning Objectives|You Will Need)\s*:?\s*$", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
        static double TemplateFit(Forest f, List<MLine> L)
        {
            var c = new Dictionary<string, int>(); foreach (var m in L) { var k = m.Style.ToLowerInvariant(); int v; c.TryGetValue(k, out v); c[k] = v + 1; }
            double s = 0, t; foreach (var kv in c) if (kv.Key != "normal" && f.Template.TryGetValue(kv.Key, out t)) s += Math.Min(t, (double)kv.Value / L.Count); return s;
        }
        static void DecidePlan(Forest f, List<MLine> L)
        {
            f.Fits = f.Template.Count == 0 || TemplateFit(f, L) >= 0.45;
            foreach (var m in L)
            {
                m.Want = m.Rule; m.Why = "";
                if (m.Mk != "") { if (!m.Typed && Starts(m.Rule, 'L') && m.Rung > 0) m.Want = "L" + m.Rung; continue; }
                if (!f.Fits || !m.Known || Starts(m.Best, 'L') || Starts(m.Rule, 'L')) continue;      // another template, a style the model never saw, or a real list: the rules decide
                if (m.Best == m.Rule) continue;
                if (m.Conf >= (m.Best == "P" ? 0.6 : 0.5)) { m.Want = m.Best; if (m.Conf < 0.65) m.Why = "?"; }
                else if (m.Conf >= 0.45) m.Why = m.Best;
            }
            // the standard: title lines on top, the parts and "Objective 2-4" are Heading 1, the sentence of the objective is Heading 2
            int goals = L.FindIndex(q => !q.Table && PartRx.IsMatch(q.Text));
            if (goals > 0 && goals <= 4 && L.Take(goals).All(q => !q.Table && q.Mk == "" && q.Num["bold"] > 0.95 && q.Num["words"] <= 20)) for (int i = 0; i < goals; i++) { L[i].Want = "T"; L[i].Why = ""; }
            for (int i = 0; i < L.Count; i++)
            {
                var m = L[i]; if (m.Table || m.Mk != "") continue; bool bold = m.Num["bold"] > 0.95 || Starts(m.Orig, 'H');
                if (bold && PartRx.IsMatch(m.Text)) { m.Want = "H1"; m.Why = ""; continue; }
                if (!bold || m.Num["words"] > 6 || !ObjRx.IsMatch(m.Text)) continue;
                m.Want = "H1"; m.Why = "";
                for (int k = i + 1; k < L.Count && k <= i + 3 && !L[k].Table && L[k].Mk == "" && !ObjRx.IsMatch(L[k].Text) && (L[k].Num["bold"] > 0.5 || Starts(L[k].Orig, 'H')); k++)
                {
                    string w = L[k].Text.Replace("Date:", "").Trim(' ', '\t', '\u00a0', '\n', '_', '.');
                    if (k == i + 1) { L[k].Want = "H2"; L[k].Why = ""; }
                    else { L[k].Want = "P"; L[k].Why = w.Length == 0 ? "" : "join"; }                  // only "Date:", or the sentence goes on in a second paragraph
                }
            }
            int prev = 0; foreach (var m in L) { if (!Starts(m.Want, 'H')) continue; int h = m.Want[1] - '0'; if (h > prev + 1) { h = prev + 1; m.Want = "H" + h; } prev = h; }
        }
        // ---- what each line becomes: the model decides, inside rules it may not break
        public static void Decide(Forest f, List<MLine> L) { if (f != null && f.Mode == "plan") DecidePlan(f, L); else Decide(L); }
        public static void Decide(List<MLine> L)
        {
            for (int i = 0; i < L.Count; i++)
            {
                var m = L[i]; m.Want = m.Rule; m.Why = "";
                bool ruleList = Starts(m.Rule, 'L'), bestList = Starts(m.Best, 'L'); int lad = Array.IndexOf(Ladder, m.Mk);
                if (m.Table) continue;                                        // tables: as the rules left them
                if (lad >= 0 && m.Outline && (ruleList || bestList))
                {
                    // inside a lecture outline the marker itself says the level: I = 1, A = 2, 1 = 3, a = 4, i = 5
                    if (m.Known || ruleList) m.Want = "L" + (lad + 1);
                }
                else if (!m.Known) { }                                        // a style the model never saw: the rules decide
                else if (lad >= 0 && bestList && m.Conf >= 0.5)
                {
                    if (m.Depth == 0) m.Want = "L1";                          // a list that is not part of an outline starts at level 1
                    else if (!ruleList || m.Conf >= 0.9) m.Want = m.Best;
                }
                else if (m.Mk == "bul")
                {
                    if (ruleList) { if (bestList && m.Conf >= 0.9) m.Want = m.Best; }
                    else if (bestList && m.Conf + 0.0 >= 0.35)
                    {
                        // a bullet typed by hand: next to another bullet the same level, under a numbered line one level deeper
                        string w = null;
                        for (int k = i - 1; k >= 0 && L[k].Section == m.Section; k--)
                        {
                            if (L[k].Mk == "" ) { if (L[k].Text.TrimEnd().EndsWith(":")) break; else continue; }
                            if (!Starts(L[k].Want, 'L')) continue;
int pl = L[k].Want[1] - '0'; if (pl > 8) pl = 8;
                            if (L[k].Mk != "bul") { w = "L" + (pl + 1); break; }
                            double dl = m.Num["left"] - L[k].Num["left"];
                            if (dl > 100) { w = "L" + (pl + 1); break; }          // further in than the bullet above: its child
                            if (dl < -100) continue;                              // further out: look for the bullet it belongs with
                            w = "L" + pl; break;
                        }
                        m.Want = w ?? "L1";
                    }
                }
                else if (m.Mk != "" || bestList)
                {
                    // a numbered line is never made a heading, and text without a number is never made a list
                    if (m.Mk != "" && !bestList && Starts(m.Rule, 'L')) { }
                }
                else if (m.Best == "P" && m.Rule != "P") { if (m.Conf >= 0.85) m.Want = "P"; }
                else if (m.Best != m.Rule && m.Conf >= 0.5) m.Want = m.Best;
                if (m.Want == m.Rule && m.Best != m.Rule && m.Conf >= 0.5 && m.Mk == "" && !bestList && m.Known) m.Why = m.Best;
                if (m.Want != m.Rule && !(lad >= 0 && m.Outline) && m.Mk != "bul" && m.Conf < 0.6) m.Why = "?";
            }
            // siblings stay siblings: two real headings on the same level in the original get the same level here
            for (int i = 0; i < L.Count; i++)
            {
                var m = L[i]; if (!Starts(m.Want, 'H') || !Starts(m.Orig, 'H') || m.Table) continue;
                for (int k = i - 1; k >= 0; k--)
                {
                    if (L[k].Want == "T" || (Starts(L[k].Want, 'H') && !Starts(L[k].Orig, 'H'))) break;
                    if (!Starts(L[k].Want, 'H')) continue;
                    if (L[k].Orig[1] < m.Orig[1]) break;
                    if (L[k].Orig == m.Orig) { if (m.Want != L[k].Want) { m.Want = L[k].Want; m.Why = ""; } break; }
                }
            }
            // headings: never skip a level going down (Heading 1 -> Heading 3 becomes Heading 2)
            int prev = 0; bool changed = L.Any(q => q.Want != q.Rule && (Starts(q.Want, 'H') || Starts(q.Rule, 'H')));
            if (changed) foreach (var m in L) { if (!Starts(m.Want, 'H')) continue; int h = m.Want[1] - '0'; if (h > prev + 1) { h = prev + 1; m.Want = "H" + h; } prev = h; }
        }

        // ================================================================ "Edit list levels" as a page (version 6.7)
        static string J(string s)
        {
            var b = new StringBuilder("\"");
            foreach (char c in s) { if (c == '"' || c == '\\') b.Append('\\').Append(c); else if (c < 32 || c > 126) b.Append("\\u" + ((int)c).ToString("x4")); else b.Append(c); }
            return b.Append("\"").ToString();
        }
        static List<PInfo> MainParas(Pkg pk) { var l = ReadPart(pk, pk.Get("word/document.xml")); Fill(pk, l); return l.Where(q => q.Main >= 0).ToList(); }
        static string NumKind(Pkg pk, PInfo p)
        {
            if (p.NumId == null || p.Label.Length == 0) return "";
            var lv = pk.Lvl(p.NumId, p.Ilvl); var t = A(Kid(lv, "lvlText"), "val") ?? ""; var k = FmtKind(lv);
            if (k != "bul" && t.Replace("%" + (p.Ilvl + 1), "").Contains("%")) return "oth";   // "1.1": made of several levels
            return k;
        }
        // the tables: column widths, merged cells, shading, and which paragraphs stand in each cell (the page shows them side by side)
        static void KidsOf(XmlNode e, string name, List<XmlElement> to)
        {
            foreach (XmlNode c in e.ChildNodes)
            {
                var x = c as XmlElement; if (x == null) continue;
                if (x.LocalName == name) to.Add(x); else if (x.LocalName == "sdt" || x.LocalName == "sdtContent" || x.LocalName == "customXml" || x.LocalName == "ins" || x.LocalName == "moveTo") KidsOf(x, name, to);
            }
        }
        static bool Drawn(XmlElement b) { return b != null && b.ChildNodes.OfType<XmlElement>().Any(x => { var v = A(x, "val"); return !string.IsNullOrEmpty(v) && v != "nil" && v != "none"; }); }
        static string TablesJson(Pkg R, List<PInfo> rl)
        {
            var ix = new Dictionary<XmlNode, int>(); for (int i = 0; i < rl.Count; i++) ix[rl[i].P] = i;
            var sb = new StringBuilder(); var tl = new List<XmlElement>(); KidsOf(Kid(R.Get("word/document.xml").DocumentElement, "body"), "tbl", tl);
            foreach (var t in tl)
            {
                var pr = Kid(t, "tblPr"); var gr = Kid(t, "tblGrid"); var mar = Kid(pr, "tblCellMar"); bool bd = Drawn(Kid(pr, "tblBorders")); var rows = new StringBuilder(); var trs = new List<XmlElement>(); KidsOf(t, "tr", trs);
                if (!bd) for (string sid = A(Kid(pr, "tblStyle"), "val"); !string.IsNullOrEmpty(sid) && !bd; ) { var st = R.Get("word/styles.xml") == null ? null : R.Get("word/styles.xml").GetElementsByTagName("style", W).OfType<XmlElement>().FirstOrDefault(x => A(x, "styleId") == sid); if (st == null) break; bd = Drawn(Kid(Kid(st, "tblPr"), "tblBorders")); var up = A(Kid(st, "basedOn"), "val"); if (up == sid) break; sid = up; }
                foreach (var tr in trs)
                {
                    var tp = Kid(tr, "trPr"); var cells = new StringBuilder(); var tcs = new List<XmlElement>(); KidsOf(tr, "tc", tcs);
                    foreach (var tc in tcs)
                    {
                        var cp = Kid(tc, "tcPr"); var vm = Kid(cp, "vMerge"); var sh = Kid(cp, "shd"); var tw = Kid(cp, "tcW"); string fill = sh == null ? "" : A(sh, "fill") ?? ""; if ((fill.Length != 6 || !fill.All(Uri.IsHexDigit)) || fill.ToUpperInvariant() == "FFFFFF") fill = "";
                        if (Drawn(Kid(cp, "tcBorders"))) bd = true;
                        int a = -1, z = -1; foreach (XmlNode p in tc.GetElementsByTagName("p", W)) { int k; if (ix.TryGetValue(p, out k)) { if (a < 0) a = k; z = k; } }
                        string wt = tw == null ? "" : A(tw, "type") ?? "dxa";
                        cells.Append((cells.Length > 0 ? "," : "") + "{\"n\":" + Math.Max(1, Int(A(Kid(cp, "gridSpan"), "val") ?? "1")) + ",\"w\":" + (wt == "dxa" ? Int(A(tw, "w") ?? "0") : 0) + ",\"v\":" + (vm == null ? 0 : A(vm, "val") == "restart" ? 1 : 2) + ",\"s\":" + J(fill) + ",\"a\":" + J(A(Kid(cp, "vAlign"), "val") ?? "") + ",\"p\":[" + (a < 0 ? "" : a + "," + z) + "]}");
                    }
                    var th = Kid(tp, "tblHeader"); string hv = th == null ? "0" : A(th, "val") ?? "1";
                    rows.Append((rows.Length > 0 ? "," : "") + "{\"h\":" + Int(A(Kid(tp, "trHeight"), "val") ?? "0") + ",\"hd\":" + (hv == "0" || hv == "false" || hv == "off" ? 0 : 1) + (Kid(tp, "gridBefore") != null ? ",\"gb\":" + Int(A(Kid(tp, "gridBefore"), "val") ?? "0") : "") + ",\"c\":[" + cells + "]}");
                }
                if (rows.Length == 0) continue;
                sb.Append((sb.Length > 0 ? "," : "") + "{\"g\":[" + (gr == null ? "" : string.Join(",", gr.ChildNodes.OfType<XmlElement>().Where(x => x.LocalName == "gridCol").Select(x => Int(A(x, "w") ?? "0").ToString()).ToArray())) + "],\"ind\":" + Int(A(Kid(pr, "tblInd"), "w") ?? "0") + ",\"bd\":" + (bd ? 1 : 0) + ",\"ml\":" + Int(A(Kid(mar, "left") ?? Kid(mar, "start"), "w") ?? "108") + ",\"mr\":" + Int(A(Kid(mar, "right") ?? Kid(mar, "end"), "w") ?? "108") + ",\"r\":[" + rows + "]}");
            }
            return "[" + sb + "]";
        }
        // every paragraph with text, as the page shows it. origPath may be null. pages = page of each main paragraph (or empty)
        public static string View(string origPath, string fixedPath, int[] pages)
        {
            var R = Pkg.Load(fixedPath); var rl = MainParas(R); List<PInfo> ol = null; Pkg O = null;
            if (origPath != null) { O = Pkg.Load(origPath); ol = MainParas(O); if (ol.Count != rl.Count) ol = null; }
            int tw = 9360; var sp = R.Get("word/document.xml").GetElementsByTagName("sectPr", W); if (sp.Count > 0) { var se = (XmlElement)sp[sp.Count - 1]; var pz = Kid(se, "pgSz"); var pm = Kid(se, "pgMar"); if (pz != null && pm != null) { int q = Int(A(pz, "w") ?? "0") - Int(A(pm, "left") ?? "0") - Int(A(pm, "right") ?? "0"); if (q > 3000 && q < 16000) tw = q; } }
            var sb = new StringBuilder("{\"orig\":" + (ol != null ? "true" : "false") + ",\"tw\":" + tw + ",\"dt\":" + R.DefaultTab + ",\"tb\":" + TablesJson(R, rl) + ",\"p\":["); bool first = true;
            var cells = new Dictionary<XmlNode, int>(); var ci = System.Globalization.CultureInfo.InvariantCulture;
            for (int i = 0; i < rl.Count; i++)
            {
                var r = rl[i]; if (r.Text.Replace('\ufffc', ' ').Trim().Length == 0) continue;
                int off = 0; if (r.NumId != null && r.Label.Length > 0) while (off < r.Text.Length && (r.Text[off] == ' ' || r.Text[off] == '\t')) off++;
                var runs = new StringBuilder(); string cur = null; var acc = new StringBuilder(); double sz = 0; var cache = new Dictionary<XmlElement, Dictionary<string, string>>();
                Action flush = () => { if (acc.Length > 0) { if (runs.Length > 0) runs.Append(","); runs.Append("[" + J(acc.ToString()) + "," + cur + "]"); acc.Clear(); } };
                for (int k = off; k < r.Chars.Count; k++)
                {
                    var c = r.Chars[k]; Dictionary<string, string> q;
                    if (!cache.TryGetValue(c.Run, out q)) { q = ResolveR(R, r, Kid(c.Run, "rPr"), null); cache[c.Run] = q; }
                    double z = Int(q["sz"]) / 2.0; if (z > sz) sz = z;
                    string key = ((q["b"] == "1" ? 1 : 0) + (q["i"] == "1" ? 2 : 0) + (ULine(q["u"]) ? 4 : 0) + (q["vertAlign"] == "superscript" ? 8 : q["vertAlign"] == "subscript" ? 16 : 0) + (q["strike"] == "1" ? 32 : 0)).ToString() + "," + J(ColorHex(q["color"])) + "," + J(ThemeFont(R, q["f.a"])) + "," + z.ToString(ci) + "," + J(q["highlight"]);
                    if (key != cur) { flush(); cur = key; }
                    acc.Append(c.C == '\t' || c.C == '\n' || c.C == '\f' || c.C == '\v' ? ' ' : c.C == '\ufffc' ? ' ' : c.C);
                }
                flush();
                string kind = KindOf(R, r), lab = r.NumId != null ? r.Label.Trim() : "", olab = lab, otx = null; int op = Int(r.PP["ind.l"]) + Int(r.PP["ind.fl"]), oty = 0;
                if (ol != null)
                {
                    var o = ol[i]; op = Int(o.PP["ind.l"]) + Int(o.PP["ind.fl"]); string core = o.Text;
                    if (o.NumId != null && o.Label.Length > 0) olab = o.Label.Trim();
                    else { var mm = MkRx.Match(o.Text); if (mm.Success && !(kind == "P" || kind[0] == 'H' || kind == "T")) { olab = mm.Value.Trim(); core = o.Text.Substring(mm.Length); oty = 1; } else olab = ""; }
                    if (Key(core) != Key(r.Text)) otx = core.Replace('\t', ' ').Trim();
                }
                int cell = 0; for (var x = r.P.ParentNode; x != null; x = x.ParentNode) if (x.LocalName == "tc") { if (!cells.TryGetValue(x, out cell)) { cell = cells.Count + 1; cells[x] = cell; } break; }
                string shd; r.PP.TryGetValue("shd", out shd);
                Func<PInfo, bool> gap = x => { var g = x.NumId != null && x.Label.Length > 0 ? null : MkRx.Match(x.Text); return g != null && g.Success && g.Value.TrimStart().Contains("\t"); };   // a typed number followed by a tab
                Func<PInfo, Pkg, string> pp = (x, K) => { var lead = new string(x.Text.TakeWhile(ch => ch == '\t' || ch == ' ').ToArray()); string sf = ""; if (x.NumId != null) { var su = Kid(K.Lvl(x.NumId, x.Ilvl), "suff"); sf = x.Label.Length == 0 ? "" : su == null ? "tab" : A(su, "val"); }
                    string sa; return "[" + x.PP["ind.l"] + "," + x.PP["ind.fl"] + "," + x.PP["ind.r"] + "," + Twips(x.PP["eff.b"]) + "," + Twips(x.PP["eff.a"]) + "," + x.PP["sp.l"] + "," + J(x.PP["sp.lr"]) + "," + J(x.PP["jc"]) + "," + J(x.PP.TryGetValue("tabs", out sa) ? sa : "") + "," + J(lead) + "," + J(sf) + "]"; };
                sb.Append((first ? "" : ",") + "{\"m\":" + i + ",\"k\":" + J(kind) + ",\"f\":" + J(NumKind(R, r)) + ",\"lab\":" + J(lab) + ",\"olab\":" + J(olab) + ",\"r\":[" + runs + "],\"sz\":" + sz.ToString(ci)
                    + ",\"pp\":" + pp(r, R) + (ol != null ? ",\"opp\":" + pp(ol[i], O) + (gap(ol[i]) ? ",\"og\":1" : "") : "") + (gap(r) ? ",\"tg\":1" : "") + ",\"nl\":" + (r.NumId != null && r.Label.Length > 0 ? "[" + ((r.LabelR["b"] == "1" ? 1 : 0) + (r.LabelR["i"] == "1" ? 2 : 0) + (ULine(r.LabelR["u"]) ? 4 : 0) + (r.LabelR["vertAlign"] == "superscript" ? 8 : r.LabelR["vertAlign"] == "subscript" ? 16 : 0) + (r.LabelR["strike"] == "1" ? 32 : 0)) + "," + J(ColorHex(r.LabelR["color"])) + "," + J(ThemeFont(R, r.LabelR["f.a"])) + "," + (Int(r.LabelR["sz"]) / 2.0).ToString(ci) + "]" : "null") + ",\"op\":" + op + (oty == 1 ? ",\"ty\":1" : "") + (r.PP["jc"] == "center" ? ",\"c\":1" : "") + (string.IsNullOrEmpty(shd) ? "" : ",\"bar\":1") + (r.PP["pBdr.bottom"] != "" ? ",\"ln\":1" : "") + (cell > 0 ? ",\"cell\":" + cell : "")
                    + (otx != null ? ",\"ot\":" + J(otx) : "") + (pages != null && i < pages.Length ? ",\"pg\":" + pages[i] : "") + "}");
                first = false;
            }
            return sb.Append("]}").ToString();
        }
        // what every list line shows now: main paragraph number -> number / bullet
        public static Dictionary<int, string> ShownNumbers(string path)
        {
            var R = Pkg.Load(path); var l = ReadPart(R, R.Get("word/document.xml")); Labels(R, l); var d = new Dictionary<int, string>();
            foreach (var p in l) if (p.Main >= 0 && p.NumId != null && p.Label.Length > 0) d[p.Main] = p.Label.Trim();
            return d;
        }
        // makes the list lines show exactly these numbers (a line that would show another one starts its list there). Returns the lines that could not be set.
        // lines that different programs may number differently (their level so far only had deeper lines under it)
        public static List<int> UnsureNumbers(string path)
        {
            var R = Pkg.Load(path); var l = ReadPart(R, R.Get("word/document.xml")); Labels(R, l);
            return l.Where(p => p.Main >= 0 && p.Unsure && p.Label.Any(char.IsLetterOrDigit) && NumKind(R, p) != "bul" && NumKind(R, p) != "oth").Select(p => p.Main).ToList();
        }
        public static List<int> SetNumbers(string path, Dictionary<int, string> want)
        {
            var R = Pkg.Load(path); var bad = new List<int>(); bool dirty = false;
            for (int round = 0; round < 1500; round++)
            {
                R.Reindex(); var l = ReadPart(R, R.Get("word/document.xml")); Labels(R, l); PInfo hit = null; string w = null;
                foreach (var p in l)
                {
                    if (p.Main < 0 || p.NumId == null || p.Label.Length == 0 || bad.Contains(p.Main) || !want.TryGetValue(p.Main, out w)) continue;
                    if (Key(p.Label) == Key(w) && !p.Unsure) continue;
                    var k = NumKind(R, p); if (k == "bul" || k == "oth") { bad.Add(p.Main); continue; }
                    hit = p; break;
                }
                if (hit == null) break;
                // the paragraph carries its own list number (it may come from the style)
                var pPr = PPrOf(hit.P); var np = Kid(pPr, "numPr");
                if (np == null || Kid(np, "numId") == null) { if (np == null) { np = NewW(hit.P.OwnerDocument, "numPr"); Insert(pPr, np, PPrOrder); } np.RemoveAll(); var il = NewW(hit.P.OwnerDocument, "ilvl"); SetA(il, "val", hit.Ilvl.ToString()); np.AppendChild(il); var ni = NewW(hit.P.OwnerDocument, "numId"); SetA(ni, "val", hit.NumId); np.AppendChild(ni); }
                try { MakeNumberFix(R, hit, w, l)(); dirty = true; } catch { bad.Add(hit.Main); }
            }
            if (dirty) { R.Dirty.Add("word/document.xml"); R.Dirty.Add("word/numbering.xml"); R.Save(path); }
            return bad;
        }
        // ---------------------------------------------------------- levels by position (version 7.9)
        // The ladder (I, A, 1, a, i) gives the first level of a section. After that a mark that is already open keeps its level and a new mark goes
        // one level below the line it stands under: a missing step leaves no gap, and a 1. under iv. is not taken for the outer 1. 2. 3.
        class Step { public string K; public double X; public int L; public int Last; }
        static string[] MarkKinds(List<MLine> L)
        {
            var o = new string[L.Count]; var last = new Dictionary<string, int>();
            Func<MLine, string> core = m => (m.Lab ?? "").Trim().Trim('(', ')', '.', ' ');
            for (int i = 0; i < L.Count; i++)
            {
                var m = L[i]; if (Starts(m.Rule, 'H') || m.Rule == "T") { last.Clear(); continue; }
                if (!Starts(m.Rule, 'L') || m.Table) continue;
                if (m.Mk == "bul") { o[i] = "*"; continue; }
                string c = core(m); if (c.Length == 0) continue; string p = m.Lab.Trim().StartsWith("(") ? "(" : ""; int v;
                if (int.TryParse(c, out v)) { o[i] = p + "1"; m.Val = v; last[o[i]] = v; continue; }
                if (!c.All(q => q >= 'a' && q <= 'z') && !c.All(q => q >= 'A' && q <= 'Z')) continue;
                bool up = char.IsUpper(c[0]); string kl = p + (up ? "A" : "a"), kr = p + (up ? "I" : "i"); int ll, lr; if (!last.TryGetValue(kl, out ll)) ll = -9; if (!last.TryGetValue(kr, out lr)) lr = -9;
                int rom = c.ToLowerInvariant().All(q => "ivxlcdm".IndexOf(q) >= 0) ? RomanVal(c) : 0; int let = c.Length == 1 ? char.ToLowerInvariant(c[0]) - 96 : 0;
                string nx = i + 1 < L.Count ? core(L[i + 1]).ToLowerInvariant() : "";
                bool isR = rom > 0 && (let == 0 || lr == rom - 1 || rom == 1 && (ll != let - 1 || nx == "ii"));
                if (!isR && let == 0) continue;
                o[i] = isR ? kr : kl; m.Val = isR ? rom : let; last[o[i]] = m.Val;
            }
            return o;
        }
        static int Rank(string k) { int n = Array.IndexOf(new[] { "I", "A", "1", "a", "i", "(a", "(i", "(1" }, k); return n < 0 ? 9 : n; }
        // an outline: I., II. with A. under them
        public static bool IsOutline(List<MLine> L)
        {
            var K = MarkKinds(L); int n = 0; string was = ""; for (int i = 0; i < L.Count; i++) { if (K[i] == null || K[i] == "*") continue; if (was == "I" && K[i] == "A") n++; was = K[i]; }
            return n >= 2;
        }
        // sets Want (L1..L9) on every list line; Why = "ask" on a 1. that may belong under the line above it
        public static int Positions(List<MLine> L)
        {
            var K = MarkKinds(L); var st = new List<Step>(); int n = 0, was = 0, now = 0; MLine prev = null;
            for (int i = 0; i < L.Count; i++)
            {
                var m = L[i]; m.Want = m.Rule; m.Why = "";
                if (Starts(m.Rule, 'H') || m.Rule == "T") { st.Clear(); was = now = 0; prev = null; continue; }
                if (K[i] == null) continue;
                int t = Int(m.Rule.Substring(1)); if (t < 1) continue; string k = K[i]; double x = m.X;
                if (k == "*")
                {
                    // a bullet moves together with the numbered line it stands under
                    int q = was > 0 && t > was ? t - was + now : t; if (q != t) { m.Want = "L" + q; n++; }
                    while (st.Count > 0 && st[st.Count - 1].L >= q) st.RemoveAt(st.Count - 1);
                    st.Add(new Step { K = "*" + m.Lab, X = x, L = q }); prev = m; continue;
                }
                int hit = -1; for (int z = st.Count - 1; z >= 0 && hit < 0; z--) if (st[z].K == k && Math.Abs(st[z].X - x) <= 120) hit = z;
                if (hit < 0 && st.Count > 0 && !(x > st[st.Count - 1].X + 120)) for (int z = st.Count - 1; z >= 0 && hit < 0; z--) if (st[z].K == k) hit = z;
                // indents that do not fit: E. after D. goes on with the same list, and the first A. right after I. stands under it
                if (hit < 0) for (int z = st.Count - 1; z >= 0 && hit < 0; z--) if (st[z].K == k && m.Val == st[z].Last + 1) hit = z;
                bool under = hit < 0 && m.Val == 1 && st.Count > 0 && Rank(k) < 5 && Rank(k) == Rank(st[st.Count - 1].K) + 1;
                if (hit >= 0)
                {
                    if (m.Val == 1 && st[hit].Last > 0 && hit < st.Count - 1 && prev != null && prev.Text.TrimEnd().EndsWith(":")) m.Why = "ask";
                    st.RemoveRange(hit + 1, st.Count - hit - 1);
                }
                else
                {
                    while (st.Count > 0 && !under) { var e = st[st.Count - 1]; if (x > e.X + 120 || Math.Abs(x - e.X) <= 120 && (e.K[0] == '*' || Rank(k) > Rank(e.K))) break; st.RemoveAt(st.Count - 1); }
                    st.Add(new Step { K = k, X = x, L = st.Count > 0 ? Math.Min(9, st[st.Count - 1].L + 1) : t });
                }
                var c = st[st.Count - 1]; c.Last = m.Val; was = t; now = c.L; prev = m; if (c.L != t) { m.Want = "L" + c.L; n++; }
            }
            return n;
        }
        static bool CanGo(XmlNode x) { var n = x.LocalName; if (n == "br") { var t = A((XmlElement)x, "type"); return t != "page" && t != "column"; } return n == "t" || n == "tab" || n == "ptab" || n == "sym" || n == "cr" || n == "noBreakHyphen"; }
        static List<string> WordBits(string s) { return System.Text.RegularExpressions.Regex.Matches(s, @"[\p{L}\p{Nd}]+|[\s\S]").Cast<System.Text.RegularExpressions.Match>().Select(m => m.Value).ToList(); }
        // the parts that differ between the line in the file and the new words, word by word: from, to (in the file), from, to (in the new words)
        static List<int[]> Hunks(string old, int off, string text, Func<char, char> n)
        {
            var res = new List<int[]>(); Func<string, string> flat = s => new string(s.Select(n).ToArray());
            int a = 0; while (off + a < old.Length && a < text.Length && n(old[off + a]) == n(text[a])) a++;
            int z = 0; while (z < old.Length - off - a && z < text.Length - a && n(old[old.Length - 1 - z]) == n(text[text.Length - 1 - z])) z++;
            int oa = off + a, oz = old.Length - z, ta = a, tz = text.Length - z; if (oa == oz && ta == tz) return res;
            var O = WordBits(flat(old.Substring(oa, oz - oa))); var T = WordBits(flat(text.Substring(ta, tz - ta)));
            if (O.Count == 0 || T.Count == 0 || (long)O.Count * T.Count > 4000000) { res.Add(new[] { oa, oz, ta, tz }); return res; }
            var L = new int[O.Count + 1, T.Count + 1];
            for (int i = O.Count - 1; i >= 0; i--) for (int j = T.Count - 1; j >= 0; j--) L[i, j] = O[i] == T[j] ? L[i + 1, j + 1] + 1 : Math.Max(L[i + 1, j], L[i, j + 1]);
            int x = 0, y = 0, po = oa, pt = ta; int[] cur = null;
            while (x < O.Count || y < T.Count)
            {
                if (x < O.Count && y < T.Count && O[x] == T[y]) { if (cur != null) { res.Add(cur); cur = null; } po += O[x].Length; pt += T[y].Length; x++; y++; continue; }
                if (cur == null) cur = new[] { po, po, pt, pt };
                if (y >= T.Count || x < O.Count && L[x + 1, y] >= L[x, y + 1]) { po += O[x].Length; x++; cur[1] = po; } else { pt += T[y].Length; y++; cur[3] = pt; }
            }
            if (cur != null) res.Add(cur);
            return res;
        }
        // changes only the words that differ, so bold / italic parts of the line keep their look
        public static bool SetText(string path, int main, string text, string lead)
        {
            var R = Pkg.Load(path); var pi = MainParas(R).FirstOrDefault(q => q.Main == main); if (pi == null) return false;
            Func<char, char> n = c => c == '\t' || c == '\n' || c == '\u00a0' || c == '\f' || c == '\v' || c == '\ufffc' ? ' ' : c;
            string old = pi.Text; int off = 0; if (pi.NumId != null && pi.Label.Length > 0) while (off < old.Length && (old[off] == ' ' || old[off] == '\t')) off++;
            if (!string.IsNullOrEmpty(lead) && off == 0)      // its number was just turned into typed text: only the words after it are changed
            {
                int q = 0; while (q < old.Length && char.IsWhiteSpace(old[q])) q++;
                if (string.CompareOrdinal(old, q, lead, 0, lead.Length) == 0) { off = q + lead.Length; while (off < old.Length && (old[off] == ' ' || old[off] == '\t')) off++; }
            }
            // only the words that differ are touched: a tab, picture or link elsewhere in the line is never in the way
            var hk = Hunks(old, off, text, n);
            foreach (var h in hk) for (int i = h[0]; i < h[1]; i++) if (!CanGo(pi.Chars[i].Src)) return false;     // a picture, note mark or page break is never removed here
            var all = pi.Chars.Select(q => q.Src).OfType<XmlElement>().Where(q => q.LocalName == "t").Distinct().ToList();
            for (int x = hk.Count - 1; x >= 0; x--)
            {
                int from = hk[x][0], to = hk[x][1]; string mid = text.Substring(hk[x][2], hk[x][3] - hk[x][2]).Replace('\u00a0', ' ');
                XmlElement host = null; int pos = 0; Func<int, bool> isT = q => q >= 0 && q < pi.Chars.Count && pi.Chars[q].Src.LocalName == "t";
                if (mid.Length > 0)
                {
                    int f = -1; for (int i = from; i < to && f < 0; i++) if (isT(i)) f = i;
                    if (f >= 0) { host = (XmlElement)pi.Chars[f].Src; pos = pi.Chars[f].Off; }
                    else if (from > off && isT(from - 1)) { host = (XmlElement)pi.Chars[from - 1].Src; pos = pi.Chars[from - 1].Off + 1; }
                    else if (isT(to)) { host = (XmlElement)pi.Chars[to].Src; pos = pi.Chars[to].Off; }
                    else
                    {
                        int k = from > 0 ? from - 1 : to; if (k >= pi.Chars.Count) return false;
                        var nb = (XmlElement)pi.Chars[k].Src; if (nb.ParentNode == null || nb.ParentNode.LocalName != "r") return false;
                        host = NewW(nb.OwnerDocument, "t"); if (from > 0) nb.ParentNode.InsertAfter(host, nb); else nb.ParentNode.InsertBefore(host, nb); all.Add(host);
                    }
                }
                for (int i = to - 1; i >= from; i--) { var c = pi.Chars[i]; var t = (XmlElement)c.Src; if (t.LocalName == "t") t.InnerText = t.InnerText.Remove(c.Off, 1); else if (t.ParentNode != null) t.ParentNode.RemoveChild(t); }
                if (host != null) host.InnerText = host.InnerText.Insert(Math.Min(pos, host.InnerText.Length), mid);
            }
            foreach (var t in all) t.SetAttribute("space", "http://www.w3.org/XML/1998/namespace", "preserve");
            R.Dirty.Add("word/document.xml"); R.Save(path); return true;
        }
        // the words of every paragraph, before and after: only the lines in newText may differ (and then only to that text). Returns the first line that breaks this, or -1
        public static int WordsKept(string before, string after, Dictionary<int, string> newText)
        {
            var O = Pkg.Load(before); var ol = MainParas(O); var R = Pkg.Load(after); var rl = MainParas(R); if (ol.Count != rl.Count) return 0;
            for (int i = 0; i < ol.Count; i++)
            {
                bool oL = ol[i].NumId != null && ol[i].Label.Length > 0, rL = rl[i].NumId != null && rl[i].Label.Length > 0;
                string a = ol[i].Text, b = rl[i].Text; string w; if (newText.TryGetValue(i, out w)) { a = w; b = b.Replace("\ufffc", ""); if (!rL && oL) b = MkRx.Replace(b, "", 1); if (Key(a.Replace('\u00a0', ' ')) != Key(b.Replace('\u00a0', ' ')) && Key(MkRx.Replace(a, "", 1)) != Key(b)) return i; continue; }
                if (Key(a) == Key(b)) continue;
                if (!oL && rL && Key(MkRx.Replace(a, "", 1)) == Key(b)) continue;      // a typed number became a list number
                if (oL && !rL && Key(a) == Key(MkRx.Replace(b, "", 1))) continue;      // a list number became typed text
                if (oL && !rL && Key(ol[i].Label + a) == Key(b)) continue;             // the same for a number like 1.1
                return i;
            }
            return -1;
        }
        // the parts of the table style that reach this line, weakest first: whole table, bands, first / last column, first / last row, corners (version 6.9)
        static List<XmlElement> TableParts(Pkg pk, PInfo pi)
        {
            if (pi.TabS != null) return pi.TabS;
            var o = new List<XmlElement>(); pi.TabS = o; XmlElement tc = null, tr = null, tbl = null;
            for (var x = pi.P.ParentNode as XmlElement; x != null; x = x.ParentNode as XmlElement) { if (x.LocalName == "tc" && tc == null) tc = x; else if (x.LocalName == "tr" && tr == null) tr = x; else if (x.LocalName == "tbl") { tbl = x; break; } else if (x.LocalName == "txbxContent") break; }
            if (tbl == null || tr == null || tc == null) return o;
            var tp = Kid(tbl, "tblPr"); var ts = Kid(tp, "tblStyle"); if (ts == null) return o;
            var chain = pk.StyleChain(A(ts, "val")); if (chain.Count == 0) return o;
            var lk = Kid(tp, "tblLook"); int bits = 0; string h = lk == null ? null : A(lk, "val"); if (h != null) int.TryParse(h, System.Globalization.NumberStyles.HexNumber, System.Globalization.CultureInfo.InvariantCulture, out bits);
            Func<string, int, bool> on = (n, b) => { var v = lk == null ? null : A(lk, n); return v != null ? OnOffVal(v) == "1" : (bits & b) != 0; };
            bool fr = on("firstRow", 0x20), lr = on("lastRow", 0x40), fc = on("firstColumn", 0x80), lc = on("lastColumn", 0x100), hb = !on("noHBand", 0x200), vb = !on("noVBand", 0x400);
            var rows = tbl.ChildNodes.Cast<XmlNode>().Where(q => q.LocalName == "tr").ToList(); var cols = tr.ChildNodes.Cast<XmlNode>().Where(q => q.LocalName == "tc").ToList(); int ri = rows.IndexOf(tr), ci = cols.IndexOf(tc);
            bool isF = fr && ri == 0, isL = lr && ri == rows.Count - 1 && ri > 0, isA = fc && ci == 0, isZ = lc && ci == cols.Count - 1 && ci > 0; int rb = 1, cb = 1;
            foreach (var s in chain) { var sp = Kid(s, "tblPr"); var a = Kid(sp, "tblStyleRowBandSize"); if (a != null) rb = Math.Max(1, Int(A(a, "val") ?? "1")); a = Kid(sp, "tblStyleColBandSize"); if (a != null) cb = Math.Max(1, Int(A(a, "val") ?? "1")); }
            var want = new List<string>(); want.Add("wholeTable");
            if (vb && !isA && !isZ && ci >= 0) want.Add(((ci - (fc ? 1 : 0)) / cb) % 2 == 0 ? "band1Vert" : "band2Vert");
            if (hb && !isF && !isL && ri >= 0) want.Add(((ri - (fr ? 1 : 0)) / rb) % 2 == 0 ? "band1Horz" : "band2Horz");
            if (isA) want.Add("firstCol"); if (isZ) want.Add("lastCol"); if (isF) want.Add("firstRow"); if (isL) want.Add("lastRow");
            if (isF && isA) want.Add("nwCell"); if (isF && isZ) want.Add("neCell"); if (isL && isA) want.Add("swCell"); if (isL && isZ) want.Add("seCell");
            o.AddRange(chain); foreach (var w in want) foreach (var s in chain) foreach (var k in Kids(s)) if (k.LocalName == "tblStylePr" && A(k, "type") == w) o.Add(k);
            return o;
        }
        // ================================================================ headings made on the page (version 6.9)
        // a line that became a heading, the title or normal text keeps the look it had: every run is compared with the same run in the file before the change
        // (style and character style together, Word's own defaults included) and what the new style changed is written on the run. labels = number now typed in front.
        // fix = false only looks: the numbers of the lines that still look different ("line|what") are returned
        public static List<string> HeadLook(string before, string path, Dictionary<int, string> labels, bool fix)
        {
            var bad = new List<string>(); var O = Pkg.Load(before); var ol = MainParas(O); var R = Pkg.Load(path); var all = ReadPart(R, R.Get("word/document.xml")); Fill(R, all);
            var by = new Dictionary<int, PInfo>(); foreach (var q in all) if (q.Main >= 0) by[q.Main] = q;
            Func<char, char> n = c => c == '\t' || c == '\u00a0' ? ' ' : c; bool dirty = false;
            foreach (var kv in labels)
            {
                PInfo r; if (!by.TryGetValue(kv.Key, out r) || kv.Key >= ol.Count) continue; var o = ol[kv.Key]; int off = r.Chars.Count - o.Chars.Count, lab = kv.Value.Length;
                bool same = off >= 0; for (int i = 0; same && i < o.Chars.Count; i++) if (n(o.Chars[i].C) != n(r.Chars[i + off].C)) same = false;
                if (!same) { bad.Add(kv.Key + "|words"); continue; }
                var done = new HashSet<string>();
                for (int i = 0; i < r.Chars.Count; )
                {
                    var run = r.Chars[i].Run; int j = i; while (j < r.Chars.Count && r.Chars[j].Run == run) j++;
                    Dictionary<string, string> want = null; string chars = "";
                    if (i >= off) { want = ResolveR(O, o, Kid(o.Chars[i - off].Run, "rPr"), null); for (int k = i; k < j; k++) chars += r.Chars[k].C; }
                    else if (i < lab && o.NumId != null && o.LabelR != null) { want = o.LabelR; chars = kv.Value; }
                    if (want != null)
                    {
                        var have = ResolveR(R, r, Kid(run, "rPr"), null); var dk = DiffKeys(want, have, chars);
                        if (fix && TableParts(R, r).Count > 0) { var own = new Dictionary<string, string>(); ApplyRPr(own, Kid(run, "rPr"), null, false); var tt = new Dictionary<string, string>(); foreach (var t in TableParts(R, r)) ApplyRPr(tt, Kid(t, "rPr"), null, false); foreach (var k in tt.Keys) if (ToggleSet.Contains(k) && !own.ContainsKey(k) && !dk.Contains(k)) dk.Add(k); }
                        if (fix && dk.Count > 0)
                            foreach (var g in new[] { new[] { "f.a", "f.h", "f.e", "f.c" }, new[] { "b", "bCs" }, new[] { "i", "iCs" }, new[] { "sz", "szCs" } })      // the parts that belong together are written together
                                if (g.Any(k => dk.Contains(k))) foreach (var k in g) { string x, y; if (!dk.Contains(k) && want.TryGetValue(k, out x) && have.TryGetValue(k, out y) && x != y) dk.Add(k); }
                        if (dk.Count > 0) { if (fix) { WriteR(RPrOf(run), want, dk); dirty = true; } else foreach (var k in dk) done.Add(RName(k)); }
                    }
                    i = j;
                }
                if (!fix)
                {
                    foreach (var k in new[] { "jc", "ind.l", "ind.fl", "ind.r", "eff.b", "eff.a", "sp.l", "sp.lr", "shd" }) { string x, y; o.PP.TryGetValue(k, out x); r.PP.TryGetValue(k, out y); if ((x ?? "") != (y ?? "")) done.Add(k == "shd" ? "shading" : k == "jc" ? "alignment" : k.StartsWith("ind") ? "indent" : "spacing"); }
                    if (done.Count > 0) bad.Add(kv.Key + "|" + string.Join(", ", done.ToArray()));
                }
            }
            if (dirty) { R.Dirty.Add("word/document.xml"); R.Save(path); }
            return bad;
        }
        // ================================================================ paragraph and format changes made on the page (version 6.8)
        // everything is written on the line itself, so no other line changes. One LookEdit per line.
        static string ThemeFont(Pkg pk, string v)
        {
            if (v == null || !v.StartsWith("t:")) return v ?? "";
            var th = pk.Get("word/theme/theme1.xml"); if (th == null) return "";
            string t = v.Substring(2), group = t.StartsWith("major", StringComparison.Ordinal) ? "majorFont" : "minorFont", part = t.EndsWith("EastAsia", StringComparison.Ordinal) ? "ea" : t.EndsWith("Bidi", StringComparison.Ordinal) ? "cs" : "latin";
            foreach (XmlNode g in th.GetElementsByTagName("*")) if (g.LocalName == group) foreach (XmlNode k in g.ChildNodes) { var e = k as XmlElement; if (e != null && e.LocalName == part) return e.GetAttribute("typeface"); }
            return "";
        }
        static bool PicFont(string f) { f = (f ?? "").ToLowerInvariant(); return f.StartsWith("symbol") || f.StartsWith("wingdings") || f.StartsWith("webdings") || f.StartsWith("zapfdingbats") || f.StartsWith("mt extra"); }
        static string ColorHex(string c) { var v = (c ?? "auto").Split('|')[0]; return v == "" ? "auto" : v == "auto" ? v : v.ToUpperInvariant(); }
        static bool ULine(string u) { return !string.IsNullOrEmpty(u) && u != "none"; }
        static string Twips(string v) { if (v == "auto") return "280"; if (v.StartsWith("L")) return (Int(v.Substring(1)) * 240 / 100).ToString(); return Int(v).ToString(); }
        // what has to be written so that a run with the look `have` gets the look chosen on the page: "flags \t colour \t font \t size"
        static Dictionary<string, string> LookDiff(Pkg pk, Dictionary<string, string> have, string look, bool noFont)
        {
            var w = new Dictionary<string, string>(); var a = look.Split('\t'); int f = Int(a[0]);
            string b = (f & 1) != 0 ? "1" : "0", it = (f & 2) != 0 ? "1" : "0", st = (f & 32) != 0 ? "1" : "0";
            if (have["b"] != b) { w["b"] = b; w["bCs"] = b; }
            if (have["i"] != it) { w["i"] = it; w["iCs"] = it; }
            if (have["strike"] != st) w["strike"] = st;
            if (ULine(have["u"]) != ((f & 4) != 0)) w["u"] = (f & 4) != 0 ? "single" : "none";
            string va = (f & 8) != 0 ? "superscript" : (f & 16) != 0 ? "subscript" : "baseline", hv = have["vertAlign"] == "superscript" || have["vertAlign"] == "subscript" ? have["vertAlign"] : "baseline";
            if (va != hv) w["vertAlign"] = va;
            string c = a[1] == "auto" ? "auto" : a[1].ToUpperInvariant(); if (ColorHex(have["color"]) != c) w["color"] = c;
            string cur = ThemeFont(pk, have["f.a"]); if (!noFont && a[2] != "" && !PicFont(cur) && !string.Equals(cur, a[2], StringComparison.OrdinalIgnoreCase)) { w["f.a"] = a[2]; w["f.h"] = a[2]; w["f.c"] = a[2]; }
            double z; if (double.TryParse(a[3], System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out z) && z >= 1) { string sz = ((int)Math.Round(z * 2)).ToString(); if (have["sz"] != sz) { w["sz"] = sz; w["szCs"] = sz; } }
            return w;
        }
        static string DiffKey(Dictionary<string, string> d) { return string.Join(";", d.OrderBy(q => q.Key, StringComparer.Ordinal).Select(q => q.Key + "=" + q.Value).ToArray()); }
        static char Flat(char c) { return c == '\t' || c == '\n' || c == '\u00a0' || c == '\f' || c == '\v' || c == '\ufffc' ? ' ' : c; }
        // where the words shown on the page start in the paragraph (after its number or leading spaces), or -1
        static int WordsAt(PInfo r, string text)
        {
            var sb = new StringBuilder(); foreach (var ch in r.Text) sb.Append(Flat(ch)); string all = sb.ToString(); sb.Clear(); foreach (var ch in text) sb.Append(Flat(ch)); string t = sb.ToString();
            if (t.Length == 0) return -1; int off = 0; while (off < all.Length && (all[off] == ' ')) off++;
            if (string.CompareOrdinal(all, off, t, 0, t.Length) == 0 && off + t.Length <= all.Length) return off;
            return all.IndexOf(t, StringComparison.Ordinal);
        }
        // the look wanted for every character of the paragraph (null = leave it)
        static string[] Wanted(PInfo r, LookEdit e, int at)
        {
            var w = new string[r.Chars.Count];
            if (at >= 0) foreach (var s in e.Segs) { var p = s.Split(new[] { '\t' }, 3); int a = at + Int(p[0]), b = at + Int(p[1]); for (int i = Math.Max(0, a); i < b && i < w.Length; i++) w[i] = p[2]; }
            if (e.Num != "" && (r.NumId == null || r.Label.Length == 0)) { int end = at > 0 ? at : 0; for (int i = 0; i < end; i++) w[i] = e.Num; }     // a number that is typed text
            return w;
        }
        static void WriteRuns(Pkg pk, PInfo r, string[] want)
        {
            var d = r.P.OwnerDocument; int i = 0;
            while (i < r.Chars.Count)
            {
                var run = r.Chars[i].Run; int j = i; while (j < r.Chars.Count && r.Chars[j].Run == run) j++;
                var have = ResolveR(pk, r, Kid(run, "rPr"), null); var diffs = new Dictionary<string, Dictionary<string, string>>(); var key = new string[j - i];
                for (int k = i; k < j; k++) { var df = want[k] == null || r.Chars[k].C == '\ufffc' ? new Dictionary<string, string>() : LookDiff(pk, have, want[k], r.Chars[k].Src.LocalName == "sym"); var ks = DiffKey(df); key[k - i] = ks; diffs[ks] = df; }
                if (key.All(q => q == key[0])) { if (key[0] != "") WriteR(RPrOf(run), diffs[key[0]], diffs[key[0]].Keys.ToList()); i = j; continue; }
                // parts of the run differ: it is split, every part keeps the run's own settings
                var pieces = new List<KeyValuePair<string, List<XmlNode>>>();
                Action<string, XmlNode> add = (q, n) => { if (pieces.Count == 0 || pieces[pieces.Count - 1].Key != q) pieces.Add(new KeyValuePair<string, List<XmlNode>>(q, new List<XmlNode>())); pieces[pieces.Count - 1].Value.Add(n); };
                foreach (XmlNode n in run.ChildNodes.Cast<XmlNode>().ToList())
                {
                    var x = n as XmlElement; if (x == null || x.LocalName == "rPr") continue;
                    var mine = new List<int>(); for (int k = i; k < j; k++) if (r.Chars[k].Src == x) mine.Add(k);
                    if (mine.Count == 0) { add(pieces.Count > 0 ? pieces[pieces.Count - 1].Key : "", x); continue; }
                    if (x.LocalName != "t") { add(key[mine[0] - i], x); continue; }
                    string s = x.InnerText; int a = 0;
                    while (a < mine.Count) { int b = a; while (b < mine.Count && key[mine[b] - i] == key[mine[a] - i]) b++; var t = NewW(d, "t"); t.SetAttribute("xml:space", "preserve"); t.InnerText = s.Substring(a, b - a); add(key[mine[a] - i], t); a = b; }
                }
                foreach (var pc in pieces)
                {
                    var nr = (XmlElement)run.CloneNode(false); var old = Kid(run, "rPr"); if (old != null) nr.AppendChild(old.CloneNode(true));
                    foreach (var n in pc.Value) nr.AppendChild(n);
                    if (pc.Key != "") WriteR(RPrOf(nr), diffs[pc.Key], diffs[pc.Key].Keys.ToList());
                    run.ParentNode.InsertBefore(nr, run);
                }
                run.ParentNode.RemoveChild(run); i = j;
            }
        }
        static Dictionary<string, string> WantP(PInfo r, LookEdit e, HashSet<string> keys)
        {
            var w = new Dictionary<string, string>(r.PP); string v;
            if (e.P.ContainsKey("l") || e.P.ContainsKey("fl") || e.P.ContainsKey("r"))
            {
                if (e.P.TryGetValue("l", out v)) w["ind.l"] = v; if (e.P.TryGetValue("fl", out v)) w["ind.fl"] = v; if (e.P.TryGetValue("r", out v)) w["ind.r"] = v;
                w["ind.lc"] = "0"; w["ind.rc"] = "0"; w["ind.flc"] = "0"; keys.Add("ind.l");
                // a tab stop between the number and its text would stop the text before the place chosen on the page
                int l = Int(w["ind.l"]), n = l + Int(w["ind.fl"]); var t = ParseTabs(w["tabs"]); var drop = t.Keys.Where(q => q > n && q < l).ToList();
                if (r.NumId != null && r.Label.Length > 0 && drop.Count > 0) { foreach (var q in drop) t.Remove(q); w["tabs"] = TabsKey(t); keys.Add("tabs"); }
            }
            if (e.P.ContainsKey("sb") || e.P.ContainsKey("sa") || e.P.ContainsKey("ls") || e.P.ContainsKey("lr"))
            {
                if (e.P.TryGetValue("sb", out v)) w["eff.b"] = v; if (e.P.TryGetValue("sa", out v)) w["eff.a"] = v; if (e.P.TryGetValue("ls", out v)) w["sp.l"] = v; if (e.P.TryGetValue("lr", out v)) w["sp.lr"] = v; keys.Add("eff");
            }
            if (e.P.TryGetValue("jc", out v)) { w["jc"] = v; keys.Add("jc"); }
            return w;
        }
        public static List<string> SetLooks(string path, List<LookEdit> edits)
        {
            var bad = new List<string>(); var R = Pkg.Load(path); var all = ReadPart(R, R.Get("word/document.xml")); Fill(R, all);
            var by = new Dictionary<int, PInfo>(); foreach (var q in all) if (q.Main >= 0) by[q.Main] = q;
            var shared = new Dictionary<string, string>(); bool lists = false;
            foreach (var e in edits)
            {
                PInfo r; if (!by.TryGetValue(e.Main, out r)) { bad.Add(e.Main + "|line"); continue; }
                try
                {
                    if (e.P.Count > 0) { var ks = new HashSet<string>(); var w = WantP(r, e, ks); WriteP(r, w, ks, new Dictionary<string, XmlElement>()); }
                    int at = e.Text == "" ? -1 : WordsAt(r, e.Text); if (e.Segs.Count > 0 && at < 0) bad.Add(e.Main + "|words");
                    if ((e.Segs.Count > 0 && at >= 0) || (e.Num != "" && (r.NumId == null || r.Label.Length == 0))) WriteRuns(R, r, Wanted(r, e, at));
                    if (e.Num != "" && r.NumId != null && r.Label.Length > 0) lists |= WriteNumberLook(R, r, e.Num, all, edits, shared);
                }
                catch (Exception x) { bad.Add(e.Main + "|" + x.Message); }
            }
            R.Dirty.Add("word/document.xml"); if (lists) R.Dirty.Add("word/numbering.xml"); R.Save(path); return bad;
        }
        // the look of a list number: on the paragraph mark; where the list level itself says otherwise, the line gets a list of its own (same number, same place)
        static bool WriteNumberLook(Pkg R, PInfo r, string look, List<PInfo> all, List<LookEdit> edits, Dictionary<string, string> shared)
        {
            bool pic = NumKind(R, r) == "bul"; var d = LookDiff(R, r.LabelR, look, pic); if (d.Count == 0) return false;
            var m = Ensure(PPrOf(r.P), "rPr", PPrOrder); WriteR(m, d, d.Keys.ToList());
            var lvl = R.Lvl(r.NumId, r.Ilvl); var lr = Kid(lvl, "rPr"); if (lr == null) return false;
            var lv = new Dictionary<string, string>(); ApplyRPr(lv, lr, null, false); var over = d.Keys.Where(k => lv.ContainsKey(k) && lv[k] != d[k]).ToList(); if (over.Count == 0) return false;
            string ab = R.AbsId(r.NumId), id = r.NumId + "/" + r.Ilvl + "/" + DiffKey(d); string own;
            if (shared.TryGetValue(id, out own))      // a line before it, from the same list and with the same change, already has the copy
            {
                var np = Ensure(PPrOf(r.P), "numPr", PPrOrder); np.RemoveAll(); var il = NewW(r.P.OwnerDocument, "ilvl"); SetA(il, "val", r.Ilvl.ToString()); np.AppendChild(il); var ni = NewW(r.P.OwnerDocument, "numId"); SetA(ni, "val", own); np.AppendChild(ni); return true;
            }
            var users = all.Where(q => q.NumId != null && q.Ilvl == r.Ilvl && R.AbsId(q.NumId) == ab).ToList(); var same = new HashSet<int>(edits.Where(q => q.Num == look).Select(q => q.Main));
            if (!users.All(q => q.Main >= 0 && same.Contains(q.Main))) { string was = r.NumId; Isolate(R, r); shared[id] = r.NumId; lr = Kid(R.Lvl(r.NumId, r.Ilvl), "rPr"); }
            foreach (var k in over) RemoveRKey(lr, k);
            return true;
        }
        // one key per line: place, spacing, number and look. Two files (or two moments) are compared with it
        public static string[] LookKeys(string path)
        {
            var R = Pkg.Load(path); return MainParas(R).Select(p =>
            {
                var sb = new StringBuilder(); foreach (var k in PKeys) { if (k.StartsWith("sp.b") || k.StartsWith("sp.a") || k == "contextualSpacing") continue; sb.Append(p.PP[k]).Append('|'); }
                sb.Append(p.PP["eff.b"]).Append('|').Append(p.PP["eff.a"]).Append('|').Append(p.Label).Append('|').Append(p.Suff).Append('|').Append(p.LabelSig).Append('|'); string last = null; foreach (var c in p.Chars) { if (c.Sig != last) { sb.Append('{').Append(c.Sig).Append('}'); last = c.Sig; } sb.Append(c.C); } return sb.ToString();
            }).ToArray();
        }
        // the lines whose saved look is not the one chosen on the page: "line|what"
        public static List<string> LooksWrong(string path, List<LookEdit> edits)
        {
            var bad = new List<string>(); var R = Pkg.Load(path); var l = MainParas(R);
            foreach (var e in edits)
            {
                if (e.Main < 0 || e.Main >= l.Count) { bad.Add(e.Main + "|line"); continue; } var r = l[e.Main]; string v;
                if ((e.P.TryGetValue("l", out v) && r.PP["ind.l"] != v) || (e.P.TryGetValue("fl", out v) && r.PP["ind.fl"] != v) || (e.P.TryGetValue("r", out v) && r.PP["ind.r"] != v)) bad.Add(e.Main + "|indent");
                if ((e.P.TryGetValue("sb", out v) && r.PP["eff.b"] != v) || (e.P.TryGetValue("sa", out v) && r.PP["eff.a"] != v) || (e.P.TryGetValue("ls", out v) && r.PP["sp.l"] != v) || (e.P.TryGetValue("lr", out v) && r.PP["sp.lr"] != v)) bad.Add(e.Main + "|spacing");
                if (e.P.TryGetValue("jc", out v) && r.PP["jc"] != v) bad.Add(e.Main + "|alignment");
                int at = e.Text == "" ? -1 : WordsAt(r, e.Text); var w = Wanted(r, e, at); bool off = e.Segs.Count > 0 && at < 0; XmlElement run = null; Dictionary<string, string> h = null;
                for (int i = 0; i < w.Length && !off; i++) { if (w[i] == null || r.Chars[i].C == '\ufffc') continue; if (r.Chars[i].Run != run) { run = r.Chars[i].Run; h = ResolveR(R, r, Kid(run, "rPr"), null); } if (LookDiff(R, h, w[i], r.Chars[i].Src.LocalName == "sym").Count > 0) off = true; }
                if (off) bad.Add(e.Main + "|format");
                if (e.Num != "" && r.NumId != null && r.Label.Length > 0 && LookDiff(R, r.LabelR, e.Num, NumKind(R, r) == "bul").Count > 0) bad.Add(e.Main + "|number format");
            }
            return bad;
        }
    }
}
'@

# the trained model itself: plain numbers, made from the team's finished files (not edited by hand)
$script:ModelText = @'
S4CMODEL|1|LOUT, 19 chapters, Dec 2026
classes|H1|H2|H3|L1|L2|L3|L4|L5|P|T
cols|style=Chapter_Title|style=LO_1_A|style=LO_1_B|style=LO_2|style=LO_3|style=LO_Head_Rom|style=LO_Shaded_line|style=Normal|style=Text|style=Text_numbered|style=heading 2|style=heading 3|orig=H1|orig=H2|orig=H3|orig=L1|orig=L2|orig=P|rule=H1|rule=H2|rule=H3|rule=H4|rule=L1|rule=L2|rule=L3|rule=L4|rule=L5|rule=P|mk=1|mk=A|mk=I|mk=a|mk=bul|mk=i|pstyle=-|pstyle=LO_1_A|pstyle=LO_1_B|pstyle=LO_2|pstyle=LO_3|pstyle=LO_3_a|pstyle=LO_4|pstyle=LO_Shaded_line|pstyle=Normal|pstyle=PK_BL_01|pstyle=Text|pstyle=Text_numbered|pstyle=heading 1|pstyle=heading 2|pstyle=heading 3|nstyle=-|nstyle=Chapter_Title|nstyle=LO_1_A|nstyle=LO_1_B|nstyle=LO_2|nstyle=LO_3|nstyle=LO_3_a|nstyle=LO_4|nstyle=LO_Head_Rom|nstyle=LO_Shaded_line|nstyle=Normal|nstyle=PK_BL_01|nstyle=Text|nstyle=Text_numbered|nstyle=heading 2|nstyle=heading 3|prule=-|prule=H1|prule=H2|prule=H3|prule=L1|prule=L2|prule=L3|prule=L4|prule=L5|prule=P|nrule=-|nrule=H1|nrule=H2|nrule=H3|nrule=L1|nrule=L2|nrule=L3|nrule=L4|nrule=L5|nrule=P|pmk=-|pmk=1|pmk=A|pmk=I|pmk=a|pmk=bul|pmk=i|nmk=-|nmk=1|nmk=A|nmk=a|nmk=bul|nmk=i|ph=-|ph=H1|ph=H2|ph=H3|ph=H4|pt=-|pt=a. complete all the student workbook activities for chapter #|pt=answers to assessment in action questions|pt=assessment in action|pt=chapter #|pt=enhancements|pt=group activities|pt=instructor directions|pt=knowledge objectives|pt=lecture|pt=lesson review|pt=medicine|pt=national ems education standard competencies|pt=post-lecture|pt=preparatory|pt=skills objectives|pt=support materials|pt=teaching tips|pt=unit activities|pt=unit summary|pt=you are the emr|po=-|po=H1|po=H2|po=H3|po=P|parent=-|parent=1|parent=A|parent=I|parent=a|parent=bul|parent=i|words=answers to assessment in action questions|words=assessment in action|words=assignments|words=chapter #|words=group activities|words=instructor directions|words=lesson review|words=medical terminology review|words=preparatory|bar|bold|center|colon|depth|dl|dn|dorig|ital|left|leftrank|nlist|outline|period|plist|pos|rel|scount|sib|size|swords|typed|upper|val|words
styles|AIA_LL|AIA_NL|Chapter_Number|Chapter_Title|LO_1_A|LO_1_B|LO_2|LO_2_Num|LO_3|LO_3_a|LO_4|LO_4_i|LO_Head_Rom|LO_Shaded_line|List Paragraph|Normal|Normal (Web)|OBJ_Txt_CF10|PK_BL_01|Text|Text_numbered|heading 1|heading 2|heading 3|obj_txt|you_nl
formats|LOUT
t|155<1.5 22 23 149<1.5 145<0.5 166<0.5 169<6.5 164<15 84 155<0 123 14 153<0.5 69 44 =1:67,8:33 =1:67,8:33 =1 164<13 100 162<2.5 =2:50,8:50 =2 =1:14,2:55,8:32 126 150<-180 =1:67,2:33 =1 =1:33,2:67 =2 =1 =3 146<0.5 =8 99 10 74 =1 =1:50,2:50 =1:62,2:38 167<0.095 =1:75,8:25 =1 =9 169<10.5 =2:12,3:12,8:75 169<38.5 =8 64 =8 165<15.503 =3:25,8:75 =8 130 132 99 =3 =3:67,8:33 =4 =4 =0 155<0.5 131 =5:75,6:25 =5 73 169<3.5 165<15.338 =5 =5:83,8:17 =5 4 =5 =5:67,6:33 154<170 =4 165<13.479 127 112 156<0.5 =3:14,4:86 =4 =4:38,5:62 =3:67,5:33 16 112 111 45 167<0.078 167<0.022 =3 =3:70,4:30 162<30.5 =3:67,4:33 =4 =3 162<48.5 =4 =3 =4 =4 165<31.483 2 53 169<14.5 =3 48 58 =3 110 =3 =3:95,8:5 165<15.434 165<14.891 =3 =3:75,8:25 =3 150<-180 =3 =3:75,5:25 167<0.08 167<0.052 =3:83,8:17 =3 =3:50,8:50 169<11 =3 168<4 =3:33,8:67 =3 73 154<900 131 31 96 =5 =4 =6 =5 168<0.5 71 =3:20,5:80 =3 162<8.5 158<0.5 =5:50,7:50 =7 =7 149<3.5 81 =6 3 =6 161<-0.5 =6 =5:33,6:67 =7
t|24 155<1.5 23 6 27 155<-0.5 99 34 156<0.5 161<0.5 =1 =1:33,9:67 79 42 152<-0.5 =1 =1:80,2:20 =1:40,2:60 74 19 162<3.5 =2:67,8:33 =2 =1:20,2:40,8:40 127 169<2.5 =2 2 =1:50,2:50 167<0.109 =2 =1:33,2:67 =1:92,2:8 =9 79 =1 167<0.069 =1 =1:86,2:14 25 149<1 165<31.483 2 104 128 169<14.5 =3 162<39.5 =3 150<180 168<4 76 167<0.015 =3 165<14.891 =3 =3:67,8:33 162<49.5 =3:75,8:25 =3 =3 167<0.086 =3 =3:83,8:17 =3 =1:17,3:83 96 =3 =3:73,8:27 146<0.038 169<24.5 =3:83,8:17 =3:25,8:75 =3 =5 =6 155<-0.5 162<10.5 =7:13,9:87 159<0.5 162<82.5 167<0.156 47 =8 165<15.83 =3:20,8:80 =8 59 =1:60,8:40 =8 =1:67,8:33 1 =8 =1:73,7:27 130 127 161<0.5 =3 =3:33,8:67 154<180 132 =3:50,4:50 =4 162<77.5 169<35.5 =5 =3 168<2.5 =5 =3:33,5:67 39 =4 =3:33,4:67 =0 149<0.5 15 167<0.045 162<43 =3:50,4:50 =4 =4 154<540 =3:50,5:50 109 162<45.5 108 =4 165<21.267 =3:71,4:29 =4 165<13.915 =4 =3 =3:17,4:83 146<0.5 93 =4 100 =4:75,5:25 =4 =4 31 23 =7 =4 =6 154<540 151<180 =5 165<15.52 150<180 =5 165<11.439 148<0.5 167<0.012 =5:80,8:20 =5 =5 =5 167<0.057 =5 54 =5 167<0.09 =5:60,8:40 =5:75,8:25 167<0.113 89 167<0.034 =3:50,5:50 118 =3:60,5:40 =3 =6 =5
t|154<585 155<0.5 22 129 100 157<0.5 121 =3 =8 29 162<40.5 =3 =5:75,6:25 =4 =8 165<2.167 6 10 147<0.5 69 =2 20 =1:40,2:60 =2 =9 42 44 74 51 =1:80,2:20 =1 =1:33,2:67 =1 =1:33,2:67 =0 155<-0.5 169<6.5 79 58 99 90 94 =1:50,2:50 =1 =1 =1 169<4 =9 =8:14,9:86 127 99 150<-180 153<0.5 =1 =2:77,8:23 =2 162<45.5 =1:38,2:15,8:46 =1 101 =1 =2 169<10 =2:17,8:83 47 =8 162<44.5 =8 169<38.5 =8 =3:33,8:67 162<4.5 105 =1:40,3:60 =3 =3 2 127 =3 110 =3 165<31.483 146<0.026 167<0.015 =3 169<41 =3 165<15.126 =3 =3:67,8:33 167<0.095 =3:91,8:9 =3 146<0.019 =3:50,8:50 =3:67,8:33 167<0.08 169<4.5 =3:86,8:14 =3 =3:71,8:29 23 105 166<0.5 =3 167<0.01 165<11.439 165<11.115 =5 =5:40,8:60 =5 91 =5 54 =5 =5:93,8:7 =3 51 149<0.5 =3:80,5:20 =4 =4 73 154<900 9 155<1.5 44 =4 =3 26 =6 =7 157<0.5 165<14.549 =4 165<16.671 =3 =4 =6 133 23 154<1440 =5 =3:64,5:36 169<5.5 =4 162<44.5 156<0.5 =3:25,4:75 =4 =3 155<2.5 =5:60,7:40 =7 25 =7 =6
t|154<585 157<0.5 161<1.5 22 155<-0.5 165<9.096 156<0.5 6 2 =1 =1:80,8:20 =0 141 145<0.5 162<2.5 101 =1:33,2:67 =2:75,8:25 =2 =0 126 =1 =2 169<3.5 153<0.5 154<180 140 84 74 =1 169<2.5 =1:40,8:60 =1 167<0.093 =1:88,8:12 =1 =1:60,8:40 =8 =2 169<6.5 =1:29,8:71 106 =8 162<44.5 =8 165<16.708 =3:25,8:75 =8 29 165<13.479 131 =3:83,8:17 =4 =3 =3 2 165<31.483 128 76 62 =3 169<41 =3 169<43.5 =3:83,8:17 =3 165<15.434 =3:82,8:18 =3 =3 105 =3:86,8:14 =3 68 169<4.5 =3:67,8:33 =3 =3 6 164<15 169<3.5 126 105 =1 84 79 =1 =1:67,2:33 =1:50,2:50 169<1.5 35 =1:75,2:25 =1:75,2:25 =2 =1:14,2:86 =9 =0 28 162<18.5 165<8.715 =3 =4 146<0.009 169<4.5 =3 =3:20,6:80 15 =4 169<28 =4:25,5:75 =4 165<15.52 =5 3 =5 151<180 =5 169<3.5 =5:67,8:33 =5 91 33 155<1.5 121 81 15 =4 165<13.915 =4 162<45.5 111 162<30.5 =3:67,4:33 =4 =4 =3 151<180 =3 =3:14,4:86 =3 168<0.5 101 62 70 =3:71,5:29 =3:20,5:80 =5 =4 =6 162<8.5 169<16.5 =5:33,7:67 =7 =7 133 25 =4:50,6:50 =6 42 =7 =5:40,7:60
t|149<2.5 149<1.5 22 129 159<0.5 =8 155<-0.5 84 =7:40,8:60 =8 24 15 23 165<14.508 86 =4 167<0.081 =4 =3:67,4:33 =3:50,4:50 =4 163<0.5 169<3.5 =3 131 155<1.5 165<14.389 =4 70 =3:43,4:57 167<0.074 =3:25,4:75 =3:50,4:50 =4 =3:25,5:75 =4 169<5.5 =3 =3:50,5:50 165<2.167 19 145<0.5 96 58 =1:6,9:94 =9 =2 =0 10 =0 61 78 84 =1:17,2:83 =1:38,2:62 100 =1 74 =1:67,2:33 =1:71,2:29 =1 167<0.089 149<-0.5 169<11.5 17 162<43 99 =3:20,4:80 =4 =3:57,4:43 167<0.077 146<0.5 =8 69 =1:77,2:8,9:15 =1 =1:33,2:67 44 128 167<0.009 =3:14,8:86 =8 =8 146<0.009 162<41 =3:67,8:33 =8 =8 =3 156<0.5 76 168<1 =1 =1:40,3:60 46 =3:57,9:43 =9 165<7.587 127 69 161<1.5 =2 =1:17,2:83 44 =2 =2:50,8:50 159<0.5 =1 79 =1:57,2:43 =2 166<0.5 23 108 8 =1 169<2.5 =2 =2:40,3:40,8:20 =5 162<30.5 =3:80,4:20 =4 =3 165<31.483 169<4.5 100 =3 =3:60,8:40 =3 105 =3:57,8:43 =3 150<-540 169<2.5 =5:60,8:40 =5 =5 91 31 =7 =6 133 =6 =7
t|149<2.5 157<0.5 169<3.5 18 19 154<180 147<0.5 84 127 27 8 169<1.5 =1:33,2:67 =2 167<0.077 =1:71,2:29 =2 6 =1:67,8:33 =0 =0:6,1:94 162<19.5 =0:62,1:38 162<45 162<37 =1 =1:67,2:33 =1 =9 23 100 108 =3 =3:56,5:44 =8 35 15 =4 167<0.101 =4 =3:25,4:75 =3:33,4:67 156<0.5 1 =1 167<0.093 =1:80,8:20 =1 84 151<180 69 =1 =1:85,2:15 8 100 =0:67,1:33 =2:50,8:50 =1:90,8:10 126 =1:25,2:75 =1:25,2:75 50 =0 =9 154<585 154<142 156<0.5 166<0.5 165<11.002 61 145<0.5 169<4.5 =9 =8:40,9:60 =0 =1 =8 165<10.012 =1:50,3:50 =3 168<0.5 121 =2 =8 =3 162<19.5 165<28.951 126 =3 93 =3 =3:75,4:25 169<11 =3 105 =3:45,8:55 =3 51 =3 169<5 =3:75,8:25 =3 23 166<0.5 155<1.5 =3 15 =5 =3:43,5:57 =4 151<-540 162<45.5 44 =4 =3:25,4:75 =3:88,4:12 165<14.312 =4 165<16.671 =3 129 =4 169<7.5 =3:22,4:78 =3:67,4:33 149<1.5 161<3.5 154<180 =4 35 =3:50,4:25,5:25 =4 =3 169<3.5 91 165<15.338 =5 =5:67,8:33 165<13.302 =5 =5:50,8:50 =5 149<3.5 =6 =7
t|24 31 164<11.5 33 =1:38,7:50,8:12 =7 146<0.846 155<-0.5 165<5.743 =0 167<0.011 122 165<15.503 106 167<0.008 =8 =3:25,8:75 =3:25,8:75 =8 =8 =8 22 163<0.5 130 162<45.5 61 =3:60,4:40 162<30.5 =3:33,4:67 =4 154<1260 =3 =4 162<57.5 162<48.5 =4 =3 =4 154<540 129 149<1.5 150<-180 =3:88,8:12 =4 =5 49 =3 19 =3 =1:33,3:67 =7 162<113 99 110 2 =3 169<4.5 68 =3:29,8:71 =3 =3 146<0.026 146<0.019 167<0.016 154<180 =3 165<31.483 165<15.434 93 =3 162<56.5 =3:67,8:33 =3 =3 =3:25,8:75 =3 =3 162<44.5 165<20.354 =3:57,8:43 =3:67,8:33 =3 =3 101 =3 =5 29 164<15 156<0.5 162<41 =1 162<48.5 =1:40,2:60 162<67.5 =1:67,8:33 =1 106 150<-180 13 162<3.5 =2:50,8:50 162<38 =2 167<0.087 =1:50,2:50 =2 165<2.5 =1 =1:25,2:75 11 2 153<0.5 140 =1:85,5:15 =1:29,8:71 138 162<9 =1:33,2:67 =1:33,2:33,8:33 113 =1 35 =1:43,2:57 =1:88,2:12 =1:6,2:94 =1 =2 =9 =4 23 =6 =4 15 4 =5 164<11.5 =6 87 =5 38 =5:75,8:25 =5 167<0.113 =3 =3:17,5:83
t|22 28 31 149<3 129 155<-0.5 156<0.5 =8 =3:20,7:20,8:60 24 15 =4 118 131 151<-180 =3:44,4:56 169<4.5 99 =4 162<47 =4 =3 =4 =3:25,5:75 =3 165<14.787 =5 =3 145<0.5 29 158<0.5 79 19 147<0.5 155<0 20 =1 =1:71,2:29 24 96 =3:71,4:29 =3:10,4:90 =3 =9 61 165<3.625 42 105 =1 =1:90,2:10 =1:25,2:75 =1 =1 167<0.102 123 167<0.069 150<-180 =1 162<45.5 =8 =1 20 165<15.842 =2 =1:40,2:40,3:20 =2 =1 93 17 =1:20,2:40,5:40 161<0.5 90 165<9.829 =2 =1:33,2:67 169<2.5 =2:75,8:25 =2:40,8:60 =2 =2 64 99 165<21.267 =8 =3:50,8:50 =8 106 =8 =3:17,8:83 =3 =0 =7 17 =4 =6 157<0.5 149<0.5 =3 =4 73 54 =5 131 =5 169<18.5 167<0.056 =5 162<40 =5:88,8:12 =5 169<20.5 =5:67,8:33 =5 162<69.5 =5:67,8:33 =5 149<1 151<-322 167<0.01 161<0.5 165<15.399 =3:92,8:8 =3 =3:67,8:33 2 =3 159<0.5 =3 =3:83,8:17 165<31.483 110 =3 86 =3 154<180 =3 169<44.5 162<35 =3 =3:86,8:14 =3 146<0.127 =3:67,8:33 =3 =5
t|26 164<11.5 74 31 =1:20,5:40,7:40 =6 133 =6 =7 24 149<0.5 18 22 168<0.5 27 154<540 84 147<0.5 148<0.5 17 169<5 152<0.5 151<180 155<0 162<3.5 79 =1:45,2:55 =2 =1 =3:75,5:25 93 =1:88,2:12 =1 =2 62 =2:86,5:14 =2 159<0.5 117 =2 =1:17,2:67,8:17 19 21 167<0.098 =2 =2:33,8:67 =2 =0:67,8:33 99 =1 162<46.5 =1:67,8:33 =1 =9 86 165<2.333 =1:94,2:6 =1 =1:50,2:50 119 165<15.025 =4 165<16.244 =3 45 130 15 =4 151<360 167<0.119 =3:60,4:40 =3:33,4:67 =3:17,4:83 =4 =4 =3 155<0 164<14 145<0.5 51 167<0.08 162<33.5 129 61 =3:20,8:80 =8 =8 =8 1 =8 =1 =1:55,8:45 =0 =9 =4 =3 165<31.483 100 48 58 =3 166<0.5 =3 =3:94,8:6 165<15.434 110 =3 169<16.5 =3:83,8:17 =3 =3 165<10.07 =3:88,8:12 =3 146<0.019 =3:25,8:75 =3 164<15 =0 =9 31 146<0.009 100 =5 =4 =4 166<0.5 =4 =6 15 169<3.5 70 =5 165<14.151 =5 =5:83,8:17 =5 129 =3 81 =3:50,5:50 =3:50,5:50 =7
t|31 155<0.5 149<0.5 164<12.5 27 165<3.75 151<180 =1:60,2:20,3:20 167<0.108 =2 101 169<2.5 =2:67,8:33 =1:17,2:67,8:17 165<2.417 =2 =2:67,8:33 155<-0.5 84 167<0.075 69 140 =1 =1:25,8:75 =1 74 8 =2 =2:60,8:40 =2:90,8:10 162<45 =1:88,2:12 =1 146<0.508 146<0.01 =3 165<31.483 68 =3 167<0.09 =3 146<0.028 =3:83,8:17 =3 105 =3:40,8:60 =3 =1:14,3:86 155<-0.5 6 167<0.064 165<10.592 =3:33,8:67 =8 1 74 =7:20,8:80 =8 =1 =0 =3 163<0.5 6 34 107 69 152<0.5 150<-180 =1:75,2:25 159<0.5 =1 =1:90,2:10 =2 93 151<180 142 =1:25,2:75 =1:30,2:70 =1 =2 =9 =9 =0 =3 146<0.5 =5 =4 149<3 163<0.5 24 165<14.383 15 =4 45 =4:20,5:80 167<0.047 =3:50,4:50 =3:11,4:89 16 162<45.5 162<29 167<0.092 =4 =3:70,4:30 =4 =3 =4 118 99 =3 =5 =3 29 22 149<1.5 100 =3 =4 165<15.52 =5 38 =5 3 =5 =5:80,8:20 162<99.5 =3 =5 =4 =7 16 =6 =4
t|31 149<1.5 22 145<0.5 129 29 130 155<-0.5 =8 128 69 =4 =3:20,4:80 9 =5:75,8:25 =3 16 24 74 165<14.549 167<0.025 =3:40,4:60 =4 162<47 =4 =3 =4 167<0.038 =3:17,5:83 =3 =4 =4 155<-0.5 167<0.058 27 =1 47 =8 162<44.5 =8 =3:20,8:80 147<0.5 99 1 96 123 62 42 169<5 165<12.386 45 162<3.5 =1:88,2:12 =1 84 =1:80,2:20 =1:60,2:40 =1:62,2:38 =2:83,8:17 74 =1:17,2:83 =1:20,2:80 151<180 127 =1:11,2:89 =2 =2 =1 167<0.168 90 =2 169<2.5 =2 =2:78,8:22 =2:67,8:33 74 =1 =1:40,8:60 169<2.5 66 =1:71,8:29 =1:92,8:8 =1 =9 154<720 104 =3 156<0.5 =1:67,3:33 =3 119 167<0.027 =3:78,4:22 24 162<33 =3:17,4:83 =4 =3:56,5:44 =3 27 =0 151<180 =0:83,3:17 =0 165<31.483 67 2 68 167<0.01 146<0.009 =3 =3:94,8:6 =3 146<0.026 =3 105 165<15.434 =3:86,8:14 =3 =3 52 =3:75,8:25 =3 17 158<0.5 =3:56,8:44 =3 =3 169<17.5 =3:50,8:50 =3 33 54 =5 150<-540 40 =5:75,8:25 =5 87 =5 169<18.5 3 =5 148<0.5 =5:96,8:4 =5 165<12.145 =5:50,8:50 =5 150<450 =7 =5:14,7:86 17 =4 =6
t|26 154<585 157<0.5 22 18 166<0.5 146<0.632 165<5.743 =0 27 =3 66 47 =8 162<44 =8 =3:17,8:83 =8 46 84 148<0.5 160<2 =9 94 123 19 96 =2 165<2.417 =2 167<0.113 =2 102 101 =1:17,2:67,8:17 =2:86,8:14 =2 =2:56,8:44 =1 42 142 =1 79 =1 =1:43,2:57 =1:50,2:50 140 =1 =1:67,8:33 45 102 167<0.093 =1:80,2:20 =1 =1:60,2:40 =1:14,2:86 =9 131 168<9.5 =3 =3:60,8:40 =4 145<0.5 =9 =0 51 2 17 =3 167<0.01 110 =3 162<43 162<26.5 =3:83,8:17 =3:67,8:33 =3 110 =3 165<31.483 =3 =3:60,8:40 150<180 =3 =3:83,8:17 84 =3 =3:60,8:40 155<0.5 149<0.5 =3 28 72 =4 169<16.5 =4 =4:75,6:25 =5 17 =4:86,5:14 149<1.5 =4 91 =5 165<9.432 =5:75,6:25 167<0.106 =5 38 =5 =5:75,8:25 155<1.5 162<57.5 15 162<18.5 =4:75,7:25 =4 23 =3 76 165<16.671 62 =3:57,4:43 =3 8 =4 162<41.5 69 =3:33,4:67 =3:67,4:33 =3 =3 96 16 =4:86,7:14 =4 =4 31 155<2.5 23 165<15.956 =5 =3:57,5:43 =4 =7 =6 =7
t|28 25 146<0.822 83 149<3.5 27 155<-0.5 =0 155<0.5 162<4.5 =1:43,3:57 162<113 =3 126 =3:67,4:33 =3 24 162<58 15 =4 120 165<16.671 8 =3 =3:75,4:25 44 =4 162<32.5 =3:80,4:20 =3:33,4:67 =4 =4 112 9 169<5.5 =5 =3:57,5:43 =3:93,5:7 =6 163<0.5 154<540 169<5.5 154<180 =0 =8 121 162<33.5 =3:5,8:95 =8 =8 74 =4:25,7:75 =4 127 =3 51 =6 165<12.016 =3:86,6:14 =6 =7 =7 168<0.5 79 162<2.5 =9 152<-0.5 156<0.5 165<12.271 =1 159<0.5 =1:86,8:14 =1 78 =1:71,2:14,5:14 =1 167<0.101 165<2.5 =1:62,2:38 =1:83,2:17 =2 123 167<0.074 165<18.182 167<0.063 =1 =1:75,2:25 =1:60,8:40 1 167<0.162 100 =2 61 =2 169<2.5 =2 165<2.75 =2:67,8:33 =2:86,8:14 =1:17,2:58,8:25 =1:80,8:20 =1 =4 =6 149<1.5 131 110 90 =3 168<14 =3 =3:75,8:25 161<0.5 167<0.086 169<41 =3 162<43 =3:75,8:25 =3 165<16.408 =3:71,8:29 =3 169<24.5 =3 165<25.062 =3 =3:25,8:75 =4 150<-540 169<2.5 =5:86,8:14 =5 82 =5 167<0.01 169<19.5 =5:83,8:17 =5 =5
t|149<2.5 112 6 23 154<142 163<0.5 167<0.058 27 =1 =8 147<0.5 106 156<0.5 165<13.93 =1 169<2 =1:60,2:40 =1:75,8:25 2 169<3.5 21 10 165<14.627 8 =1 =1:67,8:33 =1:71,2:29 100 59 169<1.5 =1 =1:83,2:17 =1:60,2:40 51 =1:50,2:50 42 =1:88,2:12 =1:20,2:80 =1:11,2:89 101 =2:60,8:40 =2 169<2.5 74 167<0.168 =2 =2:67,8:33 =2 100 =2 =1:20,2:80 =2 =9 81 88 149<0.5 162<4.5 =1:20,3:80 =3 =4 =4 =4 149<1 131 129 22 17 =3:81,5:19 168<2 =4 =3:71,8:29 =3 165<31.483 69 155<1.5 =3 =3:57,5:43 79 167<0.01 9 =3 162<44.5 =3:83,8:17 =3 =3 =3 146<0.02 =3:33,8:67 146<0.041 =3:83,8:17 =3 =8 =5 165<14.312 168<6.5 51 3 =4 =4:92,5:8 =3:25,4:75 =3:50,4:50 162<45.5 156<0.5 =3:43,4:57 =4 154<1260 =3 =4 =0 149<1.5 164<13 158<0.5 81 =4:33,5:67 =4 =4 168<0.5 =0 =3 165<15.52 =5 95 =5 38 =5 =5:90,8:10 149<3.5 =6 =7
t|24 149<2.5 22 23 165<2.167 146<0.5 =0 161<3.5 164<13 =2 61 105 =1:71,2:29 84 =1:40,2:60 =1:57,2:43 =1 =9 155<-0.5 146<0.64 8 37 =8 =3:25,8:75 106 =8 162<44 =8 =3:10,8:90 79 0 165<3.25 =1:20,2:40,9:40 152<-0.5 167<0.087 =1:75,2:25 =1 =1:83,2:17 =9 148<0.5 123 27 19 167<0.18 44 162<16 =2 =2:67,8:33 =2 =2:67,8:33 =2:38,8:62 =1 =1 74 =1 =1:60,8:40 151<180 130 157<0.5 165<7.853 =1:50,3:50 58 =3 =3:67,8:33 169<17 =5 =4:25,5:75 162<36.5 =3:75,4:25 =4 146<0.5 110 =3 =5 =4 32 128 113 =3:50,5:50 =4 =4 15 =4 119 90 =3:80,4:20 165<15.025 100 =4 =3:40,4:60 130 61 =3:33,4:67 167<0.079 =3:40,4:60 =3:25,4:75 162<47 =4 =3 =3 37 36 127 =3 62 =3 161<0.5 165<15.434 146<0.01 167<0.015 =3 =3:75,8:25 =3 =3 168<2.5 =3:67,8:33 =3 2 =3 156<0.5 90 =3 =3:80,8:20 =3:71,8:29 167<0.095 =3:44,5:56 =3 154<900 26 =6 =7 =7 9 154<540 165<15.52 =5 169<4 =5:20,8:80 =5 108 =3:33,5:17,6:50 =5 32 =5 154<900 =3 =5
t|154<585 112 157<0.5 22 168<0.5 6 169<6.5 79 61 147<0.5 146<0.5 167<0.101 =3:67,8:33 =8 100 153<0.5 =1:60,2:20,8:20 =1 51 =1:25,2:75 74 =1:44,2:56 =1 =9 =1 152<0.5 153<0.5 169<4.5 101 167<0.069 165<17.16 =1 =1:67,8:33 =1 =1:60,8:40 =2 164<13 19 21 165<2.25 =2 90 167<0.119 =2 =1:25,2:75 167<0.18 =2 =2:50,8:50 =2 =2:56,8:44 =1:60,2:40 =2 126 =8 162<44 =8 =3:20,8:80 =0 53 23 129 148<0.5 =3:43,8:57 =3 10 =3 =1:7,3:93 =3:44,4:56 =4 169<41.5 79 84 =3 100 =3 =3:67,8:33 =3 110 =3 =3:92,8:8 28 5 =4 =3 =5 28 145<0.5 23 =3:11,6:89 131 =4 =5 80 =0 =3 54 =5 135 158<0.5 =5 87 =5 =5:95,8:5 =5:94,8:6 133 32 166<0.5 =4 =6 24 121 58 74 15 =4 86 69 99 =4 162<45.5 =4 =3 =3:67,4:33 =3:57,4:43 =4 8 =3:33,4:67 =3:50,4:50 =3 155<1.5 =3 99 =3 =5 42 =7 83 169<12.5 =7 =5:50,7:50 =7
t|149<2.5 24 23 18 27 162<4.5 2 106 86 14 19 =1:25,3:25,9:50 94 =1 35 =1:80,2:20 =1:60,2:40 =1 162<3.5 151<180 79 =1:78,2:22 =1:25,2:50,3:25 =1 =2 =2 74 165<2.167 =2 101 =2:33,8:67 =2:50,3:25,8:25 165<2.75 =2 =1:33,2:67 155<-0.5 153<0.5 162<41.5 84 =0:67,8:33 =1 =1 151<180 =1:67,2:33 90 =2:86,8:14 =2 127 =3 161<0.5 155<0.5 150<180 151<-180 167<0.01 162<46 162<20.5 =3 =3:67,8:33 =3 =3 =3 165<15.434 162<57 =3:67,8:33 =3 =3 62 =3:75,5:25 =3 169<24 =3 168<4.5 =3:33,8:67 =3 166<0.5 162<12.5 58 6 =7:20,8:80 =0 =9 158<0.5 128 =8 167<0.073 =8 =1 159<0.5 167<0.009 167<0.008 =8 =3:20,8:80 =8 162<39.5 =3:25,8:75 =8 129 131 3 28 168<6.5 =4 =3:33,4:67 =3:88,5:12 =5 =5 =3 160<1 =9 =0 163<0.5 131 169<3.5 130 =4 =3:11,4:89 165<14.312 =4 165<16.244 =3 162<45.5 167<0.151 =4 =3:50,4:50 =3:80,4:20 146<0.5 =3 =5 127 =4 =3:33,5:67 32 91 =5 169<2.5 165<11.517 =5 =5:67,8:33 =5 162<50.5 =3:33,5:67 =3 31 =7 =6
t|31 149<1.5 155<-0.5 145<0.5 165<9.096 20 161<3.5 2 42 127 159<0.5 =1 78 =1:50,7:50 =1 51 84 =2 =1:62,2:38 =1 =1:30,2:70 =2 =9 167<0.106 44 =1:56,2:44 126 2 =1 =2 =2 167<0.166 =2 =1:25,2:75 96 158<0.5 154<180 167<0.078 =2:20,8:80 =1 =8 165<11.545 =3:25,8:75 47 =8 167<0.009 =3:12,8:88 =8 148<0.5 102 =1:71,2:29 162<54.5 =1:20,2:80 =2 167<0.046 =1:80,8:20 =1 =0 146<0.846 155<0.5 81 36 110 168<16.5 =3 129 =3:67,8:33 =3 167<0.088 58 =3 165<15.434 =3:86,8:14 =3 165<15.126 =3 162<32.5 =3 =3:62,8:38 2 =3 68 =3:25,8:75 =3 =3:40,4:60 168<4.5 15 127 81 =4 =4:60,5:40 =3 80 165<16.671 167<0.033 =3:83,4:17 =3 155<1.5 81 =3:40,4:60 =3:50,4:50 =3:40,5:60 167<0.142 155<1.5 162<46.5 =4 130 =3 90 =3:75,4:25 162<58 =3 =4 =4:86,5:14 =3:33,5:67 =3 3 =4 168<1.5 =4:80,5:20 =4 28 112 56 54 =5:50,7:50 =7 =7 =7 169<2.5 165<14.151 =5 =5:50,8:50 169<18.5 =5 169<19.5 4 =5 =5:50,8:50 =5 166<0.5 =4 =6
t|31 154<900 28 146<0.822 155<-0.5 6 106 =8 162<44.5 =8 =3:25,8:75 =0 155<0.5 146<0.508 151<180 100 =3 32 =3 169<4.5 =3:50,8:50 =3 169<19 =3 =3:67,4:33 167<0.093 =3 =1:43,3:57 162<57.5 165<16.671 169<5.5 =3 =3:75,4:25 =4 32 =7 =4 29 147<0.5 156<0.5 =1 106 2 169<3.5 153<0.5 140 =1 =1:80,8:20 8 42 138 78 84 =1:40,2:60 =1:50,2:50 =1 150<-180 =1 =1:86,2:14 142 =1:25,2:75 =1:40,2:60 =2 69 =2:40,5:60 =2 167<0.191 101 167<0.125 =2 =1:25,2:75 =2 =2:75,8:25 =2 =9 =4 69 9 149<1.5 131 =3 =4 167<0.01 82 =5 168<1.5 =5:75,8:25 =5 167<0.058 =5 165<15.52 =5 35 =5 =5:86,8:14 129 22 155<0.5 =3 =5 =3 48 =3 167<0.092 =3 146<0.028 =3:50,8:50 =3 126 110 =3 162<79 167<0.015 162<38.5 =3 165<15.126 =3 =3:89,8:11 165<15.126 =3 =3:86,8:14 =3:50,5:50 146<0.02 =3:33,4:67 =3 157<0.5 167<0.038 130 99 =3:50,4:50 =3 =5 167<0.151 99 167<0.07 =4 =3:83,4:17 154<1170 =4 =5 =3:50,4:12,5:38 =7 70 149<2 =4 =6 =4
t|31 33 149<1.5 154<142 157<0.5 155<-0.5 145<0.5 169<6.5 164<15 79 69 27 152<-0.5 165<14.627 =1 =1:67,2:33 =1:67,2:33 167<0.081 =1:20,8:80 =1 161<0.5 =1 167<0.116 =1:10,2:90 =1:71,2:29 69 165<2.5 =2 126 11 19 20 =1:20,2:20,8:60 =1:12,2:62,8:25 167<0.063 =1 =1:75,8:25 =1 =2 105 100 167<0.087 =1:25,2:75 162<3.5 =2:80,8:20 =2 =1:33,8:67 =1:83,2:17 =9 100 =8 64 =8 169<38.5 =8 =3:17,8:83 =0 =3 146<0.5 =3 =4 130 22 84 162<98 165<21.267 129 169<5.5 =3:67,4:33 =4:20,7:60,8:20 169<4 80 =3:50,4:50 167<0.084 =4 =3:60,4:40 165<18.746 =3 =3:75,4:25 23 =3:30,5:70 165<22.938 =3:20,4:80 =4 165<12.889 =4:33,5:67 =4 149<-0.5 =8 =3 2 146<0.018 =3 146<0.032 165<28.309 169<16.5 162<35 =3 =3:80,8:20 165<15.434 162<55 =3:88,8:12 =3 =3 63 =3:75,8:25 =3 =3 167<0.046 =3 68 =3:67,8:33 =3 24 15 96 79 =3:33,4:67 =4 =4 167<0.106 162<49 =4 165<14.389 =4 =3 =3 169<5.5 =3 =3:44,5:56 169<3.5 162<52 167<0.074 =5:75,8:25 =5 =5 =5 81 7 =7 =5:12,7:88 59 =7 =5:30,7:70 149<2 =4 =6
t|31 24 149<3 157<0.5 15 149<-0.5 145<0.5 167<0.058 169<10.5 130 27 159<0.5 =1:80,3:20 =1 =8 =4 =8 155<0 151<180 160<2 =9 126 152<-0.5 167<0.08 =2:43,8:57 94 165<12.452 =1 167<0.095 =1:83,8:17 =1 162<3.5 59 =1:86,2:14 =1:38,2:62 =1 =1:29,2:71 146<0.5 =8 165<2.75 =1:33,2:67 =1:29,2:71 123 162<29 94 167<0.138 =2 162<3.5 =1:50,2:25,8:25 =2 =1 162<37.5 =8 99 20 153<0.5 =1 =2 =2:75,8:25 =1 =1 =4 =0 53 149<0.5 167<0.01 165<22.509 151<-180 162<32 =3 =3:75,8:25 =3 =3:50,8:50 49 76 168<2.5 165<15.126 =3 110 =3 167<0.015 =3 167<0.016 =3:60,8:40 167<0.086 =3 162<38.5 =3 =3:60,8:40 =3 162<46.5 =3 =3:75,8:25 10 =3 =1:50,3:50 =4 =3:50,4:50 130 90 36 =3 165<8.616 169<5 =3:67,8:33 =3 =3 154<900 36 =3 =3:86,8:14 162<43 167<0.139 =4 =3:20,4:80 =3 155<1.5 101 162<47 =4 =3 =4 =4 30 149<1.5 29 =3:33,5:44,7:22 =4 =5 =3 =7 149<0.5 167<0.113 100 155<1.5 =3 =3:40,5:60 =3 =5 73 =5 168<3.5 165<13.836 =5 =5:50,8:50 =5 166<0.5 =4 =6
t|31 155<0.5 149<0.5 155<-0.5 6 165<9.096 161<3.5 164<12.5 156<0.5 =1:75,8:25 2 =1:20,2:80 167<0.119 =2 100 =2 =2:67,8:33 106 101 69 87 =1 =1:92,2:8 =1:33,2:67 136 78 =1:50,2:50 =1 =2 =2 =9 169<6.5 1 146<0.5 =8 21 102 99 =1 =1:86,8:14 =1:50,2:50 =1:12,2:88 167<0.087 =1:67,8:33 169<2.5 =1 =1:88,8:12 130 156<0.5 =8 =7:20,8:80 =3:25,8:75 =0 10 165<31.483 146<0.01 70 36 =3 100 =3 =3:80,8:20 168<14.5 =3 =3:67,8:33 68 167<0.016 167<0.015 =3 165<15.126 =3 =3:83,8:17 =3 167<0.09 =3 154<180 =3 146<0.028 =3:67,8:33 =3 105 =3:40,8:60 =3 =1:29,3:71 149<1.5 =4 =5 24 149<3 127 15 163<0.5 =4 131 =4:60,5:40 =4 162<58 169<4.5 44 167<0.069 =3:89,4:11 162<46.5 =4 =3 =4 169<7 =3 156<0.5 =3:33,4:67 =3 22 =4 =3 84 110 =3 =5 167<0.048 =5 =3:75,5:25 =7 168<0.5 169<4.5 162<45 =5 =3 =3 54 =5 150<180 135 =5 40 =5:86,8:14 =5 167<0.056 169<18.5 =5 =5:83,8:17 165<13.482 =5 =5:50,8:50 16 =6 =4
t|154<585 155<0.5 149<0.5 145<0.5 27 164<12.5 146<0.821 110 36 87 =3 162<11.5 =1:17,3:83 =3 169<4.5 68 =3:62,8:38 =3 =3 161<0.5 165<15.126 =3 165<15.434 =3:33,8:67 =3 165<25.062 =3 =3:71,8:29 165<6.907 96 127 =1:67,2:33 =1:33,2:67 167<0.18 19 =2 =2:33,8:67 =2:60,8:40 19 156<0.5 =1:83,2:17 167<0.077 =1:57,2:43 21 =2:75,8:25 =2 162<40.5 =1:17,8:83 169<1.5 =1:83,8:17 =1 152<0.5 110 161<3.5 159<0.5 =1 165<3.625 113 87 =1:75,2:25 =1 42 =1:83,2:17 =1:25,2:75 =1 =9 =2 =2 168<0.5 146<0.632 =8 58 =1 =9 =3 157<0.5 =0 =3 151<540 =4 =5:83,6:17 24 129 149<1.5 168<0.5 =3:40,5:60 =4 127 =5:25,6:75 =5 =3 150<180 =5 169<3.5 162<72.5 =5:57,8:43 =5 =5 31 157<0.5 15 155<1.5 =4 =5 162<58 154<900 165<17.296 =3 =4 108 154<1440 165<14.859 =3:60,4:40 167<0.065 =3:33,4:67 =4 =3 155<1.5 167<0.139 =4 =3:50,4:50 =5 =4 =7 166<0.5 =4 =6
t|155<1.5 129 149<1.5 164<15 146<0.64 134 23 159<0.5 =8 74 22 71 169<6.5 =4 =7:75,8:25 =3 =3 150<180 =4 =3:80,8:20 16 165<13.479 =4 118 151<-180 62 =3:80,4:20 =3:12,4:88 154<900 169<5 =3:67,4:33 =4 =4 =3 =4 44 76 =3 =3:67,8:33 169<14.5 =3:25,8:75 =8 3 =4 132 167<0.037 151<180 167<0.015 =4 =4:86,5:14 =4 =4:60,5:40 =4 =3 31 162<40 35 =5 162<34 =5 =5:50,8:50 169<18.5 =5 4 =5 150<-180 =5 =5:80,8:20 =6 18 154<142 166<0.5 167<0.062 143 96 =8 =1:33,8:67 =1 84 161<3.5 6 123 19 117 167<0.076 =1:60,2:20,8:20 167<0.18 161<1.5 =2 =1:20,2:80 =2:67,8:33 162<31.5 =1:50,2:50 =1:80,8:20 169<2.5 100 164<13 =1:50,2:50 =1 78 =1:33,2:33,8:33 =1:33,2:67 =2:50,8:50 =1 =0 =9 128 161<1.5 =0:40,2:60 =1:78,2:22 165<12.452 =1 144 =1 =1:67,8:33 =3 23 110 169<3.5 44 =3:67,8:33 =3 =3 165<31.483 58 146<0.01 =3:97,8:3 =3 =3:93,8:7 =3:71,8:29 154<1260 169<4.5 120 167<0.096 =4 =3:25,4:75 =4 165<18.746 =3:86,4:14 162<32.5 =3:40,4:60 =4 =4 6 =9 =0 31 154<540 =5 157<0.5 162<58 99 =3 =5 =4 =7 =6
t|25 22 149<3.5 23 157<0.5 6 163<0.5 169<11.5 79 162<2.5 =9 146<0.5 166<0.5 27 162<50.5 =5 =3 =8 =4 59 138 51 =1 164<13 =1:67,8:33 =1 35 =1:50,2:50 126 =1 =1:80,2:20 =1:17,2:83 148<0.5 1 155<0 127 167<0.14 =2 =1:40,2:50,8:10 110 62 =1:71,2:29 =1 =2 =3:25,4:50,5:25 =1:67,8:33 121 =1 =1:50,8:50 90 169<38.5 =8 169<40.5 =3:33,8:67 =8 =3:67,8:33 150<180 =3 =3:67,5:33 =0 149<2.5 28 146<0.5 =3:60,7:40 =4 167<0.01 4 =5 169<19.5 =5:50,8:50 =5 91 167<0.058 =5 167<0.059 70 =5 =5:75,8:25 =5 54 =5 167<0.106 =5 =5:50,8:50 =6 149<0.5 15 149<-0.5 =4 =3 162<45.5 =4 101 53 =3 =5 =4 55 150<180 =4 126 =4:67,5:33 =4 =4:60,5:40 =7 155<0.5 2 162<17 62 =3 161<0.5 =3 146<0.016 =3:50,8:50 =3 =3 90 =3 =3:83,8:17 110 =3 =5 =6
t|154<585 22 149<1.5 157<0.5 165<2.167 147<0.5 13 6 =1:6,2:94 =0 59 128 35 42 =1:80,2:20 =1:20,2:80 =1:88,2:12 =1 =1:14,2:86 =9 146<0.829 166<0.5 23 =8 =3 169<3.5 =4 129 =3:60,8:40 104 =3 146<0.49 =3 =1:33,3:67 76 84 148<0.5 169<2.5 61 96 106 93 =1:67,2:22,9:11 =1 =2 =2 165<2.75 =2:67,8:33 =2 162<33 169<3.5 =2:67,8:33 =2 =2:40,8:60 140 =1 =1:33,8:67 45 74 =1 1 =1:67,2:33 =1 =2 =9 168<0.5 =3:20,5:80 162<12 23 =3:60,4:40 =4 =4 151<540 73 165<15.52 =5 167<0.058 =5 169<4 =5:75,8:25 =5 165<13.561 =5 =5:80,8:20 135 =5 =5:33,6:67 3 146<0.009 84 =3 101 162<41 =3:67,8:33 =3 =3 165<31.483 162<40 =3 162<42 146<0.041 =3:36,8:64 =3 =3 146<0.038 =3:38,8:62 =3 =5 33 157<0.5 16 165<15.025 167<0.039 169<6.5 24 =3:25,4:75 =5 =3:20,4:80 165<14.383 =4 =3:30,4:70 165<17.296 =3 62 167<0.106 169<5 =3:62,4:25,5:12 =3 162<36 =3:43,4:57 =5 =4 =4 167<0.288 169<25.5 =6 130 73 =6:67,7:33 =6 =6 =6:86,7:14 166<0.5 168<2.5 =5:25,7:75 =7 =7
t|25 24 146<0.821 149<3.5 155<-0.5 162<12.5 131 =0 =8 1 =8 =7:40,8:60 155<0.5 81 162<4.5 45 158<0.5 =3 =1:50,3:50 =3 168<16.5 110 2 =3 78 167<0.065 =3:75,8:25 =3:67,8:33 =3 146<0.019 69 =3 79 146<0.014 =3 165<19.688 =3 =3:75,8:25 167<0.015 =3 =3:81,8:19 =3 42 =3 168<20.5 =3:40,8:60 =3 =3:67,4:33 157<0.5 22 162<57.5 149<0.5 162<45.5 16 86 62 165<19.458 =4 169<5.5 =3:75,4:25 =3:33,4:67 =4 =3:75,4:25 =4 15 =4 =3 =4 128 86 =3:33,4:67 =4 =4 =3 154<540 =5 =6 =7 29 147<0.5 99 79 90 164<13.5 =1:12,2:88 126 =1:91,2:9 =1:45,2:55 =1 123 8 165<8.78 19 69 =2 167<0.166 =2 =2:67,8:33 101 =2:50,8:50 =1:17,2:83 =1:50,8:50 21 153<0.5 =1:64,8:36 =2:67,8:33 =1:18,2:82 =1 162<113 79 =1 =1:80,8:20 =1:33,5:67 =9 =4 28 149<2.5 162<50.5 109 =5 =3 =3 =6 151<180 =5 54 =5 169<18.5 35 =5 165<15.52 =5 =5:67,8:33 131 =5 =5:67,8:33 =6
t|31 149<1.5 149<0.5 155<-0.5 169<7.5 17 103 136 100 86 =1 59 =1 =1:25,2:75 69 62 =1:80,2:20 106 =1:96,2:4 =2 =1:29,2:71 =2 =9 6 153<0.5 164<14 146<0.5 167<0.245 =8 =7:33,8:67 165<12.582 167<0.093 =1:67,8:33 =1 =1 =9 100 =2 =2:67,8:33 =0 130 106 165<11.545 =2:33,8:67 8 162<26 =8 =7:33,8:67 =8 167<0.009 =3:40,8:60 =8 =3:40,8:60 154<585 23 110 2 134 =3 168<16.5 =3 =3:89,8:11 159<0.5 =3 =3:83,8:17 162<43 165<31.483 162<38.5 =3 =3:29,8:71 =3:40,8:60 =3 146<0.265 =3 =3:60,5:40 22 154<1620 165<14.383 24 =4 =5 62 169<5.5 =4 169<9.5 =3:80,4:20 =4 162<47 =4 =3 =3:50,5:50 =3 =4 154<540 54 =5 165<15.52 87 =5 37 =5 =5:75,8:25 169<4 =5:33,8:67 =5 166<0.5 =5:20,7:80 =7 154<900 166<0.5 =4 =6 =4
t|149<2.5 149<1.5 155<-0.5 18 158<0.5 19 27 147<0.5 151<180 110 150<-180 =1 128 =1:67,2:33 =1:60,2:40 =2 127 167<0.069 =1 2 =2 100 167<0.185 =2 =2:67,8:33 169<2.5 =2 =1:29,2:71 86 =1 =2 =9 146<0.577 90 162<13 126 =0 =8 =8 =0 125 =1 =9 69 99 126 =1:43,2:14,8:43 162<3.5 =1:86,2:14 =1:57,2:43 84 121 =0:67,2:33 =1 =1 161<1 =2:75,8:25 167<0.139 35 =0:25,2:75 =1:67,2:33 150<-180 =1:67,2:33 =1:75,2:25 130 47 =8 169<38.5 =8 =3:17,8:83 =3:20,8:80 162<7 =9 =0 149<0.5 155<0.5 134 10 165<31.483 150<322 =3 169<3.5 =3:86,8:14 146<0.026 =3 167<0.09 =3 162<43 =3:67,8:33 =3 105 =3:75,8:25 =3 =1:9,3:91 69 58 =3 =3:50,8:50 =3 154<540 96 =3 =3:50,5:50 155<1.5 24 15 =4 169<7 162<46.5 61 =4 =3:29,4:71 69 101 =3 =4 =3:80,4:20 80 =3:20,4:80 =3 =3 23 111 167<0.113 154<1980 =3:57,5:43 =3 =5 =5 =4 =4 135 =5 167<0.106 =5 54 =5 =5:80,8:20 31 =7 =6
t|24 31 33 157<0.5 22 169<6.5 145<0.5 146<0.625 154<540 28 94 =8 59 =3 =3:80,8:20 169<2.5 =4 =3:17,4:83 162<57.5 165<16.244 162<48.5 167<0.07 =3:25,4:75 =4 =3 79 =4 =3:50,4:50 =4 147<0.5 156<0.5 162<62 =1 165<12.452 =1 169<1.5 =1:75,8:25 =1 123 20 121 164<13 21 167<0.143 =2:50,8:50 =1:25,2:75 =2 126 78 =1:62,2:38 =1 74 =1:27,2:73 =1:50,2:50 165<20.555 =1 =1:75,8:25 165<9.377 162<3.5 150<-180 =1:50,2:25,8:25 =2 =2 =1:75,2:25 =1 =9 =0 168<0.5 156<0.5 23 165<15.503 64 =8 165<14.859 =8 =3:29,8:71 =8 =3:75,4:25 15 154<360 =2:40,8:60 =4 =3:83,4:17 =3 110 67 =3 169<13.5 =3:67,8:33 =3 165<31.483 156<0.5 =3 169<41 86 167<0.086 =3 167<0.095 =3:89,8:11 =3 =3 =3:93,8:7 =3:25,8:75 146<0.009 164<15 155<0 =3:50,7:50 =5 =3 15 =4 168<2.5 =4:50,5:50 =4 =7 23 =6 =4 163<0.5 118 167<0.028 =3 =3:29,5:71 =3 131 133 165<13.783 =5 =5:50,6:50 =5 =5
t|31 24 33 22 112 18 155<-0.5 146<0.64 145<0.5 =8 =0 79 107 147<0.5 152<-0.5 20 152<-5 =1 43 84 =1 =1:83,2:17 =1 =1:67,2:33 35 =1:33,2:67 =1:83,2:17 =9 46 =1:22,9:78 =9 167<0.103 123 61 =2 114 102 20 =1:33,2:50,8:17 =1:83,2:17 169<1.5 =1:29,2:71 =2 =2 =1 162<52 90 167<0.138 =2 161<1 =1:20,2:80 =1:20,2:80 169<2.5 =2:83,8:17 =2:43,8:57 =1:57,2:29,8:14 154<540 129 155<0.5 134 167<0.067 =4 =3:25,4:75 =3:75,8:25 158<0.5 100 =5 9 =4 =3 =5 =3 15 =4 99 =4 120 165<16.671 =3 130 =3:28,4:72 =4 =4 12 =0 =9 145<0.5 149<0 =3:33,5:50,7:17 =4 =0 149<1 165<31.483 167<0.01 128 =3:86,8:14 =3 2 167<0.016 166<0.5 =3 168<2.5 169<42.5 154<180 =3 165<15.434 =3:82,8:18 =3 =3 =3 =3 169<4.5 156<0.5 =3:75,8:25 =3:67,8:33 =3 168<2.5 =3:57,8:43 =3 =5 =7 149<0.5 99 =3 155<1.5 =3 =5 158<0.5 150<-540 165<13.836 =5 =5:50,8:50 =5 =5 154<900 112 110 =4 =6 =6 =4
t|24 31 22 23 33 6 29 27 79 61 161<3.5 35 150<-180 165<2.5 =1 =1:67,2:33 126 =1:55,2:27,8:18 =1:40,2:60 =1 =9 167<0.093 =1:86,2:14 =1 148<0.5 51 159<0.5 123 162<1.5 =1:38,2:62 =2 =1 44 =2 102 =2:71,8:29 =2 =1:85,2:15 165<14.198 =1:67,8:33 165<18.182 =1 =1:80,8:20 166<0.5 164<14 169<2.5 69 =8 =1 150<180 1 162<44.5 =8 64 =8 169<35.5 =8 =3:33,8:67 =1:25,8:75 =7:40,8:60 =9 168<0.5 =4 149<1 =3 =5 126 149<0.5 165<9.332 =1:33,3:67 =3 =4 =3 =0 =7 129 15 154<180 =4 162<117 =4 =4:71,5:29 113 101 158<0.5 165<16.671 167<0.053 =3:43,5:57 =3 =4 =4 =4 =3 44 =3:80,4:20 119 16 169<4 162<34 167<0.084 =4 =3:20,4:80 =4 165<18.746 =3:83,4:17 =3:55,4:45 =4 =3 155<0.5 76 2 110 =3 146<0.026 162<38.5 =3 162<43 =3:75,8:25 =3 162<38.5 =3 =3:75,8:25 169<4.5 =3:83,8:17 =3 15 162<45 162<28.5 162<20.5 =3:83,8:17 =3 =3:57,8:43 =3 =3 110 =3 =5 42 =6 23 =6 =4 28 118 99 =3 129 =5:70,6:30 =5 =3:87,5:13 54 =5 91 169<18.5 =5 151<180 =5 70 =5 =5:75,8:25 165<13.305 =5 =5:75,8:25
t|154<585 22 29 155<0.5 164<13.5 27 79 149<-0.5 115 =1 167<0.093 =1:75,8:25 =1 35 =3:43,5:14,6:43 =5 123 19 100 44 =2 167<0.168 =2 =2:50,8:50 167<0.129 93 165<3.25 =2 =2:75,8:25 =2 =1:50,2:50 148<0.5 =2:43,8:57 =1:75,8:25 =1 169<11.5 1 113 61 146<0.069 =0:56,8:44 =3 =0 =8 =1 163<0.5 8 165<14.191 =3:17,8:83 =8 47 =8 167<0.009 =3:33,8:67 =8 167<0.014 =3 =3:67,8:33 146<0.5 51 =0 84 =0 =0:40,3:60 147<0.5 128 59 105 51 =1:78,2:22 =1:56,2:44 =1 =1:14,2:86 =1 =9 149<1.5 149<0.5 165<13.369 =3:67,5:33 =3 =4 73 169<17.5 =5 169<18.5 168<1.5 3 =5 =5:94,6:6 =5 =5 4 =5 =5:67,6:33 129 =4 13 =3 167<0.092 =3 =1:50,3:50 3 2 110 =3 78 93 =3 165<15.126 =3 165<16.671 146<0.016 =3:67,8:33 =3:67,8:33 =3 =3 79 =3 167<0.072 =3 =3:67,8:33 =5 26 168<0.5 165<15.025 167<0.031 =3:38,4:38,5:12,7:12 169<6.5 23 169<5.5 =4 =4:83,5:17 =4 15 =4:50,7:50 =3:33,4:67 165<16.244 =3 155<0.5 =3 24 61 =4 108 =4 169<9.5 167<0.139 =3:80,4:20 =3:40,4:60 =4 =3:43,5:57 155<1.5 =4 154<900 =6 84 =5:50,7:50 =7 =7
t|28 25 33 129 161<3.5 149<2 155<-0.5 74 112 =8 =3:25,7:75 =8 162<56.5 23 154<900 =3 =5 15 =4 167<0.095 165<16.671 =3 =4 =3:20,4:80 134 15 93 168<5.5 =4 99 =3:60,4:40 =4 =4 168<0.5 162<213 =4 =5 =4 =3:15,4:85 =6 =3 155<-0.5 146<0.599 169<5.5 27 =0 45 =0:43,8:57 =0 165<15.503 67 =8 126 =8 =3:14,8:86 =8 162<2.5 147<0.5 167<0.118 =2 =2:50,8:50 =9 20 153<0.5 148<0.5 61 =1:75,8:25 =1 140 =1 =1:50,8:50 156<0.5 =1 17 126 78 84 =1:75,2:25 =1:57,2:43 =1 42 =1:50,2:50 =1:23,2:77 162<47.5 100 =2 =2:20,8:80 =2 100 101 =1:40,2:60 =2 126 161<0.5 165<7.975 =2 =1:33,2:50,8:17 =1 =2 155<0.5 =3 167<0.027 =3 120 162<27 =3 155<1.5 =4 =3:33,5:67 =4 =7 =6 149<1.5 113 27 48 =3 62 =3 162<43 161<0.5 =3:91,8:9 =3 =3 70 =3 =3:50,8:50 =4 =5
t|31 157<0.5 18 155<-0.5 165<9.096 145<0.5 79 160<2 =9 100 105 =1 =1:91,2:9 69 42 =1:78,2:22 =1:57,2:43 =1:27,2:73 141 105 167<0.138 100 =2 169<2.5 =2 =2:75,8:25 162<16 =1:43,2:57 =2 =1:57,2:43 127 =2 =1 =0 146<0.64 =8 153<0.5 165<12.49 162<65 =1:80,8:20 =1 =1 162<45 =1:38,2:62 =2 80 155<0.5 48 161<0.5 127 =3 169<41 =3 168<4 169<42.5 165<16.408 =3:75,8:25 =3 =3 =3 110 =3 162<22.5 =3:60,8:40 =3 167<0.088 =3 146<0.028 =3:67,8:33 146<0.029 =3 =3:92,8:8 101 162<57.5 162<48.5 24 99 =3:25,4:75 =4 =3:50,5:50 118 =3:50,4:50 =3 =4 =3 155<0.5 =3 24 162<58 154<900 167<0.078 =3:70,4:30 90 =3:17,4:83 =4 15 =4 108 167<0.058 =4 =3:33,4:67 =3:17,4:83 69 =4 9 =4 =3:33,4:67 =5 162<6.5 =9 =0 24 146<0.64 161<3 131 154<540 =4:17,5:83 =7 =5 =3 1 169<11.5 150<-180 =4 162<111.5 =4 =4:33,5:67 =4 =4 54 =5 70 89 150<-360 165<13.448 =5 =5:75,8:25 =5 =5 167<0.01 =5:33,8:67 =5 157<0.5 =4 =6
t|31 24 33 29 154<142 163<0.5 18 167<0.058 146<0.632 =8 =1 156<0.5 107 27 20 161<2.5 162<58.5 =1 144 =1 =1:80,8:20 =1:67,9:33 =1:60,2:40 =0:43,1:14,8:43 167<0.119 =9 169<3.5 =1:20,9:80 =9 141 161<1.5 146<0.5 =0 19 100 167<0.166 =2 =2:88,8:12 162<52 =2 =1:67,8:33 162<41 44 =2 =8 =1 165<3.875 35 167<0.139 74 =0:25,2:75 =1:25,2:75 51 =1:67,2:33 =1:33,2:67 =1:67,2:33 =1 123 =2 =1 12 =0 =9 =3 70 22 149<1.5 165<11.271 155<-0.5 =8 =3:40,4:60 146<0.011 167<0.024 =3 131 165<14.549 =4 111 =4 =3:50,4:50 =3:29,4:71 =3 =5 155<0.5 48 67 100 169<41.5 =3 8 167<0.015 =3 165<15.434 162<49.5 =3:75,8:25 =3 =3 =3 169<4.5 =3:75,8:25 =3 =3:92,8:8 146<0.026 =3 =3:86,8:14 62 =3:43,5:57 =3 150<-10 17 =3 =3:75,8:25 162<281.5 162<58 165<16.244 162<44 169<6.5 =4 =3:14,4:29,5:57 162<48.5 =3:60,4:40 =3 58 =4 =3:33,4:67 =4 =5 149<0.5 =3 =4 =7 163<0.5 70 =3 =3:33,5:67 73 167<0.058 =5 70 =5 162<40 =5:88,8:12 =5 167<0.106 =5 167<0.118 =5:67,8:33 =5 23 =6 =4
t|112 155<-0.5 18 165<9.096 147<0.5 27 19 123 167<0.189 169<1.5 79 =1 =2 14 100 =2 162<2.5 =1:20,2:80 =2 =2 =1:40,2:20,8:40 =1 79 138 94 165<2.75 =0:6,1:94 =1 84 =1 =1:83,2:17 =1:67,2:33 164<13 =2:75,8:25 =1:50,2:50 101 =0:50,1:33,8:17 =0 =9 79 158<0.5 146<0.551 =8 167<0.097 =1:75,2:25 =1 =8 21 150<-180 =1 169<3.5 162<45.5 =1:62,8:38 =1 =8 162<50.5 =1:75,2:25 =2 98 =0 =9 155<0.5 146<0.822 10 162<28.5 2 161<0.5 =3 167<0.016 =3:62,8:38 =3 169<4.5 =3:71,8:29 =3 =3 146<0.231 =3 =1:33,3:67 =4 149<1.5 16 15 105 151<-180 62 =4 =4:43,5:57 =4 =3 70 162<43 150<360 =3:25,4:50,5:25 =3:11,4:89 162<58 =3 =3:89,4:11 118 155<1.5 101 162<45.5 108 =4 =3:33,4:67 =3 =4 80 =3:40,4:60 =4 =3 =4 28 31 158<0.5 =5:33,7:67 =7 =6 =5 25 29 154<540 145<0.5 165<15.52 169<33.5 150<180 =5 54 =5 169<18.5 =5 =5:67,8:33 93 =5 =3:20,5:80 169<3.5 =5:43,8:57 =5 163<0.5 =0 =3 97 26 =6:67,7:33 =7 =7 =4 =6
t|155<1.5 149<1.5 29 6 155<-0.5 146<0.64 =8 160<2 =9 99 1 79 42 86 101 51 =1:60,2:40 =1 =1 78 =1:22,2:78 =1 78 =1:75,2:25 =2 167<0.075 =1:83,8:17 141 51 152<-5 162<2.5 =1:33,2:56,8:11 20 162<38 =2:43,8:57 =2 =2 =2 =1:80,2:20 152<0.5 =1 =2 69 =1:75,8:25 =1 165<20.555 161<0.5 61 =1:25,2:25,8:50 =1 =1 =1:50,8:50 162<57.5 16 149<0.5 23 165<31.483 52 127 =3 165<15.434 167<0.016 162<44.5 =3:38,8:62 =3 =3 =3 96 =3 =3:62,8:38 168<3.5 68 =3:73,8:27 =3:75,8:25 =3 162<50.5 162<26 =3 167<0.047 62 =3:71,4:29 =4 111 =3:11,4:89 =4 =3 =4 9 =4 =3 169<6.5 130 23 =3 86 =4:67,5:33 =4 =4 130 27 =3 =3:67,8:33 =4 =0 157<0.5 =3 =4 149<2.5 169<3.5 162<52 133 =5:29,8:71 =5 =5 167<0.01 165<11.439 82 =5 =5:60,8:40 =5 =5 =6 149<3.5 28 17 9 70 =3:50,5:50 =3:20,5:80 =4:58,5:42 =6 =5 =7
t|31 164<11.5 149<3 112 =1:75,8:25 =4:20,5:60,7:20 =7 22 23 24 168<0.5 169<6.5 145<0.5 156<0.5 164<15 146<0.5 100 =4:60,8:40 =8 162<41 =1 1 =1:71,2:29 167<0.093 =1:67,8:33 =1 =9 9 2 152<0.5 86 153<0.5 165<15.064 123 44 =1:75,8:25 =1 =1 =1:70,8:30 161<1.5 =2 42 =1:85,2:15 =1:20,2:80 110 78 84 =1:25,2:75 =1:73,2:27 =1 =2 =2 167<0.18 162<3.5 20 =2:75,8:25 =2 =2 =2:80,8:20 =4 =0 130 106 =8 167<0.009 =3:29,8:71 =8 =4:75,8:25 155<1.5 149<0.5 =3 155<0.5 =4 =5 =7 32 169<2.5 162<52 =5:67,8:33 =5 4 =5 169<18.5 =5 169<19.5 =5:75,8:25 =5 44 96 =3 167<0.043 =3:50,5:50 =3 =3:50,5:50 15 99 100 =3:40,4:20,5:40 =3:33,4:67 =4 131 162<58 169<4.5 167<0.065 61 =3:9,4:91 =4 169<2 =4 162<47 =3:20,4:80 =3 151<-900 =3:50,4:50 165<18.746 =3 =3:62,4:38 =4 =3:58,5:42 162<113 110 100 =3 84 167<0.082 =3 =3:86,8:14 158<0.5 =3:80,8:20 =3 167<0.09 162<19.5 146<0.01 =3 78 =3:82,8:18 =3 =3 146<0.014 =3 165<15.126 =3 165<19.753 =3:67,8:33 =3:80,8:20 28 =3 =5 16 =6 =4
t|31 149<1.5 23 155<-0.5 158<0.5 145<0.5 160<2 =9 79 126 167<0.075 =1:25,2:38,8:38 61 13 =1:20,2:60,8:20 78 =1:64,2:36 =1 =1 19 =8 69 =1:33,2:67 =1:25,2:75 123 20 27 153<0.5 =1 169<1.5 =2 90 =1:20,2:80 161<0.5 =2:44,8:56 =2 165<15.173 =1:67,8:33 =8 45 101 152<-4 169<2.5 =2 161<0.5 =1:43,2:43,8:14 =1:40,2:60 =2 =2 =2 =1 =0 126 =8 162<44.5 =8 =3:25,8:75 149<0.5 154<585 165<31.483 146<0.508 36 128 110 =3 169<16.5 161<0.5 167<0.095 165<15.434 =3:83,8:17 =3 =3 =3 =3 =3 101 102 =3:67,8:33 =3 =3 162<45 =1:29,3:71 =3 167<0.018 =3:60,8:40 =3 166<0.5 155<1.5 =3 108 =3:62,5:38 =5 =4 =4 15 165<8.915 69 167<0.077 =4 =3:25,4:75 151<180 =3:50,4:50 =4 113 =4 161<0.5 =4 =3:33,4:67 118 131 129 167<0.106 58 169<4.5 99 =4 =3:18,4:82 =4 =3:50,4:50 =3 169<7 162<33 =3:50,4:50 169<4.5 =4 =3:25,4:75 167<0.094 =3 =3:25,4:75 =3:40,5:60 =3 28 =7 =5 149<2 =4 =6
t|31 24 162<65.5 22 155<2.5 145<0.5 129 155<-0.5 162<13 =7:25,8:75 =8 15 134 28 =4 169<4.5 =4 =5 =3 118 165<13.477 =4 154<900 96 =3:75,4:25 167<0.087 167<0.067 =3:75,4:25 =3:60,4:40 =3 =4 =3 169<6.5 164<15 19 32 167<0.069 167<0.046 =1 =1:67,8:33 27 141 79 =1:71,2:29 21 165<8.78 69 162<2.5 =1:20,2:80 =2 =2 =2:80,8:20 =2 =1:42,2:58 149<-0.5 =1 =3 151<-360 =3:50,4:50 162<33 =3:17,4:83 =4 156<0.5 11 13 =1:50,8:50 =1 =1 165<7.587 94 =2:60,8:40 69 =2 150<-180 =1:80,2:20 35 =1:29,2:71 =1:67,2:33 99 =1:67,8:33 =1:88,8:12 =9 168<0.5 159<0.5 =8 58 162<44.5 15 =4:83,8:17 =4 =3 =3:80,4:20 =3 18 151<180 167<0.159 =0:60,3:40 =0 =0 =0 =7 146<0.009 2 =3 169<5 167<0.063 =3:67,8:33 =3:83,8:17 =3 105 167<0.016 169<33 =3 =3:55,8:45 146<0.028 169<18.5 =3:67,8:33 =3 =3 =3 155<1.5 112 22 23 129 155<0.5 154<180 =4 =8 =5 149<-0.5 167<0.118 =1:75,8:25 =1 =3 =4 133 53 =3 =3:50,5:50 =5 29 =5 =4 =7 32 54 =5 150<180 150<-540 =5:89,8:11 =5 95 =5 167<0.012 =5:50,8:50 162<40 =5:75,8:25 =5 162<50.5 =3:30,5:70 =3 23 =6 =4
t|164<11.5 154<900 133 155<0.5 =1:25,6:50,8:25 =6 72 =7 =5:20,7:80 =7 24 29 154<585 165<2.55 145<0.5 160<2 =9 161<1.5 90 =1:7,2:93 169<1.5 =2 165<2.167 =2 =8 99 51 =1:40,2:60 74 78 =1:67,2:33 =1:67,2:33 =1 =1 =0 22 146<0.641 127 155<-0.5 =8 131 162<86.5 =3 =5:25,6:75 42 =3:20,4:80 =4 157<0.5 123 =3 =8 167<0.048 =5 =3:78,5:22 147<0.5 79 41 169<3.5 126 =1 =1:33,2:67 =2:57,5:43 =1 167<0.075 140 =1 =1:71,8:29 127 165<8.78 162<2.5 =1:50,2:50 =2 27 169<2.5 =2 =2:33,8:67 =1 101 =1 62 =2 =1:14,2:86 =9 162<99.5 146<0.01 2 =3 68 96 =3:67,8:33 =3:83,8:17 =3 167<0.01 =3:77,8:23 165<31.483 48 =3 146<0.028 =3:94,8:6 =3 110 =3 =3:33,8:67 =5 112 129 15 74 =4 151<-180 =4:50,6:50 =4 101 80 =3 154<900 =3 =4 =4 155<0.5 =3 162<27 =3 169<5 =4 15 =4 119 150<360 =3:33,4:67 =3:67,4:33 =3 149<3.5 =6 =7 129 59 157<0.5 =3 =4 165<10.896 =3 69 =3:33,4:67 =3 104 =3 68 =1:33,3:67 =3 32 =5 165<14.787 =5 162<45 81 =3:50,5:50 =3:33,5:67 =3
t|149<2.5 149<1.5 22 23 6 29 169<11.5 79 164<15 146<0.696 159<0.5 84 =8 37 =3:14,8:86 =8 15 162<55 163<0.5 =5:57,7:29,8:14 =3 =4 45 =3:60,5:40 =3 45 165<12.452 113 =1 =1:75,2:25 159<0.5 =1:57,8:43 =1 51 =1:20,2:80 =1 84 =9 =3:4,9:96 153<0.5 14 93 27 90 140 =1 =1:75,8:25 =1:75,5:25 =1:50,8:50 =3:30,4:70 69 152<0.5 =1 =2 =2 94 100 2 =2 44 =2 90 =2 =2:92,8:8 165<8.227 162<1.5 =1:50,2:50 =2 =2:33,8:67 =1:67,2:33 9 155<-0.5 159<0.5 126 =8 167<0.009 =3:25,8:75 =8 146<0.063 =3:33,8:67 =8 =3 =3 129 =4 167<0.116 =3 =1:33,3:67 =0 168<0.5 131 101 169<6.5 15 =4 162<46.5 165<18.697 =4 9 =3:67,4:33 =4 =3 165<22.938 162<41.5 =3:75,4:25 =3:83,4:17 =4 =4 =3:25,5:75 162<9 =3:14,4:86 =4 84 165<31.483 67 158<0.5 =3 167<0.016 93 =3 167<0.015 =3 =3:90,8:10 =3 61 169<12 =3:67,8:33 =3 =3 =3:80,8:20 162<29 69 =3 =3:43,8:57 =3 165<15.52 4 =5 151<180 =5 158<0.5 =5 =5:88,8:12 169<3.5 =5:83,8:17 =5 31 =7 =6
t|31 33 24 23 22 145<0.5 166<0.5 27 161<3.5 66 2 152<0.5 141 20 156<0.5 =1 19 162<50.5 =1:33,2:67 =2 165<3.625 42 86 =1:78,2:22 =1:62,2:38 =2 165<15.842 =1 =1:67,8:33 86 =1:60,2:20,8:20 =2 =1 =2 19 167<0.122 169<1.5 =1:12,2:88 =2 20 =1:20,2:80 =1:29,2:57,8:14 =2:50,8:50 =1 =9 147<0.5 146<0.237 151<-180 =7:33,8:67 106 37 =8 =3:12,8:88 165<15.503 =3:25,8:75 =8 =1:67,8:33 =9 129 149<1.5 154<180 =4 167<0.046 =3:33,4:67 =4 =5 =3 27 =0 156<0.5 =0 =0:80,3:20 155<0.5 84 99 110 =3 165<28.309 58 =3 =3:93,8:7 =3:92,8:8 =3 169<4.5 =3:82,8:18 =3 157<0.5 =3 =5 154<180 =4 165<13.479 127 =4 =3:40,5:60 9 162<30.5 =3:67,4:33 165<14.859 =3 69 =4 165<18.182 =4 =3:60,4:40 111 =3:92,4:8 15 =4 167<0.097 =3:36,4:64 =3 149<0.5 165<20.411 167<0.034 =3:33,5:67 =3 =3:60,5:40 167<0.11 165<15.52 4 =5 82 =5 40 158<0.5 =5 =5:83,8:17 =5 54 =5 150<180 =5 =5:75,8:25 162<56 =5:50,8:50 =5 7 =7 =5:22,7:78 16 =6 =4
t|25 24 149<3.5 149<0.5 22 18 163<0.5 167<0.031 23 78 =8 169<38.5 =8 162<44.5 =8 =3:25,8:75 45 69 =3:86,5:14 =3:60,4:40 =4 154<540 79 27 164<15 32 128 42 78 152<-0.5 =1:75,2:25 =1:40,2:60 =1 =1:20,2:80 74 =1 167<0.101 =1:67,2:33 162<3.5 =1 =0:17,1:83 =3:60,5:40 =9 162<6.5 =9 1 167<0.171 =8 =0:62,8:38 =1 123 145<0.5 27 19 167<0.069 =1:80,3:20 =2 162<42.5 13 =2:40,8:60 =1:75,2:25 =1 =1:78,8:22 =0 =1 165<14.383 162<44 =4:60,7:40 =4 169<3.5 45 =4 =3:29,4:71 167<0.069 162<43 =4 =3 16 165<21.696 80 =3:50,4:50 =3:83,4:17 =4 =4 150<-190 165<11.729 =3 =3:40,8:60 165<8.353 =1:33,3:67 =3 17 =9 =0 52 146<0.01 =3 76 146<0.012 =3:60,8:40 110 =3 167<0.086 =3 146<0.029 =3:92,8:8 =3:86,8:14 =3:93,8:7 90 =3:80,8:20 =3 164<11.5 =6 149<1.5 =4 162<70.5 62 =5:67,6:33 =5:60,6:40 =5 =7 28 167<0.145 112 118 167<0.028 =3 =3:50,5:50 71 =3:80,5:20 =3 =6 =5 135 54 =5 167<0.01 86 =5:80,8:20 =5 =5 168<3.5 168<2.5 =5 54 =5 =5:60,8:40 =5 =6
t|24 149<2.5 1 22 6 159<0.5 27 160<2 =9 2 100 8 =1 99 =1:20,2:80 162<46.5 =1:60,8:40 =1 141 =1:33,3:67 152<0.5 =1 =2 117 =2 =1:50,2:50 29 146<0.632 154<180 =8 37 =3:20,8:80 =8 =9 =3 23 155<-0.5 27 136 8 96 113 59 51 =1 167<0.129 =1 =1:86,2:14 =1:14,2:86 =1:21,2:79 52 167<0.101 =2 =2:20,8:80 =2 165<14.175 =1:33,2:67 165<15.77 =1 =1:67,8:33 =2 165<12.656 =3:25,8:75 =8 155<0.5 146<0.766 165<6.834 =1:33,3:67 134 =3 =3:86,8:14 =4 157<0.5 101 =4 =3 =5 165<15.467 15 28 =4 165<12.145 =4:40,5:60 =4 131 99 =4 167<0.076 =3:75,4:25 =3:20,4:80 =3:50,5:50 15 =4 81 165<21.696 108 165<16.671 =3 =4 =3 =4 =4 =0 162<99.5 128 168<2.5 165<31.483 165<15.434 146<0.009 =3 162<44.5 62 =3 =3:60,8:40 =3 =3 150<180 =3:33,8:67 =3:60,8:40 =3 36 =3 167<0.08 101 167<0.044 =3 =3:67,8:33 =3 =3:67,8:33 =5 112 29 28 146<0.5 69 =3:25,8:75 =3 79 =1 =1:80,8:20 =5 151<180 110 =3 =4 146<0.5 =3 =4 =4 25 33 =6 =7 =6 15 28 =5:90,6:10 54 =5 165<15.338 167<0.01 162<112.5 =5:56,8:44 =5 =5 169<3.5 =5:50,8:50 =5 167<0.116 70 =3 =3:67,5:33 =5
t|31 24 149<3 23 155<-0.5 145<0.5 164<12.5 146<0.64 53 =8 159<0.5 =8 =3:33,7:33,8:33 165<6.907 167<0.194 162<4.5 19 11 167<0.082 =1:25,2:75 162<1.5 =1:25,2:75 =2 =1:33,2:67 =1:17,2:33,8:50 =2 =2:60,8:40 102 84 143 165<17.16 =1:67,8:33 =2:50,8:50 =1 144 =1 =1:88,8:12 21 =1:75,2:25 =2 160<2 =9 110 152<0.5 69 51 =1 42 =1:88,2:12 =1:25,2:75 101 =1:20,2:80 84 =1 =1:67,2:33 =2 =2 =0 146<0.846 27 149<1 2 165<31.483 =3 =3:80,8:20 90 156<0.5 =3 =3:83,8:17 =3:88,8:12 =5 149<-0.5 =4 131 70 162<107.5 =3 =3:80,5:20 =3:75,8:25 =5 =4 155<0.5 =4 127 15 =4 53 101 157<0.5 154<900 118 167<0.065 =3:62,4:38 =3 =3 162<45.5 108 =4 =3:29,4:71 =3 =4 =4 =5 =3:43,5:57 =7 96 4 165<15.52 =5 3 =5 37 167<0.057 =5 =5:75,8:25 =5 87 =5 =5:79,8:21 81 =3:38,5:62 162<50.5 =3:50,5:50 =3 154<900 149<2 =4 =6 =4
t|31 22 149<3 3 155<0.5 129 146<0.64 168<0.5 158<0.5 =7:33,8:67 =8 149<1 165<14.389 =3:67,8:33 =3 =5 =4 6 166<0.5 27 19 164<15 167<0.072 162<46 =1:67,2:33 =1 123 79 156<0.5 =1 =1:50,2:50 164<12.5 117 167<0.15 =2 =2:60,8:40 =2:71,8:29 =2 =1 =9 96 126 79 167<0.093 =1:70,8:30 105 =1 =1:84,2:16 =1:50,2:50 69 =1:33,2:67 =1:44,2:56 100 167<0.063 =1 =1:50,8:50 =2:29,8:71 107 167<0.085 =8 =1 =9 =3 =0 157<0.5 15 127 155<1.5 =4 =5 =3 23 108 =3 =5 162<45.5 99 =3:50,4:50 162<29 =3:25,4:75 =4 62 =3 165<13.477 =4 =3 17 =4 51 =5 162<67 24 =4:80,5:20 =5 =5 149<1.5 17 =5 27 =4 =3:25,8:75 =5 =7 128 37 110 =3 146<0.026 45 =3 146<0.01 =3 162<19.5 58 =3:80,8:20 =3:75,8:25 =3 169<14.5 165<19.167 =3 =3:80,8:20 165<16.651 =3:50,8:50 =3 =3:40,5:60 52 =3 90 169<4.5 =3:67,8:33 =3 =3 17 =4 =6
t|149<2.5 155<0.5 154<142 23 5 168<0.5 164<13.5 146<0.64 165<3.554 =0 169<38.5 =8 169<39.5 =3:57,8:43 =8 99 1 153<0.5 152<0.5 169<4.5 167<0.075 =1:80,8:20 =1 =2 =2 90 =2 101 102 =8 =2 =2 117 =1 =1:62,8:38 140 79 =1 =1:75,2:25 =1:67,8:33 18 147<0.5 128 42 100 =1:78,2:22 84 =1:67,2:33 =1:56,2:44 69 =1:20,2:80 =1:25,2:75 137 =0:18,1:82 =1 =9 147<0.5 =0 =9 151<180 157<0.5 19 =3 104 =3 =1:60,3:40 74 =4:83,5:17 =4 129 84 53 =4:75,5:25 =4 =4 =3 =3 =4 53 155<-0.5 =8 110 2 27 =3 74 134 =3 =3:83,8:17 =3 150<180 =3:91,8:9 169<5 =3:80,8:20 =3 161<0.5 146<0.026 167<0.015 =3 162<44.5 48 =3:75,8:25 =3 =3 165<15.434 =3:67,8:33 =3 150<180 =3:67,8:33 =3:60,8:40 =7:27,8:73 163<0.5 15 162<50.5 165<15.332 167<0.057 =4:71,5:29 =4 =4 =4 3 24 119 162<45.5 167<0.142 =4 =3:50,4:50 155<1.5 162<58 =3 =4 =4 =3 162<45 =3:17,5:83 =3 =5 23 157<0.5 93 =3:40,5:60 =3 38 =5 162<43.5 168<3.5 =5:86,8:14 =5 =5 17 =4 167<0.044 =4:43,5:57 =4 33 =6 =7
t|149<2.5 155<0.5 23 22 166<0.5 6 169<6.5 161<3.5 19 113 156<0.5 =1 153<0.5 45 152<0.5 61 =1 143 =1:86,8:14 =1 =2 =2 20 =2 165<2.417 69 167<0.114 =1:33,2:67 =2 =2 167<0.14 =2:80,8:20 =1:20,2:40,8:40 =8 59 156<0.5 144 =1 =1:60,8:40 148<0.5 17 126 78 =1:78,2:22 =1 =1:58,2:42 =2:71,8:29 167<0.061 =1 =1:44,8:56 =1:25,2:75 =9 156<0.5 =8 =3:25,7:25,8:50 =0 157<0.5 134 167<0.119 =3 168<4 =1:25,3:75 =3 =3:86,8:14 29 =3:11,5:89 =4 165<31.483 36 =3 90 =3 =3:75,8:25 146<0.05 =3:75,8:25 =3 168<8.5 =4 161<0.5 =4 =3:25,4:75 157<0.5 23 162<50.5 108 167<0.022 =3 =5 =5 28 17 =3 =4 =3 165<13.479 165<9.062 168<3.5 =4 =3:60,4:40 =4 81 15 =4 120 162<45.5 8 =4 =3:80,4:20 =3 =4 =4 149<1.5 =4:84,5:16 162<40 70 =5 151<180 =5 =5:89,8:11 =5 73 31 =7 =6 155<2.5 25 =7 =6 135 =7 =6
t|28 23 149<3.5 154<540 155<-0.5 6 167<0.058 19 169<4.5 =1:45,8:55 156<0.5 165<15.503 106 =8 =3:29,8:71 =8 =3:20,8:80 =1 147<0.5 146<0.605 =8 79 42 45 113 162<41 =1 1 =1:57,2:43 =1 =1:67,2:33 59 =1:60,2:40 =1:50,2:50 69 =1:33,2:67 =2 123 165<8.616 150<-180 162<3.5 152<-5 =2:22,8:78 =1:50,2:50 =2 =2 167<0.077 74 =1:80,2:20 =1:80,8:20 153<0.5 =1 21 =2:33,8:67 =2 =1 =9 =0 146<0.829 25 75 =3 162<19 =1:40,3:60 =3 =6 =4 157<0.5 17 99 =3 154<900 =3 =5 =4 162<10.5 73 =6 =6:60,7:40 151<-540 27 =6 51 =6:75,7:25 =6 =6 =7 15 129 =4 =3:25,4:75 162<58 154<900 162<48.5 =3:60,4:40 =3 162<45.5 108 =4 =3:25,4:75 =3 =4 22 155<0.5 162<78.5 =3 =3:33,5:33,8:33 105 157<0.5 =4 165<15.52 =5 38 54 =5 71 =5:75,8:25 =5 167<0.065 =5 =5:83,8:17 =3 165<31.483 155<0.5 68 127 =3 146<0.019 146<0.009 =3 169<68 154<180 =3 151<-180 165<16.671 =3:80,8:20 =3 162<35 =3 =3:83,8:17 =3 =3 169<14.5 =3 167<0.086 =3 =3:60,8:40 86 =3:60,5:40 162<72 =3 =3:89,5:11 110 =3 169<24.5 =3:75,8:25 =3:20,8:80
t|31 149<1.5 22 149<0.5 6 155<-0.5 27 147<0.5 2 136 156<0.5 =1 106 20 21 151<180 165<3.625 150<-180 =1:71,2:29 78 =1:12,2:88 69 =1:33,2:67 =1:80,2:20 =1 161<0.5 167<0.063 =1 =1:60,8:40 =1 162<50.5 =1:50,2:50 =2 96 =1 =1:71,2:14,8:14 =2 =2 100 =2 162<3.5 20 =2:17,8:83 =1:20,2:80 =2 =9 160<2 =9 158<0.5 1 =8 =1 126 =8 165<16.084 =3:43,8:57 =8 154<540 162<245.5 168<10.5 146<0.508 =3 162<43.5 =1:50,3:50 =3 =3:40,8:60 =5 71 162<57.5 119 23 =3:40,5:60 162<50.5 15 =4 169<5.5 162<29.5 =3:20,4:80 =4 =3:62,4:38 167<0.065 =3:50,4:50 =3:90,4:10 =3 =4 15 =4:12,5:88 129 =3 81 =3:50,5:50 =3:67,4:33 =0 =4 110 2 =3 167<0.052 =3:83,8:17 =3 150<180 151<-180 165<15.434 78 162<56.5 =3:67,8:33 =3 =3 =3 =3 162<46 167<0.086 =3 =3:55,8:45 =3 24 154<540 =5 =7 54 =5 167<0.011 165<11.441 =5:80,8:20 =5 165<15.52 =5 169<3.5 =5:67,8:33 =5 16 =6 =4
t|25 22 33 1 112 6 146<0.773 23 156<0.5 87 129 155<-0.5 =8 =3:70,4:20,8:10 47 =8 165<15.503 =3:20,8:80 =8 169<6 =8 =3 149<1 149<-0.5 162<57.5 151<180 118 102 =3:50,5:25,8:25 =3 =3 =8 =4:81,8:19 =3 154<540 =5 =6 15 128 127 =4 =3:25,5:75 =4 154<540 =3 167<0.027 151<-360 =3:75,4:25 =3 118 111 167<0.144 167<0.059 =4 162<41.5 =4 =3:33,4:67 =3:75,4:25 167<0.084 =3:36,4:64 =3:80,4:20 =3 124 99 94 123 148<0.5 84 165<17.414 93 90 162<1.5 =1:33,2:17,9:50 100 =2:86,4:14 =2 167<0.108 =2 101 =2:67,8:33 =2 =2 =2:57,8:43 93 74 =1 =1:60,2:40 =2:75,4:25 =1 =1 165<3.625 100 45 =1:88,2:12 59 =1:80,2:20 =1:38,2:62 74 35 =2 =1:50,2:50 =1:25,2:75 =1 125 79 =1 162<44 =1:50,2:50 =1 =9 =9 =0 154<180 165<6.008 =0 =4 149<2.5 167<0.236 4 162<40 162<34 =5 169<3.5 =5:83,8:17 =5 =5 168<1.5 =5:83,8:17 =5 3 =5:60,7:40 =5 =6 28 157<0.5 168<0.5 99 =1 61 =1:67,8:33 =1 =3 29 151<-540 =6:67,7:33 =6 =4 =5 166<0.5 =5:45,7:55 =7 110 2 =3 68 156<0.5 =3:67,8:33 =3:80,8:20 =3 37 162<19.5 162<15.5 =3 =3:43,8:57 =3 =3:33,5:67 =6
t|25 24 149<3.5 22 23 18 8 166<0.5 147<0.5 156<0.5 19 113 167<0.054 =8 165<2.75 =0:67,1:33 =1 =8 17 =1 =0:10,1:90 123 164<13.5 162<30 20 162<6.5 100 =2 =2:83,8:17 =0:50,2:38,7:12 162<1.5 =1:50,2:50 61 =2 162<2.5 =2:75,8:25 =2 =1:12,3:38,7:38,8:12 42 79 113 =1 =1:86,2:14 =0:20,1:40,2:40 152<-0.5 =1:83,2:17 =1:20,2:80 =1 =9 129 164<11.5 =6 95 150<180 149<1.5 168<9.5 118 =4 167<0.053 =3:40,4:60 =4 =3:80,8:20 =5 45 =5 =4:50,6:50 =5 146<0.49 =3 169<12.5 =1:50,3:50 =3 169<5 167<0.069 90 =1:33,2:11,8:56 =1 84 =2 =1 =8 161<4.5 =0 =9 149<0.5 128 =3 99 =4 167<0.027 =3:67,4:33 16 165<16.671 165<15.025 169<3.5 =4 =3:22,4:67,5:11 =3 9 =3:25,4:75 =4 =4 =4 149<1 110 100 =3 36 =3 =3:50,8:50 45 =3 162<43 162<35 =3 =3:14,8:86 =3 =5 =7 168<0.5 162<50.5 =3:33,5:67 =3 149<2.5 151<180 =5 87 =5 167<0.057 158<0.5 =5 35 =5:75,8:25 =5 54 =5 =5:75,8:25 =6 =6
t|154<585 24 149<0.5 165<2.55 153<0.5 162<8 18 =1:14,9:86 =9 =0 161<1.5 165<2.417 =2 =2:67,8:33 42 99 59 126 =1 =1:67,2:33 =1:40,2:60 =1 =1:33,2:67 146<0.829 154<142 168<0.5 =8 19 =3 =1:6,3:94 165<10.69 100 =3 113 =3:50,8:50 =8 127 =3 76 68 168<2.5 169<41.5 165<24.42 =3 =3:67,8:33 =3 =3 146<0.026 =3 161<0.5 105 162<34.5 =3 =3:50,8:50 =3 =3:67,8:33 162<46 =3:67,8:33 =3 110 19 123 79 162<3 =9 167<0.075 =2:25,5:75 =1 148<0.5 165<8.78 =2 169<1.5 =1:50,2:50 100 =2 =1:33,2:33,8:33 =1 =1 140 165<3.25 =1:67,2:33 61 =1:86,2:14 =1 =1:40,8:60 =2 154<180 =4 127 70 =4:45,6:55 =4 =5 150<-540 169<2.5 =5:86,8:14 =5 168<1.5 162<40 151<180 =5 =5:83,8:17 4 =5 =5:91,8:9 =5 83 149<3.5 157<0.5 165<15.025 81 44 155<1.5 =4 =4:83,5:17 162<35.5 =4 =3:44,4:56 =4:20,5:80 162<45.5 155<0.5 =3 162<26 =3 23 =3:80,5:20 =4 102 =3 =3:89,4:11 73 =6 39 =6 =6:75,7:25 =7 33 =6 =7
t|164<11.5 133 95 165<17.519 =6 =6:67,8:33 =6 26 155<2.5 =4:25,5:75 =7 =7 146<0.846 69 112 164<13 156<0.5 22 166<0.5 27 154<900 =3:50,4:50 =3:14,4:86 165<7.296 =0:57,8:43 47 =8 165<15.064 =8 165<20.411 =3:25,8:75 =8 165<13.946 =3 =3:75,4:25 =3 155<0.5 148<0.5 62 165<6.054 =0:11,3:89 167<0.268 =3 =3:80,8:20 163<0.5 =0:40,3:60 161<0.5 110 =3 162<43 162<32 =3 =3:60,8:40 =3 =3:78,8:22 79 =3 =8 110 150<10 23 27 80 154<900 =3 =3:67,5:33 =5 =4 16 167<0.08 162<58 162<45.5 =4 111 =3 =3:57,4:43 =4 165<15.025 =4 =3:40,4:60 =4 155<1.5 =3 167<0.098 =3:17,5:83 =3:43,5:57 45 =5 =5:57,6:43 164<16 =0 =3 28 30 25 163<0.5 =0:95,3:5 =7 =6 =3 165<15.52 =5 95 =5 150<180 =5 54 =5 =5:75,8:25 155<-0.5 165<8.689 =0 =8 150<180 162<113 110 36 =3 =3:86,8:14 146<0.015 =3 58 =3 =3:86,8:14 =3:83,5:17 165<14.857 =4 165<19.038 =3:57,4:43 =3:33,4:67 157<0.5 147<0.5 99 123 19 167<0.058 =1 79 21 =1:67,2:33 =1 162<2.5 165<2.75 =2:86,8:14 =2 =2 10 =1:12,8:88 45 101 =1:53,2:47 =1:83,2:17 69 =1:80,2:20 =1 =1 115 =1 162<65 =1:67,8:33 =1 =9 131 =4 =5
t|149<2.5 129 149<1.5 22 29 155<-0.5 156<0.5 =8 =3:14,7:14,8:71 16 162<57.5 162<48.5 23 =3:11,5:89 131 =4 =3:38,4:62 =3 154<540 128 =4 =3:25,5:50,8:25 =4 =4 =4 =3 4 150<-540 3 =5 38 =5 167<0.075 =5 =5:80,8:20 =5 150<180 =5 95 =5 =5:60,8:40 165<3.55 145<0.5 161<3.5 99 127 44 100 =1:75,3:25 69 =1:57,2:43 =1:33,2:67 150<-180 167<0.116 =1:17,2:83 =2:67,8:33 162<2.5 =1:17,2:83 =2 150<-180 153<0.5 =2 59 =1:75,2:25 =1:50,2:50 =1 =1 =9 168<0.5 =0 =3 154<142 156<0.5 149<-0.5 146<0.628 =8 76 167<0.093 =1:82,2:9,8:9 =1 =9 165<10.012 =1:25,3:75 =3 96 153<0.65 =3 =1 167<0.077 140 74 =1:75,8:25 =1 =1:60,8:40 167<0.163 61 169<3 =2 =2:67,8:33 =2 =1:33,2:67 23 22 99 =3 =5 165<31.483 165<6.054 105 96 167<0.05 =3:75,8:25 =3 =3:75,8:25 =3 146<0.01 =3 169<24.5 =3 146<0.01 =3:60,8:40 146<0.019 105 79 165<14.936 =3 =3:60,8:40 =3 =3 =3 146<0.038 169<36 =3:20,8:80 =3 =3 169<4.5 =4 162<44.5 96 =3:50,4:50 162<40 =3:40,4:60 =4 =3 33 =6 =7
t|25 24 154<900 146<0.829 155<-0.5 165<3.554 =0 37 =8 =3:17,8:83 22 149<1.5 155<0.5 134 17 =1:12,3:88 =3 =3:83,8:17 165<14.549 128 32 169<2.5 =4 =3:38,4:62 =3 =4 165<16.671 =3 =3:17,4:83 149<2.5 =5 31 =7 =6 95 165<31.483 110 =3 133 165<15.434 76 79 =3 167<0.014 =3 165<15.126 =3 =3:50,8:50 =3:80,8:20 =3 =3:50,5:50 105 =3:40,8:60 =3 =3:75,5:25 29 164<15 19 84 100 150<-180 128 =2 20 167<0.087 =1:20,2:80 =2 167<0.166 =2 =2:67,8:33 162<49.5 =2 =2:33,5:67 123 27 8 165<3.25 162<2.5 =1:33,2:67 =2 =2 =1:80,2:20 =1 =1 61 =1:86,2:14 =1 42 165<18.218 150<-180 59 =1:67,8:33 =1:20,2:80 35 =1 128 =1:80,2:20 =1:67,2:33 =1:50,8:50 =1:38,2:62 =9 =4 33 111 169<4.5 =4 151<-180 =4:38,7:62 69 =3:67,4:33 =3 =4 =7 15 161<-0.5 168<2.5 =5:40,6:60 =6 162<37 135 162<34 =5 168<1.5 81 =5:71,8:29 =5 =5 =5:71,8:29 4 =5 70 =5 =5:80,8:20 165<20.411 =3 =3:33,5:67 =6
t|31 22 24 164<11.5 168<0.5 =1:33,7:67 146<0.108 =7 =4:25,7:75 129 149<1.5 149<0.5 155<0.5 167<0.014 =3:88,8:12 =8 15 =4 162<46.5 =4 162<58 =3 53 =4 =5 =4 28 =7 =5 6 163<0.5 169<11.5 164<15 154<540 79 152<-0.5 167<0.048 =8 105 165<14.627 =1 =1:86,2:14 =1:78,2:22 165<2.5 =1:64,2:36 =2 127 20 153<0.5 =1:75,8:25 102 165<18.182 =2 =2:50,8:50 =2 159<0.5 162<16.5 =2 =1:14,2:86 =2:85,8:15 136 19 =1 =1:57,2:43 =2 169<4.5 162<33 =3:17,4:83 =4 76 162<44.5 167<0.129 =4 =3:33,4:67 =3 =3:67,4:33 =9 79 146<0.009 47 =8 162<44.5 =8 =3:17,8:83 =8 =4:25,8:75 =3 =0 28 162<50.5 167<0.032 =3:71,5:29 =5 =3 165<15.52 =5 169<3.5 =5:75,8:25 =5 2 162<113 169<40.5 167<0.01 146<0.009 =3 165<15.434 =3:75,8:25 =3 48 =3 162<38.5 =3 146<0.028 167<0.077 =3 =3:80,8:20 =3 167<0.015 =3 168<4.5 165<23.524 28 =3 162<46 =3:83,8:17 =3 =3:40,8:60 =3 129 =3:40,5:60 =3 167<0.04 =3 =3:64,8:36 23 =6 =4
t|31 24 149<3 22 163<0.5 164<13.5 130 11 151<180 146<0.64 154<720 6 150<180 =8 =3:33,8:67 =0 162<44.5 61 =3:17,4:50,7:33 =4 108 =3:50,4:30,7:20 =3 70 61 =1:40,2:40,8:20 162<45 165<13.149 =1 =1:80,2:20 =1 =5 6 167<0.069 99 =1:67,8:33 =1:33,8:67 165<14.098 165<2.417 =2 165<3.25 =1:20,2:60,8:20 21 167<0.109 =1:25,2:75 =2 =2 =1:20,2:60,4:20 =0 152<0.5 86 =1 =2 =2 165<14.549 9 =3:17,4:83 =4 162<47 121 =4 =8 =3 147<0.5 145<0.5 137 74 167<0.139 =1:50,2:50 =1 42 =1:43,2:57 =1:67,2:33 =1 =0 =9 157<0.5 3 149<0.5 7 =3 154<180 =3 =3:75,8:25 =4 =4 131 146<0.009 =3:10,5:90 =4 =5 169<24.5 67 162<113 =3 =3:71,5:29 169<15 =3:50,8:50 =3 15 162<43 110 =3 167<0.015 146<0.014 =3 167<0.01 =3:67,8:33 =3 =3:64,8:36 =3 =3 =7 32 169<2.5 73 =5 =5:75,8:25 167<0.01 167<0.01 =5 151<180 =5 =5:75,8:25 =5 165<14.787 =5 165<20.411 =3 =3:50,5:50 23 =6 =4
t|24 154<585 23 6 146<0.829 22 149<-0.5 53 167<0.009 162<44.5 =8 =3:29,8:71 =8 =3:25,8:75 129 149<1 =3 87 74 =5:33,6:67 =5 =5 =3 149<1 36 110 =3 146<0.01 =3 162<43 48 162<35 161<0.5 =3 =3:75,8:25 =3:17,8:83 162<32 =3 =3:83,8:17 =3 101 169<5 =3:50,8:50 =3 =3 =5 166<0.5 147<0.5 19 123 79 90 11 =1:60,2:40 =1:25,2:75 =1 165<14.098 162<2.5 =2:71,8:29 128 =2 169<3.5 2 =1:9,2:91 =2 =2:83,8:17 74 =1:67,2:33 167<0.125 =1:20,2:80 =1:33,2:67 =1 84 165<3.625 151<180 152<-0.5 =1:71,2:29 74 =1:14,2:86 =1:22,2:78 =1:40,2:20,8:40 161<1 162<42.5 =1:33,8:67 =1 =1 86 144 159<0.5 =1 =1:80,2:20 =1:86,8:14 45 =1:50,2:50 =1:33,2:67 =9 =4 =0 90 166<0.5 169<42.5 =3:14,4:86 =4 =4 =3:50,4:25,5:25 31 133 165<14.383 9 169<4 =4 =4:67,7:33 =4 154<900 61 162<47 =4 =3 =3 16 169<4.5 167<0.128 =4 =3:20,4:80 70 =3:83,4:17 =3:86,4:14 =4 =7 157<0.5 =4 =6 28 118 166<0.5 150<180 =3:50,5:50 =5 =6 =3 54 =5 162<40 167<0.057 =5 =5:55,8:45 70 =5 169<17 =5 =5:50,8:50
t|31 155<0.5 149<0.5 169<3.5 155<-0.5 162<8.5 161<3.5 17 128 161<2.5 62 152<-0.5 78 =1:33,2:67 =1 74 =2 =1:50,2:50 152<0.5 151<180 =1:75,2:25 =1 =2 =1 =1 162<1.5 =1:25,2:75 90 =2 167<0.108 =2 =2:75,8:25 =9 145<0.5 154<180 1 19 148<0.5 156<0.5 =1:67,2:33 =2 =1 153<0.5 162<44.5 =1:75,8:25 =1 =1:67,2:33 61 =1:40,8:60 =1 =8 =0 99 165<8.616 149<-0.5 =3:80,8:20 =3 =3 =3 156<0.5 69 155<-0.5 27 61 77 =0:50,9:50 =0 =1 167<0.088 169<38 =8 58 165<16.084 =3:40,8:60 =8 =8 =0:50,9:50 165<6.907 =1:60,3:40 150<-540 =3:75,8:25 =3 22 169<29.5 =3:25,8:75 =8 161<0.5 84 146<0.018 =3 169<26 78 =3:92,8:8 =3 =3 51 =3 =3:83,8:17 169<19.5 =3 =3:78,8:22 155<-0.5 20 8 =2:67,7:33 =8 101 =2:80,8:20 =2 =3 149<1.5 =4 =5 155<2.5 32 23 166<0.5 167<0.022 =3 =3:70,5:30 149<1 =3 73 24 128 =5 =5:14,7:86 4 167<0.058 =5 70 =5 54 =5 =5:80,8:20 168<1.5 =5:90,8:10 =5 133 54 =5 162<89 =5:67,8:33 =5 =7 37 =4 =4:67,5:33 16 118 24 167<0.108 167<0.021 =3:67,5:33 167<0.069 169<5.5 154<900 =3:38,4:46,5:15 =4 =4 =4 162<48.5 162<30.5 =3:88,4:12 =4 =3 15 =5 71 =5 =3:25,5:75 71 150<180 =3:33,4:67 =3:75,4:25 =3 =4 =7 23 =6 =4
t|17 22 23 147<0.5 164<12.5 162<112 155<-0.5 =1:33,2:67 165<20.411 165<14.787 155<1 =3 =5 =3 =3:50,5:50 =7 106 159<0.5 =1 13 =2 152<-5 =1 59 150<-180 =1 =1:50,2:50 =2 =2 =9 154<540 32 =4 157<0.5 =3 =5 167<0.022 =3 162<58 162<48.5 167<0.146 44 =4 79 =4 =3:14,4:86 =3:60,4:40 111 =3:62,4:38 =3 =4 100 =3 169<5.5 =3:29,8:71 =3 24 164<11.5 82 133 112 130 =1:8,6:69,8:23 =6 =6 154<900 =4:40,7:60 =7 133 167<0.288 =6 =6:83,7:17 =7 23 22 18 149<2.5 146<0.787 149<-0.5 9 6 159<0.5 =8 162<34.5 =3:33,8:67 =8 =0 =4 149<1 28 =3 99 =3 =3:75,8:25 =5 129 =4 164<14 2 153<0.5 =1 21 =2:71,8:29 =2 150<-180 20 167<0.116 =1:25,2:75 =1:33,2:33,8:33 =2 169<2.5 =2 169<3.5 =1:25,2:75 =2 =9 133 =6 =7 =0 149<1 167<0.01 =3:94,8:6 167<0.016 167<0.015 =3 =3:90,8:10 =3 =5 128 168<5 167<0.079 =4:33,5:67 =4 =3 =4 164<11.5 =5:71,6:29 169<2.5 150<-540 168<2.5 =5 =5:67,8:33 =5 70 =5 54 =5 148<0.5 162<112.5 =5:67,8:33 =5 =5
t|31 149<1.5 23 6 168<0.5 146<0.652 17 155<1.5 2 =3 78 167<0.05 =3:67,8:33 =3:86,8:14 =3 169<6.5 108 =3:25,5:75 =5 =3 166<0.5 150<180 167<0.009 35 76 165<15.503 =3:33,8:67 =8 =8 =8 =8 =7:20,8:80 =4 161<3.5 156<0.5 61 =1:75,8:25 =1 123 148<0.5 164<13.5 165<14.098 =2 162<53 =2:80,8:20 =1 152<-5 =1 162<3.5 100 45 =1:75,2:25 84 =1:71,2:29 =1:57,2:43 =1:56,2:44 =1:30,2:70 150<-180 =1 167<0.063 =1 =1:75,8:25 =1 =9 149<0.5 110 76 =3 129 =3:67,8:33 =3 169<40.5 169<16.5 162<38.5 =3 167<0.095 =3:83,8:17 =3 =3 167<0.015 =3 =3:67,8:33 =4 =0 149<0.5 15 90 162<64 =3:50,4:50 =4 =4 112 167<0.027 =3 167<0.069 162<46.5 =4 165<13.915 =4 =3 99 =3:75,4:25 165<16.671 45 =3:33,4:67 =3 162<26 =3 =4 =5 =4 28 =7 150<-540 167<0.106 =5 169<3.5 =5:80,8:20 =5 54 =5 167<0.01 70 =5 =5:86,8:14 35 =5 =5:97,8:3 16 =6 =4
t|24 25 154<900 22 129 146<0.64 157<0.5 155<-0.5 =8 130 165<13.479 156<0.5 =3:50,4:50 =4 =3 80 169<6.5 =4 =3:12,4:88 16 118 101 167<0.1 165<14.787 =4 =3:62,4:38 =3:75,4:25 =4 =3 =4 164<11.5 27 =7 =6 28 155<1 =3 =6:40,7:60 =5 162<278 =4 132 =4:93,5:7 =4 29 145<0.5 158<0.5 147<0.5 151<190 156<0.5 144 8 =1 =1:89,2:11 =1:67,8:33 149<-0.5 161<1.5 44 =2 =1:60,2:40 59 128 152<-0.5 =1:75,2:25 =1:63,2:37 =1 =1:33,2:67 =3 165<14.098 127 19 96 =2 162<2.5 162<1.5 =1:25,2:75 =2:75,8:25 =2 =1:11,2:67,8:22 169<4 =1 =2 167<0.081 165<15.83 =1:75,8:25 =1 100 =2 =1:50,2:17,8:33 =9 86 47 =8 165<15.83 =3:14,8:86 =8 =3 =0 167<0.118 =3 =1:17,3:83 110 2 =3 150<180 =3 =3:78,8:22 162<19.5 9 =3 68 161<0.5 =3 =3:40,8:60 =3:67,8:33 167<0.016 146<0.01 =3 146<0.019 154<180 =3 165<15.434 =3:60,8:40 =3 =3 =3 166<0.5 157<0.5 162<26 =3 162<44.5 99 =3:20,4:80 =4 16 =3 =4 =7 =7 =6 15 130 4 =5 70 =5 =5:71,8:29 =5:83,6:17 169<4.5 =3:40,5:60 =3
t|155<1.5 149<1.5 23 6 155<-0.5 27 164<15 137 156<0.5 115 =1 =1:94,8:6 19 127 148<0.5 167<0.113 =2 169<3.5 162<2.5 =1:17,2:50,8:33 =2 =2:67,8:33 =1 101 =1 151<180 =2 =1:30,2:70 8 79 51 =1:40,2:60 74 =1:80,2:20 =1:75,2:25 =2:70,8:30 165<18.746 =1 =1:25,8:75 =1 =9 107 157<0.5 1 47 =8 167<0.009 =3:20,8:80 =8 150<-180 =1 =1:20,8:80 =3:33,7:67 167<0.103 =8:25,9:75 =9 27 100 48 127 =3 167<0.016 168<2.5 165<15.434 169<42.5 =3:75,8:25 =3 =3 9 =3 167<0.01 151<-180 162<43 =3:83,8:17 =3 =3 =3 =3 161<0.5 =3 =3:83,8:17 165<9.332 =3:33,8:67 =3 162<57.5 146<0.355 =3 =3:43,4:57 110 168<0.5 =4 58 =3 =3:50,8:50 =4 =0 96 168<0.5 154<900 62 =3:67,4:17,5:17 165<11.499 =4 =3:60,4:40 169<6.5 =4 =3:33,4:67 167<0.254 =4 =3:33,4:67 165<14.312 154<540 =3:50,4:25,5:25 =4 15 =4 162<45.5 165<19.458 =4 =3:33,4:67 =3 149<2.5 73 87 =5 4 =5 95 =5 =5:83,8:17 165<13.561 =5 =5:60,8:40 =6 33 161<0.5 157<0.5 24 =4 111 =3:62,5:38 =5 =6 4 135 =5 =5:89,6:11 =5:75,6:25 59 =7 158<0.5 =5:29,7:71 =7
t|31 26 24 23 22 6 163<0.5 167<0.058 155<0 165<12.949 159<0.5 =8 =3:20,7:40,8:40 146<0.254 169<38.5 =8 162<44.5 =8 =3:33,8:67 =1:67,8:33 =4 164<15 79 154<180 20 42 169<8.5 61 162<9.5 152<-0.5 150<-180 =1 =1:83,2:17 =1:57,2:43 =1:50,8:50 =1 =8 =1:44,2:56 =1:25,2:75 130 =8 =4 153<0.5 169<4.5 128 127 =2 =1 =1 60 =2:86,8:14 =2 51 162<3.5 =2:84,8:16 102 165<18.182 =2 =2:80,8:20 =2 =1:33,2:50,8:17 =9 129 149<1.5 149<0.5 =3 =4 87 33 =5 =7 =5 167<0.118 =3 =1:29,3:71 =0 165<31.483 133 110 100 =3 84 =3 =3:88,8:12 169<16.5 165<15.126 =3 169<14.5 =3 =3:50,8:50 169<41 =3 169<42.5 167<0.015 =3 165<15.126 =3 =3:80,8:20 =3 93 =3 =3:60,5:40 =3:65,8:35 163<0.5 146<0.5 165<14.312 130 =3:25,4:75 =4 167<0.069 165<16.244 =3 169<5.5 =4 =3 162<47 130 165<19.458 =4 =3:17,4:83 =4 =3:60,4:40 =5 146<0.765 168<5.5 =4 =3 =4 15 162<37 35 =5 167<0.048 =5 =5:33,8:67 4 =5 82 =5 38 168<4.5 =5:50,8:50 =5 =5 108 =3 =5 =7 165<10.966 157<0.5 =4 =6 =6
t|31 24 22 33 6 23 163<0.5 169<6.5 164<15 154<180 156<0.5 19 74 69 =1:80,8:20 =1 =1:33,2:50,8:17 =1 123 20 19 1 165<14.198 =2 =1:17,2:50,8:33 =1 44 113 84 150<-180 51 =2 =1:60,2:40 =1 =1:50,2:50 =1:33,2:67 99 =2:14,8:86 140 =1 =1:67,8:33 167<0.08 =1:80,2:20 167<0.138 165<2.167 =1:5,2:95 =2 165<4.054 =1:67,2:17,8:17 =2 =1 131 =4 =8 =9 8 90 66 =3:20,7:20,8:60 =8 =2:40,4:60 =8 129 146<0.5 157<0.5 =3:82,8:18 167<0.048 =5 =3:20,5:80 =4 104 =3 153<0.383 =1:33,3:67 =3 129 15 131 =4 35 =4 =4:75,5:25 167<0.044 29 169<6.5 =4 =4:80,5:20 =4 162<46.5 =4 =3:50,4:50 32 =3 167<0.032 =3 69 169<6 =4 =3:50,4:50 =4 =0 =7 128 167<0.019 157<0.5 165<31.483 =3 =3:50,8:50 =5 157<0.5 146<0.028 150<180 =3 146<0.024 =3 =3:88,8:12 =3 133 =3 =3:83,5:17 169<4.5 151<-180 36 =3 68 =3:67,8:33 =3 =3 =3 149<0.5 165<14.787 =5 70 167<0.104 =3 =3:75,5:25 =3:25,5:75 151<180 =5 167<0.01 162<112.5 87 =5 =5:40,8:60 =5 165<15.52 =5 38 =5 =5:94,8:6 157<0.5 =4 =6
t|24 149<2.5 81 22 6 155<-0.5 158<0.5 164<15 156<0.5 113 61 =1:50,8:50 167<0.075 =1:20,2:40,8:40 =1 =8 123 165<7.296 51 162<3.5 19 =2 61 =2 =2:25,8:75 =2 162<3.5 152<-5 =1 169<1.5 =1:50,2:50 =1:67,2:33 =1 146<0.632 =8 140 153<0.5 =1 =2 =1:20,8:80 =1 =9 8 7 =7:60,8:40 =8 167<0.009 64 =8 =3:57,8:43 =8 112 154<540 129 146<0.5 110 149<0.5 =3:86,8:14 =4 51 =5 87 =3:50,5:50 =5 =4 10 =3 =1:8,3:92 16 169<4.5 165<15.025 =4 162<47 =4 =3 119 167<0.039 101 =3:71,4:29 =4 =4 =3 =4 168<0.5 =5 =4 =0 165<31.483 149<1 36 =3 169<4.5 162<29 68 =3:50,8:50 =3 =3 =3 =5 168<3.5 146<0.02 =3:25,8:75 =3:83,8:17 =3 28 163<0.5 =3:50,4:50 =4 =3:33,5:67 130 133 =6 =7 =6 154<540 165<15.52 =5 158<0.5 87 =5 =5:75,8:25 =5 166<0.5 154<900 =3 80 169<6.5 108 =3:75,5:25 =5 =3 =5 =6
t|149<2.5 149<1.5 149<0.5 149<-0.5 17 146<0.652 22 15 70 162<64 =4:86,5:14 =4 =4 162<45.5 120 155<1.5 165<19.458 =4 165<23.213 =3:71,4:29 =4 =3:33,5:67 =4 162<58 =3 =4 8 169<5 68 =3:67,8:33 =3 =3 =3 124 156<0.5 =1 162<9.5 152<0.5 169<4 19 =1 51 126 =1:25,2:75 =1:25,2:75 100 150<-180 =1 =1:71,2:29 =1:55,2:45 =2 =2 =1:17,5:83 =9 18 169<11 146<0.5 154<540 165<5.743 =0 165<12.897 =8 =3:17,8:83 =4 0 165<6.907 167<0.138 169<2.5 167<0.087 =1:17,2:83 =2 =2:78,8:22 167<0.166 =1:20,2:40,9:40 =2:67,8:33 99 102 169<2.5 165<16.394 =1 =2 =1:50,8:50 169<1.5 =1:22,2:78 =1:17,2:83 140 =1 =1:67,8:33 =9 156<0.5 =8 =3:14,8:86 =0 165<31.483 90 153<0.358 48 169<24.5 =3 146<0.019 146<0.009 =3 162<38.5 =3 168<2.5 =3:80,8:20 =3:89,8:11 =3 165<15.126 =3 158<0.5 =3 167<0.086 =3 169<14.5 =3 =3:60,8:40 104 =3 =1:50,3:50 168<14.5 =3 =3:67,8:33 169<44 146<0.041 =3:17,8:83 =3 =3 =4 87 =5 169<3.5 162<74 =5:67,8:33 =5 151<180 =5 35 158<0.5 =5 =5:67,8:33 =5 133 =6 =7
t|25 33 155<0.5 1 154<142 166<0.5 158<0.5 164<13.5 153<0.5 146<0.632 6 =8 =0 152<0.5 86 140 =1 =1:55,8:45 =2 =2 69 162<3.5 =1:33,2:67 =2 =2 146<0.5 =0 164<15 61 161<2.5 78 62 =1:17,2:83 =1:57,2:43 101 =1:45,2:55 =1 =1 =1 =9 128 126 =8 165<15.503 =3:14,8:86 =8 =8 23 146<0.504 =3 =1:17,3:67,4:17 =4 37 27 165<31.483 110 165<6.554 78 =3:82,8:18 =3 =3 76 69 162<43 =3:91,8:9 =3 =3 =3:76,8:24 146<0.02 =3:50,8:50 150<180 =3 =3:83,8:17 131 134 =3 =3:83,8:17 =8 =8 149<0.5 66 44 99 168<0.5 153<0.203 =1:25,3:75 =3 =3 =1:60,7:20,8:20 =1 =1 146<0.509 =4:33,5:67 =4 28 166<0.5 23 167<0.034 =3:33,5:67 71 =3:71,5:29 =3 162<58 162<45.5 165<20.214 =4 167<0.062 =3:33,4:67 =4 165<14.312 =3:11,4:89 167<0.076 =3 =3:75,4:25 112 =4 169<47.5 =4:67,5:33 =4 165<13.947 154<540 =4 =6 =4 129 157<0.5 =4 165<15.52 167<0.01 4 =5 70 =5 =5:67,8:33 =5 169<4 72 =5:17,8:83 =5 =5 =3 =7 =6
t|24 25 26 154<142 157<0.5 155<-0.5 161<1.5 27 84 153<0.5 123 128 =2 19 =1 =1:64,8:36 =1 162<3.5 90 =2 =2:40,8:60 169<3.5 =2 100 =2 =2:33,8:67 167<0.094 99 =1:60,2:40 =1:71,8:29 =1 169<5.5 165<5.353 =0 84 =1:40,8:60 =1 106 =8 169<38 =8 =3:11,8:89 17 18 61 169<4 113 165<4 78 84 =1:40,2:60 =1:67,2:33 =1 =1 =1:41,2:59 =2 =1 =9 18 6 =9 =0 =0 =3 30 =4 =3 22 164<11.5 133 162<10.5 =6:86,7:14 =6 =7 80 155<0.5 155<-0.5 159<0.5 =8 =3:25,8:75 168<8.5 =3 =3:62,8:38 169<9 101 169<4.5 165<13.479 =4 162<48.5 =3:29,4:71 =3:67,4:33 84 130 =4:80,5:20 =4 =4 =5 131 162<62.5 =3:33,4:67 =5:25,6:75 =5 3 165<14.312 169<2.5 =3:25,4:75 =4 162<45.5 130 162<30.5 =3:67,4:33 =4 =4 146<0.5 62 =3:50,4:50 =3 =4 112 =4 =5 155<0.5 2 127 =3 162<43 165<16.585 146<0.039 =3:38,8:62 =3 58 =3 =3:89,8:11 =3 167<0.08 =3 =3:60,8:40 62 =3:33,5:67 =3 =7 =6 154<540 =5 155<1.5 =3 154<1980 17 44 =5 169<3.5 =5 =3:33,5:67 =6 =3
t|31 24 149<3 23 146<0.829 18 156<0.5 27 167<0.126 127 =3 165<24.71 165<15.434 58 =3 =3:83,8:17 =3 =3:75,8:25 58 =0:33,1:33,3:33 =3 159<0.5 128 167<0.174 84 169<38.5 =8 =3:17,8:83 169<2.5 =8 =3:25,8:75 =0:50,8:50 =8 168<1 100 134 =0:50,4:50 =8 =8 =3 155<0.5 6 121 95 167<0.31 146<0.009 =3 105 165<28.309 169<40.5 =3 165<15.434 =3:75,8:25 =3 =3:67,8:33 =3 37 =3:67,8:33 =3 =3:71,7:29 148<0.5 =3 =8 =0 163<0.5 =4 110 169<6.5 =3:50,5:50 =3 =5 =0 163<0.5 147<0.5 84 123 148<0.5 165<3.25 161<1.5 169<2.5 165<2.417 =2 =2:50,8:50 =1:25,2:50,8:25 101 42 =1:67,2:33 =1:29,2:71 78 =1:75,2:25 =1 167<0.128 167<0.095 150<-180 =2 =1:33,2:67 =2 100 =2 =1:40,2:40,8:20 165<20.555 =1 =1:60,8:40 =1 86 167<0.079 =1:75,2:25 =1 =1:25,2:75 =9 =4 149<0.5 16 157<0.5 118 154<540 =3 155<1.5 119 162<26 =3 167<0.039 70 =3 169<7 =3:33,4:67 =4 8 165<14.478 =4 165<16.671 =3 =4 =4 =3 =4 =3 =5 =4 =4 =7 17 118 45 =3:54,5:46 =5 81 =3:60,5:40 =3 82 =5 70 162<37 89 165<12.202 =5 =5:67,8:33 =5 =5 54 =5 169<17 165<15.52 =5 =5:75,8:25 =5:57,8:43 149<2 =4 =6
t|154<585 149<1.5 23 165<2.417 152<-5 164<15 6 164<13 165<1.9 =1:22,2:78 20 =2:89,8:11 =2 =1 =0 =9 59 152<-0.5 =1:90,2:10 35 =1:78,2:22 =1:62,2:38 =1:50,2:50 22 168<0.5 27 126 136 2 8 153<0.5 11 162<64.5 =1:75,9:25 =1 =1 61 =1:60,8:40 =1 153<0.5 165<18.182 101 =1 =1:75,8:25 =1:67,8:33 161<0.5 =2:83,8:17 =2 165<3.25 =1:25,2:75 =2 =2 =2 167<0.064 106 78 165<12.656 99 =8 =3:33,8:67 =8 =8 162<44.5 =8 =3:27,8:73 113 58 117 =1:88,8:12 =1 =9 =8 149<0.5 84 167<0.118 =3 =1:17,3:83 =3 =4 48 127 156<0.5 51 =3 =3:86,8:14 =3 167<0.016 167<0.015 =3 =3:80,8:20 =3 167<0.09 =3 165<25.764 110 =3 146<0.028 =3:67,8:33 =3 =3:50,8:50 168<0.5 =3:38,5:62 157<0.5 167<0.095 =3:25,4:75 =4 =4 151<540 154<180 =5:67,6:33 95 =5 165<15.52 167<0.011 54 =5 =5:67,8:33 =5 169<3.5 =5:67,8:33 =5 158<0.5 =5:80,6:20 =5:50,6:50 154<900 31 33 165<14.549 =4 167<0.074 =3 69 =3:86,4:14 =3 =7 162<8.5 25 167<0.03 =6 =4:75,6:25 =6 =6 155<2.5 162<45.5 154<1170 167<0.144 81 =4 =3:33,4:67 =3:33,4:56,7:11 71 =3:33,5:67 =3:25,5:75 15 45 =4 =5 =3 =7
t|22 31 28 149<3 157<0.5 6 155<-0.5 167<0.064 146<0.64 126 =8 =3:6,8:94 =1 164<15 156<0.5 126 19 44 =1 165<14.627 =1 =1:67,8:33 =1 =8 51 62 148<0.5 79 =1:43,2:43,8:14 1 61 =2 69 117 =2 =1:25,2:75 2 =2 20 =2:67,8:33 165<1.9 =2 =2:71,8:29 =1 =1:75,8:25 152<0.5 150<-180 =2 141 =1:50,2:33,8:17 =1 =2 100 128 =1:87,2:13 =1 42 =1:80,8:20 =1:33,2:67 =9 154<540 162<6 =1:20,3:80 =3 165<14.383 167<0.039 101 =4:20,5:80 =4 =4 165<16.244 169<2.5 =4 8 =3 =3:83,4:17 129 =4 155<1.5 15 =4 169<7 80 =4 =3:50,4:50 151<-360 =3:50,4:50 =3 154<1980 99 =3 =5 =3 =0 163<0.5 =3:33,5:17,7:50 5 =4 86 =4 =3:20,4:80 =7 23 154<135 =3:67,5:33 149<1 156<0.5 =3:50,8:50 =3 150<-540 165<12.911 =5 =5:78,8:22 4 =5 167<0.011 150<0 =5 =5:67,8:33 =5 101 =4 =3:67,5:33 59 155<1.5 167<0.023 =6 =4:33,6:67 =6 112 =4 =6 165<31.483 162<113 52 169<41.5 =3 127 =3 154<180 =3 165<15.434 =3:89,8:11 =3 156<0.5 =3 =3:75,8:25 129 =3:50,5:50 =3 151<-180 =3:40,8:60 =3:75,8:25
t|25 23 131 26 24 22 18 149<-0.5 146<0.64 8 32 167<0.025 66 =3:50,8:50 =8 44 =0:40,7:60 =0 =4 106 =8 165<15.503 =3:33,8:67 =8 156<0.5 0 165<12.452 =1 165<13.852 =1:60,8:40 150<-180 =1 =1:80,2:20 =9 169<3.5 127 162<33 87 162<3.5 69 167<0.116 =2 =1:33,2:67 =2:25,8:75 =2 =1:41,2:59 153<0.5 162<41.5 =1:75,8:25 =1 =2 45 =1 =1:56,2:44 162<33 =2 =2:83,8:17 164<11.5 33 =6 =7 149<0.5 =3 154<180 =4 162<70.5 =5:20,6:80 =5 164<16 =0 =9 165<31.483 57 84 155<0.5 2 169<41 =3 169<42.5 =3:92,8:8 =3 79 =3 =3:67,8:33 169<6.5 =3:75,5:25 =3 100 =3 165<15.83 =3:60,8:40 =3 =3:75,5:25 167<0.019 =3:17,8:83 =3 28 112 162<50.5 15 =5 109 =5 =3 =3 =6 =5 =7 28 100 =3 =8 165<15.52 151<180 =5 4 =5 =5:75,8:25 169<4.5 =5:60,8:40 =5 15 129 112 53 =4 35 =4 =4:75,5:25 =4 69 =4 =3:50,4:50 162<58 165<21.267 162<45.5 165<16.306 =4 130 =3:50,4:50 =4 =3 167<0.048 =3:25,4:75 =4 149<0 150<180 169<4.5 =4 =4:83,5:17 =4:75,5:25 =4 =6
t|25 24 33 149<0.5 22 169<6.5 154<540 6 162<2.5 164<14 =1:20,2:80 =9 2 152<0.5 129 165<10.351 =8 =3:29,5:14,8:57 169<4.5 42 153<0.5 121 61 152<-4.5 =1:25,3:25,8:50 =1 101 =1 =1:91,8:9 =1:60,8:40 165<11.856 100 79 167<0.139 =1 =1:83,2:17 =1:62,2:38 =1:50,2:50 =2 =1:33,2:67 152<-5 126 =3:67,8:33 =3 =2 =2 162<3.5 74 =2:80,8:20 =2 =2 =0 165<15.025 =4 9 165<21.267 =3:29,4:71 =4 162<47 =4 =3 163<0.5 154<180 158<0.5 =2:17,8:83 =8 112 162<44.5 =4 =3:60,4:40 =3:17,5:33,7:50 134 167<0.118 =3 =1:14,3:86 =3:40,8:60 99 162<42 154<180 =3 162<40.5 100 165<31.483 =3 169<29 =3:67,8:33 =3 149<-0.5 36 =3 =3:33,8:67 =3 168<2.5 =3:60,8:40 =3 =3 =3 149<1.5 =4 31 =5 =6 =7 130 129 91 =5 168<3.5 162<74 =5:75,8:25 =5 =5 151<-360 =5 =3:40,5:60 118 161<-0.5 =6 =5 =3 =6
t|131 31 164<11.5 154<360 =1:29,4:29,5:14,8:29 =7 23 24 6 162<4.5 125 146<0.508 =3 156<0.5 162<2.5 =9 =1 150<-180 19 165<3 =1:17,2:67,8:17 =2 94 =2:17,8:83 =1:50,2:50 127 94 96 =2 167<0.122 =2 =1:33,2:67 =1:44,2:56 167<0.106 =1 45 =1:62,2:38 =1:40,2:60 =9 149<0.5 159<0.5 27 150<180 153<0.65 19 163<0.5 =1 =3 162<68.5 121 =1:25,3:12,8:62 =1:67,8:33 =1 162<33 =1:20,2:80 =2 2 165<28.309 =3 =3:83,8:17 =3:82,8:18 167<0.079 163<0.5 146<0.223 =8 =1:40,8:60 =3 1 =3 =1 155<-0.5 153<0.5 146<0.584 =8 =1 162<21.5 =1:50,2:50 8 =2 =2:90,8:10 74 154<585 36 165<31.483 151<-180 134 128 146<0.019 =3:88,8:12 =3 =3 =3:75,8:25 110 =3 162<38.5 =3 165<15.126 =3 =3:80,8:20 168<3.5 =3:60,8:40 =3 169<4.5 =3:50,8:50 =3 169<3.5 =3 =3:40,4:60 154<540 =3 =4 33 146<0.5 =5 =4 =7 =0 28 108 155<1.5 =3 70 =3:78,5:22 =3:75,5:25 =5 133 167<0.101 =5 162<76.5 =5:75,8:25 =5 =5 112 80 167<0.027 =3:82,4:18 84 154<900 162<48.5 =4 =3:29,4:71 =4 =3:67,4:33 165<14.312 =4 167<0.059 162<47 =3:25,4:75 =3 162<49 =4 =3:33,4:67 =4 166<0.5 =4 =6 100 30 =5 =3 163<0.5 74 =3 =8 =4
t|130 22 33 28 23 149<2 155<-0.5 145<0.5 158<0.5 84 156<0.5 =9 123 121 79 101 42 =1:57,2:29,7:14 =1:33,2:67 =1 93 148<0.5 100 45 167<0.18 2 21 =1:33,2:67 =2 =2 =2:60,8:40 =1:29,2:71 1 19 =2 =2:50,8:50 =1:50,8:50 =1 =2 169<8.5 =1:83,8:17 =8 =1 162<2 =9 129 =8 156<0.5 167<0.087 =1:17,2:67,8:17 167<0.097 =1:75,8:25 =1 165<2.5 =1:58,2:42 =1:25,2:75 =8 =0 149<0.5 32 =3 167<0.113 =3:83,5:17 =5 =4 =6 168<0.5 96 =3:71,4:29 69 167<0.076 =3:83,4:17 162<37 =4 =3:33,4:67 165<18.746 =3:50,4:50 =3:17,4:83 =4 155<0.5 112 =3 =5 149<1.5 158<0.5 =4 =3 165<15.52 4 =5 150<180 =5 81 =5:88,8:12 =5 169<3.5 =5:43,8:57 =5 17 97 =5:33,7:67 =7 =7 110 36 =3 69 =3 =3:71,8:29 133 58 150<180 146<0.01 167<0.016 165<15.434 165<14.891 =3 =3:67,8:33 =3 =3:75,8:25 =3 =3 165<15.126 =3 162<25.5 =3 =3:50,8:50 =3:70,5:30 31 145<0.5 100 149<0 15 162<55 154<900 =4 161<0.5 =5 =4 =4 99 =4 165<16.671 =3 =4 =4 =3 =3 166<0.5 =4 =6
t|149<2.5 129 146<0.724 24 22 130 163<0.5 94 162<47 =8 =3:29,8:71 =3:33,7:33,8:33 126 101 =3:83,4:17 =5 =4 146<0.037 16 99 =3:5,4:95 165<14.549 =4 93 154<900 111 =3 =3:50,4:50 =4 =3:83,4:17 =4 =8 127 =3 74 =3:25,5:75 =3 32 162<37 82 =5 35 72 167<0.04 =5 =5:83,8:17 =5 =5:60,8:40 =5 167<0.038 =3:33,5:67 =3 166<0.5 167<0.018 =4:67,5:33 =4 =4 154<142 6 149<-0.5 167<0.064 143 162<47 =8 99 =8 84 167<0.015 =8 =1:25,8:75 =8 =1 161<3.5 84 51 127 19 167<0.074 =1:33,2:33,8:33 167<0.121 =2 169<3.5 100 =2 =1:57,2:43 =2 162<35 =2:40,8:60 =1:67,8:33 86 =1 105 =2 =1:20,2:80 152<-5 =1 74 35 =1 =1:67,2:33 =1:38,2:62 105 20 167<0.093 144 =1 =1:67,8:33 =1 =1:50,2:50 =1:29,2:71 =9 13 =3 75 =3 =1:40,3:60 =0 109 155<0.5 165<6.054 167<0.046 =3 167<0.092 =3:71,8:29 =3 110 =3 162<43 146<0.019 162<35 76 =3 =3:88,8:12 =3:17,8:83 162<28.5 =3 =3:67,8:33 =3 169<4.5 167<0.094 =4 24 69 =3:33,4:67 =3:75,4:25 =3:33,5:67 93 165<21.422 165<18.746 =3 =3:86,4:14 =4 =3 167<0.041 169<17 =3:67,4:33 =3 =4 149<3.5 =6 =7
t|24 31 26 23 169<3.5 22 153<0.5 146<0.5 126 74 =0 167<0.098 =0:67,8:33 18 =0:80,3:20 =0 =8 161<3 14 37 74 =1 165<18.182 =1 =1:40,8:60 =4 152<0.5 =1 =2 =9 161<1.5 165<2.667 19 =2 =1:17,2:33,8:50 =2 126 79 127 =1 59 =1 =1:67,2:33 =1:70,2:30 =1:45,2:55 167<0.092 99 =3:71,8:29 =3 =3 146<0.846 156<0.5 159<0.5 27 22 =0 =3 1 =8 =3:25,8:75 134 110 51 111 167<0.126 =3 =1:20,3:80 42 =3:80,4:20 =3 =3:75,8:25 64 =3:73,8:27 =3 158<0.5 =3:50,8:50 =8 149<1 27 146<0.01 =3 146<0.01 =3:75,8:25 146<0.03 169<16.5 169<14.5 165<19.167 =3 =3:67,8:33 =3:88,8:12 =3 =3 32 168<0.5 =3:14,7:14,8:71 =3 =4 38 28 =7 =5 =7 27 159<0.5 99 156<0.5 =1:33,9:67 =2:67,8:33 =1 44 =2 =2:67,8:33 1 =4:71,9:29 =4 154<170 =4 37 162<58 15 168<4.5 =4 =3 167<0.027 =3 150<540 69 154<900 162<46.5 =4 =3 61 =4 120 =3:50,4:50 =4 =3:86,4:14 =3:8,4:92 =4 169<3.5 =4 =5 =7 59 =6 16 =6 =4 154<540 91 169<3.5 168<1.5 162<72.5 =5:83,8:17 =5 =5 70 =5 167<0.01 4 =5 =5:67,8:33 =5 54 =5 165<12.224 =5 =5:83,8:17 169<6.5 81 =5 45 =3:50,6:50 =3 62 =3:50,6:50 =3
t|155<1.5 24 129 23 149<0.5 22 155<0.5 28 165<10.252 167<0.146 =3:33,8:67 =7:43,8:57 =8 =3:78,8:22 =4 =3 29 27 25 =5 =6 =5 =4 131 45 =4 162<56.5 165<14.478 =4 150<180 165<16.671 =3 =4 =3:60,4:40 =4 167<0.041 =5 165<13.479 =4 =3 22 149<-0.5 145<0.5 158<0.5 161<3.5 154<540 151<180 152<-5 44 =1 165<14.627 =1 =1:67,2:33 93 42 79 78 105 =1:75,2:25 =1:71,2:29 74 =1:80,2:20 =1 =2 =1:40,2:60 74 =2 =1:33,2:67 123 121 167<0.069 =1:75,8:25 13 167<0.108 162<33 =2 162<49.5 =1:17,2:83 =2 162<3.5 19 165<2.417 =2 =2:60,8:40 =2:25,8:75 100 =2 =1:25,2:50,8:25 =1:83,2:17 =1:60,8:40 =1 167<0.027 167<0.021 =3 =3:75,4:25 169<7 =4 =3:30,4:70 =9 126 =8 162<44 =8 =3:38,8:62 =0 153<0.358 =3 =1:17,3:83 169<40.5 48 2 110 =3 64 169<32.5 165<15.434 =3:93,8:7 =3 =3 =3 90 =3 =3:88,8:12 167<0.086 =3 165<24.696 146<0.028 =3:67,8:33 =3 =3:67,8:33 146<0.01 =3 110 =3 165<15.126 =3 =3:43,8:57 149<0.5 =3 73 =5 54 =5 165<12.758 =5 =5:75,8:25 25 33 31 99 62 =3 =4 =5 =6 17 =5:27,7:73 =7 =6
t|31 155<0.5 146<0.829 22 166<0.5 6 3 162<12.5 =7:25,8:75 128 167<0.009 =3:11,8:89 =8 =8 =3:14,8:86 =0 151<540 129 162<60.5 =3 =3:33,4:33,5:33 =3 =5 52 110 =3 169<16.5 162<44.5 162<15.5 =3 =3:60,8:40 =3 168<2.5 48 162<43 167<0.015 =3 162<26.5 =3 =3:80,8:20 =3 =3 =3 79 =3 =3:80,8:20 149<0 124 164<15 151<180 152<-5 44 =1 19 =1:91,2:9 =1 78 165<3.875 110 =1:27,2:73 =2 =1 =1:67,2:33 2 148<0.5 106 123 167<0.144 74 169<1.5 =1:50,2:50 =2 =2:62,8:38 =1 =1 =2 =1 19 117 162<2.5 =2:88,8:12 =2 =1:33,2:67 =2:80,8:20 =9 =9 =4 33 24 127 167<0.039 129 162<240.5 80 =3:50,4:50 =4 =5 61 =3 =3:57,4:43 15 =4 9 69 167<0.056 =4 =3:33,4:67 =4 165<16.671 101 =3 =3:10,4:90 =4 157<0.5 =3 =5 149<0.5 165<14.787 =5 70 =3 =3:67,5:33 54 =5 168<1.5 4 169<4 =5:80,8:20 =5 =5:71,8:29 150<-540 169<2.5 =5:80,8:20 =5 =5 112 97 =7 =5:25,7:75 =7 165<10.966 166<0.5 =4 =6 =6
t|154<585 24 22 157<0.5 145<0.5 155<-0.5 146<0.64 64 =8 167<0.009 =3:25,8:75 =8 160<2 =9 99 96 136 126 59 =1 =1:44,2:56 113 151<180 =1:14,2:86 =2 35 =1:40,2:60 =1:75,2:25 =2 19 167<0.061 =1 162<33 167<0.185 =2 =2:80,8:20 21 =1:50,2:50 =2 =8 144 169<2.5 162<38.5 =1:33,2:33,8:33 =1 =1 =1:50,8:50 149<0.5 162<4.5 35 =3 =1:50,3:50 162<79 =3 51 =3:83,8:17 =3 =4 =0 29 112 35 74 =3:43,5:57 =5 =5 161<-0.5 =6 =3:25,5:75 =4 165<31.483 162<113 100 =3 167<0.046 =3 61 =3:57,8:43 =3 87 =3:25,5:75 =3 105 =3:20,8:80 =3 150<-540 162<52 =5:67,8:33 =5 167<0.058 =5 167<0.059 54 =5 =5:83,8:17 =5 33 168<0.5 16 165<14.383 155<1.5 167<0.13 =4 =4:67,7:33 169<5 =4 =4:64,5:36 162<37.5 155<1.5 169<7 =4 =3:57,4:43 167<0.125 =3:75,5:25 =5 111 =3 =3:83,4:17 =4 17 =4 =6 164<11.5 =7 80 73 167<0.044 =7 =5:17,7:83 =7 =5:40,7:60
t|24 164<11.5 31 33 =1:33,4:33,8:33 =7 =6 129 146<0.64 25 155<0.5 163<0.5 167<0.017 =3:20,8:80 =8 162<113 76 =3 169<15.5 =3:67,8:33 =3 =3:67,4:33 133 110 165<13.479 =4 165<16.244 162<57.5 169<5.5 =3 =3:22,4:78 =4 =4 162<70.5 =5:71,6:29 =5 28 =7 =5 =6 17 51 =4:33,5:67 =4 =4 165<3.607 145<0.5 161<3.5 69 126 164<12.5 =1:20,2:80 164<13.5 =1 61 =1:83,2:17 =1 141 =1:38,2:62 =2 162<3.5 79 =1:57,2:43 =1:14,2:57,8:29 =2 =9 168<0.5 =0 =3 156<0.5 159<0.5 155<-0.5 158<0.5 84 =9 165<13.594 =1 =1:33,2:17,8:50 106 =8 =3:8,8:92 =3 169<3.5 146<0.5 167<0.113 =3:67,4:33 =3 =1 165<28.309 151<-585 =3:67,4:33 100 128 167<0.01 =3:95,8:5 =3 =3 169<7 =3:83,8:17 =3 =3:78,8:22 151<190 154<900 153<0.89 101 =3 86 =3 161<0.5 167<0.016 162<38.5 =3 =3:95,8:5 =3 169<40 =3 =3:83,8:17 =1 162<45.5 162<30.5 =3:33,4:67 =4 =3:67,4:33 153<0.5 146<0.632 155<0.5 79 =3 =3:50,8:50 =3:30,4:70 =1 165<16.371 =2 =2:80,8:20 168<0.5 80 165<20.411 96 =3 167<0.043 =3:75,5:25 =3 =3:71,5:29 =5 155<1.5 73 4 =5 87 =5 =5:80,8:20 165<12.937 =5 =5:89,8:11 130 =5 =6
t|31 149<1.5 29 155<-0.5 169<7.5 6 147<0.5 156<0.5 3 100 61 =1:60,8:40 99 90 =1:75,2:25 =1 =1 =1:62,8:38 =8 123 10 20 113 153<0.5 162<45.5 165<15.83 =7:29,8:71 =1:50,8:50 =1 19 =2 =2:60,8:40 =8 167<0.08 =1:83,2:17 162<36 167<0.156 =2 =2:75,8:25 =2:71,8:29 113 79 84 =1 =1:80,2:20 =1:40,2:60 69 =1:57,2:43 =1:17,2:83 =1 =9 =0 165<11.545 =2:25,8:75 126 165<12.949 74 =7:25,8:75 =8 =8 169<38 =8 =3:29,8:71 23 154<585 169<24.5 100 27 146<0.026 =3 110 =3 169<14.5 =3 =3:93,8:7 7 =3 =3:50,8:50 146<0.078 169<4.5 =3:60,8:40 =3 =3 110 =3 161<0.5 64 167<0.015 167<0.011 162<38.5 =3 165<15.126 =3 =3:67,8:33 =3 169<41 =3 162<45 =3:50,8:50 =3 =3 =3:60,8:40 27 162<37.5 =3:40,5:60 118 =3:94,5:6 =3 =4 162<58 149<0.5 15 96 =3:25,4:75 =4 162<45.5 167<0.151 =4 =3:60,4:40 =3 =4 130 167<0.095 =4:20,5:80 =4 =4 157<0.5 =3 =4 26 161<-0.5 110 =5:40,7:60 =7 73 54 =5 167<0.01 167<0.01 =5 =5:80,8:20 =5 162<69.5 =5:60,8:40 =5 =7 16 =6 =4
t|149<2.5 149<1.5 149<0.5 18 22 149<-0.5 32 158<0.5 156<0.5 128 100 0 =0:60,9:40 =9 =8 61 =0:50,1:25,8:25 =1 2 146<0.559 6 =7:33,8:67 =0 110 148<0.5 106 153<0.5 =1 165<13.05 161<1 =2:50,8:50 165<3.625 105 69 =1:50,2:50 =1:60,2:40 =1:25,2:75 =1 =2 =2 140 =1 =1:55,8:45 =2 20 162<3.5 =2:50,8:50 =2 165<2.75 =2 165<4.554 =1:33,2:67 =2 130 106 99 =8 159<0.5 =8 =7:17,8:83 165<16.833 =3:40,8:60 =8 =3:14,8:86 162<57.5 162<48.5 23 167<0.034 =3:75,5:25 =5 130 162<45.5 167<0.151 70 =3:33,4:67 =4 =3:83,4:17 =3 =4 130 =3:67,4:33 =3 157<0.5 =4 =5 94 153<0.358 162<79 =3 =3:75,8:25 =1:29,3:71 =3 76 2 110 =3 161<0.5 146<0.026 =3 165<15.434 =3:75,8:25 =3 165<25.062 =3 =3:75,8:25 159<0.5 =3 =3:50,8:50 110 =3 =3:75,8:25 17 =9 =0 =4 167<0.11 162<37 82 =5 87 =5 167<0.071 =5:75,8:25 =5 =5 165<15.52 =5 =5:71,8:29 133 =6 =7
t|31 26 129 145<0.5 24 28 146<0.615 155<-0.5 165<9.886 =7:20,8:80 =8 161<-0.5 =7 113 165<14.549 =4 9 =4 165<16.671 =3 =4 =3 15 =4 167<0.015 =4 =4:70,5:30 149<0.5 =3 157<0.5 =4 =5 15 165<15.52 =5 131 167<0.099 =5 =5:50,8:50 167<0.057 =5 167<0.075 =5:75,8:25 =5 =3 =3 6 164<12.5 155<-0.5 79 146<0.628 47 =8 169<38.5 =8 =3:29,8:71 153<0.5 115 =1 51 =1 =1:67,8:33 =1:33,2:67 162<29 90 100 =1:17,2:83 167<0.122 =2 =1:33,2:67 162<3.5 167<0.116 =2:80,8:20 =2:29,8:71 =2 102 143 69 19 153<0.5 =1:20,8:80 =2:50,8:50 =1:50,8:50 =1 =1 169<1.5 =1:12,2:88 =2 150<585 80 154<900 19 2 127 =3 110 =3 167<0.016 162<19.5 162<15.5 =3 =3:56,8:44 167<0.015 58 =3 =3:95,8:5 =3:83,8:17 =3 169<4.5 52 =3:60,8:40 =3:82,8:18 =3 167<0.115 =3 =1:40,3:60 151<-900 =3:62,4:38 151<-360 =4 =3:25,4:75 155<0.5 =3 169<4.5 169<2.5 =4 =4:75,5:25 101 =3:60,4:40 =3 80 =3:33,4:33,5:33 =3:17,4:83 164<15 136 66 126 105 =1 78 =1:64,2:36 =1 138 =2 165<2.5 74 =1:75,2:25 =1:40,2:60 =1:67,2:33 =1 =2 41 =9 =3 =0 =7 166<0.5 =4 =6
t|24 149<2.5 22 149<0.5 145<0.5 158<0.5 146<0.714 168<0.5 154<540 74 =3:33,8:67 =8 16 99 =4 162<26 =3:57,7:43 70 169<3.5 =3:40,4:60 167<0.042 =3:20,4:80 =4 130 120 =3:50,4:50 =4 162<48.5 =4 =3 =4 =3 156<0.5 84 =9 162<2 =9 102 =1 =1:75,2:25 19 123 99 162<33 161<1.5 162<2.5 100 =2:75,8:25 =2 =2 =1:40,2:60 102 =1:57,2:43 =1:22,2:78 =5 =1 2 167<0.069 162<43 =1:17,8:83 =1 59 87 162<3.5 =1:88,2:12 =1 74 =1:83,2:17 =1:67,2:33 =1:43,2:57 =2:40,8:60 159<0.5 156<0.5 47 =8 162<44 =8 =3:38,8:62 =3 155<-0.5 134 =3:33,7:33,8:33 =8 165<8.353 =1:33,3:67 =3 127 =0 =0:96,3:4 128 149<1.5 =4 =5 =4 110 100 =3 36 =3 =3:75,8:25 162<99.5 146<0.01 =3 146<0.013 162<32.5 =3:40,8:60 =3 146<0.019 162<45 =3:86,8:14 =3 =3 =5 133 =6 =7 166<0.5 15 =5 108 =3 =5 154<540 =5 =6
t|155<1.5 149<1.5 155<-0.5 145<0.5 165<9.096 161<3.5 79 86 78 156<0.5 =1 =1:67,7:33 165<3.125 =1:69,2:31 =1:60,8:40 152<-0.5 =1:60,2:40 =2 62 142 162<3.5 74 167<0.116 =2:80,8:20 =2:29,8:71 167<0.12 =2 =1:50,2:50 =2 =1:55,2:45 159<0.5 161<1.5 126 =1 =2 =1:71,2:29 =2 =9 167<0.058 146<0.64 159<0.5 =8 100 =7:40,8:60 =8 =1 61 74 =1:33,8:67 =8 153<0.5 140 162<45.5 165<15.041 =1 =1:50,8:50 =1 =1:33,8:67 169<2.5 =2 =1:20,2:80 =0 146<0.822 70 150<540 22 99 94 168<1.5 =3:64,4:36 =3 =3 17 118 15 =4 =3:33,4:67 =3 74 =3:50,4:50 =4 165<31.483 67 146<0.01 =3 105 167<0.086 169<40.5 =3 162<45 =3:75,8:25 =3 162<38.5 =3 =3:67,8:33 =3 158<0.5 =3:86,8:14 =3 110 =3 =3:33,8:67 167<0.037 =3:60,4:40 167<0.104 =4 =3:29,4:71 155<0.5 42 =3 =3:83,8:17 162<58 62 167<0.133 169<8.5 =4 =3:20,4:80 =3:75,4:25 169<4.5 165<16.671 =3 =4 =4 =4 132 162<278 =4 168<6.5 =4:33,5:67 =4 =4 169<2.5 162<52 =5:56,8:44 =5 164<11.5 =5:60,6:40 54 =5 167<0.01 150<180 =5 =5:80,8:20 150<180 =5 167<0.05 =5 =5:75,8:25 31 155<2.5 149<3 130 99 =3 =5 169<5 =4 =4:50,5:50 =7 =7 =6
t|25 22 28 33 23 165<2.167 17 124 128 45 74 =1:50,2:50 =1:20,2:80 =1:71,2:29 =1 =9 145<0.5 156<0.5 =1:11,9:89 =2 =0 155<-0.5 27 69 41 152<0.5 153<0.5 79 =1:20,9:80 19 =1 =1:75,8:25 151<180 =1 21 114 =1:15,2:85 =2 =2 =2 =1 156<0.5 =1 2 45 =1:12,2:88 =2 169<2.5 =2:50,8:50 =2 0 112 169<3.5 131 =1 =8 =8 =3:20,7:80 =9 149<0.5 149<-0.5 166<0.5 155<1.5 =3 99 =3 =5 =4 =3 164<11.5 =6 165<12.726 =4 =4:43,6:57 131 15 69 =4 149<0.5 167<0.058 =3:33,4:67 =4 =4 162<58 165<16.671 61 169<3.5 =3:67,4:33 =3 169<2 =4 =3:33,4:67 62 151<-360 =3:25,4:75 169<5.5 =3:25,4:75 =3:67,4:33 =4 =4 =3:62,5:38 59 =7 165<8.293 =7 =5:50,7:50 149<1.5 113 105 =3:67,8:33 =3 =4 =5 95 169<24.5 110 36 =3 51 =3 =3:67,8:33 30 165<28.309 162<43 =3:94,8:6 =3 =3:75,8:25 =3 165<31.483 101 =3 76 169<42.5 169<41 =3 =3:92,8:8 =3 165<15.434 =3:60,8:40 =3 =3:62,8:38 =3:80,5:20 =6
t|154<585 24 23 165<2.417 6 147<0.5 2 45 87 =1 =1:50,2:50 =1:25,2:75 101 19 =2 =2:33,8:67 =2 =9 =0 22 168<0.5 8 146<0.5 =8 41 164<15 167<0.106 96 127 153<0.5 =2 =1:83,2:17 =1 =2 156<0.5 =1 167<0.134 =2 162<21.5 101 =1:50,2:50 =1:67,8:33 =1:14,2:86 =9 169<1.5 =1:75,8:25 =1 158<0.5 148<0.5 102 =1:38,2:62 =2 162<46.5 =1:56,8:44 =1 =8 149<0.5 151<-180 =3:71,8:29 104 =3 =1:17,3:83 149<1.5 =4 31 =5 =6 110 100 =3 36 =3 =3:71,8:29 165<31.483 146<0.026 133 58 =3 =3:89,8:11 =3:67,5:33 167<0.095 =3:67,8:33 =3 =3:57,8:43 29 113 =3:25,5:75 168<1.5 =3:60,4:40 =4 =4 4 91 =5 167<0.106 =5 =5:71,8:29 168<1.5 =5:62,8:38 =5 26 149<2.5 24 16 15 84 162<55 =4 =4:80,7:20 =4 23 =3 165<13.915 =4 70 8 =3:67,4:33 165<21.267 =3:20,4:80 =3:14,4:86 162<45.5 45 =3:20,4:80 =4 =3 =4 45 81 =5 =3:62,5:38 =3 31 =7 =6 =7
t|149<2.5 155<0.5 22 23 29 145<0.5 146<0.335 168<0.5 162<13.5 =7:30,8:70 37 106 =8 169<38.5 =8 =3:9,8:91 =3:17,8:83 112 =3 =5 164<15 156<0.5 20 165<12.412 =1 165<12.932 =1:75,8:25 =1 =1:40,2:60 136 127 148<0.5 13 117 159<0.5 =2 44 =2:67,3:33 21 165<2.167 =2 =1:20,8:80 =2 =1:71,2:29 78 =1:83,2:17 =1:33,2:67 90 =1:67,8:33 =1 162<3.5 59 79 =1:80,2:20 =1:75,2:25 =1:10,2:90 =1 =2 =9 27 =0 110 =0 =0:60,3:40 93 149<0.5 153<0.358 =3 =1:12,3:88 =4 =4 156<0.5 165<12.743 =3:25,4:75 =4 =4 165<31.483 48 110 =3 76 =3 162<35 =3 165<14.936 =3 =3:67,8:33 165<15.434 167<0.09 =3 165<14.288 =3 =3:71,8:29 =3 110 =3 =3:12,8:88 28 81 15 95 =4 =4:89,5:11 24 162<58 154<900 69 96 =3:75,4:25 =3:57,4:43 =3:78,4:22 169<4.5 =4 162<43 169<8.5 =3:67,4:33 =4 =3 90 =4 =4:73,5:27 =3:50,5:50 162<50.5 154<1530 =5 =3:40,5:60 =3 157<0.5 129 =4 =3 91 169<18.5 =5 87 =5 54 =5 =5:71,8:29 54 =5 165<13.448 =5 =5:67,8:33 33 =6 =7
t|154<585 155<0.5 149<0.5 6 162<4.5 164<15 166<0.5 19 127 106 101 150<-180 =1:50,2:50 162<2.5 =1:25,2:75 =2 162<2.5 =2:50,3:25,8:25 =2 =2 101 =1 =2 128 51 127 =1:33,2:67 =1:25,2:75 113 78 =1:60,2:40 =1 =1:62,2:38 44 =1 116 =2:33,8:67 =1 35 =3 =1:14,3:86 =9 22 155<-0.5 153<0.582 169<3.5 154<180 121 169<1.5 =1 165<11.458 =1:67,8:33 =1 167<0.057 =1:40,8:60 =1:62,8:38 =8 8 76 =3:40,8:60 =8 106 =8 =3:4,8:96 10 162<34 52 =2:67,8:33 =2 =2 =1 =3 150<180 36 =3 156<0.5 =3:67,8:33 =3 162<42 167<0.081 =3 167<0.098 146<0.029 =3:50,8:50 =3:75,8:25 =3 =3 =0 29 72 =5 =5:33,6:67 =4 132 24 129 157<0.5 86 =3:71,4:29 =4 99 =5 =5:50,6:50 =3 158<0.5 162<40 167<0.097 87 =5 =5:91,8:9 =5:71,8:29 =5 =5 =4 133 149<2 81 165<14.383 167<0.033 =4:91,5:9 =4 121 162<45.5 154<1440 129 =4 167<0.133 =4 =3:50,4:50 =5 44 =3 80 =3 =3:67,4:33 =3 15 =4:67,5:33 165<20.411 =3 =3:50,4:50 =6 162<9 165<11.357 =5:31,7:69 =7 =7
t|149<2.5 149<1.5 22 149<0.5 163<0.5 161<1.5 169<11.5 32 84 123 165<14.098 19 27 165<3.25 159<0.5 162<1.5 =1:25,2:75 =2 =2:88,8:12 8 =2 =1:14,2:86 90 =0:25,7:50,8:25 =0 =1:14,2:14,8:71 27 148<0.5 =2:86,8:14 162<42 =1:62,8:38 =1 158<0.5 =1:50,8:50 =8 =1 131 27 19 161<0.5 90 =1:80,2:20 =1 =1:33,2:67 =1 150<-180 =0:12,1:88 =0:57,1:43 =8 3 162<57.5 162<45.5 154<1440 162<26 =3 =4 =3:17,5:83 118 81 111 =3 15 =4 =3 =3:33,4:33,5:33 =3 =4 =5 32 126 =8 162<44.5 =8 =3:25,8:75 =3:78,4:22 145<0.5 147<0.5 128 78 110 126 151<180 =1:44,2:56 =1 =1:25,2:75 =2 105 42 =1:78,2:22 =1:43,2:57 =1 =1 =9 =0 168<10.5 =3 =3:43,8:57 =4 2 110 =3 161<0.5 =3 145<0.5 165<25.062 =3 =3:60,8:40 =3 79 =3:88,8:12 =3:67,8:33 165<15.52 54 =5 4 =5 162<119 168<2.5 =5:40,8:60 =5 =5 167<0.058 =5 151<180 =5 89 =5:60,8:40 =5 26 162<13.5 33 =6 =7 133 =6 =7 =7
t|25 22 33 23 155<0.5 149<-0.5 158<0.5 18 79 162<2.5 =9 27 126 165<13.707 61 13 =0:17,1:67,8:17 78 =1:88,2:12 =1 =1 =1:67,2:33 =1:58,2:42 146<0.551 6 126 =7:50,8:50 =8 =0 =1 148<0.5 6 153<0.5 169<4.5 106 =1 =2 =2 165<2.417 152<-5 =2 =1:40,2:60 20 161<0.5 =2:62,8:38 =2 52 167<0.117 =2:56,8:44 =2:33,8:67 =2 =0 146<0.632 =8 99 =1 167<0.061 =1 =1:67,8:33 139 =0 =9 8 =3:15,7:23,8:62 =8 151<180 146<0.829 28 =3 129 =3:50,8:50 =3 =4 99 87 =4 =3:20,4:80 =3:20,5:80 31 168<0.5 27 162<50.5 99 =3 =5 =3 =4 146<0.178 162<37 169<3.5 167<0.08 =5:60,8:40 =5 =5 =5 105 =5 =3 =6 15 28 129 =4 =3:12,4:88 101 =4 =3:67,5:33 101 165<16.671 162<44 =4 165<14.312 =3:67,5:33 =3 58 =4 =3:40,4:60 =4 155<2.5 =5:20,7:80 =7 3 127 2 =3 156<0.5 =3 169<3.5 =3:75,8:25 =3 165<31.483 110 =3 169<41 162<38.5 =3 48 76 =3 162<48.5 =3:67,8:33 =3 167<0.086 =3 =3:92,8:8 =3:94,8:6 168<2.5 =3:25,8:75 62 =3:80,8:20 =3 =5 =6
t|25 149<1.5 157<0.5 22 165<2.167 6 153<0.5 =9 164<13 =2 138 116 =1:67,2:33 =1 35 =1:40,2:60 =1:20,2:80 =0 149<-0.5 158<0.5 32 41 154<180 147<0.5 169<3.5 79 126 =1 =1:75,2:25 127 61 =2 148<0.5 167<0.119 =2 20 =1:40,2:20,8:40 =2:67,8:33 159<0.5 =1:62,8:38 =1 =1 165<9.906 =2 =2:20,8:80 =9 =8 165<13.057 =1 =1:75,8:25 24 128 =3 108 80 165<15.333 =4 =3:20,4:80 165<14.312 =4 154<900 162<47 =4 =3 165<15.879 169<2 =4 =3:67,4:33 =4 165<21.267 69 =3 =3:67,4:33 =4 130 99 =3 =5 81 =3 167<0.046 =3:50,5:50 =3 128 167<0.009 =3:40,8:60 =8 =8 99 3 165<10.234 162<13 =3:60,4:40 =3 86 =3 62 =3:67,4:33 =3 =4 169<11.5 =4 =3:17,4:17,8:67 67 165<31.483 167<0.016 167<0.015 =3 =3:83,8:17 =3 159<0.5 =3:75,8:25 146<0.019 =3:33,8:67 =3 167<0.053 =3 =3:60,8:40 146<0.009 133 =3 35 =3 167<0.093 =3:75,7:25 =3 155<0.5 =4 32 =4 =5 28 155<2.5 101 95 164<11.5 =7 =5:33,7:67 =6:67,7:33 =6 =7 70 =5 54 =5 169<18.5 =5 =5:83,8:17 =6
t|149<2.5 129 149<1.5 22 29 155<-0.5 151<-180 =7:38,8:62 130 =8 =3:20,8:80 81 15 76 51 23 118 167<0.063 =3:20,4:40,5:40 =4 =4 =4 =3:25,4:75 =3:25,4:75 90 =3:57,4:43 101 131 165<16.671 =3 =4 =3:20,5:80 =4 =3:81,5:19 =4 =3 165<15.52 169<18.5 =5 150<180 =5 35 =5:86,8:14 =5 167<0.058 =5 165<16.367 131 =5:67,8:33 =5:80,8:20 =5 155<-0.5 169<7 18 161<3.5 84 123 145<0.5 19 27 161<0.5 44 =2:60,8:40 167<0.08 =1:50,2:50 162<2.5 =2:67,8:33 =2 161<1.5 =2 =1:25,2:75 =1:67,8:33 169<2.5 74 164<13 =1:80,2:20 =1:94,2:6 162<38 151<180 101 =1:67,2:33 =1:67,2:33 =2:67,8:33 =1 =1:25,2:25,8:50 =0 =1 152<-0.5 51 142 165<14.627 27 =1 =0:17,1:83 =1:80,2:20 =1:75,2:25 =1:60,8:40 =2 =9 139 =0 =9 101 106 =8 =3:6,8:94 =2:33,8:67 154<900 110 13 165<6.054 149<-0.5 167<0.062 =3:67,8:33 =3 =3 =3 =1:9,3:91 78 162<19.5 165<28.951 =3 =8 169<16.5 169<14.5 =3 =3:83,8:17 76 167<0.016 167<0.015 =3 162<48.5 =3:80,8:20 =3 =3 165<16.408 =3:86,8:14 =3 =3 155<1.5 16 169<4.5 167<0.106 =4 =3:33,4:67 151<-360 =3:33,4:67 =3:89,4:11 =4 169<3.5 =3:67,5:33 =3:33,5:67 33 =6 =7
t|31 22 168<0.5 16 165<2.167 146<0.5 =0 147<0.5 164<13 2 =1:40,2:60 =2 86 =1 84 =1:75,2:25 =1:43,2:57 =9 158<0.5 155<0 154<180 79 164<15 61 128 =1:60,2:40 =1 99 167<0.118 =1:80,2:20 =1 =1 =9 162<29 123 165<2.417 =2:33,8:67 167<0.134 =2 167<0.168 =1:33,2:67 =2 =1 167<0.038 =8 153<0.5 162<46.5 162<39.5 =1:75,8:25 =1:33,8:67 =1 161<0.5 =2:67,8:33 =2 =8 15 27 =4:70,5:30 =4 162<45.5 155<1.5 162<29 62 =3:50,4:50 =4 =4 =3:64,5:36 23 =3 118 162<58 =3 =4:79,5:21 =3 =8 =4 154<540 24 146<0.822 149<0.5 165<5.773 =1:50,3:50 =3 23 =5 162<117 =4 =4:80,5:20 =4 4 =5 70 =5 95 =5 =5:71,8:29 17 151<-180 =5:60,7:40 =7 =7 110 100 =3 36 =3 =3:75,8:25 53 51 165<31.483 76 146<0.01 165<15.434 =3:85,5:5,8:10 =3 150<180 =3 146<0.026 =3 165<18.065 =3:80,8:20 =3 162<43 =3:73,8:27 =3 167<0.014 =3:57,8:43 =3:14,8:86 =3 =5 166<0.5 =4 =6
t|31 149<1.5 23 165<2.417 162<8.5 160<2 =9 13 100 =2 165<2.167 =2 =2:75,8:25 113 150<-180 =1:86,2:14 =1 =1:39,2:61 =0 22 29 8 61 165<6.054 20 160<2 =9 101 =2:75,8:25 =1:80,3:20 150<-180 =2 123 =2 =1 159<0.5 165<10.982 =8 146<0.118 =8 =3:43,8:57 165<14.359 165<13.946 168<1 128 =1:67,8:33 =5:50,7:50 146<0.069 =3:60,8:40 =3 =4 =3 20 21 =1 =1:33,2:67 =2:62,8:38 27 146<0.5 99 =3 =5 99 148<0.5 90 =1:14,2:86 =2 =1:67,8:33 =1 =8 149<0.5 19 =3 156<0.5 =1:60,3:40 =3 =4 127 52 2 =3 =3:75,8:25 79 =3 =3:83,8:17 165<31.483 =3 169<28.5 =3 =3:40,8:60 15 129 =4 17 =4 =3 86 167<0.151 112 167<0.027 =3:67,4:33 111 45 165<14.859 =3:27,4:73 =4 =4 96 =3:33,4:67 =3:44,4:56 =4:79,5:21 =3:71,4:29 =3:62,4:38 83 26 155<2.5 162<37 150<-540 =5:57,8:43 169<3.5 =5:77,8:23 =5 167<0.01 151<180 =5 87 =5 162<124.5 =5:60,8:40 =5 =5 =7 =7 =7 111 118 =6 =4 =4
t|31 24 149<3 129 22 159<0.5 =8 23 149<1.5 155<-0.5 8 =3:12,7:12,8:75 =8 168<7.5 84 169<11.5 =4 =3:50,4:50 =4 =3:50,4:50 =5 32 128 169<3.5 =4 =4:60,5:40 =4 45 165<14.826 169<3.5 =4 =4:33,5:67 =4 165<14.478 169<3.5 =3:11,4:89 =4 154<900 167<0.087 118 162<49 =4 =3 =3 =3 =4 155<0.5 =3 =5 6 146<0.829 155<-0.5 128 165<15.503 169<35 =8 =3:33,8:67 =8 =8 23 110 10 169<3.5 169<2.5 =3 165<8.616 =3:80,8:20 =3 =3 =1:8,3:92 168<2.5 161<0.5 =3 =3:71,8:29 58 =3 =3:72,8:28 154<720 =3 119 167<0.025 =3 151<-360 =3:50,4:50 69 =4 =3:8,4:92 =3 164<15 156<0.5 99 =1:92,2:8 =1 123 51 148<0.5 27 142 100 =2 167<0.106 =2 19 =1:33,2:67 =2:50,8:50 150<-180 =1:33,2:67 =1 =1 162<44 =1:80,8:20 =1 165<2.5 69 150<-180 =1:86,2:14 =1:88,2:12 150<-180 =1 42 =1:89,2:11 =2 =1:17,2:33,8:50 =1 =9 =0 =7 32 54 =5 168<1.5 169<4 =5:75,8:25 169<18.5 =5 =5:83,8:17 =5 154<900 =3 61 =5 150<360 =3:75,5:25 =3:33,5:67 149<2 =4 =6
t|164<11.5 31 146<0.233 168<2.5 95 =7 73 167<0.031 =7 =5:20,7:80 =7 =7 =1:20,7:80 =6 24 29 15 154<585 168<0.5 6 158<0.5 99 156<0.5 161<2 129 =8 169<2.5 =1 =1:50,3:50 =9 17 123 51 169<1.5 =1:40,2:60 79 =1:25,2:75 =2 69 162<3.5 =1:44,2:56 =1:67,2:33 45 =1:71,2:29 =1 =1 2 27 150<-180 153<0.5 =1 =2 =2 =1:71,8:29 74 165<3 =2:77,8:23 =2 162<1.5 =1:33,2:67 =2 128 =9 146<0.577 =8 121 =1 =1:89,8:11 8 =3:11,8:89 =8 =0 22 146<0.012 100 149<1 =3:67,8:33 =5 =4 =3 162<99.5 165<31.483 158<0.5 =3 79 64 162<43 146<0.019 162<26 =3 =3:60,8:40 =3 =3 =3 =3 =3:88,8:12 =5 33 149<2 =4 =6 =7 80 2 154<900 155<0.5 =3 154<540 =3 84 =3:83,4:17 =3:20,4:80 156<0.5 =3:25,4:75 =4 96 =3:56,8:44 =3 167<0.033 =3 101 120 162<46.5 167<0.084 =4 151<360 =3:50,4:50 =3 165<14.478 =3:33,5:67 =3 =4 =4 128 126 =4 =3 129 =4 =3 32 165<15.52 70 =5 3 169<18.5 =5 35 =5:60,8:40 =5 =5 169<3.5 89 =5:40,8:60 =5 =5 162<50.5 99 =3 =5 =3
t|154<585 131 22 24 129 157<0.5 166<0.5 =8 =3:67,8:33 146<0.5 110 161<-0.5 =6 =3:38,6:62 =3:40,5:60 =4 145<0.5 168<0.5 165<12.107 156<0.5 128 =9 167<0.037 =8 19 167<0.105 =1 =1:67,9:33 =1 96 123 164<13.5 =2 165<3.75 167<0.129 35 =1:17,2:83 =1 150<-180 =1:50,2:50 =1:50,2:50 =1 =1 162<1.5 =1:40,2:60 20 =2:83,8:17 =2 21 146<0.632 162<44.5 =8 47 =8 =3:18,8:82 153<0.5 121 =1 167<0.061 =1 =1:75,8:25 =2:50,8:50 153<0.5 =1 =2 167<0.118 =3 59 =1:60,3:40 =3 =0 169<2.5 135 =5 =5:83,8:17 =5 53 127 2 =3 52 =3:67,8:33 =3 168<1.5 146<0.028 146<0.024 =3 =3:50,8:50 =3 79 58 =3 =3:95,8:5 =3 =3:57,5:43 149<1.5 161<3.5 27 28 =3:57,5:43 =4 =8 =3 151<180 =5 162<40 169<5.5 =5:83,8:17 =5 =5 133 149<2 165<14.383 7 167<0.039 154<900 =4 =4:50,5:50 =4 =4 165<21.267 161<0.5 162<34.5 =3:50,4:50 150<540 165<17.296 =3 =3:75,4:25 167<0.073 =3:67,4:33 =3:86,4:14 =4 167<0.037 =3:67,4:33 155<1.5 =4 =5 =6 149<3 =5:50,7:50 =7
t|155<1.5 155<0.5 146<0.821 155<-0.5 6 130 167<0.245 =8 =7:25,8:75 =3:33,8:67 =0 24 53 165<31.483 110 19 2 58 =3 70 =3 =3:75,8:25 68 =3:91,8:9 =3 146<0.231 =3 =1:12,3:88 169<32 30 167<0.01 =3:91,8:9 146<0.026 =3 =3:90,8:10 =3 =3 167<0.018 =3:67,8:33 =3:78,8:22 165<8.232 =3 =3:67,6:33 =5 23 168<0.5 160<2 =9 156<0.5 165<14.627 =1 =1:67,2:33 110 2 106 165<18.746 59 102 153<0.5 =1 19 =1:33,2:33,8:33 100 45 =1 =1:86,2:14 42 =1:75,2:25 =1:57,2:43 =2 =1:17,2:83 =1:14,8:86 =2 165<2.167 =2 61 =2 165<2.75 =2:17,8:83 =1:29,2:71 =2 =4 =4 157<0.5 23 163<0.5 27 =3 =4 =3 15 162<9.5 =3:14,4:86 =4 120 81 169<3.5 =3 99 =4 167<0.095 162<45.5 =4 =3 167<0.151 =4 =3:75,4:25 =3:12,4:88 =4 24 146<0.5 128 =5 =5:50,6:50 168<1.5 =4:50,5:50 =4 162<40 95 =5 169<4 89 =5:62,8:38 =5 =5 =5 133 149<2.5 101 93 129 =5 108 =3 =5 =5 =4 =6 154<540 =5 59 =7 73 158<0.5 =5:80,7:20 =7 =7
t|25 155<0.5 129 22 168<0.5 161<-0.5 =7:60,8:40 =8 29 35 =3 =5 =4 =3 164<12.5 155<-0.5 169<6.5 153<0.5 145<0.5 17 =1:25,2:75 61 =1:60,8:40 167<0.069 140 =1 =1:33,8:67 =1 =0 167<0.108 =2 100 165<2.167 =1:25,2:75 =2 165<2.667 =2:78,8:22 =2 96 169<38.5 =8 162<44.5 =8 167<0.011 =3:50,8:50 =8 =2:25,8:75 127 165<6.054 169<3.5 =3:50,8:50 167<0.061 =3 =1:33,3:67 =3 165<31.483 168<2.5 146<0.028 154<180 =3 162<35 =3 162<43 =3:50,8:50 =3 =3 =3 110 =3 =3:38,8:62 145<0.5 34 162<2.5 =9 20 79 167<0.101 42 =1:86,2:14 =1:40,2:60 159<0.5 =1 45 =1:75,2:25 =1 =1:17,2:83 126 69 =1 =2 =2 =9 161<4.5 =0 =3 33 157<0.5 16 129 15 111 =4 166<0.5 150<180 =4:91,5:9 =4:75,5:25 =4 101 23 =3 118 162<46.5 =4 =3 =3 =4 93 162<45.5 81 155<1.5 100 165<19.458 =4 =3:57,4:43 =4 =3:25,5:75 =3:29,4:29,5:43 =3 =3 =4 28 154<540 32 =4 =5 =6 54 =5 168<1.5 3 =5:86,8:14 165<15.338 =5 =5:75,8:25 91 =5 165<12.224 =5 =5:75,8:25 17 40 =5:57,7:43 =7 =7 =6
t|25 155<0.5 146<0.822 165<2.3 =0 156<0.5 159<0.5 15 106 76 =8 169<15 =3:14,8:86 =8 169<38.5 =8 162<44.5 =8 =3:33,8:67 =3 134 150<180 110 =3 167<0.01 =3:94,8:6 =3 =8 44 =3:83,8:17 =8 155<-0.5 121 =7:50,8:50 =8 169<40.5 24 2 93 =3 167<0.092 =3 167<0.093 162<45 =3:83,8:17 =3 =3 69 =3:67,8:33 =3 =5 165<15.274 169<44.5 =3:62,8:38 =3 162<19.5 =3:88,8:12 =3 163<0.5 2 164<15 152<0.5 156<0.5 51 167<0.093 =1:80,2:20 =1 =1:33,8:67 123 148<0.5 169<3.5 1 8 69 42 =1:67,2:33 =1:50,2:50 86 =1:20,2:80 84 51 =1:40,2:60 =1 =1:50,2:50 =2 =1 162<17 =2 =2:62,8:38 167<0.063 =1 =1:55,8:45 =1 =2 =9 20 21 =1:17,2:50,8:33 =2 =2 =4 24 17 28 33 165<13.477 16 9 =4:33,5:67 =4 =4 15 =4 112 162<45.5 162<29 =3:22,4:78 =4 =3 =4 =7 =3 155<2.5 31 127 33 =4 =7 149<1 =3 =5 =6 =7 15 28 54 =5:75,6:25 =6 167<0.01 167<0.01 =5 =5:80,8:20 162<37 35 =5 162<34 =5 =5:75,8:25 =5 150<540 =3 =3:33,5:67 =6
t|31 24 33 129 111 146<0.64 30 22 155<-0.5 100 146<0.061 =3:17,7:67,8:17 =8 =8 157<0.5 162<57.5 162<43 =4 =3 =4 =5 149<1 =3 =5 =3 15 =4 169<37 =4:33,5:67 =4 149<-0.5 162<57.5 162<48.5 =4 =3 =4 86 =3:92,8:8 =3 145<0.5 150<-190 167<0.032 =3 79 164<12.5 169<2.5 =1 =1:67,3:17,4:17 =1:56,2:44 165<14.198 100 164<13.5 167<0.183 162<3.5 =2:80,3:20 =2 =2:67,8:33 =1:50,2:50 =1:20,8:80 =1:57,2:14,3:14,8:14 146<0.846 156<0.5 41 155<-0.5 47 =8 162<44.5 =8 =3:33,8:67 23 100 128 167<0.01 162<46 162<24 =3 =3:67,8:33 =3 =3 =3 69 =3 =3:78,8:22 =3:50,4:50 58 =8 122 =3:25,8:75 =8 154<900 121 52 165<31.483 9 =3 150<180 =3 110 =3 146<0.026 =3 146<0.029 165<15.434 =3:75,8:25 =3 =3 146<0.21 =3:75,8:25 =3 167<0.048 =3 =3:75,8:25 148<0.5 =3 =8 162<45.5 165<19.458 =4 167<0.13 =3:57,4:43 =3:67,4:33 =3:75,4:25 156<0.5 147<0.5 20 =1 =1:57,2:43 =9 153<0.5 152<0.5 74 =1:20,2:80 167<0.069 =1:50,8:50 =1 =2 13 117 =2 =1:25,2:25,8:50 51 =1 74 =2 =1:50,2:50 161<4.5 =0 =3 =7 15 87 =5 4 =5 =5:82,8:18 108 =3 =5 16 =6 =4
t|149<2.5 112 22 155<-0.5 18 158<0.5 156<0.5 131 161<3.5 146<0.551 =0:75,8:25 167<0.075 =1:67,2:33 =1 =9 =8 123 165<7.296 94 146<0.5 =0 61 =2 169<2.5 165<2.167 =2 =2:75,8:25 =1:12,2:88 161<2.5 78 45 69 =1:40,2:60 =1:57,2:43 =1:14,2:86 42 =1 =1:50,2:50 =1 153<0.5 19 159<0.5 121 =1:30,8:70 =8 =1 =1 169<3.5 161<0.5 =2 167<0.101 =1:33,2:67 =1:33,2:67 =2:67,8:33 =1 126 =8 167<0.009 =3:25,8:75 =8 6 =9 =0 149<1.5 155<0.5 149<0.5 58 165<8.353 =1:25,3:75 =3 =3:67,8:33 =4 24 15 28 =4 167<0.108 =3:75,4:25 =4 119 165<13.477 =4 9 108 =4 167<0.027 =3 =4 162<46.5 =4 =3 =3 155<1.5 =3 108 70 =3:60,5:40 =3:75,5:25 =5 =5 149<1 169<4.5 165<7.115 166<0.5 156<0.5 =3:50,8:50 =3:67,8:33 =3 =3 110 =3 167<0.015 =3 146<0.01 154<180 =3 =3:62,8:38 165<16.408 162<49.5 =3:75,8:25 =3 =3 =5 149<1.5 149<0.5 155<-0.5 =0:96,7:4 167<0.08 =3:33,5:67 =3 =4 38 =5 162<43.5 148<0.5 169<2.5 =5:75,8:25 =5 =5 =5 25 26 155<2.5 =6 =7 =7 =6
t|155<1.5 149<1.5 23 22 145<0.5 166<0.5 8 162<2.5 96 =9 167<0.118 =2 =2:67,8:33 146<0.5 155<0 74 =7:56,8:44 =8 =3 79 128 152<-0.5 45 =1:80,2:20 =1:80,2:20 87 =2 69 =1:71,2:29 =1:29,2:71 165<12.452 =1 =1:75,8:25 51 1 123 100 =2 165<2.917 =2:67,8:33 =2 =1 =1 =1:70,8:30 169<5 153<0.5 69 167<0.063 =1:88,8:12 =1:67,8:33 =1 =2 =8 157<0.5 168<0.5 =4 168<10.5 19 =3 =1:10,3:90 =3:60,8:40 =4 37 =0 =0:80,3:20 146<0.01 96 =3 52 =3 =3:89,8:11 76 146<0.01 =3:78,8:22 =3 165<15.126 =3 =3:58,8:42 168<0.5 15 =4 162<45.5 162<29 =3:29,4:71 99 =3:20,4:80 =4 101 165<14.916 =3:89,5:11 =3 =4 28 =4 162<11.5 =3:25,4:75 =4 130 151<585 165<15.52 151<180 =5 167<0.01 167<0.01 =5 =5:75,8:25 =5 82 =5 169<3.5 =5:67,8:33 =5 =5:67,6:33 =6 33 31 101 99 =3 =5 =4 =6 166<0.5 56 97 =5:25,7:75 =5:50,7:50 =7 =7
t|25 149<1.5 157<0.5 155<-0.5 145<0.5 146<0.64 =8 161<3.5 84 123 142 165<8.616 51 162<3.5 150<-180 167<0.116 =2:50,8:50 =2:33,8:67 =2 =2 128 42 =1:75,2:25 =2 =1 162<42 =2:17,8:83 161<0.5 148<0.5 =1:50,2:50 =1 =1:25,2:75 =1:73,2:27 =1 152<-0.5 61 156<0.5 =1:75,8:25 =1:86,2:14 =1 =1:60,2:40 =9 =0 23 27 155<1.5 110 151<-180 76 2 =3 =3:92,8:8 =3 =3 165<31.483 58 165<15.434 169<16.5 =3:80,8:20 =3 =3 165<15.434 162<62.5 =3:50,8:50 =3 =3 =3:29,8:71 99 =3 =5 154<540 99 =3 =3:86,8:14 =4 16 119 165<15.025 168<3.5 94 =4 =3:33,4:67 =3:60,4:40 130 150<360 =3:14,4:86 167<0.076 =3:75,4:25 =3:33,4:67 165<16.671 =3 =4 =3 =4 29 154<180 =3 =5:67,7:33 =4 33 154<540 162<37 151<180 =5 3 =5 89 86 =5:50,8:50 =5 =5 4 =5 87 =5 167<0.016 =5:75,8:25 =5 =6 155<2.5 168<3 =5:50,7:50 =7 =7 =6
t|25 22 133 154<135 149<0.5 149<-0.5 18 167<0.058 27 =1 47 =8 =3:3,8:97 161<3.5 84 153<0.582 145<0.5 126 169<4.5 148<0.5 =1 =1:83,8:17 152<-4.5 =8 =2 =2 =0 79 100 =1 =1:46,2:54 19 165<2.417 =2 117 90 =2 52 2 =2 =2:67,8:33 =2 =1:38,2:25,8:38 =2:57,8:43 27 128 101 =1:33,2:67 =1:60,2:40 8 =1 =1:71,2:29 165<5.353 =0 66 =1:78,8:22 =1:60,8:40 =9 164<16 =0 =9 153<0.358 =3 162<79.5 =1:25,3:75 =3 146<0.009 =5 =4 23 161<-0.5 =6 28 29 131 165<14.857 81 62 =4:80,6:20 =4 =3:25,5:50,6:25 108 =3 =5 =8 =3 149<1 168<8.5 =3 =3:67,8:33 38 =5 165<13.547 =5 =5:67,8:33 127 165<14.312 53 1 169<2.5 151<-180 =4 =3:25,4:75 =4 =3:14,4:86 =4:75,5:25 165<16.244 154<900 =3 119 =4 =3 162<26 =3 167<0.025 162<82 =3 =4 =4 =3:67,5:33 28 83 155<1 =4 59 =7 73 =5:25,7:75 =7 =7 =5 149<1 67 158<0.5 =3 146<0.009 =3 165<31.483 9 =3 165<15.434 165<15.126 =3 =3:45,8:55 =3 =3:64,8:36 162<29 =3:43,8:57 =3 =5 =6
t|130 24 22 154<900 31 129 23 168<0.5 =8 27 =7 149<1.5 157<0.5 =3 =4 =5 32 112 165<12.288 =4:75,5:25 =4 =4 =3:67,5:33 155<-0.5 145<0.5 158<0.5 58 65 20 84 153<0.5 146<0.559 =8 =1 161<1.5 102 90 =2 =8 =2 105 35 =1:33,2:67 =1:80,2:20 45 =1 =1:67,2:33 86 61 19 =1:88,8:12 =1:25,2:50,8:25 =1 59 =1:75,2:25 =1:25,2:75 101 123 159<0.5 165<8.225 151<180 =1:25,2:75 =2 =1:50,2:17,8:33 =1 =1 150<-180 =2 =1:17,2:83 =9 =9 106 =8 162<44.5 =8 165<15.064 =8 =3:33,8:67 =0 =3 =6 90 =7 15 =4 162<45.5 167<0.141 169<7.5 =4 =3:50,4:50 =3:80,4:20 =3 162<113 99 165<31.483 110 165<7.115 167<0.092 69 =3:75,8:25 =3:89,8:11 =3 =3 167<0.01 162<43 =3:67,8:33 =3 169<16.5 146<0.028 165<6.834 =3 =3:50,8:50 =3 =3 110 =3 =3:40,8:60 =3 1 =5 =3 44 165<15.52 54 =5 4 =5 87 =5 =5:75,8:25 169<3.5 =5:62,8:38 =5 99 =3 =5 25 145<0.5 110 113 24 168<0.5 151<-540 =4 70 167<0.037 =3:33,4:50,8:17 169<3.5 =3:22,4:78 =4 99 =4 62 =4 15 =4 162<51 =3:38,4:62 =3 =4 118 165<13.876 =5 =6 =3 =3 1 146<0.14 =6 =4:83,6:17 146<0.5 =6 =4 =3 =6
t|154<585 24 149<0.5 22 6 155<-0.5 27 161<3.5 19 123 151<180 14 =1 =2 162<59 =2 169<1.5 =2 =1:25,2:75 =1 61 42 78 74 150<-180 =1:29,2:71 =1:77,2:15,8:8 =2 126 =1 =1:75,2:25 74 =2 =1:40,2:60 151<180 =1 140 167<0.091 =1 =2:33,8:67 =1:50,8:50 =9 46 8 128 =8 158<0.5 =1 165<11.099 =3:25,8:75 =8 47 =8 162<42.5 =8 =3:14,8:86 =9 149<-0.5 =3:67,5:33 =3 =0 67 169<24.5 146<0.026 =3 69 110 =3 =3:71,8:29 =3 165<31.483 93 169<25.5 58 =3 165<15.434 =3:80,8:20 =3 =3 154<180 =3 162<43 162<32.5 =3 =3:57,8:43 =3 146<0.02 =3:40,8:60 =3 167<0.046 =3 =3:43,8:57 28 29 =6 =4 149<1.5 =4 =5 54 =5 165<15.52 =5 168<1.5 =5:75,8:25 =5 33 31 23 166<0.5 108 15 =5:40,7:60 =3 =5 =4 167<0.024 =3:75,4:25 167<0.153 16 58 99 =4 162<50.5 169<7.5 =4 =3:33,4:67 =3 =3:33,4:67 =4 =3:50,4:50 17 =4 =6 7 =7 167<0.022 =7 =5:50,7:50
t|149<2.5 157<0.5 155<-0.5 27 145<0.5 147<0.5 156<0.5 167<0.087 =1:40,2:60 =1 123 19 17 =2 162<46 165<2.75 101 =2 =2:70,8:30 =2 =1:32,2:68 165<3.625 161<2.5 105 150<-180 =1:50,2:25,8:25 42 =2 =1:17,2:83 59 =1 =2 =1 =1:77,8:23 =1 =9 =0 146<0.632 165<3.554 =0 47 =8 =3:4,8:96 165<6.353 =9 =1 23 155<0.5 162<4.5 35 =3 =1:50,3:50 165<6.907 96 167<0.05 =3:86,8:14 =3 =3:78,8:22 151<-180 7 161<0.5 =3 128 =3:75,8:25 =3 111 =3 =3:83,8:17 167<0.016 146<0.009 =3 165<15.434 =3:83,8:17 =3 =3 86 27 167<0.098 165<14.787 =5 =3:80,5:20 155<1.5 =3 =3:57,5:43 118 =3:33,4:67 =4 167<0.083 =3 =3:67,4:33 15 168<4.5 =4 =3:20,4:80 101 120 162<45.5 167<0.142 150<540 =4 =3:20,4:80 =3:75,4:25 =3 =4 =4 149<1.5 161<3.5 162<278 135 =4 167<0.095 =4 =4:75,7:25 134 =4:62,5:38 =4 =3 162<37 150<-540 =5:86,8:14 169<3.5 =5:80,8:20 =5 4 =5 131 =5 150<180 =5 =5:86,8:14 133 =6 =7
t|25 24 26 23 22 164<13.5 155<-0.5 8 146<0.5 113 6 165<10.726 =3:25,7:25,8:50 =8 =0 =8 84 141 100 =2 165<2.167 =2 162<15.5 =1:20,2:40,8:40 =1:25,2:50,8:25 152<0.5 =1 =2 110 =1 =1:17,2:83 96 146<0.628 =8 =1 153<0.5 74 =1 140 =1:50,8:50 =1:33,8:67 =2 110 154<540 155<0.5 17 168<4.5 =1:25,3:75 =3 =3 =3:80,5:20 112 =4 =6:40,7:60 131 146<0.64 97 154<900 37 =6 155<1.5 =5 =6 =7 155<2.5 =6 =7 =4 =5 6 160<2 =9 44 42 165<2.5 152<-0.5 =1 =1:75,2:25 45 =1:75,3:25 =1:40,2:60 78 =1:50,2:50 =1:33,2:67 =1 =0 149<1 146<0.01 165<5.169 164<15 52 =3:67,8:33 167<0.074 =3 =3:80,8:20 =3 =3 76 62 =3 167<0.016 110 =3 =3:50,8:50 =3 =3:67,8:33 =5 15 127 =4 =3:40,5:60 86 165<13.915 62 =4:60,5:40 =4 168<0.5 162<45.5 169<4.5 =4 165<23.213 =3:75,4:25 =4 =3 =4 =3:78,4:22 =7 15 28 31 =5 =6 150<180 =5 54 =5 169<18.5 =5 =5:75,8:25 162<45 =3:20,5:80 =3 =6
t|31 26 24 149<0.5 155<-0.5 6 27 164<15 151<180 156<0.5 8 =1 =1:71,2:29 161<1.5 141 =2 =1:40,2:60 165<3.125 78 =1:33,2:67 =1:67,2:33 =1 141 148<0.5 162<3.5 69 =1:38,2:62 =1:14,2:14,8:71 100 =2 167<0.121 =2:83,8:17 =2:71,8:29 167<0.061 =1 =1:75,8:25 123 =2 =1 =9 0 146<0.632 1 106 167<0.183 =8 =7:20,8:80 167<0.009 =3:67,8:33 =8 =7:50,8:50 =1 =9 =0 70 150<540 154<585 2 104 68 167<0.01 127 =3 162<43 =3:80,8:20 =3 110 =3 162<38.5 =3 93 =3 165<15.126 =3 =3:75,8:25 146<0.026 =3 165<15.434 169<14.5 =3 =3:60,8:40 =3 162<22.5 =1:20,3:80 =3 151<-180 =3:80,8:20 =3:92,8:8 9 =3 17 =3:15,4:85 =4 169<4.5 =3:29,4:71 =3 90 162<61.5 =3 =3:60,5:40 154<540 23 167<0.016 =3:67,8:33 =3 =3:17,5:83 165<14.312 =4 165<16.244 169<3.5 =3:17,4:83 =3 167<0.146 =4 =3:75,4:25 23 29 161<-0.5 =7 =5 =4 128 169<3.5 =4 =4:25,5:75 =4 163<0.5 118 71 =3:75,5:25 =3:14,5:86 =3 165<11.439 168<1.5 167<0.011 81 =5:67,8:33 =5 =5 =5 =5 =7 166<0.5 =4 =6
t|149<2.5 24 1 155<-0.5 145<0.5 156<0.5 162<8 61 =9 =1 167<0.08 126 =8 167<0.009 =3:14,8:86 =8 128 =8 =1 148<0.5 141 10 146<0.5 =8 90 61 =2 165<2.667 =2 8 =1:33,2:67 =2 165<9.377 =2 =2:67,8:33 165<3.625 126 51 =1:25,2:75 =1:79,2:21 42 =1:44,2:56 =1:8,2:92 =1 123 =2 =1 27 74 =1 162<44 =1:60,8:40 =1 =8 =0 70 154<585 22 146<0.766 127 28 49 =3 =1:25,3:75 =3:75,4:25 157<0.5 =3 168<3.5 =5 =3:67,5:33 =4 162<99.5 2 146<0.009 =3 167<0.016 165<31.483 76 168<2.5 =3:90,8:10 =3 165<16.849 =3:60,8:40 =3 =3:43,8:57 =3 159<0.5 =3 =3:71,8:29 =5 79 8 167<0.08 =4 165<14.549 =4 =3:50,4:50 162<34 =3:20,4:80 =3:33,4:67 =3:75,4:25 165<8.5 =3 150<-180 29 =3 =3:86,4:14 119 15 162<9 =4:67,5:33 =4 162<45.5 76 =4 =3:40,4:60 111 101 62 =3:60,5:40 =3 =4 =3 =3 23 155<-0.5 51 164<11.5 =1:67,7:33 =1 =1:17,8:83 157<0.5 =3 146<0.5 =5 =4 =4 15 167<0.058 =5 165<15.52 =5 169<3.5 =5:20,8:80 =5 169<4.5 150<360 =3:67,5:33 =5 =3 72 155<2.5 26 =6 =7 25 =7 =6 133 =6 =7
t|25 157<0.5 164<12.5 129 169<7.5 155<-0.5 =8 24 162<57.5 15 =4 130 =3 162<47 =4 =3 =4 162<50.5 =5 =3 74 146<0.035 149<0.5 32 =3 =3:50,4:50 =4:67,5:33 =8 90 =8 =4 146<0.787 155<-0.5 169<5.5 =0 =8 80 81 151<-540 61 =3:75,4:25 =3:75,4:25 167<0.016 128 161<0.5 162<43 167<0.015 162<38.5 =3 =3:67,8:33 =3:83,8:17 =3 146<0.01 =3 =3:50,8:50 =3 =3 =3:64,4:9,5:27 22 162<27 =3 =3:24,4:76 =3 96 153<0.5 14 =1 =1:75,2:25 =1:40,2:60 153<0.5 162<43 =1:29,8:71 =1 21 19 =2 =2:50,8:50 =2 141 162<8 160<2 =9 169<5 159<0.5 =1 161<2.5 79 113 45 =1 =1:80,2:20 69 =1:64,2:36 =1:33,2:67 =1:33,2:67 =1 =2 17 =1 =0 126 =1 =2 28 149<3.5 146<0.009 164<14.5 =6 =3 17 167<0.015 =4 =4:80,5:20 =4 =7 81 162<37 169<3.5 3 =5 =5:80,8:20 =5 167<0.01 4 =5 =5:75,8:25 =5 =5 =6
t|25 24 129 149<3.5 23 110 168<1.5 32 156<0.5 =8 161<-0.5 =6:25,7:75 =3:33,8:67 =4 162<131.5 =3 =3:40,5:60 149<2.5 146<0.5 28 =3 =5 =4 =6 15 55 =4 =4:78,5:22 101 165<16.671 150<180 =3 =3:75,5:25 =4 =4 =7 154<142 6 155<-0.5 156<0.5 169<7 58 85 1 =1 167<0.093 =1:83,8:17 =1 =9 46 =8:50,9:50 =9 128 165<15.503 165<14.859 =8 =3:33,8:67 =8 =8 19 96 127 =1:8,2:92 123 =2 =1 27 74 61 =2 169<2.5 165<2.417 =2 =2:80,8:20 =2 =2 =1:50,8:50 59 44 100 69 =1 79 =1:90,2:10 =1:88,2:12 42 =1 =1:36,2:64 =1:56,8:44 =1:20,2:80 104 =3 92 =3 =1:40,3:60 =0 22 96 17 =3:75,4:25 =3 99 70 =3:25,4:75 =4 165<21.267 108 120 =3:60,4:40 =4 =3:70,4:30 =4 128 165<31.483 162<43 162<39.5 =3 169<12.5 =3 =3:50,8:50 =3 146<0.038 =3:67,8:33 =3 52 165<10.044 118 =3:75,8:25 =3 =3 100 =3 =3:50,8:50 118 154<540 70 =5 151<180 =5 169<18.5 54 =5 162<40 =5:60,8:40 =5 54 =5 =5:62,8:38 99 =3 166<0.5 =5 =6 =3:93,5:7 =6
t|31 24 164<11.5 154<360 =1:67,4:33 =7 22 157<0.5 6 155<-0.5 27 161<3.5 156<0.5 19 20 =1 =1:88,2:12 =1 123 164<13.5 140 143 165<14.727 19 69 169<2.5 =2 =1:33,2:67 =2 =2:62,8:38 99 =1:14,2:71,8:14 =1 =1 =1:71,8:29 69 165<3.125 =1:89,2:11 =1 101 =1:20,2:80 51 =1:20,2:80 =1 =1 =9 146<0.64 64 =8 123 165<15.503 =3:33,8:67 =8 =8 76 165<10.596 =1:67,9:33 =1 =9 154<540 80 131 146<0.508 =3 162<19 =1:33,3:67 =3 =3:25,4:75 =3:17,4:83 15 =4 84 76 165<13.915 =4 167<0.112 165<16.671 169<3.5 =3:75,4:25 =3 130 =3:50,4:50 =4 169<4.5 =3:40,4:60 =4 =3:50,4:50 =3:17,4:83 =0 83 29 101 151<-180 =7 =3:33,5:33,7:33 167<0.048 =5 =3:75,5:25 =4 =7 165<31.483 149<1 100 128 167<0.01 165<16.408 165<13.946 =3 =3:50,8:50 =3 110 =3 165<15.434 162<44.5 168<2.5 =3:50,8:50 =3 =3 =3 =3 169<4.5 =3:56,8:44 =3 =5 146<0.038 146<0.014 =3:60,8:40 =3:50,8:50 =3 168<0.5 162<50.5 61 =5 =3:67,5:33 =3 135 167<0.01 167<0.01 =5 162<118.5 =5:80,8:20 =5 =5 167<0.106 =5 =5:93,8:7 166<0.5 =4 =6
'@

# the same for lesson plans (LPLN)
$script:ModelTextPlan = @'
S4CMODEL|1|LPLN, 20 chapters, Dec 2026
mode|plan
template|bl2:0.1532|bl3:0.1412|heading 2:0.1063|col subhead:0.0977|bl1:0.0833|h3:0.0820|heading 1:0.0345|objective list:0.0304|obj text:0.0199|list paragraph:0.0072|bl4:0.0052
classes|H1|H2|H3|L1|L2|L3|L4|P|T
cols|style=BL1|style=BL2|style=BL3|style=BL4|style=H3|style=Normal|style=Obj Text|style=heading 1|style=heading 2|orig=H1|orig=H2|orig=H3|orig=L1|orig=L2|orig=L3|orig=L4|orig=P|rule=H1|rule=H2|rule=H3|rule=L1|rule=L2|rule=L3|rule=L4|rule=P|rule=T|mk=bul|pstyle=-|pstyle=BL1|pstyle=BL2|pstyle=BL3|pstyle=BL4|pstyle=Col Subhead|pstyle=H3|pstyle=List Paragraph|pstyle=Normal|pstyle=Obj Text|pstyle=heading 1|nstyle=BL1|nstyle=BL2|nstyle=BL3|nstyle=BL4|nstyle=H3|nstyle=Normal|nstyle=Obj Text|nstyle=heading 1|nstyle=heading 2|prule=-|prule=H1|prule=H2|prule=H3|prule=L1|prule=L2|prule=L3|prule=L4|prule=P|nrule=H1|nrule=H2|nrule=H3|nrule=L1|nrule=L2|nrule=L3|nrule=L4|nrule=L5|nrule=P|pmk=-|pmk=bul|nmk=bul|ph=-|ph=H1|ph=H2|ph=H3|pt=-|pt=boxes|pt=evaluation|pt=features|pt=instructor\u2019s notes|pt=learning objectives|pt=objective #-#|pt=outside assignments|po=-|po=H1|po=H2|po=H3|po=P|words=boxes|words=features|words=figures|words=glossary|words=goals of the lesson|words=lecture outline|words=objective #-#|words=tables|glyph=#|glyph=.|glyph=D|glyph=V|glyph=o|bar|bold|colon|depth|dl|dn|dorig|left|leftrank|nlist|period|plist|pos|rel|rung|scount|size|swords|tbl|tcol|trow|upper|val|words
styles|BL1|BL2|BL3|BL4|Col Subhead|H3|List Paragraph|Normal|Obj Text|Objective List|heading 1|heading 2
formats|LPLN
t|97 106<0.5 99<0.512 24 106<-0.5 =7 =3 =7 18 116<0.5 104<-5.5 119<0.056 =1 47 19 =0:67,7:33 =0 =8 48 =0 =1 84 =2 118<1 =1 =2 118<-0.5 121<5 55 =7 =0:75,7:25 115<10.381 =1 49 =1 =7 =1 106<3.5 112<1.5 =3 95 115<3.341 =6 =5 =4 12 103<-803 =5:50,6:50 115<1.73 106<6.5 =6 =5:25,6:75 =6 105<642 =4 =6 112<2.5 =4 =5
t|97 24 95 18 111<-0.5 =2 20 105<389 118<0.5 121<4.5 =0 72 =1 =8 4 =3:17,7:83 =7 94 0 =5 =6 38 112<3.5 =5 =6 =5:25,6:75 105<407 =3 =6 119<0.213 91 103<29 =1 78 =7 =1 =0 =7 105<562 =4 113<28.5 119<0.064 =3:50,4:50 =4 =4 99<0.5 =7 118<1 71 =1 121<14 =0:75,1:25 =1 =2 119<0.571 14 =5 21 =5 29 106<3 =4:71,5:29 =5 =5 =4:50,5:50
t|16 114<9.5 11 =1 =2 97 112<1.5 26 117<0 25 91 44 121<8 =0 =1 =0:50,1:50 =0 =8 =7 =3 12 106<2.5 121<4.5 =4 =4:50,5:50 102<262 38 =6 105<850 =6 =5:50,6:50 =5:17,6:83 113<75.5 105<644 =4 =6 112<3 =4 =6 112<2.5 =4 =5 99<0.5 =7 119<0.109 36 =1 =1:20,7:80 116<0.5 81 =0 =7 84 =2 =1
t|97 16 95 18 96 19 106<2.5 121<4.5 =0 25 =1:25,5:75 =8 41 =6 113<25.5 =6 112<3.5 =5 =6 114<9.5 =2 =7 =3 =1 =4 99<0.512 =7 121<5 117<0.5 91 119<0.121 =7 78 =1:25,7:75 =7 =0 118<1 =1 =2 70 =1 18 =1 =7 115<2.69 =5 119<0.511 22 2 =5 105<647 121<3.5 106<3 =4:60,5:40 =5 112<2.5 =4 =5 =5 =5 =4:50,5:50
t|97 12 114<9.5 118<1 =1 =2 99<0.512 26 =7 35 119<0.026 =5 115<1.73 103<-35 =6 31 =6 106<6.5 =6 =5:50,6:50 =6 =4 6 80 117<0 119<0.074 =1 =0 118<1 =1 =2 =8 36 57 =0:60,1:40 113<5.5 =1 121<6.5 =1:50,7:50 =1 119<0.067 121<8.5 =7 =1:33,7:67 =7 112<1.5 =3 105<769 =4 =6 106<2.5 53 112<2.5 =4 =5 =5 =5
t|26 99<0.512 =7 18 111<0.5 111<-0.5 =2 121<1.5 =2 =1:25,2:75 119<0.058 =1 121<4.5 24 =0 =0:50,7:50 =8 118<-0.5 36 6 =0:33,1:67 100<0.5 =1 119<0.075 =1 =1:50,7:50 =7 =1 95 105<274 =3 3 94 52 97 =5:75,6:25 42 =5 51 =5 =4:25,5:75 30 93 =5 =5:50,6:50 12 22 113<60 =5 119<0.292 115<2.602 =5 112<2.5 =4 =5 =4:67,5:33 =5 =5 =6 112<3.5 =5 =6 105<562 =4 21 119<0.054 =3:67,4:33 =4 =4
t|24 95 97 10 20 111<-0.5 =2 26 55 99<0.512 =7 78 89 57 =8 =7 =0 =1 6 113<28 =0 115<8.062 =0:50,7:50 =0 =0:50,7:50 106<2.5 =3:33,5:67 103<-803 =5:50,6:50 102<306 =6 =5:50,6:50 105<405 =3 =6 =1 22 21 =5 40 103<-597 42 =5 =4:50,5:50 =5 14 =5 112<2.5 =4 =5 =5 =4 78 114<9.5 =2 119<0.108 =7 87 99<0.5 =7 35 =1:50,2:50 115<11.689 =2 =1:20,2:80 =2 =1
t|24 112<2.5 112<1.5 118<1 18 119<0.107 119<0.051 =1 =1:40,8:60 45 =0 71 =8 =0 103<29 =1 121<5.5 =7 70 =1 =7 99<0.512 117<0.5 =3 =7 =2 =4 106<6.5 97 112<3.5 =5 =6 =5 112<3.5 =5 =6 78 92 99<0.512 =7 118<1 =0:10,1:60,7:30 =2 =2 =1
t|16 97 105<225 112<0.5 10 114<9.5 =2 116<0.5 68 48 =0 =1 =8 =7 =1 =3 23 105<677 115<2.617 119<0.038 119<0.036 =4 =3:50,4:50 =4 =4 102<315 93 =6 38 =5:33,6:67 =6 =5:50,6:50 112<3.5 =5 =6 42 52 =5 102<8 14 =5 121<3.5 119<0.069 119<0.061 =5 =4:50,5:50 =5 106<3 119<0.043 =4:50,5:50 =4 =5 =5 102<35 =5 =4:50,5:50 99<0.5 =7 57 91 118<1 =1 =2 =0 119<0.175 78 =7 =1 =7
t|24 95 106<1.5 18 114<9.5 =2 26 118<0.5 27 121<5.5 =0 =1 =8 =7 40 113<24 106<0.5 =3 60 =3 =3:50,5:50 =3 105<282 =3 =5 119<0.022 37 =7 =1 119<0.213 5 116<0.5 121<6.5 =1:50,7:50 =1 =1 83 =1 =0 =7 106<6.5 94 93 14 28 =5 103<138 =5 =3:25,5:75 60 59 =5 103<-632 102<122.5 119<0.051 106<4.5 =4:67,5:33 =5 =5 =5 =5 52 =5 103<-102 =5 121<3.5 106<3 =4:40,5:60 =5 =4 =5:40,6:60 =6 97 115<1.73 53 119<0.092 =5:80,6:20 =6 =6 =6 =5 115<2.617 102<560 =4 0 =3:67,4:33 =4 =4 78 99<0.512 =7 114<9.5 =2 113<96.5 119<0.118 =2:80,7:20 =1 =2 =1
t|82 102<-2 114<9.5 =2 99<0.5 117<0.5 =4:50,7:50 =7 119<0.069 =1 16 =0 19 =0:80,2:20 =0 8 111<0.5 4 111<-0.5 119<0.137 =2 113<93 =2 =1:50,2:50 84 105<29 121<1.5 =2:33,7:67 =7 =7 22 118<1 =1 =2:23,3:15,4:15,7:46 =5 42 114<9.5 =2 =7 111<-0.5 =2 =7 121<4.5 36 =0 =7 80 36 =1 =1:50,7:50 =8 =1 97 95 18 117<0.5 105<407 112<0.5 =7 =3 94 112<3.5 =5 =6 121<1.5 113<52.5 106<8.5 =6 54 =6 =5:17,6:83 =6 =6 114<9.5 =2 =7 =1 =4 60 58 =5 102<35 =5 =4:50,5:50 113<66.5 =5 106<2.5 21 =5 30 =4:50,5:50 =4 =5
t|24 112<2.5 112<1.5 118<1 7 19 100<0.5 =1 49 113<13 =1 121<8.5 =1:67,7:33 =1 =7 55 =1 =0 121<4.5 =0 =8 106<-0.5 99<0.512 =7 =2 =3 =4 112<3.5 =5 =6 6 111<-0.5 =2 109<0.5 71 99<0.5 =7 121<3 =1:33,2:67 =1 =7 70 =7 =2 121<11.5 =1:33,7:67 =1
t|24 97 99<0.012 95 83 94 112<2 =3 =5:67,6:33 112<3.5 =5 =6 =7 =4 18 114<9.5 =2 121<4.5 =0 56 117<1 =1 =7 =8 119<0.213 91 115<8.233 =1 49 =1 =7 =0 =7 113<71 112<2.5 =4 =5 =5 6 99<0.5 =7 121<2.5 =2 119<0.128 =1 =1:50,2:50 81 =1:50,7:50 =1
t|24 18 114<9.5 =2 97 70 99<0.512 =7 25 46 =0 =1 =8 96 94 14 35 =4 42 =4 =4:75,7:25 61 =5:50,6:50 =5 54 =6 41 =6 =5:8,6:92 =3 119<0.524 22 112<2.5 =4 =5 =5 =4:50,5:50 105<29 121<5.5 36 =0:60,7:40 =7 78 =7 =1 =1 99<0.512 =7 116<0.5 121<7.5 =0:50,7:50 =1 118<1 =1 =2
t|97 95 24 10 11 106<-0.5 78 25 70 6 =0 =0:67,7:33 =7 =8 55 =1 =7 0 102<-160 =3 96 113<52.5 121<4.5 112<3.5 =5 =6 =5:33,6:67 =6 =3 20 =6 =3 50 =2 111<-0.5 =2 =7 =1 114<9.5 =2 114<10.5 84 102<-256 =2:67,7:33 =7 118<0.5 =1 121<2.5 =2:83,7:17 =7 6 98<0.5 =0:50,1:50 =1 83 =1 =1:40,7:60 102<562 =4 20 =4 =3:50,4:50 21 =5 1 106<2.5 30 =4:50,5:50 =4 =5 =5
t|105<374.5 114<9.5 118<1 =1 =2 112<0.5 91 7 78 111<0.5 99<0.512 =7 82 118<1 =1 =2 =2 18 =1:75,7:25 =7 121<3 =7 =1 121<4.5 =0 27 =1 =8 =0 96 83 =4 =7 =3 106<1.5 1 20 =4 97 =4 =5 102<459 =4 =3:33,4:67 21 105<869 12 53 94 =5 =6 97 =5:75,6:25 =5 97 =4 =5 115<1.73 121<2.5 119<0.087 =5:13,6:87 =6 =5:33,6:67 =6 105<550 105<509 =4 119<0.088 =4 =4:67,5:33 95 112<3.5 112<2.5 =4 =5 =6 =4
t|24 106<0.5 18 117<0.5 112<0.5 55 47 57 =0 =1 =8 =0 =3 50 121<3 =2 =2:67,7:33 58 74 113<26 =2:57,7:43 =2 =7 121<3.5 =2 =7 103<29 =1 81 =7 37 =7 =1 97 95 96 53 62 =6 15 =6 112<3.5 =5 =6 106<2.5 =5 =6 =3 =4 60 102<60 =5 67 =4:50,5:50 =5 112<2.5 =4 =5 99<0.5 =7 121<1.5 =2 79 43 =1 119<0.118 =1:75,2:25 =1 =0:17,1:17,7:67
t|112<1.5 18 111<-0.5 =2 16 114<10.5 112<0.5 =7 =3 121<4.5 =0 47 =1 =8 57 99<0.512 =7 114<10.5 121<1.5 =2 =1:50,2:50 113<24.5 =0:50,1:50 =0 98<0.5 =1 =1:80,7:20 91 103<29 =1 48 =7 =1 =0 105<541 95 =5 =4 97 28 94 112<2.5 =4 =5 31 106<8.5 =6 121<1.5 =6 =5:25,6:75 103<-854.5 =5:50,6:50 106<8 =6 =5:11,6:89 105<677 =4 =6 103<-632 102<35 =5 =4:50,5:50 121<3.5 =5 30 =5 52 =5 14 =5 =4
t|97 95 16 10 111<-0.5 =2 20 105<389 9 96 =7 =3 65 78 =0 =1 =8 93 102<306 115<1.73 31 =6 119<0.065 =5:29,6:71 =6 =6 =5:50,6:50 119<0.072 =5 =6 94 =3 =6 =1 78 99<0.512 =7 118<1 83 6 =1 113<6.5 =7 =1:50,7:50 =0 =2 113<5.5 =1 37 119<0.051 =1 =1:67,7:33 =1 20 =4 113<28.5 105<552 =4 =3:50,4:50 =4 112<2.5 =4 =5
t|16 97 112<1.5 118<1 9 =1 27 78 =0 =1 =8 104<-4.5 64 =3 =2:50,3:50 119<0.078 =7 114<9.5 =2 =7 3 112<2.5 =4 93 =6 =5:25,6:75 62 =6 112<3.5 =5 =6 21 =5 12 119<0.051 113<137.5 103<-122.5 =5 105<679 =4 =5 =5 112<2.5 =4 =5 =5 78 66 99<0.512 =7 64 44 113<11 =7 =1:75,7:25 =0 114<9.5 =2 118<1 44 =1 =0:67,1:33 =2 119<0.183 =2 =2:50,7:50 55 =1 =7
t|112<2.5 16 114<9.5 118<1 =1 =2 96 70 111<0.5 =7 121<4.5 =0 113<11 =8 =1:40,8:60 12 121<4.5 =4 =4:67,7:33 =4 =3 99<0.5 =7 111<0.5 115<12.347 =2 121<2.5 =2 =1 55 48 71 =7 =1 119<0.095 =1 =1:33,7:67 46 =0 =7 31 106<6.5 112<3.5 =5 =6 115<2.535 22 105<640 =5 106<8 =6 =5:29,6:71 61 =5 119<0.041 =5:67,6:33 =5 =6 97 103<-660 =5:71,6:29 62 =6 115<1.73 119<0.071 =6 =5:33,6:67 =6 =5
t|16 95 111<-0.5 19 =1 =2 97 12 112<3.5 118<0.5 72 78 =0 =1 =8 106<0.5 =7 =5 =6 94 =3 =6 102<433.5 112<2.5 =4 =5 106<3 121<4.5 =5 =4:60,5:40 =5 =4 99<0.512 =7 117<0 55 78 84 =1:50,7:50 =7 =1 46 24 =0 =0:50,1:50 =7 84 =2 118<1 =1 =2
t|16 106<0.5 8 106<-0.5 113<13.5 72 119<0.066 =1 =0 =8 111<-0.5 57 118<1 =1 =2 =1 19 45 =0 =0:50,8:50 =7 =3 =1 22 97 62 112<3.5 1 112<1.5 =3 103<-603 =4:67,5:33 =4 112<1.5 =3 =4 =6 23 =4 112<3.5 =5 =6 112<2.5 =4 =5 15 105<449.5 =4 95 =5 =4 =6 78 114<9.5 =2 91 70 71 =7 118<0.5 113<40 =1:20,7:80 =7 113<77.5 =7 55 =7 73 =7 121<4 =2:50,7:50 =7 64 =7 119<0.108 =7 99<0.5 =7 115<11.689 =2 =1:60,2:40 =0 48 19 =1:50,7:50 =1 =1
t|97 16 8 112<1.5 114<9.5 121<3 10 =2 =1 =1:89,2:11 12 55 19 110<0.5 =8 43 =1 =0 =7 =0 =3 112<2.5 =4 93 62 121<1.5 106<8.5 =6 59 =6 =5:25,6:75 =6 106<8.5 =6 119<0.097 =5:75,6:25 =6 22 =6 =5 =1 46 87 44 121<1.5 99<0.5 =7 =2 99<0.512 =7 111<-0.5 =2 119<0.134 116<0.5 =0:50,1:50 =1:80,2:20 =1:33,2:67 119<0.099 119<0.018 =1 =1:33,7:67 =0 =2 121<4.5 =7 36 =1 =1:50,7:50 112<2.5 =4 =5
t|24 112<2.5 12 18 111<-0.5 =2 114<10.5 105<180 =7 =4 25 119<0.081 =1 =0 =8 117<-0.5 69 =7 119<0.07 =1 =1:20,7:80 =1 105<225 =3 20 =4 105<562 =4 =3:25,4:75 22 97 112<3.5 =5 =6 =5 3 =5 =6 85 99<0.5 =7 116<0.5 =1 118<1 =1 =2 =2
t|24 97 118<1 17 47 5 103<29 =1 49 113<5.5 =1 84 55 119<0.076 =1 =1:50,7:50 =7 =1 113<11 =7 =1:57,7:43 49 48 =0 =1 =1 =8 =0 95 19 105<407 =3 94 113<25 =6 =5 112<3.5 =5 =6 114<9.5 =2 =7 115<2.617 21 60 =4 =3:25,4:75 =4 =4 112<2.5 =4 =5 103<48 86 111<-0.5 =2 66 99<0.5 =7 =1:70,2:30 99<0.5 =7 =2 =2 121<12.5 114<9.5 =2 =7 64 =1 =7
t|26 24 4 7 11 119<0.213 5 100<0.5 =1 36 =1 =7 44 113<93 =0:67,1:33 =1 =0 =7 55 =2:25,7:75 =2 68 78 =0 =1 =8 99<0.5 =7 =2 99<0.512 =7 121<7.5 111<-0.5 =2 66 119<0.127 =1:25,2:75 =1:67,2:33 =2 =1 21 97 105<227 =3 15 105<677 115<2.632 115<2.595 =4 =3:33,4:67 =4 113<46.5 =5 =6 115<1.73 112<3.5 =5 =6 =6 =5 112<2.5 40 =4 113<28.5 103<364 =4 51 =4 =3:33,4:67 =4 94 113<24.5 119<0.091 =5:50,6:50 =5:50,6:50 =5 =6
t|16 112<2.5 106<0.5 18 114<9.5 =2 70 99<0.512 =7 47 113<16.5 =0 55 =0:75,1:25 =0 =8 115<1.846 =3:67,7:33 =3 =1 112<1.5 =3 =4 22 112<3.5 =5 =6 102<-9 =5:60,6:40 105<869 =5 =6 6 114<9.5 =2 18 114<10.5 43 =7 99<0.5 =7 =1:50,2:50 105<29 115<12.757 =0:67,1:33 =0 =0 43 =0:50,1:50 =1 48 50 70 =1:20,7:80 =7 =1 =1
t|97 95 24 10 111<-0.5 =2 76 17 57 80 50 114<10.5 =0:40,3:60 =0:90,1:10 =7 =8 18 =1 48 =7 115<11.083 =1 121<6.5 =1:50,7:50 =1 46 =0 =1 105<405 35 =3 121<3.5 =3 =3:33,7:67 93 54 =6 41 103<-691.5 =5:20,6:80 =6 112<3.5 =5 =6 28 =5 =6 =1 99<0.5 =7 118<1 79 =1 =0:33,1:33,7:33 =2 102<562 =4 113<52 =3:33,4:67 =4 21 =5 103<-597 58 =4:60,5:40 =4:25,5:75 102<386.5 106<2.5 2 =5 =4:67,5:33 =5 =4:20,5:80
t|112<1.5 24 18 111<-0.5 =2 70 121<4.5 111<0.5 =7 =0 116<0.5 78 =8 =1 =7 106<-0.5 =1:50,7:50 =3 105<29 36 91 119<0.076 =1 =1:67,7:33 =0 =7 =1 111<-0.5 =2 46 44 99<0.5 =7 51 118<1 =1 =2 =2 113<26 =1 =0:25,7:75 =1 95 102<251.5 31 94 103<-714 =5:75,6:25 93 21 =5 113<66.5 115<2.64 =4:33,5:67 =5 119<0.069 113<87 106<3 121<3 =4:67,5:33 =4 =5 =5 115<2.683 =5 106<3 =4:50,5:50 =5 =5:67,6:33 =6 112<3.5 =5 =6 102<270.5 14 =6 =5:80,6:20 =5 =4
t|16 105<542 8 26 19 65 114<10 =1 37 =0 57 =0 =1 =8 99<0.512 =7 =2 20 112<1.5 =3 112<2.5 =4 =5 112<1.5 =3 112<2.5 =4 =5 =1 97 105<677 113<28.5 40 =4 =3:60,4:40 =4 106<8.5 113<34 14 =6 39 =6 =5:50,6:50 =6 31 =6 63 39 =5:57,6:43 =6 =6 112<2.5 =4 =5 114<10.5 87 86 111<-0.5 =2 113<76.5 =7 70 =7 99<0.5 =7 119<0.118 =1:17,2:83 =1 =2 =2 83 36 69 =1 115<11.283 =1 113<5.5 =1 121<8 =1:67,7:33 =1 =7 113<46.5 =0:67,7:33 =0
t|24 18 95 112<2.5 96 11 119<0.107 82 56 =1 =8 =4 27 30 =0 =4 =8 50 102<3 =2 =2:50,7:50 42 111<-0.5 =2 =7 119<0.113 =7 114<9.5 =2 =7 =3 97 121<7 31 41 =6 53 106<8.5 =6 =5:20,6:80 =6 59 54 =6 106<8 =6 119<0.071 =5:33,6:67 =6 39 =5:60,6:40 =6 =5:60,6:40 =5 103<68 =4 103<81 =3:50,4:50 =4 91 105<29 48 =7 =1 =1 =0 78 99<0.512 =7 118<1 79 =1 =0:25,1:50,7:25 =2 =1
t|97 24 18 117<0.5 105<227 118<0.5 27 78 =0 =1 =8 =3 23 106<5.5 14 31 =4 1 =4:67,6:33 =4 106<2.5 =5 =6 102<-9 =4:50,6:50 =6 31 =6 119<0.092 119<0.077 =6 =5:33,6:67 =6 114<9.5 =2 =7 117<-0.5 121<6 113<48.5 =7 =0 115<11.083 =1 119<0.022 =1:67,7:33 =1 =1 57 111<-0.5 =2 84 44 34 99<0.012 =7 =2:33,7:67 =2:50,7:50 =0:20,1:40,7:40 =1:22,2:22,7:57 83 =1 =7 113<71 106<1.5 =4:75,5:25 119<0.571 52 =5 112<2.5 =4 =5 =4:67,5:33 =5
t|97 67 99<0.512 112<0.5 =7 103<-209 105<640 =4 =6 71 =3 =7 19 10 17 118<1 78 56 18 43 =0:50,1:50 =1 71 =7 =0 =8 121<6.5 =1:33,7:67 =1 =2 113<16.5 =0 57 =0 =0:67,1:33 =1 117<0 121<3.5 =0 =1 =2 112<1.5 26 =7 =3 112<2.5 =4 119<0.033 93 =6 =5 106<8.5 =6 112<3.5 =5 =6 119<0.524 52 =5 106<2.5 112<2.5 =4 =5 =5 =4:50,5:50
t|97 112<1.5 8 24 96 17 78 4 91 25 105<29 121<2.5 =2 =7 =1 =8 =0 119<0.078 =7 114<9.5 =2 =7 55 =1 =7 =0 =3 99<0.512 =7 117<0 37 121<8 =0:50,7:50 =1 =1 118<1 =1 =2 =1 94 93 =4 39 =6 =5 =6 21 =5 112<2.5 =4 =5
t|95 112<2.5 99<0.512 106<-0.5 =7 70 =7 112<1.5 =3 =4 18 117<0 119<0.058 =1 25 115<10.732 =0 113<46.5 =0:50,7:50 =0 =8 24 =2 121<3 115<12.347 =2 117<2.5 =2 =1:33,2:67 =1 116<0.5 48 119<0.106 =7 =0:33,7:67 =1 =1 94 42 =5 22 113<17.5 =5 =5:33,6:67 =5 106<8.5 =6 30 103<-126 =6 =5:67,6:33 121<1.5 =6 =5:40,6:60 =4
t|66 99<0.512 20 =7 =3 18 4 114<10.5 111<-0.5 =2 =1:67,2:33 78 64 121<3.5 =0 25 =1:50,7:50 =8 7 113<55 =0:67,1:33 =0 =0 =1 =2 91 100<0.5 =1 84 121<6.5 =1:60,7:40 =1 =7 =0 106<1.5 103<347.5 106<0.5 20 99<0.5 =7 =2 =3 105<209 =3 112<2.5 =4 =5 40 105<225 =3 =4 96 =4 =3 97 95 112<3.5 62 53 =3:50,5:50 =5 =5 =6 =4 119<0.524 21 =5 103<-45 =5 113<66.5 =5 106<2.5 =4:83,5:17 =5 =4:33,5:67
t|109<0.5 99<0.512 96 =7 =3 83 7 118<1 16 =1 78 6 =1 =7 18 =1 119<0.17 =1 =7 =2 81 =8 37 =0 =0:91,1:9 91 118<1 =0:33,1:67 =2 =0 112<2.5 106<0.5 26 114<9.5 =2 43 =7 =2:20,7:80 =3 112<1.5 =3 =4 97 112<3.5 =5 =6 =5
t|24 112<2.5 105<225 18 111<-0.5 =2 20 114<10.5 =7 65 78 =0 =1 =8 =3 115<9.665 =1 69 119<0.043 =7 =0:50,7:50 119<0.095 =1 =1:67,7:33 =4 112<3.5 =5 =6 6 99<0.512 =7 84 117<0 =0:67,1:33 =2 119<0.14 =1:67,2:33 =1:50,2:50 =1
t|24 106<0.5 118<1 118<-0.5 121<4.5 115<10.232 =0 5 =7 =0 80 78 =7 =1 =8 =1 19 =3 43 102<-2 =2 114<9.5 =2 =7 99<0.512 =7 =2 105<542 20 97 =4 =5 105<227 =3 28 =4 105<485 0 =4 95 =5 =4 =5 94 3 112<2.5 =4 113<24 21 =5 121<1.5 =5:33,6:67 =5 =5 =4:71,5:29 106<8.5 =6 112<3.5 =5 =6 78 85 111<-0.5 =2 87 70 6 99<0.512 =7 =0:33,2:67 =1:50,7:50 99<0.5 =7 118<1 =1 =2 =2 =2 =1
t|107<0.5 114<9.5 118<1 =1 =2 99<0.512 66 24 121<4.5 75 113<27 =7 =3:50,7:50 =7 =7 =7 97 95 96 16 =6 =7 =3 =4 115<1.962 =4:67,5:33 =5 119<0.109 36 6 100<0.5 =1:50,8:50 =1 =1 =1:50,7:50 68 121<1.5 43 =7 =2 117<0 =0 =1 =8 105<509 112<1.5 96 =7 =3 106<3.5 =4 97 =4 =5 15 105<878 102<485 112<2.5 =4 112<3.5 =5 =6 119<0.039 113<60.5 =3:33,4:67 =4 =4 =6 62 =6 106<8 =6 112<3.5 =5 =6
t|97 18 95 111<-0.5 =2 24 106<-0.5 50 47 121<5 =0 19 =1 =1:50,7:50 =8 6 =7 =1 12 119<0.026 =5:75,6:25 119<0.061 41 106<3.5 =5:50,6:50 =6 112<3.5 =5 =6 103<-805 =5:33,6:67 =6 106<2.5 =3 =6 57 69 83 82 99<0.5 =7 =1:67,2:33 =7 =7 =7 =1 119<0.038 105<562 =4 =3:17,4:83 =4 119<0.213 103<29 =1 36 =1 =7 =7 112<2.5 =4 =5
t|16 95 97 49 111<-0.5 90 =2 =1 117<-0.5 47 48 =0 =1 =8 20 106<2.5 11 =3:75,5:25 =7 112<3.5 =5 =6 94 =3 =6 =1 21 =5 2 =5 121<3.5 115<2.69 =5 106<2.5 =4:40,5:60 =5 106<2.5 =4 =5 20 =4 102<555 =4 =3:20,4:80 111<0.5 87 86 117<0.5 79 =7 =0:2,7:98 99<0.512 =7 70 =2 117<1.5 =1:25,2:75 =1:60,2:40 =2 =2 55 49 78 =1:33,7:67 =1 18 =1 =7 71 =7 19 =0:50,1:50 =0
t|97 95 24 18 12 114<9.5 =2 112<3.5 55 117<0.5 46 37 76 =8 =5 =0:95,1:5 =1 =7 =0 =6 64 105<499 =3 =6 =3:57,6:43 119<0.213 103<29 =1 48 =7 =1 =7 86 99<0.512 =7 57 118<1 121<2.5 =0:50,1:50 =1 =2 119<0.04 =1 =1:67,7:33 =2 =4 52 115<1.962 103<-439.5 53 =4:67,5:33 =5 =5 121<4.5 =5 119<0.048 =5 51 =5 =4:33,5:67 29 106<2.5 60 121<3.5 =5 =4:50,5:50 =4 =5 =5
t|24 97 95 118<1 7 83 119<0.213 119<0.022 36 =1 =7 119<0.077 69 19 =7 =1 =1 =1 =7 58 =0:33,1:67 =0 65 55 =0:96,1:4 =0 =8 26 99<0.512 =7 =2 112<2 =3 41 106<8.5 =6 103<-374.5 =5:33,6:67 =6 112<3.5 =5 =6 102<562 =4 115<2.79 =3:50,4:50 =4 119<0.524 106<2.5 112<2.5 =4 =5 =5 =4:50,5:50 100<0.5 44 86 99<0.512 =7 114<9.5 =2 119<0.16 =1:54,2:46 =2 =2 108<0.5 =0:50,1:50 =1 111<0.5 =7 115<12.167 119<0.042 =1 =1:50,7:50 =1
t|112<2.5 99<0.512 112<0.5 =7 102<-355 112<1.5 =3 =4 96 70 =7 =4 =3 18 118<1 46 110<0.5 =8 119<0.109 =1 117<-0.5 =0 =1 =1 =2 91 100<0.5 =1 48 =7 =1 =0 94 112<3.5 =5 =6 115<1.73 103<-660 =5:33,6:67 112<3.5 =5 =6 =6
t|112<2.5 24 12 43 18 17 114<9.5 =2 117<0.5 110<1.5 =8 103<29 19 =4 =0 =1 =7 55 =1 =0 114<9.5 =1 100<0.5 119<0.015 =1 =0:50,1:50 48 =7 =1:99,7:1 118<1 115<5.572 =0 113<93 =0:50,1:50 =1 114<9.5 =2 13 =7 =4 103<286.5 105<225 =3 105<562 =4 103<35 =4 =3:33,4:67 96 =4 =3 99<0.512 =7 121<7.5 84 64 =2:50,7:50 =2 119<0.151 118<1 =1 =2 =2 =1 112<3.5 =5 =6
t|66 114<9.5 118<1 =1 =2 99<0.512 20 =7 =3 121<4.5 46 70 =0 121<2.5 =1:20,2:80 =1 =7 47 36 =1 =1:33,7:67 =8 1 95 103<284.5 112<3.5 97 96 26 113<123.5 =2 =2:67,7:33 =5 =3 60 22 103<-632 21 =5 2 =5 =4:75,5:25 =5 =5 121<3.5 106<2.5 112<2.5 =4 =5 =5 14 =5 =4:44,5:56 =6 105<47 =3 =3:83,5:17 =4 105<550 95 106<2 =3 =5 =4 102<523.5 112<3.5 95 =5 =4 =6 =4
t|26 24 18 116<0.5 27 121<5 =0 =1 =8 42 121<4.5 =2 =7 111<-0.5 =2 =7 100<0.5 5 =1 82 =0:33,1:67 =1 78 =7 119<0.048 =1 =1:75,7:25 111<-0.5 =2 44 111<0.5 84 115<8.747 =7 121<1.5 105<29 71 =2 =2:50,7:50 =7 =7 119<0.084 =7 118<1 =1 =2:75,7:25 =1 71 =1 =1:33,7:67 97 106<0.5 =3 94 21 95 =3 =4 103<-603 =4:50,6:50 105<677 =4 =6 102<306 2 106<8.5 =6 40 119<0.092 =5:60,6:40 =6 =6 =6 =5:33,6:67 119<0.571 21 =5 113<66.5 =5 106<2.5 60 =4:33,5:67 =4:67,5:33 =5 =4:50,5:50
t|26 99<0.5 =7 118<1 9 44 119<0.213 83 113<9 113<6.5 70 =1 =7 =1:20,7:80 =1 =0:50,7:50 =7 91 =1 =0 121<4.5 =0 121<9.5 =8 =1:25,8:75 =2 105<541 103<286.5 105<225 =3 97 =4 =5 105<225 =3 =4 105<869 112<2.5 =4 115<2.563 23 =5 105<671 =5 =5:67,6:33 12 61 113<28.5 14 =6 97 =5:50,6:50 =5 97 =6 =5 39 =5 =5:50,6:50 121<7.5 =5 =5:50,6:50 54 =6 115<1.73 59 106<6.5 =6 112<3.5 =5 =6 =6 =6
t|26 114<9.5 18 =2 =1 99<0.512 =7 121<4.5 70 114<10.5 =0:67,2:33 36 =0 =7 111<0.5 121<1.5 =2 =1 =7 110<1.5 =8 36 =1 =7 97 105<225 =3 95 119<0.026 =5:33,6:67 54 62 =6 119<0.057 =5:11,6:89 =6 106<8.5 =6 112<3.5 =5 =6 =4 21 =5 2 =5 106<2.5 40 =4:67,5:33 =4 =5
t|16 112<2.5 95 10 114<9.5 =2 106<-0.5 118<0.5 17 =8 78 =0 =1 =7 14 =3 =4 =1 119<0.038 105<562 =4 =3:33,4:67 =4 94 105<714 =5 113<25 =5:33,6:67 =5 59 =6 21 3 =6 106<8 =6 =5:20,6:80 =6 6 86 114<9.5 =2 114<10.5 99<0.512 =7 118<1 =1 =2 =0:81,1:19 =2 36 78 =1:67,7:33 =1 =7
t|24 95 99<0.012 97 71 112<2 =3 112<3.5 =5 =6 =7 112<2.5 =4 =5 4 17 5 45 119<0.213 115<8.233 =1 70 119<0.076 =1 =0:67,1:33 =7 =7 =8 117<-0.5 71 =1 =0 105<29 50 =2 =7 =1 121<7 =0 =1 113<15.5 33 =2 =2:50,7:50 =2 105<562 =4 119<0.039 =3:50,4:50 =4 99<0.512 =7 111<-0.5 =2 83 119<0.109 =1 118<1 =1 =2 =0:25,7:75
t|24 112<2.5 95 118<1 18 27 55 78 =0 =1 =0 =8 119<0.213 44 6 =1 69 =7 =1 119<0.015 =1 =0:80,1:20 =7 114<9.5 =2 12 50 =4 =7 =3 105<562 =4 119<0.039 =3:50,4:50 =4 3 94 112<3.5 =5 =6 =6 31 =6 112<3.5 =5 =6 109<0.5 99<0.5 =7 118<1 102<-29 =0:17,1:83 =1 =2 111<-0.5 =2 66 =7 =2:50,7:50
t|97 26 99<0.512 =7 118<1 116<0.5 78 68 49 113<6.5 =0:60,7:40 24 =0 =0:50,1:50 =7 =8 =1 =1 =2 105<227 =3 112<2.5 =4 22 112<3.5 =5 =6 53 =5:20,6:80 15 =5 =6 22 106<2.5 12 103<126 =4 =5 =5 =5 =5
t|66 114<9.5 18 =2 =1 0 17 6 114<10.5 96 84 70 =7 113<110 =7 121<3.5 105<29 =2:20,7:80 =7 =7 118<0.5 =1 117<1.5 =7 =2:30,7:70 =3 16 =8 69 =0 =1 121<5.5 =7 49 =1 =1:50,7:50 102<-29 =0 121<7 =0 =1 =3 97 94 112<1.5 117<0.5 =3 115<9.802 =2 111<-0.5 =2 =2:80,7:20 93 =4 =5:80,6:20 31 =6 113<25.5 =6 106<7 =6 103<-374.5 =6 =5:50,6:50 106<2.5 119<0.151 21 =5 14 =5 107<0.5 =4:50,5:50 =4 60 =5 121<2.5 =5 =4 =5
t|16 97 10 111<-0.5 =2 112<1.5 70 50 65 115<3.789 =0 55 =0:33,1:67 =0 =8 =7 =3 105<677 =4 94 =5 102<306 15 =6 54 =6 112<3.5 =5 =6 =5:50,6:50 =1 119<0.571 106<2.5 60 21 =5 =4:33,5:67 40 =5 =4:75,5:25 =5 =4:75,5:25 78 24 49 =0 =7 114<9.5 =2 99<0.512 =7 119<0.16 119<0.118 79 =1:17,2:83 =1:33,7:67 55 =1:80,2:20 =1 =2 36 =1 =7
t|24 97 10 117<0.5 103<349 105<225 119<0.107 112<0.5 49 25 =1 =8 =1:7,7:93 =3 80 117<-0.5 18 =0 57 =0 =7 =3 =8 105<677 =4 22 112<3.5 =5 =6 94 =5 =6 105<227 82 =0 =3 =4 99<0.512 =7 =2 =1 119<0.524 12 60 112<2.5 =4 =5 112<2.5 =4 =5 =5 =4:50,5:50 6 99<0.5 =7 84 114<10.5 =2 =0:50,1:50 117<2.5 =1:33,2:67 =1:33,2:67 =1
t|16 112<2.5 95 18 111<-0.5 =2 96 7 19 =4 =7 121<4.5 =0 80 =1 =8 =3 =1 105<562 =4 61 0 121<3.5 =3:80,4:20 =4 =4 =4 54 112<3.5 =5 =6 112<3.5 =5 =6 100<0.5 91 99<0.512 =7 121<1.5 =2 117<2.5 =1 118<1 =1 =2 =0 78 64 81 =7 =1:60,7:40 =7 115<11.417 48 18 =1 =7 =1 =1
t|16 118<1 118<-0.5 80 121<7 =0 =1 =8 =1 105<542 95 111<-0.5 =2 106<-0.5 =7 96 =5 =3 =4 15 97 115<3.176 112<3 113<28.5 106<1.5 =3:83,4:17 =4 =4 =6 106<2.5 119<0.033 =5 =4 115<3.27 =6 =4 121<6.5 121<3.5 112<2.5 =4 =5 102<421.5 22 2 =5 14 =5 21 =5 =4:50,5:50 =5 =4:40,5:60 21 =5 =4:40,5:60 106<8.5 =6 112<3.5 =5 =6 46 66 44 111<-0.5 =2 99<0.5 =7 121<2.5 83 =2 =0:20,2:80 =1 5 =1 105<29 =0 =0:83,7:17 115<10.345 =2:75,7:25 =2 36 119<0.095 =1 =1:50,7:50 113<6.5 18 =1:67,7:33 =7 =7
t|97 16 10 19 112<1.5 116<0.5 104<-5.5 =8 119<0.066 =1 =0 =3 3 112<2.5 =4 112<3.5 =5 =6 15 =4:33,6:67 112<3.5 =5 =6 58 99<0.512 =7 =2 111<-0.5 =2 =7 =1 114<10.5 102<-61 51 =2 =2:75,7:25 99<0.512 =7 118<1 117<1.5 =0:33,1:67 =1 =2 48 46 =0 50 18 =1 =7 =1 =1 106<2.5 112<2.5 =4 =5 =5
t|16 95 97 43 111<-0.5 105<29 =2 =1 12 109<0.5 121<4.5 114<10.5 =7 =0 56 9 =7 =1 =8 112<3.5 =5 =6 105<499 =3 =6 111<-0.5 19 =1 =2 117<-0.5 =0 12 =7 121<6.5 =3 =3:33,6:67 112<2.5 =4 =5 102<562 =4 115<2.491 =4 21 =3:50,4:50 =4 114<10.5 111<-0.5 =2 70 119<0.11 =7 99<0.5 =7 =0:67,2:33 76 117<1.5 =1:60,2:20,7:20 108<0.5 =1:33,7:67 =7 102<-346 =2:50,7:50 113<110 =7 =2:11,7:89 121<5.5 6 =0 71 =7 =0:67,7:33 121<8.5 119<0.038 =1:60,7:40 =1 =1
t|109<0.5 99<0.512 112<0.5 =7 101<-0.5 =3 =7 55 7 11 105<29 37 49 =1:83,2:17 18 =1 =7 24 119<0.095 =1 =1:67,7:33 =1 =1 =2 25 113<10.5 =0 115<3.568 =0 =0:75,1:25 =8 118<1 116<0.5 46 6 =0 =0:50,1:50 =7 =1 =2 95 102<-284.5 106<-0.5 =2 =3 97 106<2.5 96 121<3.5 =2 93 =7 =5 =3 112<3.5 =5 =6 21 =5 58 39 105<647 113<80.5 121<1.5 =5 113<55.5 =5 =4:83,5:17 =5 =5 =5 =4:50,5:50 =4
t|16 112<2.5 95 18 111<-0.5 =2 96 17 104<-4.5 112<1 =8 =4 =7 =0 =3 =1 =4 112<3.5 =5 =6 114<10.5 99<0.5 =7 84 =2 =1:20,2:80 121<5.5 100<0.5 =0 36 =1:20,7:80 =7 36 =1 =1:25,7:75
t|70 99<0.512 =7 118<1 17 9 57 58 113<70 =0:50,1:50 =0 =0 121<1.5 =7 =1 =8 119<0.066 =1 =0 =2 118<0.5 114<10.5 =1 35 =7 =1 96 105<530 105<209 114<9.5 =2 66 82 99<0.5 =7 =2 49 121<3.5 =2:8,7:92 =7 =7 =2:78,7:22 0 105<485 =4 119<0.088 =4 115<2.577 =5 =4:67,5:33 112<2.5 =4 =5 3 97 12 119<0.027 =5 =6 95 =6 106<1.5 113<60.5 =3:40,4:60 =4 =4 21 =5 112<2.5 =4 =5 60 106<8 =6 40 54 =5:12,6:88 103<-248.5 =5:25,6:75 =5:50,6:50 =6 =4:17,5:33,6:50 =3
t|106<-0.5 114<9.5 118<1 =1 =2 16 121<4.5 111<0.5 =7 =0 80 111<0.5 =7 =1 =8 46 24 91 =1 =0 99<0.512 =7 117<0.5 78 =0:33,1:67 =1 118<1 =1 =2 121<5.5 =7 36 =1 =1:33,7:67 96 106<1.5 120<0.5 95 =5 119<0.038 115<2.617 115<2.597 =4 =3:50,4:50 =4 =4 =7 112<2.5 =4 97 112<3.5 =5 =6 =5 =3
t|106<0.5 24 18 114<9.5 =2 106<-0.5 11 110<0.5 =8 78 =0 =1 =7 =3 103<29 83 =1 =0:50,1:50 121<5.5 =7 =1 109<0.5 111<-0.5 =2 37 46 111<0.5 117<-0.5 =7 70 =7 76 108<0.5 121<2.5 =1:50,2:25,7:25 =7 =7 =7 =0:67,1:33 50 =1:67,7:33 =1 77 111<0.5 =7 =1 =7 71 119<0.6 =2 =7 =7 12 112<3.5 95 21 =5 107<0.5 =4:50,5:50 112<2.5 =4 =5 =4 =6 103<42 97 95 96 =6 =3 =4 =5 102<-518.5 =3 95 96 =5 =3 =4
t|112<2.5 16 95 49 20 117<0.5 7 90 106<1.5 =3:50,4:50 =4 =1 72 113<16.5 =0 103<29 =0 =0:67,1:33 =8 111<-0.5 =2 =7 =3 =1 =4 78 114<9.5 =2 51 111<0.5 73 117<3.5 99<0.5 =7 119<0.14 =1:33,2:67 =2 102<29 =1:29,7:71 =7 113<77.5 =7 119<0.094 =7 =2:67,7:33 91 =7 =0 =2:50,7:50 36 =1 =1:33,7:67 112<3.5 =5 =6
t|112<2.5 112<1.5 18 16 19 99<0.5 =3 104<-5.5 =8 102<-29 =0 57 =0 =0:50,1:50 99<0.512 =7 =2 114<9.5 =2 111<0.5 99<0.512 =7 76 =1:25,2:75 =2 55 =1 5 =0:60,7:40 =0 117<-0.5 37 36 =0 =7 44 115<11.083 =1 121<6.5 =1:50,7:50 =1 =1 =1 =4 105<869 112<3.5 =5 =6 115<1.73 52 106<7 =6 112<3.5 =5 =6 =5:75,6:25 =6
t|24 95 118<1 7 35 119<0.16 113<9 48 =7 =1 =1 =1:33,7:67 83 =1 =0 47 55 113<10.5 =0 115<3.568 =0 =0:33,1:67 =0 =8 105<272 114<9.5 =2 70 =7 =3 3 94 60 106<1.5 30 =4:50,5:50 =5 103<-632 67 =5 52 =5 30 =5 =4:33,5:67 =5 112<2.5 =4 97 =6 =5 =6 62 106<8 102<-9 =5:50,6:50 =6 =5:60,6:40 =6 115<2.617 102<562 =4 =3:50,4:50 =4 78 88 87 86 84 114<9.5 =2 44 46 =7 =1:33,7:67 =1:50,7:50 121<5 =1:67,2:8,7:25 =7 =2 =2 =2 =1
t|16 95 112<2.5 19 10 26 27 48 =0 =1 =8 96 =4 =3 =1 102<-2 =2 111<-0.5 =2 =7 97 112<3.5 =5 =6 =5 21 103<60 =4 60 =4 105<424.5 =4 =3:50,4:50 =4 114<10.5 87 92 34 99<0.512 =7 79 83 =1:33,2:67 =2 =0:60,2:40 =2:62,7:38 =2 =2 48 121<2.5 81 =0 =7 36 =1 115<9.75 =1:50,7:50 =7 78 =1:50,7:50 =1
t|24 99<0.512 112<2.5 112<1.5 26 =7 =3 =4 97 93 3 =6 112<3.5 =5 =6 39 =6 =5 =5 4 9 35 105<29 37 78 113<11 =7 =2:50,7:50 =1:33,7:67 121<6.5 =1:67,7:33 =1 =1 84 116<0.5 =0 18 =2 =1 =1 68 55 89 =1 =0 =0 =8 =2 99<0.512 =7 119<0.058 =1 114<9.5 =2 118<1 70 =0:50,7:50 =1 =2
t|24 95 26 115<2.422 119<0.071 =7 111<-0.5 =2 =7 9 118<1 44 119<0.022 =7 6 =1 49 37 =1 121<6.5 =1:33,7:67 =1 =1:33,7:67 55 =1 =0 50 =2 64 =7 113<66.5 =2:50,7:50 =7 27 37 =0 =0:86,1:14 =8 112<1.5 =3 112<3.5 21 =5 106<2.5 1 121<2.5 =4:71,5:29 =4 =5 =5 =6 40 =4 113<28.5 119<0.038 =3:10,4:90 =4 =4 111<-0.5 =2 99<0.512 =7 117<0 121<7.5 =0:50,7:50 =1 121<1.5 =2 =1:50,2:50
t|97 24 18 12 114<9.5 =2 116<0.5 72 50 102<-29 =0 78 =0 =1 =1 =8 19 35 112<3.5 =5 =6 =4 =7 112<1.5 =3 112<3 =4 =6 103<29 105<29 119<0.021 =1 =0:50,1:50 =1 48 =7 115<11.417 115<11.083 =1 113<10.5 121<10.5 =1:50,7:50 =1 =1 =1 111<-0.5 =2 99<0.5 =7 111<0.5 113<96.5 119<0.151 =1:67,2:33 =2 =2 =1 106<2.5 52 21 =5 =4:50,5:50 60 103<-267.5 =4:50,5:50 =5 115<2.934 121<2.5 =4:75,5:25 =4 =5 =5
t|24 95 112<2.5 11 99<0.5 105<364 =3 =4 17 91 25 100<0.5 =1 37 36 =1 121<4.5 =7 =1:25,7:75 =1 =8 =0 48 =0 =1 114<9.5 =2 =7 97 106<2.5 =5 112<3.5 =5 =6 =5 105<562 =4 103<35 =4 =3:40,4:60 111<-0.5 =2 57 34 114<10.5 70 119<0.124 =7 119<0.128 113<77.5 =7 =2:80,7:20 =7 84 113<110 =7 64 =7 =2:20,7:80 118<0.5 =1 64 =7 119<0.106 =7 =2:50,7:50 =0:50,1:50 =2:60,7:40 55 =1 =7
t|24 112<2.5 106<0.5 8 111<-0.5 57 113<74 =2 83 =1:33,2:67 =2 =1 70 48 50 68 36 =0 =7 =8 117<0 =1 =7 121<6.5 =1:75,7:25 =1 96 19 =7 =1:33,7:67 =3 =1 103<455 66 =3 112<1.5 =3 =4 =3 105<869 97 22 =6 =5 =5 102<306 106<8.5 =6 119<0.065 =5:25,6:75 =6 =5:40,6:60 57 111<-0.5 =2 84 102<-256 =2:67,7:33 44 105<29 73 =7 121<4 =2:33,7:67 =7 =7 =0:25,1:25,7:50 99<0.5 =7 118<1 =1 =2 71 =1 =1:25,7:75
t|97 24 114<9.5 11 =1 =2 106<0.5 96 57 50 47 9 79 =0:33,1:67 =0 =0 =8 =7 55 81 78 =7 =1 121<6.5 =1:33,7:67 =1 102<-29 =0 =0:50,7:50 =3 94 32 95 96 106<2.5 =5 =6 =3 =4 =3 119<0.061 106<8.5 =6 =5:33,6:67 =6 85 114<9.5 =2 111<0.5 84 102<-256 =2:50,7:50 71 118<1.5 =7 113<97 =7 121<3.5 105<29 =2:50,7:50 =7 =7 =7 121<4.5 99<0.5 =7 =1:67,2:33 =7 5 =1 =0:67,1:33 =2 14 =5 112<2.5 =4 =5
t|105<374.5 16 11 111<-0.5 =1 20 109<0.5 65 115<3.464 =0 64 83 =0:50,1:50 =0 =0 =8 119<0.054 96 =4 =3 =4 95 =3 =4 111<-0.5 =2 =7 78 91 87 99<0.512 =7 117<0.5 =1:22,7:78 118<1 =1 =2 =2 =0 115<11.283 =1 119<0.151 =1 =7 1 22 112<2.5 =4 94 60 =5 105<690 =5 =5:75,6:25 3 =6 53 112<3.5 =5 =6 =6 95 97 =6 =5 =4 97 95 105<812 59 =6 =5:50,6:50 =6 21 105<554 =4 60 =4 =3:50,4:50 =4 =5
t|24 97 118<1 10 104<-5.5 78 45 91 =7 =0 =8 36 =1 =1:20,7:80 78 =0 =1 =1 95 111<-0.5 =2 106<2.5 96 93 =7 =5 =3 112<3.5 =5 =6 =4 112<2.5 =4 =5 114<9.5 =2 99<0.512 =7 113<99 121<1.5 =2 121<2.5 =0:50,1:50 =1 =2
t|16 97 8 95 19 104<-5.5 96 106<2.5 110<1.5 =8 =1:67,5:33 112<3.5 =5 =6 =3 9 =1 115<3.568 =0 102<-29 =0 =0:67,1:33 121<2.5 50 =2 58 =2 119<0.172 =2 =2:67,7:33 99<0.012 =7 115<4.668 =2:33,7:67 =7 106<1.5 20 =4 60 =4 53 113<45 =3:18,4:82 =4 =4 =4 =1 42 21 =5 112<2.5 =4 =5 115<2.058 =4:40,5:60 =5 78 99<0.5 =7 118<1 91 35 =7 =1 =0 =2 36 =1 =7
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
            if ($wfMode -eq 'OUTLINE') { if ($env:WF_MANUAL_SRC) { $js = Get-ManualOutline $tf } else { $js = ConvertTo-Json -InputObject (Get-OutlineData $tf) -Depth 6 -Compress; $js = $js.Substring(0, $js.Length - 1) + ',"view":' + (Get-PageView $tf) + '}' }; $tag = 'Outline: ' }
            elseif ($mc = Get-MemoryCall ([string]$env:WF_EDITS) $(if ($env:WF_MANUAL_OUT) { [string]$env:WF_MANUAL_OUT } else { $tf })) { $js = ConvertTo-Json -InputObject $mc -Depth 4 -Compress; $tag = 'Applied: ' }
            elseif ($env:WF_MANUAL_OUT) { $js = ConvertTo-Json -InputObject (Invoke-ManualEdits $tf ([IO.Path]::GetFullPath([string]$env:WF_MANUAL_OUT)) ([string]$env:WF_EDITS)) -Depth 6 -Compress; $tag = 'Applied: ' }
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
            try { Invoke-ModelStep $f $out } catch { Write-Host ('  CHECK: the trained model could not run: ' + $_.Exception.Message) -ForegroundColor Yellow }
            try { Invoke-PositionStep $f $out } catch { Write-Host ('  CHECK: the levels by position could not run: ' + $_.Exception.Message) -ForegroundColor Yellow }
            try { Invoke-LearnedRules $out } catch { Write-Host ('  CHECK: learned corrections could not run: ' + $_.Exception.Message) -ForegroundColor Yellow }
            Restore-Bullets $f $out
            Set-SureNumbers $out
            Invoke-LookCheck $f $out
            Set-SureNumbers $out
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
