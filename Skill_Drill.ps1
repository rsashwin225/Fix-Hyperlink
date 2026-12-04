# Skill Drill Tool - copies the Heading 1 text into the document Title (File > Info > Title). If the file has no Heading 1 yet, the Skill Drill title line is made one first.
# Saves a copy with the same file name in a "Remediated" folder next to the original. Nothing else in the file is changed.
# SKILL DRILL TOOL SCRIPT
param([string[]]$Paths)   # standalone use: file(s) or folder(s) to fix (drag them onto 'Run Skill Drill.cmd'); the S4C Tools hub uses the SD_FILES variable instead
$SD_VERSION = '1.4'   # shown at the start of the window; the updater compares this number with GitHub
# ---- work log: notes each saved file (name, slides or pages) for the daily report in S4C Tools ----
# Only reads the saved file; never changes it and never stops the tool if something goes wrong.
function Add-WorkLog([string]$tool, [string]$inPath, [string]$outPath) {
    try {
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $count = ''; $unit = ''
        $ext = [IO.Path]::GetExtension($outPath).ToLowerInvariant()
        $z = [IO.Compression.ZipFile]::OpenRead($outPath)
        try {
            if ($ext -eq '.docx') {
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

$W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
$DC_NS = 'http://purl.org/dc/elements/1.1/'
# the order Word expects the children of a paragraph's properties in
$PPR_ORDER = @('pStyle','keepNext','keepLines','pageBreakBefore','framePr','widowControl','numPr','suppressLineNumbers','pBdr','shd','tabs','suppressAutoHyphens','kinsoku','wordWrap','overflowPunct','topLinePunct','autoSpaceDE','autoSpaceDN','bidi','adjustRightInd','snapToGrid','spacing','ind','contextualSpacing','mirrorIndents','suppressOverlap','jc','textDirection','textAlignment','textboxTightWrap','outlineLvl','divId','cnfStyle','rPr','sectPr','pPrChange')
# the built-in Heading 1 styles, added only when the file does not have them yet
$H1_STYLE = '<w:style xmlns:w="' + $W_NS + '" w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:link w:val="Heading1Char"/><w:uiPriority w:val="9"/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:pageBreakBefore/><w:spacing w:before="240" w:line="480" w:lineRule="auto"/><w:jc w:val="center"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:rFonts w:asciiTheme="majorHAnsi" w:eastAsiaTheme="majorEastAsia" w:hAnsiTheme="majorHAnsi" w:cstheme="majorBidi"/><w:b/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr></w:style>'
$H1_CHAR = '<w:style xmlns:w="' + $W_NS + '" w:type="character" w:customStyle="1" w:styleId="Heading1Char"><w:name w:val="Heading 1 Char"/><w:basedOn w:val="DefaultParagraphFont"/><w:link w:val="Heading1"/><w:uiPriority w:val="9"/><w:rPr><w:rFonts w:asciiTheme="majorHAnsi" w:eastAsiaTheme="majorEastAsia" w:hAnsiTheme="majorHAnsi" w:cstheme="majorBidi"/><w:b/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr></w:style>'

function Fix-SkillDrill {
param([string]$Path,[string]$OutPath)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem

$src = (Resolve-Path -LiteralPath $Path).Path
if (-not $OutPath) {
    # same file name as the original, in a "Remediated" folder next to it (the original is never touched)
    if ($env:S4C_OUTMODE -eq 'name') {
        # setting "Add Remediated to the name": next to the original, e.g. CH01 Remediated.docx
        $OutPath = Join-Path (Split-Path -Parent $src) ([IO.Path]::GetFileNameWithoutExtension($src) + ' Remediated.docx')
    } else {
        $outDir = Join-Path (Split-Path -Parent $src) 'Remediated'
        if (-not (Test-Path -LiteralPath $outDir)) { [void](New-Item -ItemType Directory -Path $outDir -Force) }
        $OutPath = Join-Path $outDir ([IO.Path]::GetFileName($src))
    }
}
if ($OutPath -eq $src) { throw 'OutPath must differ from Path so the original is kept.' }
Copy-Item -LiteralPath $src -Destination $OutPath -Force
Set-ItemProperty -LiteralPath $OutPath -Name IsReadOnly -Value $false

try { $zip = [IO.Compression.ZipFile]::Open($OutPath, 'Update') } catch { Remove-Item -LiteralPath $OutPath -Force -ErrorAction SilentlyContinue; throw }
$report = New-Object System.Collections.Generic.List[string]

function Read-Part($name) {
    $e = $zip.GetEntry($name)
    if (-not $e) { return $null }
    $sr = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8)
    $x = New-Object Xml.XmlDocument
    $x.PreserveWhitespace = $true
    $x.LoadXml($sr.ReadToEnd())
    $sr.Close()
    return $x
}
function Write-Part($name, $xml) {
    $e = $zip.GetEntry($name)
    if ($e) { $e.Delete() }
    $ne = $zip.CreateEntry($name)
    $sw = New-Object IO.StreamWriter($ne.Open(), (New-Object Text.UTF8Encoding($false)))
    $xml.Save($sw)
    $sw.Close()
}

try {
    $doc = Read-Part 'word/document.xml'
    if (-not $doc) { throw 'This is not a Word document (word/document.xml is missing).' }
    $m = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
    $m.AddNamespace('w', $W_NS)

    # the first paragraph styled Heading 1 (style id Heading1, or any style whose name is "heading 1")
    $ids = @('Heading1')
    $st = Read-Part 'word/styles.xml'
    if ($st) {
        $sm = New-Object System.Xml.XmlNamespaceManager($st.NameTable); $sm.AddNamespace('w', $W_NS)
        foreach ($s in $st.SelectNodes("/w:styles/w:style[translate(w:name/@w:val,'HEADING ','heading ')='heading 1']", $sm)) { $ids += $s.GetAttribute('styleId', $W_NS) }
    }
    $h = $null
    foreach ($p in $doc.SelectNodes('/w:document/w:body//w:p', $m)) {
        $sn = $p.SelectSingleNode('w:pPr/w:pStyle', $m)
        if ($sn -and ($ids -contains $sn.GetAttribute('val', $W_NS))) {
            $t = (-join @($p.SelectNodes('.//w:t', $m) | ForEach-Object { $_.InnerText })) -replace '\s+', ' '
            $t = $t.Trim()
            if ($t) { $h = $t; break }
        }
    }
    if (-not $h) {
        # no Heading 1 yet: the "Skill Drill 2-1" title line becomes one (same look as before), then its text is used as the Title
        $titleRx = '^\s*Skill\s+Drill\s+\d+\s*[-' + [char]0x2013 + [char]0x2014 + ']\s*\d+\s*$'
        $title = $null
        foreach ($p in $doc.SelectNodes('/w:document/w:body/w:p', $m)) {
            $t = (-join @($p.SelectNodes('.//w:t', $m) | ForEach-Object { $_.InnerText })) -replace '\s+', ' '
            if ($t.Trim() -match $titleRx) { $title = $p; $h = $t.Trim(); break }
        }
        if (-not $title) { throw 'No Heading 1 and no "Skill Drill" title line (for example Skill Drill 2-1) was found, so nothing was changed.' }
        if (-not $st) { throw 'word/styles.xml is missing.' }
        $sm = New-Object System.Xml.XmlNamespaceManager($st.NameTable); $sm.AddNamespace('w', $W_NS)
        $h1 = $st.SelectSingleNode("/w:styles/w:style[@w:styleId='Heading1']", $sm)
        if (-not $h1) {
            foreach ($frag in @($H1_STYLE, $H1_CHAR)) {
                $tmp = New-Object Xml.XmlDocument; $tmp.LoadXml($frag)
                $null = $st.DocumentElement.AppendChild($st.ImportNode($tmp.DocumentElement, $true))
            }
            Write-Part 'word/styles.xml' $st
            $h1Bold = $true
            $report.Add('Heading 1 style added to the file')
        } else { $h1Bold = [bool]$h1.SelectSingleNode('w:rPr/w:b', $sm) }
        $ppr = $title.SelectSingleNode('w:pPr', $m)
        if (-not $ppr) { $ppr = $doc.CreateElement('w', 'pPr', $W_NS); $null = $title.PrependChild($ppr) }
        foreach ($n in @('pStyle','pageBreakBefore','spacing','jc','ind','rPr')) { foreach ($x in @($ppr.SelectNodes("w:$n", $m))) { $null = $ppr.RemoveChild($x) } }
        $mk = { param($name, $attrs) $e = $doc.CreateElement('w', $name, $W_NS); foreach ($k in $attrs.Keys) { $a = $doc.CreateAttribute('w', $k, $W_NS); $a.Value = [string]$attrs[$k]; $null = $e.Attributes.Append($a) }; return $e }
        $null = $ppr.AppendChild((& $mk 'pStyle' ([ordered]@{ val = 'Heading1' })))
        $null = $ppr.AppendChild((& $mk 'pageBreakBefore' ([ordered]@{ val = '0' })))
        $null = $ppr.AppendChild((& $mk 'spacing' ([ordered]@{ before = '360'; after = '80'; line = '360'; lineRule = 'auto' })))
        $null = $ppr.AppendChild((& $mk 'jc' ([ordered]@{ val = 'left' })))
        $kids = @($ppr.ChildNodes | Where-Object { $_.NodeType -eq 'Element' })
        foreach ($k in $kids) { $null = $ppr.RemoveChild($k) }
        foreach ($k in ($kids | Sort-Object { $i = [array]::IndexOf($PPR_ORDER, $_.LocalName); if ($i -lt 0) { 99 } else { $i } })) { $null = $ppr.AppendChild($k) }
        if ($h1Bold) { foreach ($x in @($title.SelectNodes('w:r/w:rPr/w:b | w:r/w:rPr/w:bCs', $m))) { $null = $x.ParentNode.RemoveChild($x) } }
        Write-Part 'word/document.xml' $doc
        $report.Add("Heading 1 given to: $h")
    }

    $core = Read-Part 'docProps/core.xml'
    if (-not $core) {
        # the file has no document properties part yet: add it
        $core = New-Object Xml.XmlDocument
        $core.LoadXml('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"></cp:coreProperties>')
        $ct = Read-Part '[Content_Types].xml'
        $ctNs = 'http://schemas.openxmlformats.org/package/2006/content-types'
        $o = $ct.CreateElement('Override', $ctNs); $o.SetAttribute('PartName', '/docProps/core.xml'); $o.SetAttribute('ContentType', 'application/vnd.openxmlformats-package.core-properties+xml')
        $null = $ct.DocumentElement.AppendChild($o); Write-Part '[Content_Types].xml' $ct
        $rl = Read-Part '_rels/.rels'
        $rNs = 'http://schemas.openxmlformats.org/package/2006/relationships'
        $r = $rl.CreateElement('Relationship', $rNs); $r.SetAttribute('Id', 'rIdCore1'); $r.SetAttribute('Type', 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties'); $r.SetAttribute('Target', 'docProps/core.xml')
        $null = $rl.DocumentElement.AppendChild($r); Write-Part '_rels/.rels' $rl
    }
    $cm = New-Object System.Xml.XmlNamespaceManager($core.NameTable)
    $cm.AddNamespace('dc', $DC_NS)
    $tn = $core.SelectSingleNode('/*/dc:title', $cm)
    if (-not $tn) {
        $tn = $core.CreateElement('dc', 'title', $DC_NS)
        $null = $core.DocumentElement.PrependChild($tn)
    }
    if ($tn.InnerText -eq $h) {
        $report.Add("Title already matches the Heading 1: $h")
    } else {
        $was = $tn.InnerText
        $tn.InnerText = $h
        Write-Part 'docProps/core.xml' $core
        $report.Add("Heading 1: $h")
        $report.Add("Title (File > Info) changed from '$was' to '$h'")
    }
}
catch {
    $zip.Dispose(); $zip = $null
    Remove-Item -LiteralPath $OutPath -Force -ErrorAction SilentlyContinue
    throw
}
finally {
    if ($zip) { $zip.Dispose() }
}

$report | ForEach-Object { Write-Host $_ }
Write-Host "Saved: $OutPath"
Add-WorkLog 'Skill Drill' $src $OutPath
}

Write-Host "Skill Drill Tool - running version $SD_VERSION" -ForegroundColor Cyan
Write-Host ''
if ($env:SD_FILES) {
    $files = @($env:SD_FILES.Split(';') | Where-Object { $_ })
} elseif ($Paths -and $Paths.Count -gt 0) {
    # files as given; a folder means every .docx inside it (sub-folders too), skipping Word's ~$ temp files and any Remediated folder
    $files = @()
    foreach ($p in $Paths) {
        if (Test-Path -LiteralPath $p -PathType Container) {
            $files += @(Get-ChildItem -LiteralPath $p -Filter '*.docx' -Recurse -File | Where-Object { $_.Name -notlike '~$*' -and $_.FullName -notmatch '[\\/]Remediated[\\/]' } | ForEach-Object { $_.FullName })
        } elseif (Test-Path -LiteralPath $p -PathType Leaf) { $files += (Resolve-Path -LiteralPath $p).Path }
    }
} else {
    Add-Type -AssemblyName System.Windows.Forms
    $owner = New-Object System.Windows.Forms.Form
    $owner.TopMost = $true
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Title = 'Select the Skill Drill Word file(s) to fix'
    $dlg.Filter = 'Word documents (*.docx)|*.docx'
    $dlg.Multiselect = $true
    if ($dlg.ShowDialog($owner) -eq 'OK') { $files = $dlg.FileNames } else { $files = @() }
}
if ($files.Count -eq 0) { Write-Host 'No file selected.' }
$saved = 0; $failed = New-Object System.Collections.Generic.List[string]
foreach ($f in $files) {
    Write-Host ''
    Write-Host ("Fixing: " + $f)
    try { Fix-SkillDrill -Path $f; $saved++ } catch { Write-Host ("FAILED: " + $_.Exception.Message) -ForegroundColor Red; $failed.Add([IO.Path]::GetFileName($f) + ' - ' + $_.Exception.Message) }
}
if ($files.Count -gt 1) {
    Write-Host ''
    Write-Host ("Done: " + $files.Count + " file(s) given, " + $saved + " saved, " + $failed.Count + " failed.") -ForegroundColor Cyan
    foreach ($x in $failed) { Write-Host ("  Not saved: " + $x) -ForegroundColor Red }
}
