# Skill Drill Tool - makes the "Skill Drill 2-1" title line a real Heading 1 (same look as before) and sets the document title to match.
# Saves a remediated copy next to the original. Text, tables and everything else are left exactly as they were.
# SKILL DRILL TOOL SCRIPT
$SD_VERSION = '1.0'   # shown at the start of the window; the updater compares this number with GitHub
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
    $OutPath = Join-Path (Split-Path -Parent $src) ([IO.Path]::GetFileNameWithoutExtension($src) + ' Remediated.docx')
}
if ($OutPath -eq $src) { throw 'OutPath must differ from Path so the original is kept.' }
Copy-Item -LiteralPath $src -Destination $OutPath -Force
Set-ItemProperty -LiteralPath $OutPath -Name IsReadOnly -Value $false

$zip = [IO.Compression.ZipFile]::Open($OutPath, 'Update')
$report = New-Object System.Collections.Generic.List[string]
$changed = $false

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

    # 1. the title line: a paragraph of its own (not in a table) that reads "Skill Drill 2-1"
    $titleRx = '^\s*Skill\s+Drill\s+\d+\s*[-' + [char]0x2013 + [char]0x2014 + ']\s*\d+\s*$'
    $title = $null
    foreach ($p in $doc.SelectNodes('/w:document/w:body/w:p', $m)) {
        $t = -join @($p.SelectNodes('.//w:t', $m) | ForEach-Object { $_.InnerText })
        if ($t -match $titleRx) { $title = $p; $titleText = ($t -replace '\s+', ' ').Trim(); break }
    }
    if (-not $title) { throw 'The "Skill Drill" title line (for example Skill Drill 2-1) was not found, so nothing was changed.' }

    $sn = $title.SelectSingleNode('w:pPr/w:pStyle', $m)
    $styleNow = if ($sn) { $sn.GetAttribute('val', $W_NS) } else { '' }
    if ($styleNow -eq 'Heading1') {
        $report.Add("Title line is already Heading 1: $titleText")
    } else {
        # 2. make sure the file has the Heading 1 style
        $st = Read-Part 'word/styles.xml'
        if (-not $st) { throw 'word/styles.xml is missing.' }
        $sm = New-Object System.Xml.XmlNamespaceManager($st.NameTable)
        $sm.AddNamespace('w', $W_NS)
        $h1 = $st.SelectSingleNode("/w:styles/w:style[@w:styleId='Heading1']", $sm)
        if (-not $h1) {
            foreach ($frag in @($H1_STYLE, $H1_CHAR)) {
                $tmp = New-Object Xml.XmlDocument
                $tmp.LoadXml($frag)
                $null = $st.DocumentElement.AppendChild($st.ImportNode($tmp.DocumentElement, $true))
            }
            Write-Part 'word/styles.xml' $st
            $h1Bold = $true
            $report.Add('Heading 1 style added to the file')
        } else {
            $h1Bold = [bool]$h1.SelectSingleNode('w:rPr/w:b', $sm)
        }

        # 3. paragraph: Heading 1, no page break before, left aligned, the spacing the original title had
        $ppr = $title.SelectSingleNode('w:pPr', $m)
        if (-not $ppr) { $ppr = $doc.CreateElement('w', 'pPr', $W_NS); $null = $title.PrependChild($ppr) }
        foreach ($n in @('pStyle','pageBreakBefore','spacing','jc','ind','rPr')) {
            foreach ($x in @($ppr.SelectNodes("w:$n", $m))) { $null = $ppr.RemoveChild($x) }
        }
        $mk = {
            param($name, $attrs)
            $e = $doc.CreateElement('w', $name, $W_NS)
            foreach ($k in $attrs.Keys) { $a = $doc.CreateAttribute('w', $k, $W_NS); $a.Value = [string]$attrs[$k]; $null = $e.Attributes.Append($a) }
            return $e
        }
        $null = $ppr.AppendChild((& $mk 'pStyle' ([ordered]@{ val = 'Heading1' })))
        $null = $ppr.AppendChild((& $mk 'pageBreakBefore' ([ordered]@{ val = '0' })))
        $null = $ppr.AppendChild((& $mk 'spacing' ([ordered]@{ before = '360'; after = '80'; line = '360'; lineRule = 'auto' })))
        $null = $ppr.AppendChild((& $mk 'jc' ([ordered]@{ val = 'left' })))
        $kids = @($ppr.ChildNodes | Where-Object { $_.NodeType -eq 'Element' })
        foreach ($k in $kids) { $null = $ppr.RemoveChild($k) }
        foreach ($k in ($kids | Sort-Object { $i = [array]::IndexOf($PPR_ORDER, $_.LocalName); if ($i -lt 0) { 99 } else { $i } })) { $null = $ppr.AppendChild($k) }
        # bold comes from the Heading 1 style now; font, colour and size stay as they were on the runs
        if ($h1Bold) {
            foreach ($x in @($title.SelectNodes('w:r/w:rPr/w:b | w:r/w:rPr/w:bCs', $m))) { $null = $x.ParentNode.RemoveChild($x) }
        }
        Write-Part 'word/document.xml' $doc
        $changed = $true
        $report.Add("Heading 1 set on: $titleText")
    }

    # 4. document title property = the heading text
    $core = Read-Part 'docProps/core.xml'
    if ($core) {
        $dcNs = 'http://purl.org/dc/elements/1.1/'
        $cm = New-Object System.Xml.XmlNamespaceManager($core.NameTable)
        $cm.AddNamespace('dc', $dcNs)
        $tn = $core.SelectSingleNode('//dc:title', $cm)
        if (-not $tn) {
            $tn = $core.CreateElement('dc', 'title', $dcNs)
            $null = $core.DocumentElement.PrependChild($tn)
        }
        if ($tn.InnerText -ne $titleText) {
            $tn.InnerText = $titleText
            Write-Part 'docProps/core.xml' $core
            $changed = $true
            $report.Add("Document title property set to: $titleText")
        } else {
            $report.Add("Document title property already: $titleText")
        }
    } else {
        $report.Add('Document title property not changed (no docProps/core.xml)')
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
foreach ($f in $files) {
    Write-Host ''
    Write-Host ("Fixing: " + $f)
    try { Fix-SkillDrill -Path $f } catch { Write-Host ("FAILED: " + $_.Exception.Message) -ForegroundColor Red }
}
