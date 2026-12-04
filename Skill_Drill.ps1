# Skill Drill Tool - the file already has its Heading 1; this copies that Heading 1 text into the document Title (File > Info > Title).
# Saves a copy with the same file name in a "Remediated" folder next to the original. Nothing else in the file is changed.
# SKILL DRILL TOOL SCRIPT
$SD_VERSION = '1.2'   # shown at the start of the window; the updater compares this number with GitHub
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

function Fix-SkillDrill {
param([string]$Path,[string]$OutPath)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem

$src = (Resolve-Path -LiteralPath $Path).Path
if (-not $OutPath) {
    # same file name as the original, in a "Remediated" folder next to it (the original is never touched)
    $outDir = Join-Path (Split-Path -Parent $src) 'Remediated'
    if (-not (Test-Path -LiteralPath $outDir)) { [void](New-Item -ItemType Directory -Path $outDir -Force) }
    $OutPath = Join-Path $outDir ([IO.Path]::GetFileName($src))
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
    if (-not $h) { throw 'No Heading 1 was found in this file, so the Title was not changed.' }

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
