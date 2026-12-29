# S4C HUB SCRIPT - the S4C Tools window. Runs a small page on this PC only (http://localhost) and opens it
# S4C-FILE-VERSION: 6.7
# in the browser. From the page you pick a tool, it checks GitHub for that one tool, then opens the tool
# in its own window exactly as before. Close this window to close S4C Tools.
$ErrorActionPreference = 'Stop'
$here = $PSScriptRoot
$exe = (Get-Process -Id $PID).Path
$script:EditAllowed = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
$script:ManualFrom = New-Object 'System.Collections.Generic.Dictionary[string,string]' ([StringComparer]::OrdinalIgnoreCase)   # "Remediate manually": the copy that is not made yet -> the original it will be made from
$script:ManualMade = New-Object 'System.Collections.Generic.Dictionary[string,string]' ([StringComparer]::OrdinalIgnoreCase)   # the copy made by a first save -> its original (for Undo)
$ci = [Globalization.CultureInfo]::InvariantCulture
# ---- keep running: a closed or locked-down console must never stop this program
function Write-Host { try { Microsoft.PowerShell.Utility\Write-Host @args } catch {} }
try { [Console]::TreatControlCAsInput = $true } catch {}

$TOOLS = [ordered]@{
    'Word_Fixer.ps1'   = @{ Name = 'Word Tool';    Rx = "WF_VERSION\s*=\s*'([^']+)'" }
    'SLID_Macro.ps1'   = @{ Name = 'SLID Tool';    Rx = "SLID_VERSION\s*=\s*'([^']+)'" }
    'IMBK_Macro.ps1'   = @{ Name = 'IMBK Tool';    Rx = "IMBK_VERSION\s*=\s*'([^']+)'" }
    'AltText_Tool.ps1' = @{ Name = 'Alt Text Tool'; Rx = "ALT_VERSION\s*=\s*'([^']+)'" }
    'Issue_Fixer.ps1'  = @{ Name = 'Issues Fix';   Rx = "IF_VERSION\s*=\s*'([^']+)'" }
    'Link_Fixer.ps1'   = @{ Name = 'Hyperlink Tool';    Rx = '(?m)^\$LF_VERSION\s*=\s*(\d+)' }
}
function Get-ToolVersion([string]$file) {
    $p = Join-Path $here $file
    if (-not (Test-Path -LiteralPath $p)) { return '' }
    $m = [regex]::Match([IO.File]::ReadAllText($p), $TOOLS[$file].Rx)
    if ($m.Success) { return $m.Groups[1].Value } else { return '' }
}
$script:titleCache = @{}
# the title of a finished file: the document title the tools set, else the title shown on slide 1 (decks) or the first Title / Heading 1 paragraph (Word). Only read for display.
function Get-DocTitle([string]$p) {
    try {
        if (-not $p -or -not (Test-Path -LiteralPath $p -PathType Leaf)) { return '' }
        $ext = [IO.Path]::GetExtension($p).ToLowerInvariant(); if ($ext -ne '.pptx' -and $ext -ne '.docx') { return '' }
        $fi = Get-Item -LiteralPath $p; $key = $p + '|' + $fi.LastWriteTimeUtc.Ticks
        if ($script:titleCache.ContainsKey($key)) { return $script:titleCache[$key] }
        Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue
        $title = ''
        $zip = [IO.Compression.ZipFile]::OpenRead($p)
        try {
            $rd = { param($n) $e = $zip.GetEntry($n); if (-not $e) { return '' }; $sr = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8); try { return $sr.ReadToEnd() } finally { $sr.Close() } }
            $core = [string](& $rd 'docProps/core.xml')
            $m = [regex]::Match($core, '<dc:title>([^<]*)</dc:title>'); if ($m.Success) { $title = $m.Groups[1].Value }
            if (-not $title.Trim()) {
                if ($ext -eq '.pptx') {
                    $s1 = [string](& $rd 'ppt/slides/slide1.xml')
                    foreach ($part in ($s1 -split '<p:sp>')) {
                        if ($part -match 'type="(ctrTitle|title)"') { $title = ([regex]::Matches($part, '<a:t>([^<]*)</a:t>') | ForEach-Object { $_.Groups[1].Value }) -join ' '; if ($title.Trim()) { break } }
                    }
                } else {
                    $d = [string](& $rd 'word/document.xml')
                    $mm = [regex]::Match($d, '<w:p[ >].*?</w:p>', 'Singleline'); $n = 0
                    while ($mm.Success -and $n -lt 400) {
                        $n++
                        if ($mm.Value -match '<w:pStyle w:val="(Title|Heading1|Heading 1)"') { $title = ([regex]::Matches($mm.Value, '<w:t[^>]*>([^<]*)</w:t>') | ForEach-Object { $_.Groups[1].Value }) -join ''; if ($title.Trim()) { break } }
                        $mm = $mm.NextMatch()
                    }
                }
            }
        } finally { $zip.Dispose() }
        $title = ([Net.WebUtility]::HtmlDecode($title) -replace '\s+', ' ').Trim(); if ($title.Length -gt 140) { $title = $title.Substring(0, 137) + '...' }
        $script:titleCache[$key] = $title
        return $title
    } catch { return '' }
}
# the integrity result written after each run (one line per checked file; the newest line wins)
function Get-IntegrityMap {
    $base = if ($env:LOCALAPPDATA) { $env:LOCALAPPDATA } else { [IO.Path]::GetTempPath() }
    $f = Join-Path (Join-Path (Join-Path $base 'S4C_Tools') 'WorkLog') 'integrity.tsv'
    $map = @{}
    if (Test-Path -LiteralPath $f) {
        foreach ($l in [IO.File]::ReadAllLines($f, [Text.Encoding]::UTF8)) {
            $c = $l.Split("`t"); if ($c.Count -lt 5) { continue }
            $n = 0; [void][int]::TryParse($c[2], [ref]$n)
            $map[$c[0].ToLowerInvariant()] = [ordered]@{ verdict = $c[1]; flagged = $n; note = $c[3]; report = $c[4] }
        }
    }
    return $map
}
function Test-LoggedPath([string]$p) {
    try { $full = [IO.Path]::GetFullPath($p) } catch { return $false }
    if (-not (Test-Path -LiteralPath $full -PathType Leaf)) { return $false }
    if ($full -notmatch '(?i)\.(docx|pptx|xlsx)$') { return $false }
    $base = if ($env:LOCALAPPDATA) { $env:LOCALAPPDATA } else { [IO.Path]::GetTempPath() }
    $dir = Join-Path (Join-Path $base 'S4C_Tools') 'WorkLog'
    $log = Join-Path $dir 'worklog.tsv'
    if (Test-Path -LiteralPath $log) {
        foreach ($l in [IO.File]::ReadAllLines($log, [Text.Encoding]::UTF8)) { $c = $l.Split("`t"); if ($c.Count -ge 6 -and ([string]::Equals($c[5], $full, 'OrdinalIgnoreCase') -or [string]::Equals($c[4], $full, 'OrdinalIgnoreCase'))) { return $true } }
    }
    foreach ($v in (Get-IntegrityMap).Values) { if ([string]::Equals([string]$v.report, $full, 'OrdinalIgnoreCase')) { return $true } }
    return $false
}
# reads an Integrity Report (made by S4C_Integrity.ps1) so the page can show it; read only
function Read-ReportSheets([string]$path) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue
    $out = New-Object System.Collections.Generic.List[object]
    $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        $rd = { param($n) $e = $zip.GetEntry($n); if (-not $e) { return '' }; $sr = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8); try { return $sr.ReadToEnd() } finally { $sr.Close() } }
        $wb = [string](& $rd 'xl/workbook.xml')
        $names = @([regex]::Matches($wb, '<sheet name="([^"]*)"') | ForEach-Object { [Net.WebUtility]::HtmlDecode($_.Groups[1].Value) })
        for ($i = 0; $i -lt $names.Count; $i++) {
            $x = [string](& $rd ('xl/worksheets/sheet' + ($i + 1) + '.xml'))
            $rows = New-Object System.Collections.Generic.List[object]
            foreach ($rm in [regex]::Matches($x, '<row r="\d+">(.*?)</row>', 'Singleline')) {
                if ($rows.Count -ge 5000) { break }
                $cells = New-Object System.Collections.Generic.List[string]
                foreach ($cm in [regex]::Matches($rm.Groups[1].Value, '<c [^>]*>(.*?)</c>', 'Singleline')) {
                    $t = [regex]::Match($cm.Groups[1].Value, '<t[^>]*>(.*)</t>', 'Singleline')
                    $cells.Add($(if ($t.Success) { [Net.WebUtility]::HtmlDecode($t.Groups[1].Value) } else { '' }))
                }
                $rows.Add($cells.ToArray())
            }
            $out.Add([ordered]@{ name = $names[$i]; rows = $rows.ToArray() })
        }
    } finally { $zip.Dispose() }
    return $out.ToArray()
}
# ---------------------------------------------------------------- team settings (hidden tools) and admin
$cfgFile = Join-Path $here 'S4C_Config.json'
# where the Skill Drill Tool saves its copy: 'folder' = Remediated folder, same name (default); 'name' = next to the original with Remediated in the name
function Get-OutMode {
    try {
        $base = if ($env:LOCALAPPDATA) { $env:LOCALAPPDATA } else { [IO.Path]::GetTempPath() }
        $pf = Join-Path (Join-Path $base 'S4C_Tools') 'prefs.json'
        if (Test-Path -LiteralPath $pf) { $o = [IO.File]::ReadAllText($pf, [Text.Encoding]::UTF8) | ConvertFrom-Json; if ([string]$o.'s4c-outmode' -eq 'name') { return 'name' } }
    } catch {}
    return 'folder'
}
# files that have a previous copy kept by the updater (one per file) and can be put back
function Get-UndoFiles {
    $out = @(); $pd = Join-Path $here '_previous'
    try { if (Test-Path -LiteralPath $pd) { foreach ($f in (Get-ChildItem -LiteralPath $pd -File)) { if ($TOOLS.Contains($f.Name) -or $f.Name -in @('S4C_Hub.html','S4C_Hub.ps1')) { $out += $f.Name } } } } catch {}
    return @($out)
}
function Get-HiddenTools {
    $h = @()
    try {
        if (Test-Path -LiteralPath $cfgFile) {
            $o = [IO.File]::ReadAllText($cfgFile, [Text.Encoding]::UTF8) | ConvertFrom-Json
            foreach ($n in @($o.hiddenTools)) { $n = [string]$n; if ($n -match '^[A-Za-z0-9_]+\.ps1$' -and $TOOLS.Contains($n)) { $h += $n } }
        }
    } catch {}
    return @($h | Select-Object -Unique)
}
# the message the admin wants every PC to show (plain text only; hidden after its "until" date)
function Get-TeamMessage {
    try {
        if (-not (Test-Path -LiteralPath $cfgFile)) { return $null }
        $o = [IO.File]::ReadAllText($cfgFile, [Text.Encoding]::UTF8) | ConvertFrom-Json
        $m = $o.message; if (-not $m) { return $null }
        $t = ([string]$m.text -replace '[\x00-\x08\x0B\x0C\x0E-\x1F]', '').Trim(); if (-not $t) { return $null }
        if ($t.Length -gt 300) { $t = $t.Substring(0, 300) }
        $u = [string]$m.until; if ($u -and $u -notmatch '^\d{4}-\d{2}-\d{2}$') { $u = '' }
        if ($u -and [string]::CompareOrdinal((Get-Date).ToString('yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture), $u) -gt 0) { return $null }
        $st = if ([string]$m.style -eq 'important') { 'important' } else { 'info' }
        $sha = [Security.Cryptography.SHA1]::Create(); $id = ([BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($st + '|' + $t))) -replace '-', '').Substring(0, 10).ToLowerInvariant()
        return [ordered]@{ text = $t; style = $st; until = $u; id = $id }
    } catch { return $null }
}
function Get-StateDir { $b = if ($env:LOCALAPPDATA) { $env:LOCALAPPDATA } else { [IO.Path]::GetTempPath() }; return (Join-Path $b 'S4C_Tools') }
# the admin tab is shown only on a PC that has this small private file (it is not part of the zip or GitHub)
function Test-Admin { return (Test-Path -LiteralPath (Join-Path (Get-StateDir) 'admin.txt') -PathType Leaf) }

# ---------------------------------------------------------------- health check: reads and tests this PC, tells what is wrong in plain words
function Get-HealthChecks {
    $list = New-Object System.Collections.Generic.List[object]
    $add = { param($st, $title, $detail, $fixLabel, $fixPath) $fx = $null; if ($fixLabel) { $fx = [ordered]@{ label = $fixLabel; path = $fixPath } }; $list.Add([ordered]@{ status = $st; title = $title; detail = $detail; fix = $fx }) }
    # 1 the Tools folder and its files
    $need = @($TOOLS.Keys) + @('S4C_Hub.html', 'S4C_RunTool.ps1', 'S4C_Update.ps1', 'S4C_SelfUpdate.ps1', 'S4C_Integrity.ps1', 'S4C_Report.ps1')
    $miss = @($need | Where-Object { -not (Test-Path -LiteralPath (Join-Path $here $_)) })
    if ($miss.Count) { & $add 'err' 'Some tool files are missing' ('Missing: ' + ($miss -join ', ') + '. Open S4C Tools from the full S4C_Tools folder, or press Check for updates to download them.') 'Show folder' $here }
    else { & $add 'ok' 'Tools folder found' ($here + '  -  ' + @(Get-ChildItem -LiteralPath $here -File -ErrorAction SilentlyContinue).Count + ' files') $null $null }
    # 2 every script can be read
    $bad = New-Object System.Collections.Generic.List[string]
    foreach ($f in @(Get-ChildItem -LiteralPath $here -Filter '*.ps1' -File -ErrorAction SilentlyContinue)) { $e = $null; $t = $null; try { [void][Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$t, [ref]$e) } catch { $bad.Add($f.Name); continue }; if ($e -and $e.Count) { $bad.Add($f.Name) } }
    if ($bad.Count) { & $add 'err' 'Some tool files are damaged' ('These files cannot be read as complete scripts: ' + ($bad -join ', ') + '. Press Check for updates to replace them.') $null $null }
    else { & $add 'ok' 'Tool files are complete' 'All scripts can be read and are complete' $null $null }
    # 3 PowerShell
    $lm = [string]$ExecutionContext.SessionState.LanguageMode
    if ($lm -ne 'FullLanguage') { & $add 'err' 'PowerShell is restricted' ('Language mode is ' + $lm + '. The tools may not run on this PC. Ask IT to allow scripts for this folder.') $null $null }
    else { & $add 'ok' 'PowerShell works' ('Version ' + $PSVersionTable.PSVersion + ', scripts can run') $null $null }
    # 4 saving files
    try {
        $od = Get-OutputDir; $tf = Join-Path $od ('.s4c_test_' + [guid]::NewGuid().ToString('N').Substring(0, 8) + '.tmp')
        [IO.File]::WriteAllText($tf, 'x'); Remove-Item -LiteralPath $tf -Force
        $free = ''; try { $dr = New-Object IO.DriveInfo ([IO.Path]::GetPathRoot($od)); $gb = [math]::Round($dr.AvailableFreeSpace / 1GB, 1); $free = '  -  ' + $gb + ' GB free'; if ($gb -lt 1) { & $add 'warn' 'Very little disk space' ('Only ' + $gb + ' GB is free where fixed files are saved (' + $od + '). Free some space before running big chapters.') 'Show folder' $od } } catch {}
        & $add 'ok' 'Can save files' ($od + ' is writable' + $free) $null $null
    } catch { & $add 'err' 'Cannot save files' ('Writing to the output folder failed: ' + $_.Exception.Message + '. Choose a folder you can write to, or ask IT to allow this folder.') $null $null }
    # 5 other copies of S4C Tools
    try {
        $me = [IO.Path]::GetFullPath((Split-Path $here -Parent)).TrimEnd('\')
        $roots = @([Environment]::GetFolderPath('Desktop'), [Environment]::GetFolderPath('MyDocuments'), (Join-Path $env:USERPROFILE 'Downloads')) | Where-Object { $_ -and (Test-Path -LiteralPath $_) } | Select-Object -Unique
        $others = New-Object System.Collections.Generic.List[string]
        foreach ($r in $roots) { foreach ($c in @(Get-ChildItem -LiteralPath $r -Filter 'S4C Tools.cmd' -Recurse -Depth 3 -File -ErrorAction SilentlyContinue)) { $d = [IO.Path]::GetFullPath($c.DirectoryName).TrimEnd('\'); if ($d -ne $me -and -not $others.Contains($d)) { $others.Add($d) } } }
        if ($others.Count) {
            $txt = ($others | ForEach-Object { $v = ''; $sf = Join-Path $_ 'Tools\SLID_Macro.ps1'; if (Test-Path -LiteralPath $sf) { $m = [regex]::Match([IO.File]::ReadAllText($sf), "SLID_VERSION\s*=\s*'([^']+)'"); if ($m.Success) { $v = ' (SLID Tool ' + $m.Groups[1].Value + ')' } }; $_ + $v }) -join '; '
            & $add 'warn' ('Another copy of S4C Tools was found (' + $others.Count + ')') ('Also at: ' + $txt + '. An old copy may be opened by mistake. Keep one folder and delete the others.') 'Show folder' $others[0]
        } else { & $add 'ok' 'Only one copy of S4C Tools' 'No other S4C Tools folder in Desktop, Documents or Downloads' $null $null }
    } catch { & $add 'warn' 'Could not look for other copies' $_.Exception.Message $null $null }
    # 6 GitHub
    try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 } catch {}
    try { $px = [Net.WebRequest]::GetSystemWebProxy(); $px.Credentials = [Net.CredentialCache]::DefaultCredentials; [Net.WebRequest]::DefaultWebProxy = $px } catch {}
    try {
        $r = Invoke-WebRequest -Uri ('https://raw.githubusercontent.com/rsashwin225/Fix-Hyperlink/refs/heads/updated-hub/S4C_Hub.ps1?t=' + [DateTime]::UtcNow.Ticks) -UseBasicParsing -TimeoutSec 12
        & $add 'ok' 'GitHub can be reached' 'The newest tool files can be downloaded' $null $null
    } catch {
        $m = [string]$_.Exception.Message; if ($m.Length -gt 160) { $m = $m.Substring(0, 160) }
        & $add 'err' 'GitHub cannot be reached' ('The connection was blocked or timed out (' + $m + '). The tools keep using the copy on this PC. Check the network, or ask IT to allow github.com and raw.githubusercontent.com.') 'Try again' 'retry'
    }
    return $list.ToArray()
}
function Get-LogRows([string]$day) {
    $base = if ($env:LOCALAPPDATA) { $env:LOCALAPPDATA } else { [IO.Path]::GetTempPath() }
    $log = Join-Path (Join-Path (Join-Path $base 'S4C_Tools') 'WorkLog') 'worklog.tsv'
    $rows = New-Object System.Collections.Generic.List[object]
    $im = Get-IntegrityMap
    if (Test-Path -LiteralPath $log) {
        foreach ($l in [IO.File]::ReadAllLines($log, [Text.Encoding]::UTF8)) {
            $c = $l.Split("`t")
            if ($c.Count -lt 8 -or $c[0] -ne $day) { continue }
            $exists = Test-Path -LiteralPath $c[5] -PathType Leaf
            $chk = $null; $k = $c[5].ToLowerInvariant(); if ($im.ContainsKey($k)) { $chk = $im[$k] }
            $rows.Add([ordered]@{ time = $c[1]; user = $c[2]; tool = $c[3]; file = [IO.Path]::GetFileName($c[4]); out = [IO.Path]::GetFileName($c[5]); count = $c[6]; unit = $c[7]; path = $c[5]; exists = $exists; title = $(if ($exists) { Get-DocTitle $c[5] } else { '' }); check = $chk })
        }
    }
    return , $rows.ToArray()
}
function Read-Status([string]$text) {
    $st = 'unknown'; $msg = ''; $reason = ''
    foreach ($line in ($text -split "`r?`n")) {
        $t = $line.Trim()
        if ($t -match 'UPDATED: version (.+)$') { $st = 'updated'; $msg = 'Updated ' + $Matches[1] }
        elseif ($t -match 'AVAILABLE: version (.+?) -> (.+)$') { $st = 'available'; $msg = 'Version ' + $Matches[2] + ' is available (you have ' + $Matches[1] + ')' }
        elseif ($t -match 'AVAILABLE: a newer file \(version (.+)\)') { $st = 'available'; $msg = 'A newer file is available (version ' + $Matches[1] + ')' }
        elseif ($t -match 'already have the latest version \((.+)\)') { $st = 'latest'; $msg = 'Newest version (' + $Matches[1] + ')' }
        elseif ($t -match '^Could not reach GitHub') { $st = 'offline'; $msg = 'Not connected - using the copy here' }
        elseif ($t -match 'looks incomplete|has errors') { $st = 'kept'; $msg = 'Connected, kept your copy' }
        elseif ($st -eq 'offline' -and $t -match '^\((.+)\)$') { $reason = $Matches[1] }
    }
    return [ordered]@{ status = $st; message = $msg; reason = $reason }
}

# ---------------------------------------------------------------- jobs: GitHub check, then the tool in its own window
$jobs = @{}
$script:ghCache = @{}
# Runs a script INSIDE this program (a background runspace): no second PowerShell process is started, so nothing can touch this window or its console.
# HasExited works like it does for a process; Stop() ends it (Id is 0 because there is no process).
function Start-InProc([string]$body, [bool]$sta = $false) {
    $rs = [runspacefactory]::CreateRunspace()
    if ($sta) { $rs.ApartmentState = 'STA'; $rs.ThreadOptions = 'ReuseThread' }
    $rs.Open()
    $ps = [powershell]::Create(); $ps.Runspace = $rs
    [void]$ps.AddScript($body)
    $h = $ps.BeginInvoke()
    $o = [pscustomobject]@{ PS = $ps; RS = $rs; H = $h; Stopped = $false; Id = 0 }
    $o | Add-Member -MemberType ScriptProperty -Name HasExited -Value { $this.Stopped -or $this.H.IsCompleted }
    $o | Add-Member -MemberType ScriptMethod -Name Stop -Value { $this.Stopped = $true; try { [void]$this.PS.BeginStop($null, $null) } catch {} }
    return $o
}
function ConvertTo-EnvPrefix([hashtable]$m) { $b = ''; foreach ($k in $m.Keys) { $b += '$env:' + $k + " = '" + ([string]$m[$k]).Replace("'", "''") + "'; " }; return $b }
function Start-Job2([string]$file, [bool]$launch, [string[]]$files = @(), [hashtable]$envs = @{}, [int]$total = 0, [bool]$checkOnly = $false) {
    $id = [guid]::NewGuid().ToString('N').Substring(0, 10)
    $out = Join-Path ([IO.Path]::GetTempPath()) ("s4c_upd_$id.txt"); $err = $out + '.err'
    $args1 = '-NoProfile -ExecutionPolicy Bypass -File "' + (Join-Path $here 'S4C_Update.ps1') + '" -Tool ' + $file + $(if ($checkOnly) { ' -CheckOnly' } else { '' })
    $sf = $out + '.status'
    $env:S4C_STATUS_FILE = $sf
    # the page and helper scripts are checked when S4C Tools opens and by "Check for updates", not before every run (that made each run wait).
    # a tool checked against GitHub in the last 10 minutes is not checked again, so the tool starts straight away.
    $cached = $null
    if ((-not $checkOnly) -and $script:ghCache.ContainsKey($file)) { $cc = $script:ghCache[$file]; if (((Get-Date) - $cc.T).TotalMinutes -lt 10) { $cached = $cc.S } }
    if ($cached) {
        Remove-Item Env:S4C_STATUS_FILE -ErrorAction SilentlyContinue
        $jobs[$id] = @{ Id = $id; File = $file; Launch = $launch; State = 'updating'; Upd = [pscustomobject]@{ HasExited = $true }; Cached = $cached; Out = $out; Err = $err; Sf = $sf; Status = $null; Tool = $null; Started = (Get-Date); CheckOnly = $checkOnly; Files = $files; Envs = $envs; Total = $(if ($total -gt 0) { $total } else { $files.Count }); Log = ($out + '.run.txt') }
        return $id
    }
    $p = Start-Process -FilePath $exe -ArgumentList $args1 -NoNewWindow -PassThru -RedirectStandardOutput $out -RedirectStandardError $err
    Remove-Item Env:S4C_STATUS_FILE -ErrorAction SilentlyContinue
    $jobs[$id] = @{ Id = $id; File = $file; Launch = $launch; State = 'updating'; Upd = $p; Out = $out; Err = $err; Sf = $sf; Status = $null; Tool = $null; Started = (Get-Date); CheckOnly = $checkOnly; Files = $files; Envs = $envs; Total = $(if ($total -gt 0) { $total } else { $files.Count }); Log = ($out + '.run.txt') }
    return $id
}
function Step-Job($j) {
    if ($j.State -eq 'updating' -and $j.Upd.HasExited) {
        if ($j.Cached) { $j.Status = $j.Cached }
        else {
            $txt = ''; try { $txt = [IO.File]::ReadAllText($j.Out) } catch {}
            $j.Status = Read-Status $txt
            if (Test-Path -LiteralPath $j.Sf) {
                $c = [IO.File]::ReadAllText($j.Sf).Split("`t")
                if ($c.Count -ge 2) { $j.Status = [ordered]@{ status = $c[0]; message = $c[1]; reason = $(if ($c.Count -ge 3) { $c[2] } else { '' }) } }
            }
            if ((-not $j.CheckOnly) -and $j.Status.status -in @('latest', 'updated', 'newer')) { $script:ghCache[$j.File] = @{ T = (Get-Date); S = $j.Status } }
        }
        # GitHub could not be reached: try once more before using the copy on this PC, so the newest version is used whenever it can be
        if ($j.Status.status -eq 'offline' -and [int]$j.Tries -lt 1) {
            $j.Tries = [int]$j.Tries + 1
            Remove-Item -LiteralPath $j.Out, $j.Err, $j.Sf -ErrorAction SilentlyContinue
            $env:S4C_STATUS_FILE = $j.Sf
            try { $j.Upd = Start-Process -FilePath $exe -ArgumentList ('-NoProfile -ExecutionPolicy Bypass -File "' + (Join-Path $here 'S4C_Update.ps1') + '" -Tool ' + $j.File + $(if ($j.CheckOnly) { ' -CheckOnly' } else { '' })) -NoNewWindow -PassThru -RedirectStandardOutput $j.Out -RedirectStandardError $j.Err } catch { Write-HubLog ('update retry could not start: ' + $_.Exception.Message) }
            Remove-Item Env:S4C_STATUS_FILE -ErrorAction SilentlyContinue
            return
        }
        Remove-Item -LiteralPath $j.Out, $j.Err, $j.Sf -ErrorAction SilentlyContinue
        if ($j.Launch) {
            # the tool window repeats the GitHub result at the top, so both windows say the same thing
            $env:S4C_GH_STATUS = [string]$j.Status.status; $env:S4C_GH_MSG = [string]$j.Status.message; $env:S4C_GH_REASON = [string]$j.Status.reason
            $a = '-NoProfile -ExecutionPolicy Bypass -File "' + (Join-Path $here 'S4C_RunTool.ps1') + '" -Tool ' + $j.File
            # files chosen on the page: hand them to the tool and run it hidden, its messages go to a log the page reads
            $fileEnv = @{ 'Word_Fixer.ps1' = 'WF_FILES'; 'SLID_Macro.ps1' = 'SLID_FILES'; 'IMBK_Macro.ps1' = 'IMBK_FILES'; 'Link_Fixer.ps1' = 'LF_FILES' }[$j.File]
            $hidden = ($j.Files -and $j.Files.Count -gt 0)
            $env:S4C_GH_STATUS = [string]$j.Status.status; $env:S4C_GH_MSG = [string]$j.Status.message; $env:S4C_GH_REASON = [string]$j.Status.reason
            if ($hidden) {
                if ($fileEnv) { Set-Item -Path ('Env:' + $fileEnv) -Value ($j.Files -join ';') }
                $env:S4C_OUTMODE = (Get-OutMode)
                foreach ($k in $j.Envs.Keys) { Set-Item -Path ('Env:' + $k) -Value ([string]$j.Envs[$k]) }
                $env:S4C_AUTO = '1'
            }
            if ($env:S4C_HUB_TEST) { $j.Tool = Start-Process -FilePath $exe -ArgumentList ($a + ' -Test') -NoNewWindow -PassThru }
            elseif ($hidden) {
                $sp = @{ FilePath = $exe; ArgumentList = $a; RedirectStandardOutput = $j.Log; RedirectStandardError = ($j.Log + '.err'); PassThru = $true }
                if (-not ($PSVersionTable.PSEdition -eq 'Core' -and -not $IsWindows)) { $sp['WindowStyle'] = 'Hidden' }
                $j.Tool = Start-Process @sp
            }
            else { $j.Tool = Start-Process -FilePath $exe -ArgumentList $a -PassThru }
            Remove-Item Env:S4C_GH_STATUS, Env:S4C_GH_MSG, Env:S4C_GH_REASON, Env:S4C_AUTO, Env:WF_FILES, Env:SLID_FILES, Env:IMBK_FILES, Env:LF_FILES, Env:SD_FILES, Env:S4C_OUTMODE -ErrorAction SilentlyContinue
            foreach ($k in $j.Envs.Keys) { Remove-Item -Path ('Env:' + $k) -ErrorAction SilentlyContinue }
            $j.State = 'running'
        } else { $j.State = 'done' }
    } elseif ($j.State -eq 'running' -and $j.Tool.HasExited) { $j.State = 'done' }
}


function Get-JobProgress($j) {
    $p = [ordered]@{ total = [int]$j.Total; done = 0; units = 0; step = 0; steps = 0; sub = 0; checking = $false; checkDone = 0; current = ''; lookDone = 0; lookTotal = 0; serving = $false; saved = 0; flagged = 0; errors = @(); failed = @(); results = @(); integrity = ''; integrityReport = ''; integrityFailed = $false; issueReport = ''; savedFiles = @() }
    if (-not $j.Log -or -not (Test-Path -LiteralPath $j.Log)) { return $p }
    $txt = ''
    try { $fs = New-Object IO.FileStream($j.Log, 'Open', 'Read', 'ReadWrite'); $sr = New-Object IO.StreamReader($fs); $txt = $sr.ReadToEnd(); $sr.Close() } catch { return $p }
    $fixN = 0; $errs = New-Object System.Collections.Generic.List[string]; $curFile = ''; $failedL = New-Object System.Collections.Generic.List[object]
    foreach ($line in ($txt -split "`r?`n")) {
        $t = $line.Trim()
        if ($t -match '^Fixing:\s*(.+)$') { $fixN++; $p.current = ($Matches[1] -replace '^.*[\\/]', ''); $curFile = $p.current; $p.step = 0; $p.sub = 0 }
        elseif ($t -match '^Step:\s*(\d+)/(\d+)') { $p.step = [int]$Matches[1]; $p.steps = [int]$Matches[2]; $p.sub = 0 }
        elseif ($t -match '^Progress:\s*(\d+)/(\d+)') { if ([int]$Matches[2] -gt 0) { $p.sub = [math]::Round([int]$Matches[1] / [int]$Matches[2], 3) } }
        elseif ($t -match '^Checking the text of ') { $p.checking = $true }
        elseif ($t -match '^Looking up (\d+) of (\d+)') { $p.lookDone = [int]$Matches[1]; $p.lookTotal = [int]$Matches[2] }
        elseif ($t -match '^Saved:\s*(.+?)\s*$') { $sv = $Matches[1]; if ($sv -match '(?i)\.xlsx$') { $p.issueReport = $sv } else { $p.saved++; if ($sv -match '(?i)\.docx$') { $p.savedFiles += , $sv; try { $sf0 = [IO.Path]::GetFullPath($sv); [void]$script:EditAllowed.Add($sf0); if (-not $j.Noted) { $j.Noted = @{} }; if (-not $j.Noted.ContainsKey($sf0)) { $j.Noted[$sf0] = $true; [void]$script:ManualFrom.Remove($sf0); [void]$script:ManualMade.Remove($sf0) } } catch { } } } }
        elseif ($t -match '^Slides:\s*(\d+)\s*$') { $p.units += [int]$Matches[1] }
        elseif ($t -match 'The review page is open at') { $p.serving = $true }
        elseif ($t -match '^Look:\s*(\{.*\})\s*$') { try { $p.look = ($Matches[1] | ConvertFrom-Json) } catch { } }
        elseif ($t -match '^Result:\s*([^|]*)\|([^|]*)\|([^|]*)\|(.*)$') { if ($p.results.Count -lt 800) { $p.results += , @{ slide = $Matches[1]; issue = $Matches[2]; status = $Matches[3]; why = $Matches[4] } } }
        elseif ($t -match '^(Integrity check (skipped|could not finish)|The text integrity check could not run)') { $p.integrityFailed = $true }
        elseif ($t -match '^Integrity:\s*(.+)$') { $p.integrity = $Matches[1]; $p.checkDone++ }
        elseif ($t -match '^Integrity report:\s*(.+)$') { $p.integrityReport = $Matches[1].Trim() }
        elseif ($t -match '^Integrity flagged:\s*(\d+)') { $p.flagged += [int]$Matches[1] }
        if ($t -match 'FAILED' -and $t.Length -lt 400) { $errs.Add($t); if ($curFile -and $failedL.Count -lt 500) { $failedL.Add([ordered]@{ name = $curFile; why = ($t -replace '^.*?FAILED:?\s*', '') }) } }
    }
    $p.done = [math]::Min([int]$j.Total, [math]::Max($p.saved, [math]::Max(0, $fixN - 1)))
    # anything the tool wrote to the error stream (for example a crash before it could print a message)
    try {
        $ep = $j.Log + '.err'
        if (Test-Path -LiteralPath $ep) {
            $fs2 = New-Object IO.FileStream($ep, 'Open', 'Read', 'ReadWrite'); $sr2 = New-Object IO.StreamReader($fs2); $et = $sr2.ReadToEnd(); $sr2.Close()
            $et = [regex]::Replace($et, "\x1B\[[0-9;]*[A-Za-z]", '')
            foreach ($el in ($et -split "`r?`n")) { $x = $el.Trim(); if ($x -and $x.Length -lt 400 -and $errs.Count -lt 3) { $errs.Add($x) } }
        }
    } catch {}
    $p.errors = @($errs.ToArray()); $p.failed = @($failedL.ToArray())
    return $p
}

# reads the sheets of a finished report (.xlsx) so the page can show it
function Read-XlsxRows([string]$path) {
    $out = [ordered]@{}
    $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        $rd = { param($n) $e = $zip.GetEntry($n); if (-not $e) { return $null }; $sr = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8); try { return $sr.ReadToEnd() } finally { $sr.Close() } }
        $shared = @(); $ss = & $rd 'xl/sharedStrings.xml'; if ($ss) { foreach ($si in ([xml]$ss).GetElementsByTagName('si')) { $shared += $si.InnerText } }
        $wb = & $rd 'xl/workbook.xml'; $rels = & $rd 'xl/_rels/workbook.xml.rels'; $tg = @{}
        foreach ($m in [regex]::Matches($rels, '<Relationship\s[^>]*?>')) { $i = [regex]::Match($m.Value, '\sId="([^"]+)"').Groups[1].Value; $t = [regex]::Match($m.Value, 'Target="([^"]+)"').Groups[1].Value; if ($i) { $tg[$i] = $t } }
        foreach ($m in [regex]::Matches($wb, '<sheet\s[^>]*?>')) {
            $nm = [regex]::Match($m.Value, '\sname="([^"]+)"').Groups[1].Value; $rid = [regex]::Match($m.Value, 'r:id="([^"]+)"').Groups[1].Value
            $x = & $rd ('xl/' + ($tg[$rid] -replace '^/?(xl/)?', '')); if (-not $x) { continue }
            $xd = New-Object Xml.XmlDocument; $xd.LoadXml($x); $ns = New-Object Xml.XmlNamespaceManager($xd.NameTable); $ns.AddNamespace('m', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
            $rows = New-Object System.Collections.Generic.List[object]
            foreach ($r in $xd.SelectNodes('//m:sheetData/m:row', $ns)) {
                if ($rows.Count -ge 300) { break }
                $cells = @{}; $mx = 0
                foreach ($c in $r.SelectNodes('m:c', $ns)) {
                    $col = 0; foreach ($ch in ([regex]::Match($c.GetAttribute('r'), '^[A-Z]+').Value).ToCharArray()) { $col = $col * 26 + ([int][char]$ch - 64) }
                    $v = ''
                    if ($c.GetAttribute('t') -eq 's') { $vn = $c.SelectSingleNode('m:v', $ns); if ($vn) { $v = $shared[[int]$vn.InnerText] } }
                    elseif ($c.SelectSingleNode('m:is', $ns)) { $v = $c.SelectSingleNode('m:is', $ns).InnerText }
                    elseif ($c.SelectSingleNode('m:v', $ns)) { $v = $c.SelectSingleNode('m:v', $ns).InnerText }
                    $cells[$col] = [string]$v; if ($col -gt $mx) { $mx = $col }
                }
                $arr = @(); for ($k = 1; $k -le $mx; $k++) { $arr += [string]$cells[$k] }
                $rows.Add($arr)
            }
            $out[$nm] = @($rows.ToArray())
        }
    } finally { $zip.Dispose() }
    return $out
}

# ---------------------------------------------------------------- the page server
# the version of this script when it was started: if GitHub later replaces the file, the page offers a restart
$hubVerRx = '# S4C-FILE-VERSION: ([0-9.]+)'
function Get-HubVer { try { $m = [regex]::Match([IO.File]::ReadAllText($PSCommandPath), $hubVerRx); if ($m.Success) { return [version]$m.Groups[1].Value } } catch {}; return $null }
$startVer = Get-HubVer
# the page pictures of the old page check (removed in Word Tool 5.4) are not used any more
try { $pvOld = Join-Path (Get-StateDir) 'PageView'; if (Test-Path -LiteralPath $pvOld -PathType Container) { Remove-Item -LiteralPath $pvOld -Recurse -Force -ErrorAction SilentlyContinue } } catch {}
function Get-FileSig([string]$f) { try { return (([IO.File]::ReadAllText($f, [Text.Encoding]::UTF8) -replace '\s+', ' ').Trim()).GetHashCode().ToString() + ':' + ([IO.File]::ReadAllText($f, [Text.Encoding]::UTF8)).Length } catch { return '' } }
$startSig = Get-FileSig $PSCommandPath
$script:servedSig = ''
$hubBase = if ($env:LOCALAPPDATA) { $env:LOCALAPPDATA } else { [IO.Path]::GetTempPath() }
$resumeFile = Join-Path (Join-Path $hubBase 'S4C_Tools') 'resume.txt'
$resumePort = 0; $resumeTok = ''
# after an update the launcher starts this program again with the same address, so the open page simply reconnects
if ($env:S4C_RESUME -eq '1') {
    try { if (Test-Path -LiteralPath $resumeFile) { $rp = ([IO.File]::ReadAllText($resumeFile)).Trim().Split('|'); if ($rp.Count -ge 2 -and $rp[0] -match '^\d+$' -and $rp[1] -match '^[0-9a-f]{32}$') { $resumePort = [int]$rp[0]; $resumeTok = $rp[1] } }; Remove-Item -LiteralPath $resumeFile -Force -ErrorAction SilentlyContinue } catch {}
}
$token = if ($resumeTok) { $resumeTok } else { [guid]::NewGuid().ToString('N') }
$listener = $null; $port = 0
foreach ($try in 1..40) {
    $port = Get-Random -Minimum 49200 -Maximum 49900
    if ($env:S4C_HUB_PORT) { $port = [int]$env:S4C_HUB_PORT }
    if ($resumePort) { $port = $resumePort }
    $l = New-Object System.Net.HttpListener
    $l.Prefixes.Add("http://localhost:$port/")
    try { $l.Start(); $listener = $l; break } catch { $l.Close(); if ($env:S4C_HUB_PORT -or $resumePort) { Start-Sleep -Milliseconds 700 } }
}
if (-not $listener) {
    # some PCs do not allow the name "localhost": try the plain loopback address
    foreach ($try in 1..40) {
        $port = Get-Random -Minimum 49200 -Maximum 49900
        $l = New-Object System.Net.HttpListener
        $l.Prefixes.Add("http://127.0.0.1:$port/")
        try { $l.Start(); $listener = $l; $script:LoopHost = '127.0.0.1'; break } catch { $l.Close() }
    }
}
if (-not $listener) { Write-Host 'Could not start S4C Tools (no free port).' -ForegroundColor Red; exit 1 }
$url = if ($script:LoopHost) { "http://$($script:LoopHost):$port/" } else { "http://localhost:$port/" }
Write-Host ''
Write-Host '  S4C Tools is open in your browser.' -ForegroundColor Green
Write-Host ('  Address: ' + $url)
Write-Host '  Keep this window open while you work. Close it to close S4C Tools.' -ForegroundColor DarkGray
Write-Host ''
if ($resumePort) { Write-Host '  S4C Tools was updated and is running again.' -ForegroundColor Green }
if (-not $env:S4C_HUB_TEST -and -not $env:S4C_HUB_NOOPEN -and -not $resumePort) { try { Start-Process $url } catch { Write-Host ('  Could not open the browser by itself. Open this address in your browser: ' + $url) -ForegroundColor Yellow } }

# the page files keep themselves up to date from GitHub in the background (the page opens straight away)
$selfStatus = Join-Path ([IO.Path]::GetTempPath()) ('s4c_self_' + $token.Substring(0, 8) + '.txt')
$selfProc = $null
function Start-SelfUpdate {
    if (Test-Path -LiteralPath (Join-Path $here 'S4C_SelfUpdate.ps1')) {
        Remove-Item -LiteralPath $selfStatus -Force -ErrorAction SilentlyContinue
        $env:S4C_SELF_STATUS = $selfStatus
        try { $script:selfProc = Start-Process -FilePath $exe -ArgumentList ('-NoProfile -ExecutionPolicy Bypass -File "' + (Join-Path $here 'S4C_SelfUpdate.ps1') + '"') -NoNewWindow -PassThru } catch {}
        Remove-Item Env:S4C_SELF_STATUS -ErrorAction SilentlyContinue
    }
}
Start-SelfUpdate

# the "Check for updates" button at the top of the page: the page files and every tool are checked against GitHub
$script:allProc = $null; $script:allOut = ''; $script:allText = $null
# small helper scripts are written to a .ps1 file in the temp folder and started with -File (some PCs stop a window that starts PowerShell with -EncodedCommand)
function Save-TempScript([string]$name, [string]$content) {
    $p = Join-Path ([IO.Path]::GetTempPath()) ('s4c_' + $name + '_' + $token.Substring(0, 8) + '.ps1')
    [IO.File]::WriteAllText($p, $content, (New-Object Text.UTF8Encoding($false)))
    return $p
}
function Start-UpdateAll([bool]$checkOnly = $false) {
    if ($script:allProc -and -not $script:allProc.HasExited) { return }
    $script:ghCache = @{}
    $co = $(if ($checkOnly) { ' -CheckOnly' } else { '' })
    $script:allText = $null; $script:selfProc = $null
    # runs as its own (hidden) PowerShell, exactly like the GitHub check before a tool run, which works on the team's PCs:
    # first the S4C Tools page files (the hub itself), then every tool. The output goes to a file this program reads.
    $script:allOut = Join-Path ([IO.Path]::GetTempPath()) ('s4c_all_' + $token.Substring(0, 8) + '.txt')
    Remove-Item -LiteralPath $script:allOut, ($script:allOut + '.err'), $selfStatus -Force -ErrorAction SilentlyContinue
    $sfile = Join-Path $here 'S4C_SelfUpdate.ps1'; $upd = Join-Path $here 'S4C_Update.ps1'
    $names = ($TOOLS.Keys | ForEach-Object { "'" + $_ + "'" }) -join ','
    # the page-file check that starts with the hub may still be writing: let it finish first, so two checks never write the same file
    try { if ($script:selfProc -and -not $script:selfProc.HasExited) { [void]$script:selfProc.WaitForExit(20000) } } catch {}
    $uall = Join-Path $here 'S4C_UpdateAll.ps1'
    try {
        if (Test-Path -LiteralPath $uall) {
            # the normal way: a script file that is already in the Tools folder (nothing is written and started again each time)
            $ps = $uall
            $args2 = '-NoProfile -ExecutionPolicy Bypass -File "' + $ps + '" -SelfStatus "' + $selfStatus + '" -Tools "' + (($TOOLS.Keys | ForEach-Object { $_ }) -join ',') + '"' + $co
        } else { Write-HubLog 'update: S4C_UpdateAll.ps1 is missing in the Tools folder'; return }
        $script:allProc = Start-Process -FilePath $exe -ArgumentList $args2 -NoNewWindow -PassThru -RedirectStandardOutput $script:allOut -RedirectStandardError ($script:allOut + '.err')
        Write-HubLog ('update: started (' + $(if ($checkOnly) { 'check only' } else { 'install' }) + ', ' + $(if (Test-Path -LiteralPath $uall) { 'script file' } else { 'temp script' }) + ')')
    } catch { $script:allProc = $null; Write-HubLog ('update: could not start: ' + $_.Exception.Message) }
}


# ---------------------------------------------------------------- the Windows file / folder window (opened by this program so the real path is known)
$picks = @{}
$PICK_SCRIPT = @'
$ErrorActionPreference = 'Stop'
$out = $env:S4C_PICK_OUT
try {
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    if (-not ('S4CFront' -as [type])) { Add-Type -TypeDefinition 'using System; using System.Threading; using System.Runtime.InteropServices; public class S4CFront { [DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr h); [DllImport("user32.dll")] static extern bool BringWindowToTop(IntPtr h); [DllImport("user32.dll")] static extern bool ShowWindow(IntPtr h, int c); [DllImport("user32.dll")] static extern void SwitchToThisWindow(IntPtr h, bool alt); [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow(); [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid); [DllImport("user32.dll")] static extern bool AttachThreadInput(uint a, uint b, bool f); [DllImport("kernel32.dll")] static extern uint GetCurrentThreadId(); [DllImport("user32.dll")] static extern IntPtr GetWindow(IntPtr h, uint cmd); [DllImport("user32.dll")] static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int cx, int cy, uint flags); [DllImport("user32.dll")] static extern void keybd_event(byte vk, byte scan, uint flags, UIntPtr extra); [DllImport("user32.dll", EntryPoint = "SystemParametersInfo")] static extern bool SpiGet(uint a, uint b, ref uint v, uint f); [DllImport("user32.dll", EntryPoint = "SystemParametersInfo")] static extern bool SpiSet(uint a, uint b, IntPtr v, uint f); static IntPtr ownerH; static volatile bool stop; public static uint LockOff() { uint old = 0; try { SpiGet(0x2000, 0, ref old, 0); SpiSet(0x2001, 0, IntPtr.Zero, 2); } catch (Exception) { } return old; } public static void LockRestore(uint old) { try { SpiSet(0x2001, 0, new IntPtr((int)old), 2); } catch (Exception) { } } public static void Raise(IntPtr h) { uint pid; uint ft = GetWindowThreadProcessId(GetForegroundWindow(), out pid); uint me = GetCurrentThreadId(); keybd_event(0x12, 0, 0, UIntPtr.Zero); keybd_event(0x12, 0, 2, UIntPtr.Zero); if (ft != 0 && ft != me) AttachThreadInput(me, ft, true); ShowWindow(h, 9); SetWindowPos(h, new IntPtr(-1), 0, 0, 0, 0, 3); BringWindowToTop(h); SwitchToThisWindow(h, true); SetForegroundWindow(h); if (ft != 0 && ft != me) AttachThreadInput(me, ft, false); } static void Watch() { for (int i = 0; i < 60 && !stop; i++) { Thread.Sleep(100); IntPtr d = GetWindow(ownerH, 6); if (d != IntPtr.Zero) { Raise(d); if (GetForegroundWindow() == d) { if (i > 3) break; } else { ShowWindow(d, 6); ShowWindow(d, 9); SwitchToThisWindow(d, true); } } } } public static void RaiseDialogLater(IntPtr owner) { ownerH = owner; stop = false; Thread t = new Thread(new ThreadStart(Watch)); t.IsBackground = true; t.Start(); } public static void StopWatch() { stop = true; } }' }
    [System.Windows.Forms.Application]::EnableVisualStyles()
    $lockOld = [S4CFront]::LockOff()
    $owner = New-Object System.Windows.Forms.Form
    $owner.TopMost = $true; $owner.ShowInTaskbar = $false; $owner.FormBorderStyle = 'None'; $owner.Opacity = 0
    $owner.StartPosition = 'CenterScreen'; $owner.Size = New-Object System.Drawing.Size(1, 1)
    $owner.Show(); $owner.Activate(); [S4CFront]::Raise($owner.Handle)
    $start = $env:S4C_PICK_START
    $res = @()
    if ($env:S4C_PICK_MODE -eq 'folder') {
        $d = New-Object System.Windows.Forms.FolderBrowserDialog
        $d.Description = $env:S4C_PICK_TITLE
        if ($start -and (Test-Path -LiteralPath $start)) { $d.SelectedPath = $start }
        [S4CFront]::RaiseDialogLater($owner.Handle); if ($d.ShowDialog($owner) -eq 'OK') { $res = @($d.SelectedPath) }
    } else {
        $d = New-Object System.Windows.Forms.OpenFileDialog
        $d.Title = $env:S4C_PICK_TITLE; $d.Filter = $env:S4C_PICK_FILTER; $d.Multiselect = $true
        if ($start -and (Test-Path -LiteralPath $start)) { $d.InitialDirectory = $start }
        [S4CFront]::RaiseDialogLater($owner.Handle); if ($d.ShowDialog($owner) -eq 'OK') { $res = @($d.FileNames) }
    }
    [S4CFront]::StopWatch(); [S4CFront]::LockRestore($lockOld); $owner.Close()
    [IO.File]::WriteAllLines($out, [string[]]$res, (New-Object Text.UTF8Encoding($false)))
} catch {
    [IO.File]::WriteAllText($out + '.err', [string]$_.Exception.Message)
}
[IO.File]::WriteAllText($out + '.done', '1')
'@
function Get-LastFolderFile { $base = if ($env:LOCALAPPDATA) { $env:LOCALAPPDATA } else { [IO.Path]::GetTempPath() }; $d = Join-Path $base 'S4C_Tools'; if (-not (Test-Path -LiteralPath $d)) { [void](New-Item -ItemType Directory -Path $d) }; return (Join-Path $d 'lastfolder.txt') }
function Get-LastFolder {
    try { $f = Get-LastFolderFile; if (Test-Path -LiteralPath $f) { $v = ([IO.File]::ReadAllText($f)).Trim(); if ($v -and (Test-Path -LiteralPath $v)) { return $v } } } catch {}
    $dl = if ($env:USERPROFILE) { Join-Path $env:USERPROFILE 'Downloads' } else { '' }
    if ($dl -and (Test-Path -LiteralPath $dl)) { return $dl }
    return [Environment]::GetFolderPath('MyDocuments')
}
function Start-Pick([string]$mode, [string]$filter, [string]$title) {
    $id = [guid]::NewGuid().ToString('N').Substring(0, 10)
    $out = Join-Path ([IO.Path]::GetTempPath()) ("s4c_pick_$id.txt")
    if ($env:S4C_PICK_FAKE) {
        $val = if ($mode -eq 'folder') { $env:S4C_PICK_FAKE_DIR } else { $env:S4C_PICK_FAKE }
        [IO.File]::WriteAllLines($out, [string[]]@($val -split ';' | Where-Object { $_ }))
        [IO.File]::WriteAllText($out + '.done', '1')
        $picks[$id] = @{ Out = $out; Proc = $null; Mode = $mode }
        return $id
    }
    $env:S4C_PICK_MODE = $mode; $env:S4C_PICK_FILTER = $filter; $env:S4C_PICK_TITLE = $title; $env:S4C_PICK_OUT = $out; $env:S4C_PICK_START = (Get-LastFolder)
    $pf = Save-TempScript 'pick' $PICK_SCRIPT
    $sp = @{ FilePath = $exe; ArgumentList = @('-NoProfile', '-STA', '-ExecutionPolicy', 'Bypass', '-File', ('"' + $pf + '"')); PassThru = $true }
    if (-not ($PSVersionTable.PSEdition -eq 'Core' -and -not $IsWindows)) { $sp['WindowStyle'] = 'Hidden' }
    $proc = Start-Process @sp
    Remove-Item Env:S4C_PICK_MODE, Env:S4C_PICK_FILTER, Env:S4C_PICK_TITLE, Env:S4C_PICK_OUT, Env:S4C_PICK_START -ErrorAction SilentlyContinue
    $picks[$id] = @{ Out = $out; Proc = $proc; Mode = $mode }
    return $id
}

$PICK_FILTERS = @{
    'Word_Fixer.ps1'   = 'Word documents (*.docx)|*.docx'
    'SLID_Macro.ps1'   = 'PowerPoint presentations (*.pptx)|*.pptx'
    'IMBK_Macro.ps1'   = 'PowerPoint presentations (*.pptx)|*.pptx'
    'AltText_Tool.ps1' = 'Deck or Word file and Excel (*.pptx;*.docx;*.xlsx;*.csv)|*.pptx;*.docx;*.xlsx;*.csv'
    'Issue_Fixer.ps1' = 'PowerPoint or Word file (*.pptx;*.docx;*.xlsx)|*.pptx;*.docx;*.xlsx'
    'Link_Fixer.ps1'   = 'Word and PowerPoint files (*.docx;*.pptx)|*.docx;*.pptx'
    'Skill_Drill.ps1'  = 'Word documents (*.docx)|*.docx'
}

# ---------------------------------------------------------------- files dropped on the page: find the original, save uploads
function Read-Body($req) { $sr = New-Object IO.StreamReader($req.InputStream, [Text.Encoding]::UTF8); try { return $sr.ReadToEnd() } finally { $sr.Close() } }
function Get-SearchRoots {
    $r = New-Object System.Collections.Generic.List[string]
    $up = $env:USERPROFILE
    foreach ($p in @([Environment]::GetFolderPath('Desktop'), [Environment]::GetFolderPath('MyDocuments'), $(if ($up) { Join-Path $up 'Downloads' }), $env:OneDrive, $env:OneDriveCommercial, $env:OneDriveConsumer, $(if ($up) { Join-Path $up 'Desktop' }), $(if ($up) { Join-Path $up 'Documents' }))) {
        if ($p -and (Test-Path -LiteralPath $p) -and -not ($r | Where-Object { $_ -ieq $p })) { $r.Add($p) }
    }
    return , $r.ToArray()
}
# items: name, size, mtime (ms since 1970). A file is "found" when name, size and saved time all match.
function Find-Originals($items) {
    $want = @{}; foreach ($it in $items) { $want[([string]$it.name).ToLowerInvariant()] = $it }
    $found = @{}
    $sw = [Diagnostics.Stopwatch]::StartNew()
    # 1) the Windows "recent files" list: a file picked in a file window is noted there with its exact folder
    try {
        $rec = [Environment]::GetFolderPath('Recent')
        if ($rec -and (Test-Path -LiteralPath $rec)) {
            $wsh = New-Object -ComObject WScript.Shell
            foreach ($k in @($want.Keys)) {
                $lnk = Join-Path $rec ($want[$k].name + '.lnk')
                if (-not (Test-Path -LiteralPath $lnk)) { continue }
                try {
                    $tp = $wsh.CreateShortcut($lnk).TargetPath
                    if ($tp -and (Test-Path -LiteralPath $tp -PathType Leaf)) {
                        $fi = Get-Item -LiteralPath $tp
                        $ms = [long]([DateTimeOffset]$fi.LastWriteTimeUtc).ToUnixTimeMilliseconds()
                        if ([long]$fi.Length -eq [long]$want[$k].size -and [math]::Abs($ms - [long]$want[$k].mtime) -le 2500 -and $fi.FullName.IndexOf(';') -lt 0) { $found[$k] = $fi.FullName }
                    }
                } catch {}
            }
        }
    } catch {}
    # 2) the usual folders, then the other drives
    $roots = New-Object System.Collections.Generic.List[string]
    foreach ($r0 in (Get-SearchRoots)) { $roots.Add($r0) }
    try { foreach ($dv in (Get-PSDrive -PSProvider FileSystem -ErrorAction SilentlyContinue)) { if ($dv.Root -and $dv.Root -ne ([string]$env:SystemDrive + '\') -and (Test-Path -LiteralPath $dv.Root) -and $dv.Root -match '^[A-Za-z]:\\$') { $roots.Add($dv.Root) } } } catch {}
    foreach ($root in $roots) {
        if ($sw.Elapsed.TotalSeconds -gt 30 -or $found.Count -ge $want.Count) { break }
        try {
            foreach ($f in (Get-ChildItem -LiteralPath $root -Recurse -File -Include '*.pptx', '*.docx', '*.xlsx', '*.csv' -Depth 8 -ErrorAction SilentlyContinue)) {
                $k = $f.Name.ToLowerInvariant()
                if (-not $want.ContainsKey($k) -or $found.ContainsKey($k)) { continue }
                $it = $want[$k]
                $ms = [long]([DateTimeOffset]$f.LastWriteTimeUtc).ToUnixTimeMilliseconds()
                if ([long]$f.Length -eq [long]$it.size -and [math]::Abs($ms - [long]$it.mtime) -le 2500 -and $f.FullName.IndexOf(';') -lt 0) { $found[$k] = $f.FullName }
                if ($found.Count -ge $want.Count -or $sw.Elapsed.TotalSeconds -gt 30) { break }
            }
        } catch {}
    }
    return $found
}
function Get-OutputDir {
    $d = Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'S4C Output'
    if (-not (Test-Path -LiteralPath $d)) { [void](New-Item -ItemType Directory -Path $d) }
    return $d
}


# opens File Explorer on the file and brings that window to the front (Windows keeps a window opened by a background program behind, this lifts it)
function Show-InExplorer([string]$p) {
    $isDir = Test-Path -LiteralPath $p -PathType Container
    $dir = if ($isDir) { $p } else { Split-Path -Parent $p }
    if ($isDir) { Start-Process explorer.exe ('"' + $p + '"') } else { Start-Process explorer.exe ('/select,"' + $p + '"') }
    try {
        if (-not ('S4CWin' -as [type])) {
            Add-Type -TypeDefinition 'using System; using System.Runtime.InteropServices; public class S4CWin { [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h); [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int c); [DllImport("user32.dll")] public static extern bool IsIconic(IntPtr h); [DllImport("user32.dll")] public static extern void keybd_event(byte vk, byte scan, uint flags, UIntPtr extra); }'
        }
        $sh = New-Object -ComObject Shell.Application
        $want = $dir.TrimEnd('\')
        for ($i = 0; $i -lt 16; $i++) {
            Start-Sleep -Milliseconds 250
            foreach ($w in @($sh.Windows())) {
                $fp = ''
                try { $fp = [string]$w.Document.Folder.Self.Path } catch { continue }
                if ($fp.TrimEnd('\') -ieq $want) {
                    $hw = [IntPtr][int64]$w.HWND
                    if ([S4CWin]::IsIconic($hw)) { [void][S4CWin]::ShowWindow($hw, 9) }
                    [S4CWin]::keybd_event(0x12, 0, 0, [UIntPtr]::Zero); [S4CWin]::keybd_event(0x12, 0, 2, [UIntPtr]::Zero)
                    [void][S4CWin]::SetForegroundWindow($hw)
                    return
                }
            }
        }
    } catch {}
}

function Send($res, [int]$code, [string]$ctype, $body, [string]$fileName) {
    $bytes = if ($body -is [byte[]]) { $body } else { [Text.Encoding]::UTF8.GetBytes([string]$body) }
    $res.StatusCode = $code; $res.ContentType = $ctype
    $res.Headers.Add('Cache-Control', 'no-store')
    if ($fileName) { $res.Headers.Add('Content-Disposition', 'attachment; filename="' + $fileName + '"') }
    $res.ContentLength64 = $bytes.Length
    $res.OutputStream.Write($bytes, 0, $bytes.Length); $res.OutputStream.Close()
}
function ToJson($o) { return ($o | ConvertTo-Json -Depth 12 -Compress) }

function Write-HubLog([string]$m) { try { $lb = if ($env:LOCALAPPDATA) { $env:LOCALAPPDATA } else { [IO.Path]::GetTempPath() }; $ld = Join-Path $lb 'S4C_Tools'; if (-not (Test-Path -LiteralPath $ld)) { [void](New-Item -ItemType Directory -Path $ld -Force) }; $lf = Join-Path $ld 'hub.log'; if ((Test-Path -LiteralPath $lf) -and (Get-Item -LiteralPath $lf).Length -gt 200000) { Remove-Item -LiteralPath $lf -Force }; [IO.File]::AppendAllText($lf, ((Get-Date).ToString('yyyy-MM-dd HH:mm:ss') + '  ' + $m + [Environment]::NewLine)) } catch {} }
try { $rd = Split-Path -Parent $resumeFile; if (-not (Test-Path -LiteralPath $rd)) { [void](New-Item -ItemType Directory -Path $rd -Force) }; [IO.File]::WriteAllText($resumeFile, ([string]$port + '|' + $token)) } catch {}
Write-HubLog ('hub started, script ' + $startVer + ', port ' + $port + ', pid ' + $PID + ', PowerShell ' + $PSVersionTable.PSVersion + ', language mode ' + $ExecutionContext.SessionState.LanguageMode)
try { Get-ChildItem -LiteralPath ([IO.Path]::GetTempPath()) -Filter 's4c_*' -File -ErrorAction SilentlyContinue | Where-Object { $_.LastWriteTime -lt (Get-Date).AddDays(-3) } | ForEach-Object { try { Remove-Item -LiteralPath $_.FullName -Force -ErrorAction Stop } catch { } } } catch { }
$quit = $false
try { Register-EngineEvent -SourceIdentifier PowerShell.Exiting -Action { try { $lb2 = if ($env:LOCALAPPDATA) { $env:LOCALAPPDATA } else { [IO.Path]::GetTempPath() }; [IO.File]::AppendAllText((Join-Path (Join-Path $lb2 'S4C_Tools') 'hub.log'), ((Get-Date).ToString('yyyy-MM-dd HH:mm:ss') + '  hub process is exiting' + [Environment]::NewLine)) } catch {} } | Out-Null } catch {}
while ($listener.IsListening -and -not $quit) {
    try { $ctx = $listener.GetContext() } catch { Write-HubLog ('GetContext failed: ' + $_.Exception.Message); Start-Sleep -Milliseconds 300; continue }
    $req = $ctx.Request; $res = $ctx.Response
    try {
        $path = $req.Url.AbsolutePath
        if ($path -ne '/api/job' -and $path -ne '/api/hub' -and $path -ne '/api/pickresult') { Write-HubLog ('request ' + $req.HttpMethod + ' ' + $path) }
        $q = @{}
        $rq = [string]$req.Url.Query
        if ($rq.StartsWith('?')) { $rq = $rq.Substring(1) }
        foreach ($pair in $rq.Split([char]'&')) {
            if (-not $pair) { continue }
            $eq = $pair.IndexOf('=')
            $k = if ($eq -ge 0) { $pair.Substring(0, $eq) } else { $pair }
            $v = if ($eq -ge 0) { $pair.Substring($eq + 1) } else { '' }
            try { $k = [Uri]::UnescapeDataString($k.Replace('+', ' ')); $v = [Uri]::UnescapeDataString($v.Replace('+', ' ')) } catch { }
            if ($k) { $q[$k] = $v }
        }
        if ($path -eq '/' -or $path -eq '/index.html') {
            $html = [IO.File]::ReadAllText((Join-Path $here 'S4C_Hub.html'), [Text.Encoding]::UTF8).Replace('__S4C_TOKEN__', $token)
            $script:servedSig = Get-FileSig (Join-Path $here 'S4C_Hub.html')
            Send $res 200 'text/html; charset=utf-8' $html $null; continue
        }
        if ($path.StartsWith('/api/') -and $req.Headers['X-S4C'] -ne $token -and $q['t'] -ne $token) { Send $res 403 'text/plain' 'no' $null; continue }
        switch ($path) {
            '/api/state' {
                $day = if ($q['day']) { $q['day'] } else { (Get-Date).ToString('yyyy-MM-dd', $ci) }
                $tl = @(); foreach ($k in $TOOLS.Keys) { $tl += [ordered]@{ file = $k; version = (Get-ToolVersion $k) } }
                $body = [ordered]@{ day = $day; today = (Get-Date).ToString('yyyy-MM-dd', $ci); user = $env:USERNAME; pc = $env:COMPUTERNAME; dir = $here; tools = $tl; hidden = @(Get-HiddenTools); undo = @(Get-UndoFiles); message = (Get-TeamMessage); admin = (Test-Admin); rows = (Get-LogRows $day) }
                Send $res 200 'application/json; charset=utf-8' (ToJson $body) $null
            }
            '/api/days' {
                # files per day for the last 60 days (for the streak); a chapter run through several tools counts once
                $base = if ($env:LOCALAPPDATA) { $env:LOCALAPPDATA } else { [IO.Path]::GetTempPath() }
                $log = Join-Path (Join-Path (Join-Path $base 'S4C_Tools') 'WorkLog') 'worklog.tsv'
                $from = (Get-Date).Date.AddDays(-60).ToString('yyyy-MM-dd', $ci)
                $map = @{}
                if (Test-Path -LiteralPath $log) {
                    foreach ($l in [IO.File]::ReadAllLines($log, [Text.Encoding]::UTF8)) {
                        $c = $l.Split("`t"); if ($c.Count -lt 8 -or [string]::CompareOrdinal($c[0], $from) -lt 0) { continue }
                        $leaf = [IO.Path]::GetFileName($c[4])
                        $k = ([IO.Path]::GetFileNameWithoutExtension($leaf) -replace '(?i)(\s+(Remediated|AltText|Links|Fixed)|_BEFORE_IMBKfix\d*)+$', '').ToLowerInvariant()
                        if (-not $map.ContainsKey($c[0])) { $map[$c[0]] = @{} }
                        $map[$c[0]][$k] = 1
                    }
                }
                $list = @(); foreach ($d in ($map.Keys | Sort-Object)) { $list += [ordered]@{ day = $d; files = $map[$d].Count } }
                Send $res 200 'application/json' (ToJson @{ days = $list }) $null
            }
            '/api/pick' {
                $mode = if ($q['mode'] -eq 'folder') { 'folder' } else { 'file' }
                $tool = [string]$q['tool']
                $flt = if ($PICK_FILTERS.ContainsKey($tool)) { $PICK_FILTERS[$tool] } else { 'Word and PowerPoint files (*.docx;*.pptx)|*.docx;*.pptx' }
                $ttl = if ($mode -eq 'folder') { 'Choose the folder this file is in' } else { 'Choose the file(s) to fix' }
                $id = Start-Pick $mode $flt $ttl
                Send $res 200 'application/json' (ToJson @{ id = $id }) $null
            }
            '/api/pickresult' {
                $pk = $picks[$q['id']]
                if (-not $pk) { Send $res 404 'text/plain' 'no such window' $null; break }
                $done = Test-Path -LiteralPath ($pk.Out + '.done'); $err = ''
                if (-not $done -and $pk.Proc -and $pk.Proc.HasExited) { $done = $true; $err = 'The file window closed unexpectedly.' }
                $files = @()
                if ($done) {
                    if (Test-Path -LiteralPath $pk.Out) { $files = @([IO.File]::ReadAllLines($pk.Out, [Text.Encoding]::UTF8) | Where-Object { $_ }) }
                    if (Test-Path -LiteralPath ($pk.Out + '.err')) { $err = [IO.File]::ReadAllText($pk.Out + '.err') }
                    if ($files.Count -gt 0) {
                        $lf = if ($pk.Mode -eq 'folder') { $files[0] } else { Split-Path -Parent $files[0] }
                        try { [IO.File]::WriteAllText((Get-LastFolderFile), $lf) } catch {}
                    }
                }
                Send $res 200 'application/json; charset=utf-8' (ToJson @{ done = $done; files = $files; error = $err }) $null
            }
            '/api/locate' {
                $items = @(((Read-Body $req) | ConvertFrom-Json) | ForEach-Object { $_ })
                $found = Find-Originals $items
                $out = @(); foreach ($it in $items) { $k = ([string]$it.name).ToLowerInvariant(); $out += [ordered]@{ name = $it.name; path = $(if ($found.ContainsKey($k)) { $found[$k] } else { '' }) } }
                Send $res 200 'application/json; charset=utf-8' (ToJson @{ files = $out }) $null
            }
            '/api/upload' {
                # the file as dropped on the page, written into the folder the person chose (an identical file already there is left alone)
                $leaf = [IO.Path]::GetFileName([string]$q['name']) -replace '[;\\/:*?"<>|]', '_'
                if ($leaf -notmatch '(?i)\.(pptx|docx|xlsx|csv)$') { Send $res 400 'text/plain' 'not a file type these tools use' $null; break }
                $dir = [string]$q['dir']
                if ($dir -and (Test-Path -LiteralPath $dir -PathType Container)) { } else { $dir = Get-OutputDir }
                $dest = Join-Path $dir $leaf
                # always the file as dropped now (an older copy of the same size must not be used); if the old copy is locked it is kept
                $fs = $null; try { $fs = [IO.File]::Create($dest) } catch { $fs = $null }
                if ($fs) { try { $req.InputStream.CopyTo($fs) } finally { $fs.Close() } } else { $null = $req.InputStream.CopyTo([IO.Stream]::Null) }
                Send $res 200 'application/json; charset=utf-8' (ToJson @{ path = $dest }) $null
            }
            '/api/runfiles' {
                $b = (Read-Body $req) | ConvertFrom-Json
                $f = [string]$b.tool
                $allow = @{ 'Word_Fixer.ps1' = @('.docx'); 'SLID_Macro.ps1' = @('.pptx'); 'IMBK_Macro.ps1' = @('.pptx'); 'AltText_Tool.ps1' = @('.pptx', '.docx', '.xlsx', '.csv'); 'Link_Fixer.ps1' = @('.docx', '.pptx'); 'Issue_Fixer.ps1' = @('.pptx', '.docx', '.xlsx'); }
                if (-not $TOOLS.Contains($f) -or -not $allow.ContainsKey($f)) { Send $res 400 'text/plain' 'this tool does not take chosen files' $null; break }
                $ok = @($b.files | Where-Object { $_ -and ($_.IndexOf(';') -lt 0) -and (Test-Path -LiteralPath $_ -PathType Leaf) -and ($allow[$f] -contains [IO.Path]::GetExtension($_).ToLowerInvariant()) })
                if ($ok.Count -eq 0) { Send $res 400 'text/plain' 'no usable files' $null; break }
                $badZip = $null; $skipped = @(); $skippedWhy = @(); $good = @()
                foreach ($zf in $ok) {
                    if ($zf -match '(?i)\.(pptx|docx|xlsx)$') {
                        $za = $null; $zs = $null
                        try { Add-Type -AssemblyName System.IO.Compression -ErrorAction SilentlyContinue; Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue; $zs = [IO.File]::Open($zf, 'Open', 'Read', 'ReadWrite'); $za = New-Object System.IO.Compression.ZipArchive($zs, [System.IO.Compression.ZipArchiveMode]::Read); $good += $zf }
                        catch { $skipped += $zf; $skippedWhy += $_.Exception.Message; if (-not $badZip) { $badZip = [IO.Path]::GetFileName($zf); $badWhy = $_.Exception.Message } }
                        finally { if ($za) { $za.Dispose() }; if ($zs) { $zs.Dispose() } }
                    } else { $good += $zf }
                }
                # one damaged file must not stop the others: they are skipped and named; Alt Text and Issues Fix work on one file, so they still stop
                if ($skipped.Count -gt 0 -and ($good.Count -eq 0 -or $f -eq 'AltText_Tool.ps1' -or $f -eq 'Issue_Fixer.ps1')) { Send $res 400 'text/plain' ($badZip + ' could not be opened (' + $badWhy + '). It may be damaged, still open in Office, or not a real Office file - close it, open it in Office, save it again and retry.') $null; break }
                $ok = @($good)
                $envs = @{}; $jobFiles = $ok
                if ($f -eq 'Word_Fixer.ps1' -and ([string]$b.format) -match '^(AUTO|LOUT|LOUT2|LPxx|LPLN|EXLP|SESx|DCxx|STD|LEARN|LEARNSAVE)$') { $envs['WF_FORMAT'] = [string]$b.format }
                if ($f -eq 'AltText_Tool.ps1') {
                    $pp = @($ok | Where-Object { $_.ToLowerInvariant().EndsWith('.pptx') -or $_.ToLowerInvariant().EndsWith('.docx') }); $xx = @($ok | Where-Object { $_.ToLowerInvariant().EndsWith('.xlsx') }); $cc = @($ok | Where-Object { $_.ToLowerInvariant().EndsWith('.csv') })
                    if ($pp.Count -eq 0 -or $xx.Count -eq 0) { Send $res 400 'text/plain' 'Alt Text Tool needs the deck (.pptx) or Word file (.docx) and the Excel file (.xlsx)' $null; break }
                    $envs['ALTMATCH_PPTX'] = $pp[0]; $envs['ALTMATCH_XLSX'] = $xx[0]
                    if ($cc.Count -gt 0) { $envs['ALTMATCH_MODE'] = '2'; $envs['ALTMATCH_MAP'] = $cc[0] } else {
                        $envs['ALTMATCH_MODE'] = '1'; $chap = [string]$b.chapter
                        # the tool runs hidden here, so it cannot ask for the chapter number: it is taken from the file name (for example ..._CH28.pptx -> 28)
                        if (-not $chap -and -not $pp[0].ToLowerInvariant().EndsWith('.docx')) { $chap = [regex]::Match([IO.Path]::GetFileNameWithoutExtension($pp[0]), '(\d{1,2})(?=\D*$)').Value }
                        if (-not $chap -and -not $pp[0].ToLowerInvariant().EndsWith('.docx')) { Send $res 400 'text/plain' 'Alt Text Tool needs the chapter number: put it in the deck file name (for example ..._CH05.pptx) and add the file again' $null; break }
                        $envs['ALTMATCH_CHAPTER'] = $chap
                    }
                    $jobFiles = @($pp[0])
                }
                if ($f -eq 'Issue_Fixer.ps1') {
                    $pp = @($ok | Where-Object { $_.ToLowerInvariant().EndsWith('.pptx') -or $_.ToLowerInvariant().EndsWith('.docx') }); $xx = @($ok | Where-Object { $_.ToLowerInvariant().EndsWith('.xlsx') })
                    $isWord = ($pp.Count -gt 0 -and $pp[0].ToLowerInvariant().EndsWith('.docx'))
                    $ln = @($b.lines | Where-Object { $_ -and $_.cond -and ($isWord -or $_.slides) })
                    if ($isWord) { $xx = @() }
                    if ($pp.Count -eq 0 -or ($xx.Count -eq 0 -and $ln.Count -eq 0)) { Send $res 400 'text/plain' 'Issues Fix needs the PowerPoint or Word file and the issues typed in' $null; break }
                    $envs['IF_PPTX'] = $pp[0]; $jobFiles = @($pp[0])
                    if ($xx.Count -gt 0) { $envs['IF_XLSX'] = $xx[0] }
                    else {
                        $lf = Join-Path ([IO.Path]::GetTempPath()) ('s4c_issue_lines_' + [guid]::NewGuid().ToString('N') + '.json')
                        [IO.File]::WriteAllText($lf, (ConvertTo-Json -InputObject @($ln | ForEach-Object { @{ slides = [string]$_.slides; cond = [string]$_.cond; note = [string]$_.note } }) -Depth 4), (New-Object Text.UTF8Encoding($false)))
                        $envs['IF_LINES'] = $lf
                    }
                }
                $id = Start-Job2 $f $true $jobFiles $envs $(if ($f -eq 'AltText_Tool.ps1' -or $f -eq 'Issue_Fixer.ps1') { 1 } else { $jobFiles.Count })
                Send $res 200 'application/json' (ToJson @{ id = $id; skipped = @($skipped); skippedWhy = @($skippedWhy) }) $null
            }
            '/api/learned' {
                # what the Word tool has learned from the person's changes (S4C_Learned.local.json, this PC only): see it, forget it, turn it off or on
                $b = $null; try { $b = (Read-Body $req) | ConvertFrom-Json } catch { }
                $lpath = Join-Path $here 'S4C_Learned.local.json'
                $act = if ($b) { ([string]$b.action).ToLowerInvariant() } else { '' }
                try {
                    if ($act -eq 'clear') { if (Test-Path -LiteralPath $lpath) { Remove-Item -LiteralPath $lpath -Force } }
                    elseif ($act -eq 'off' -or $act -eq 'on') {
                        $o = $null; if (Test-Path -LiteralPath $lpath) { try { $o = (Get-Content -LiteralPath $lpath -Raw -Encoding UTF8) | ConvertFrom-Json } catch { } }
                        if (-not $o) { $o = [pscustomobject]@{ version = 1; off = $false; rules = [pscustomobject]@{}; saves = 0; updated = '' } }
                        $o.off = ($act -eq 'off')
                        [IO.File]::WriteAllText($lpath, (ConvertTo-Json -InputObject $o -Depth 6), (New-Object Text.UTF8Encoding($false)))
                    }
                } catch { Write-HubLog ('learned: ' + $_.Exception.Message) }
                $sure = 0; $seen = 0; $saves = 0; $off = $false
                if (Test-Path -LiteralPath $lpath) {
                    try {
                        $o = (Get-Content -LiteralPath $lpath -Raw -Encoding UTF8) | ConvertFrom-Json
                        $off = [bool]$o.off; $saves = [int]$o.saves
                        foreach ($pr in $o.rules.PSObject.Properties) {
                            $tot = 0; $bc = 0
                            foreach ($qq in $pr.Value.PSObject.Properties) { $tot += [int]$qq.Value; if ($qq.Name -ne 'K' -and [int]$qq.Value -gt $bc) { $bc = [int]$qq.Value } }
                            if ($bc -gt 0) { $seen++ }
                            if ($bc -ge 3 -and ($bc * 4) -ge ($tot * 3)) { $sure++ }
                        }
                    } catch { }
                }
                Send $res 200 'application/json; charset=utf-8' (ToJson @{ ok = $true; sure = $sure; seen = $seen; saves = $saves; off = $off }) $null
            }
            '/api/manual' {
                # "Remediate manually": nothing is fixed and nothing is written here. The copy "<name> Remediated.docx" is made by the first save.
                # fresh = originals to start again from although a remediated copy exists (the earlier copy is kept by the first save)
                $b = $null; try { $b = (Read-Body $req) | ConvertFrom-Json } catch { }
                $fresh = @($b.fresh | Where-Object { $_ }); $out = @(); $seenOut = @{}
                foreach ($f in @($b.files | Where-Object { $_ })) {
                    $full = $null; try { $full = [IO.Path]::GetFullPath([string]$f) } catch { }
                    if (-not $full -or $full -notmatch '(?i)\.docx$' -or -not (Test-Path -LiteralPath $full -PathType Leaf)) { $out += [ordered]@{ name = [IO.Path]::GetFileName([string]$f); src = [string]$f; error = 'The file was not found. Add it again.' }; continue }
                    $leaf = [IO.Path]::GetFileName($full); $za = $null; $zs = $null; $why = ''
                    try {
                        Add-Type -AssemblyName System.IO.Compression -ErrorAction SilentlyContinue
                        $zs = [IO.File]::Open($full, 'Open', 'Read', 'ReadWrite'); $za = New-Object System.IO.Compression.ZipArchive($zs, [System.IO.Compression.ZipArchiveMode]::Read)
                        if (-not $za.GetEntry('word/document.xml')) { $why = 'This is not a Word document.' }
                    } catch { $why = 'It could not be opened. It may be damaged or not a real Word file: open it in Word, save it again and retry.' }
                    finally { if ($za) { $za.Dispose() }; if ($zs) { $zs.Dispose() } }
                    if ($why) { $out += [ordered]@{ name = $leaf; src = $full; error = $why }; continue }
                    $stem = [IO.Path]::GetFileNameWithoutExtension($full); $state = 'new'
                    if ($stem -match '(?i) (Remediated|Fixed)( \(\d+\))?$') { $cp = $full; $state = 'copy'; [void]$script:ManualFrom.Remove($cp) }
                    else {
                        $cp = Join-Path ([IO.Path]::GetDirectoryName($full)) ($stem + ' Remediated.docx')
                        if ((Test-Path -LiteralPath $cp -PathType Leaf) -and $fresh -notcontains [string]$f -and $fresh -notcontains $full) { $state = 'exists'; [void]$script:ManualFrom.Remove($cp) }
                        else { $script:ManualFrom[$cp] = $full; if (Test-Path -LiteralPath $cp -PathType Leaf) { $state = 'fresh' } }
                    }
                    if ($seenOut.ContainsKey($cp)) { continue }; $seenOut[$cp] = $true
                    [void]$script:EditAllowed.Add($cp)
                    $when = ''; if ($state -eq 'exists') { try { $when = (Get-Item -LiteralPath $cp).LastWriteTime.ToString('d MMM, HH:mm', $ci) } catch { } }
                    $out += [ordered]@{ name = $leaf; src = $full; out = $cp; state = $state; when = $when }
                }
                Send $res 200 'application/json; charset=utf-8' (ToJson @{ files = @($out) }) $null
            }
            '/api/wfedit' {
                # "Edit list levels" / "Fix": the Word tool lists the lines of a remediated file or applies the person's changes to it (only files this page just saved)
                $b = $null; try { $b = (Read-Body $req) | ConvertFrom-Json } catch { }
                $mode = if ($b) { ([string]$b.mode).ToUpperInvariant() } else { '' }
                $full = $null; try { $full = [IO.Path]::GetFullPath([string]$b.file) } catch { }
                $from = if ($full -and $script:ManualFrom.ContainsKey($full)) { $script:ManualFrom[$full] } else { '' }     # manual work, nothing saved yet: the original is read
                if ($from -and -not (Test-Path -LiteralPath $from -PathType Leaf)) { Send $res 200 'application/json; charset=utf-8' (ToJson @{ ok = $false; error = 'The original file is not there any more. Choose it again.' }) $null; break }
                if (-not $full -or -not $script:EditAllowed.Contains($full) -or (-not $from -and -not (Test-Path -LiteralPath $full -PathType Leaf))) { Send $res 400 'application/json; charset=utf-8' (ToJson @{ ok = $false; error = 'This file was not saved by this page, so it cannot be edited here.' }) $null; break }
                if ($mode -eq 'UNDO' -and [string]$b.backup -eq '*original') {
                    # the first manual save is taken back: the copy it made goes away and the page shows the original again
                    if (-not $script:ManualMade.ContainsKey($full) -or -not (Test-Path -LiteralPath $script:ManualMade[$full] -PathType Leaf)) { Send $res 400 'application/json; charset=utf-8' (ToJson @{ ok = $false; error = 'The earlier copy was not found.' }) $null; break }
                    try { Remove-Item -LiteralPath $full -Force -ErrorAction Stop; $script:ManualFrom[$full] = $script:ManualMade[$full]; [void]$script:ManualMade.Remove($full); Send $res 200 'application/json; charset=utf-8' (ToJson @{ ok = $true }) $null } catch { Send $res 200 'application/json; charset=utf-8' (ToJson @{ ok = $false; error = 'The remediated copy is open in Word. Close it there, then try again.' }) $null }
                    break
                }
                if ($mode -eq 'UNDO') {
                    $bk = $null; try { $bk = [IO.Path]::GetFullPath([string]$b.backup) } catch { }
                    if (-not $bk -or [IO.Path]::GetDirectoryName($bk) -ne [IO.Path]::GetDirectoryName($full) -or ([IO.Path]::GetFileName($bk) -notlike '* (before level edits*).docx') -or -not (Test-Path -LiteralPath $bk -PathType Leaf)) { Send $res 400 'application/json; charset=utf-8' (ToJson @{ ok = $false; error = 'The earlier copy was not found.' }) $null; break }
                    try { Copy-Item -LiteralPath $bk -Destination $full -Force; if ($script:ManualMade.ContainsKey($full)) { $script:ManualFrom[$full] = $script:ManualMade[$full]; [void]$script:ManualMade.Remove($full) }; Send $res 200 'application/json; charset=utf-8' (ToJson @{ ok = $true }) $null } catch { Send $res 200 'application/json; charset=utf-8' (ToJson @{ ok = $false; error = $_.Exception.Message }) $null }
                    break
                }
                if ($mode -ne 'OUTLINE' -and $mode -ne 'APPLY') { Send $res 400 'text/plain' 'bad mode' $null; break }
                $ef = $null
                if ($mode -eq 'APPLY') {
                    $ef = Join-Path ([IO.Path]::GetTempPath()) ('s4c_edits_' + [guid]::NewGuid().ToString('N') + '.json')
                    [IO.File]::WriteAllText($ef, (ConvertTo-Json -InputObject @{ edits = @($b.edits) } -Depth 6), (New-Object Text.UTF8Encoding($false)))
                }
                $lg = Join-Path ([IO.Path]::GetTempPath()) ('s4c_wfedit_' + [guid]::NewGuid().ToString('N') + '.log')
                $oj = $lg + '.json'; $env:WF_OUT_JSON = $oj
                $env:WF_FORMAT = $mode; $env:WF_FILES = $(if ($from) { $from } else { $full }); if ($from) { $env:WF_MANUAL_SRC = '1'; if ($mode -eq 'APPLY') { $env:WF_MANUAL_OUT = $full } }; $env:S4C_AUTO = '1'; if ($ef) { $env:WF_EDITS = $ef }
                if ($mode -eq 'OUTLINE' -and $b.extra) { $env:WF_EXTRA = (@($b.extra | Where-Object { "$_" -match '^\d+$' }) -join ',') }
                $outLine = $null
                try {
                    $sp = @{ FilePath = $exe; ArgumentList = ('-NoProfile -ExecutionPolicy Bypass -File "' + (Join-Path $here 'Word_Fixer.ps1') + '"'); RedirectStandardOutput = $lg; RedirectStandardError = ($lg + '.err'); PassThru = $true }
                    if (-not ($PSVersionTable.PSEdition -eq 'Core' -and -not $IsWindows)) { $sp['WindowStyle'] = 'Hidden' }
                    $pr = Start-Process @sp
                    if (-not $pr.WaitForExit(1800000)) { try { $pr.Kill() } catch { } }
                    foreach ($ln in ([IO.File]::ReadAllLines($lg, [Text.Encoding]::UTF8))) { if ($ln -match '^(Outline|Applied|Failed):\s*(.*)$') { $outLine = @{ k = $Matches[1]; v = $Matches[2] } } }
                    if ($outLine -and $outLine.k -ne 'Failed' -and (Test-Path -LiteralPath $oj)) { $outLine.v = [IO.File]::ReadAllText($oj, [Text.Encoding]::UTF8) }
                } catch { Write-HubLog ('wfedit: ' + $_.Exception.Message) }
                Remove-Item Env:WF_FORMAT, Env:WF_FILES, Env:S4C_AUTO, Env:WF_EDITS, Env:WF_EXTRA, Env:WF_OUT_JSON, Env:WF_MANUAL_SRC, Env:WF_MANUAL_OUT -ErrorAction SilentlyContinue
                Remove-Item -LiteralPath $lg, ($lg + '.err'), $oj -ErrorAction SilentlyContinue; if ($ef) { Remove-Item -LiteralPath $ef -ErrorAction SilentlyContinue }
                # the first save made the copy: from now on the page works on that copy
                if ($mode -eq 'APPLY' -and $outLine -and $outLine.k -eq 'Applied' -and $outLine.v -match '^\{"ok":true' -and (Test-Path -LiteralPath $full -PathType Leaf)) { if ($from) { [void]$script:ManualFrom.Remove($full); $script:ManualMade[$full] = $from } else { [void]$script:ManualMade.Remove($full) } }
                if (-not $outLine) { Send $res 200 'application/json; charset=utf-8' (ToJson @{ ok = $false; error = 'The Word tool did not answer. Try again.' }) $null }
                elseif ($outLine.k -eq 'Failed') { Send $res 200 'application/json; charset=utf-8' (ToJson @{ ok = $false; error = $outLine.v }) $null }
                else { Send $res 200 'application/json; charset=utf-8' $outLine.v $null }
            }
            '/api/stop' {
                # ends a tool that is waiting for the person to finish in its review page
                $j = $jobs[$q['id']]
                if ($j -and $j.Tool -and -not $j.Tool.HasExited -and $j.Tool.Id -eq 0) { try { $j.Tool.Stop() } catch {} }
                elseif ($j -and $j.Tool -and -not $j.Tool.HasExited) {
                    # stop only the tool running inside the wrapper, so the wrapper still runs the integrity check
                    $kids = @(); try { $kids = @(Get-CimInstance Win32_Process -Filter ('ParentProcessId=' + $j.Tool.Id) -ErrorAction Stop) } catch { }
                    if ($kids.Count -gt 0) { foreach ($kp in $kids) { try { & taskkill.exe /PID $kp.ProcessId /T /F 2>&1 | Out-Null } catch { } } }
                    else { try { & taskkill.exe /PID $j.Tool.Id /T /F 2>&1 | Out-Null } catch { try { Stop-Process -Id $j.Tool.Id -Force } catch {} } }
                }
                Send $res 200 'application/json' '{}' $null
            }
            '/api/integrity' {
                # the integrity report written next to a fixed file, read for the page (only the Issue / Integrity report sheets)
                $p = [string]$q['path']; $okk = $false
                try {
                    $full = [IO.Path]::GetFullPath($p)
                    if ($full -match '(?i) Integrity Report\.xlsx$' -and (Test-Path -LiteralPath $full -PathType Leaf)) { Send $res 200 'application/json; charset=utf-8' (ToJson (Read-XlsxRows $full)) $null; $okk = $true }
                } catch {}
                if (-not $okk) { Send $res 404 'text/plain' 'not found' $null }
            }
            '/api/getfile' {
                # sends back a finished file from the S4C Output folder, so the page can save it into the folder the person chose in the browser
                $p = [string]$q['path']; $ok = $false
                try {
                    $full = [IO.Path]::GetFullPath($p); $root = [IO.Path]::GetFullPath((Get-OutputDir)).TrimEnd('\', '/') + [IO.Path]::DirectorySeparatorChar
                    if ((($full.StartsWith($root, [StringComparison]::OrdinalIgnoreCase) -and $full -match '(?i)\.(pptx|docx|xlsx|csv)$') -or $full -match '(?i) (Issue|Integrity) Report\.xlsx$') -and (Test-Path -LiteralPath $full -PathType Leaf)) { Send $res 200 'application/octet-stream' ([IO.File]::ReadAllBytes($full)) $null; $ok = $true }
                } catch {}
                if (-not $ok) { Send $res 404 'text/plain' 'not found' $null }
            }
            '/api/health' {
                try { Send $res 200 'application/json; charset=utf-8' (ToJson ([ordered]@{ checks = @(Get-HealthChecks) })) $null }
                catch { Write-HubLog ('health check failed: ' + $_.Exception.Message); Send $res 500 'text/plain' 'The health check could not run.' $null }
            }
            '/api/admin' {
                if (-not (Test-Admin)) { Send $res 403 'text/plain' 'not an admin PC' $null; break }
                $sd = Get-StateDir
                switch ([string]$q['what']) {
                    'info' { Send $res 200 'application/json; charset=utf-8' (ToJson ([ordered]@{ stateDir = $sd; workLogDir = (Join-Path $sd 'WorkLog'); hubLog = (Join-Path $sd 'hub.log'); hidden = @(Get-HiddenTools) })) $null }
                    'log' {
                        $lf = Join-Path $sd 'hub.log'; $txt = ''
                        if (Test-Path -LiteralPath $lf) { $ln = @([IO.File]::ReadAllLines($lf)); $txt = (($ln | Select-Object -Last 300) -join "`n") }
                        Send $res 200 'text/plain; charset=utf-8' $txt $null
                    }
                    'save' {
                        $b = (Read-Body $req) | ConvertFrom-Json
                        $names = @(@($b.hiddenTools) | ForEach-Object { [string]$_ } | Where-Object { $_ -match '^[A-Za-z0-9_]+\.ps1$' -and $TOOLS.Contains($_) } | Select-Object -Unique)
                        $mt = ([string]$b.message.text -replace '[\x00-\x08\x0B\x0C\x0E-\x1F]', '').Trim(); if ($mt.Length -gt 300) { $mt = $mt.Substring(0, 300) }
                        $mu = [string]$b.message.until; if ($mu -notmatch '^\d{4}-\d{2}-\d{2}$') { $mu = '' }
                        $ms = if ([string]$b.message.style -eq 'important') { 'important' } else { 'info' }
                        $o = [ordered]@{ hiddenTools = $names; message = [ordered]@{ text = $mt; style = $ms; until = $mu }; updated = (Get-Date).ToString('yyyy-MM-dd HH:mm', $ci) }
                        $json = ConvertTo-Json $o -Depth 4
                        [IO.File]::WriteAllText($cfgFile, $json, (New-Object Text.UTF8Encoding($false)))
                        Send $res 200 'application/json; charset=utf-8' (ToJson ([ordered]@{ hidden = $names; file = ($json + "`r`n") })) $null
                    }
                    default { Send $res 400 'text/plain' 'unknown' $null }
                }
            }
            '/api/reportview' {
                $p = [string]$q['path']
                if ($p -and (Test-LoggedPath $p) -and $p -match '(?i)\.xlsx$') {
                    try { Send $res 200 'application/json; charset=utf-8' (ToJson ([ordered]@{ sheets = @(Read-ReportSheets ([IO.Path]::GetFullPath($p))) })) $null }
                    catch { Write-HubLog ('report view failed: ' + $_.Exception.Message); Send $res 500 'text/plain' 'The report could not be read.' $null }
                } else { Send $res 404 'text/plain' 'not found' $null }
            }
            '/api/openfile' {
                $p = [string]$q['path']
                if ($p -and (Test-LoggedPath $p)) { try { Start-Process -FilePath ([IO.Path]::GetFullPath($p)) } catch { Write-HubLog ('open file failed: ' + $_.Exception.Message) } }
                Send $res 200 'application/json' '{}' $null
            }
            '/api/openfile' {
                # opens a report Excel on this PC (only the Issue / Integrity report files)
                $p = [string]$q['path']
                try { $full = [IO.Path]::GetFullPath($p); if ($full -match '(?i) (Issue|Integrity) Report\.xlsx$' -and (Test-Path -LiteralPath $full -PathType Leaf)) { Start-Process -FilePath $full } } catch { }
                Send $res 200 'application/json' '{}' $null
            }
            '/api/openfolder' {
                $p = [string]$q['path']
                if ($p -and (Test-Path -LiteralPath $p)) { Show-InExplorer $p }
                Send $res 200 'application/json' '{}' $null
            }
            '/api/run' {
                $f = $q['tool']; if (-not $TOOLS.Contains($f)) { Send $res 400 'text/plain' 'unknown tool' $null; break }
                $id = Start-Job2 $f ($q['launch'] -ne '0') @() @{} 0 ($q['check'] -eq '1')
                Send $res 200 'application/json' (ToJson @{ id = $id }) $null
            }
            '/api/job' {
                $j = $jobs[$q['id']]
                if (-not $j) { Send $res 404 'text/plain' 'no job' $null; break }
                Step-Job $j
                $body = [ordered]@{ id = $j.Id; tool = $j.File; state = $j.State; update = $j.Status; version = (Get-ToolVersion $j.File) }
                if ($j.Files -and $j.Files.Count -gt 0) { $body['progress'] = (Get-JobProgress $j) }
                Send $res 200 'application/json' (ToJson $body) $null
            }
            '/api/delete' {
                # removes ONE chapter (all its tool runs) from this person's work log for the day; the removed lines are kept so it can be undone
                $base = if ($env:LOCALAPPDATA) { $env:LOCALAPPDATA } else { [IO.Path]::GetTempPath() }
                $dir = Join-Path (Join-Path $base 'S4C_Tools') 'WorkLog'; $log = Join-Path $dir 'worklog.tsv'; $trash = Join-Path $dir 'worklog.deleted.tsv'
                $day = $q['day']; $key = ([string]$q['key']).ToLowerInvariant(); $removed = 0
                if ($day -and $key -and (Test-Path -LiteralPath $log)) {
                    $keep = New-Object System.Collections.Generic.List[string]; $gone = New-Object System.Collections.Generic.List[string]
                    foreach ($l in [IO.File]::ReadAllLines($log, [Text.Encoding]::UTF8)) {
                        $c = $l.Split("`t"); $hit = $false
                        if ($c.Count -ge 8 -and $c[0] -eq $day) {
                            $leaf = [IO.Path]::GetFileName($c[4])
                            $k = (([IO.Path]::GetFileNameWithoutExtension($leaf) -replace '(?i)(\s+(Remediated|AltText|Links|Fixed)|_BEFORE_IMBKfix\d*)+$', '') + [IO.Path]::GetExtension($leaf)).ToLowerInvariant()
                            if ($k -eq $key) { $hit = $true }
                        }
                        if ($hit) { $gone.Add($l) } else { $keep.Add($l) }
                    }
                    if ($gone.Count) {
                        Copy-Item -LiteralPath $log -Destination (Join-Path $dir 'worklog.backup.tsv') -Force
                        [IO.File]::WriteAllLines($trash, $gone.ToArray(), (New-Object Text.UTF8Encoding($false)))
                        [IO.File]::WriteAllLines($log, $keep.ToArray(), (New-Object Text.UTF8Encoding($false)))
                        $removed = $gone.Count
                    }
                }
                Send $res 200 'application/json; charset=utf-8' (ToJson ([ordered]@{ removed = $removed })) $null
            }
            '/api/prefs' {
                $base = if ($env:LOCALAPPDATA) { $env:LOCALAPPDATA } else { [IO.Path]::GetTempPath() }
                $pd = Join-Path $base 'S4C_Tools'; if (-not (Test-Path -LiteralPath $pd)) { [void](New-Item -ItemType Directory -Path $pd -Force) }
                $pf = Join-Path $pd 'prefs.json'
                if ($req.HttpMethod -eq 'POST') {
                    $b = Read-Body $req
                    try { $null = $b | ConvertFrom-Json; [IO.File]::WriteAllText($pf, $b, (New-Object Text.UTF8Encoding($false))) } catch {}
                    Send $res 200 'application/json; charset=utf-8' '{"ok":true}' $null
                } else {
                    $txt = '{}'; try { if (Test-Path -LiteralPath $pf) { $txt = [IO.File]::ReadAllText($pf, [Text.Encoding]::UTF8); if (-not $txt.Trim()) { $txt = '{}' } } } catch {}
                    Send $res 200 'application/json; charset=utf-8' $txt $null
                }
            }
            '/api/undelete' {
                $base = if ($env:LOCALAPPDATA) { $env:LOCALAPPDATA } else { [IO.Path]::GetTempPath() }
                $dir = Join-Path (Join-Path $base 'S4C_Tools') 'WorkLog'; $log = Join-Path $dir 'worklog.tsv'; $trash = Join-Path $dir 'worklog.deleted.tsv'; $back = 0
                if (Test-Path -LiteralPath $trash) {
                    $lines = [IO.File]::ReadAllLines($trash, [Text.Encoding]::UTF8)
                    if ($lines.Count) { [IO.File]::AppendAllLines($log, $lines, (New-Object Text.UTF8Encoding($false))); $back = $lines.Count }
                    Remove-Item -LiteralPath $trash -Force -ErrorAction SilentlyContinue
                }
                Send $res 200 'application/json; charset=utf-8' (ToJson ([ordered]@{ restored = $back })) $null
            }
            '/api/report' {
                $day = [datetime]::ParseExact($q['day'], 'yyyy-MM-dd', $ci)
                $dir = Join-Path ([IO.Path]::GetTempPath()) ('s4c_rep_' + [guid]::NewGuid().ToString('N').Substring(0, 8))
                [void](New-Item -ItemType Directory -Path $dir -Force)
                $env:S4C_REPORT_DATE = $day.ToString('dd-MM-yyyy', $ci); $env:S4C_REPORT_DIR = $dir
                if ($q['titles']) { $env:S4C_REPORT_TITLES = $q['titles'] } else { Remove-Item Env:S4C_REPORT_TITLES -ErrorAction SilentlyContinue }
                if ($q['name']) { $env:S4C_REPORT_NAME = $q['name'] } else { Remove-Item Env:S4C_REPORT_NAME -ErrorAction SilentlyContinue }
                & $exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $here 'S4C_Report.ps1') | Out-Null
                Remove-Item Env:S4C_REPORT_DATE, Env:S4C_REPORT_DIR, Env:S4C_REPORT_NAME, Env:S4C_REPORT_TITLES -ErrorAction SilentlyContinue
                $rf = Get-ChildItem -LiteralPath $dir -Filter '*.txt' | Select-Object -First 1
                if (-not $rf) { Send $res 500 'text/plain' 'The report could not be made.' $null; break }
                $bytes = [IO.File]::ReadAllBytes($rf.FullName)
                Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction SilentlyContinue
                Send $res 200 'text/plain; charset=utf-8' $bytes $rf.Name
            }
            '/api/undoupdate' {
                $f = [string]$q['file']; $pd = Join-Path $here '_previous'; $src = Join-Path $pd $f
                if (-not (Get-UndoFiles).Contains($f) -or -not (Test-Path -LiteralPath $src -PathType Leaf)) { Send $res 400 'text/plain' 'there is no previous copy of this file' $null; break }
                try { Copy-Item -LiteralPath $src -Destination (Join-Path $here $f) -Force; Remove-Item -LiteralPath $src -Force; Write-HubLog ('update undone: ' + $f); Send $res 200 'application/json' (ToJson @{ ok = $true; file = $f; hub = ($f -like 'S4C_Hub.*') }) $null }
                catch { Send $res 500 'text/plain' ('could not put the previous copy back: ' + $_.Exception.Message) $null }
            }
            '/api/updateall' {
                Start-UpdateAll ($q['mode'] -eq 'check')
                Send $res 200 'application/json' '{}' $null
            }
            '/api/updateallstatus' {
                # done only when the tools AND the page files (the hub itself) have been checked
                $done = (-not $script:allProc) -or $script:allProc.HasExited
                $list = @()
                if ($done -and $script:allProc -and $null -eq $script:allText) {
                    $script:allText = ''
                    try { if (Test-Path -LiteralPath $script:allOut) { $script:allText = [IO.File]::ReadAllText($script:allOut) } } catch { Write-HubLog ('update: ' + $_.Exception.Message) }
                    try { $et = [IO.File]::ReadAllText($script:allOut + '.err'); if ($et.Trim()) { Write-HubLog ('update errors: ' + $et.Trim()) } } catch {}
                    Write-HubLog ('update: finished')
                }
                if ($done -and $script:allText) {
                    $txt = $script:allText
                    foreach ($blk in ($txt -split '(?m)^### ')) {
                        if (-not $blk.Trim()) { continue }
                        $nl = $blk.IndexOf("`n"); if ($nl -lt 0) { continue }
                        $file = $blk.Substring(0, $nl).Trim()
                        if (-not $TOOLS.Contains($file)) { continue }
                        $st = Read-Status $blk.Substring($nl + 1)
                        $list += [ordered]@{ file = $file; name = $TOOLS[$file].Name; status = $st.status; message = $st.message }
                    }
                }
                $hub = $null
                if ($done) {
                    $hl = @(); try { if (Test-Path -LiteralPath $selfStatus) { $hl = @([IO.File]::ReadAllText($selfStatus).Split("`n") | ForEach-Object { $_.Trim() } | Where-Object { $_ }) } } catch {}
                    $hv = ''; try { $hv = [regex]::Match([IO.File]::ReadAllText((Join-Path $here 'S4C_Hub.html')), 'name="s4c-hub-version" content="([0-9.]+)"').Groups[1].Value } catch {}
                    $avail = @($hl | Where-Object { $_ -like 'available: S4C_*' } | ForEach-Object { $_.Substring(11) })
                    $didUpd = @($hl | Select-Object -Skip 1 | Where-Object { $_ -like 'S4C_*' -and $_ -notlike 'S4C_Config*' })
                    $next = ''; foreach ($x in ($avail + $didUpd)) { if ($x -match '^S4C_Hub\.html .+ -> (\d[\d.]*)$') { $next = $Matches[1] } }
                    $why = ''; foreach ($x in $hl) { if ($x -like 'reason: *') { $why = $x.Substring(8) } }
                    $didUpd = @($didUpd | Where-Object { $_ -notlike 'reason: *' })
                    $hst = if ($hl.Count -eq 0) { 'unknown' } elseif ($hl[0] -eq 'offline') { 'offline' } elseif ($avail.Count) { 'available' } elseif ($didUpd.Count) { 'updated' } else { 'latest' }
                    if ($hst -ne 'latest') { Write-HubLog ('update: hub ' + $hst + ' ' + ($hl -join ' | ')) }
                    $nowVer = Get-HubVer
                    $hub = [ordered]@{ status = $hst; reason = $why; version = $hv; next = $next; files = @($avail + $didUpd); restart = [bool](Test-Path -LiteralPath ($PSCommandPath + '.new')) -or [bool]($startSig -and (Get-FileSig $PSCommandPath) -ne $startSig); htmlChanged = [bool]($script:servedSig -and (Get-FileSig (Join-Path $here 'S4C_Hub.html')) -ne $script:servedSig); canRestart = ($env:S4C_FROM_CMD -eq '1') }
                }
                Send $res 200 'application/json' (ToJson ([ordered]@{ done = $done; tools = $list; hub = $hub })) $null
            }
            '/api/hub' {
                $done = (-not $selfProc) -or $selfProc.HasExited
                $st = ''; $upd = @()
                if ($done -and (Test-Path -LiteralPath $selfStatus)) { $lines = [IO.File]::ReadAllText($selfStatus).Split("`n") | Where-Object { $_ }; if ($lines) { $st = $lines[0]; $upd = @($lines | Select-Object -Skip 1) } }
                $hv = [regex]::Match([IO.File]::ReadAllText((Join-Path $here 'S4C_Hub.html')), 'name="s4c-hub-version" content="([0-9.]+)"').Groups[1].Value
                $nowVer = Get-HubVer; $need = [bool](Test-Path -LiteralPath ($PSCommandPath + '.new')) -or [bool]($startSig -and (Get-FileSig $PSCommandPath) -ne $startSig); $hc = [bool]($script:servedSig -and (Get-FileSig (Join-Path $here 'S4C_Hub.html')) -ne $script:servedSig)
                Send $res 200 'application/json' (ToJson ([ordered]@{ done = $done; status = $st; updated = $upd; version = $hv; restart = $need; htmlChanged = $hc; canRestart = ($env:S4C_FROM_CMD -eq '1') })) $null
            }
            '/api/restart' {
                # applies an update of this program: it ends with code 75 and the launcher starts it again on the same address
                if ($env:S4C_FROM_CMD -ne '1') { Send $res 409 'text/plain' 'cannot restart from here' $null; break }
                try { [IO.File]::WriteAllText($resumeFile, ([string]$port + '|' + $token)) } catch { Send $res 500 'text/plain' 'cannot restart' $null; break }
                Send $res 200 'application/json' '{}' $null; $script:restart = $true; $quit = $true
            }
            '/api/quit' { Send $res 200 'text/plain' 'bye' $null; try { Remove-Item -LiteralPath $resumeFile -Force -ErrorAction SilentlyContinue } catch {}; $quit = $true }
            default { Send $res 404 'text/plain' 'not found' $null }
        }
    } catch {
        try { Send $res 500 'text/plain' $_.Exception.Message $null } catch {}
    }
}
Write-HubLog ('hub loop ended, quit=' + $quit + ', listening=' + $listener.IsListening)
$listener.Stop()
if ($script:restart) { exit 75 }
