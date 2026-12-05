# S4C SELFUPDATE SCRIPT - keeps the S4C Tools page files up to date from the 'updated-hub' branch on GitHub.
# S4C-FILE-VERSION: 5.1
# Started in the background by S4C_Hub.ps1. A file is replaced whenever the copy on GitHub is different from the copy on this PC
# (no version number needed) and the downloaded file is complete. The tool scripts are not touched here (each tool is checked when it is run).
param([switch]$CheckOnly)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 } catch {}
$bases = @(
    'https://raw.githubusercontent.com/rsashwin225/Fix-Hyperlink/refs/heads/updated-hub/',
    'https://github.com/rsashwin225/Fix-Hyperlink/raw/refs/heads/updated-hub/'
)
if ($env:S4C_BASE) { $bases = @($env:S4C_BASE) }
$verPs = '# S4C-FILE-VERSION: ([0-9.]+)'
$files = @(
    @{ F = 'S4C_Hub.html';       M = 'name="s4c-hub-version"'; R = 'name="s4c-hub-version" content="([0-9.]+)"'; Ps = $false },
    @{ F = 'S4C_Hub.ps1';        M = 'S4C HUB SCRIPT';        R = $verPs; Ps = $true },
    @{ F = 'S4C_RunTool.ps1';    M = 'S4C RUNTOOL SCRIPT';    R = $verPs; Ps = $true },
    @{ F = 'S4C_Report.ps1';     M = 'S4C REPORT SCRIPT';     R = $verPs; Ps = $true },
    @{ F = 'S4C_Integrity.ps1';  M = 'S4C INTEGRITY SCRIPT';  R = $verPs; Ps = $true },
    @{ F = 'S4C_UpdateAll.ps1';  M = 'S4C UPDATEALL SCRIPT';  R = $verPs; Ps = $true },
    @{ F = 'S4C_Update.ps1';     M = 'S4C UPDATE SCRIPT';     R = $verPs; Ps = $true },
    @{ F = 'S4C_SelfUpdate.ps1'; M = 'S4C SELFUPDATE SCRIPT'; R = $verPs; Ps = $true }
)
function V([string]$t, [string]$rx) { $m = [regex]::Match($t, $rx); if ($m.Success) { try { return [version]$m.Groups[1].Value } catch {} }; return $null }
try { $px = [Net.WebRequest]::GetSystemWebProxy(); $px.Credentials = [Net.CredentialCache]::DefaultCredentials; [Net.WebRequest]::DefaultWebProxy = $px } catch {}
$updated = @(); $reached = $false; $why = ''
# download one file: two GitHub addresses x two download methods (the same ways the tool updater uses), fresh copy each time
function Get-GhText([string]$name) {
    for ($round = 1; $round -le 2; $round++) {
        foreach ($b in $bases) {
            $url = $b + $name + '?t=' + [DateTime]::UtcNow.Ticks
            try {
                $r = Invoke-WebRequest -Uri $url -UseBasicParsing -TimeoutSec 20 -Headers @{ 'Cache-Control' = 'no-cache'; 'Pragma' = 'no-cache' }
                $t = if ($r.Content -is [byte[]]) { [Text.Encoding]::UTF8.GetString($r.Content) } else { [string]$r.Content }
                $script:reached = $true; if ($t) { return $t }
            } catch { if ($_.Exception.Message -match '404|Not Found') { $script:reached = $true; return $null }; $script:why = $_.Exception.Message }
            try {
                $wc = New-Object Net.WebClient; $wc.Proxy = [Net.WebRequest]::DefaultWebProxy; $wc.Encoding = [Text.Encoding]::UTF8
                $wc.Headers.Add('User-Agent', 'S4C-Tools'); $wc.Headers.Add('Cache-Control', 'no-cache')
                $t = $wc.DownloadString($url); $script:reached = $true; if ($t) { return $t }
            } catch { if ($_.Exception.Message -match '404|Not Found') { $script:reached = $true; return $null }; $script:why = $_.Exception.Message }
        }
        if ($round -eq 1 -and -not $script:reached) { Start-Sleep -Seconds 2 } else { break }
    }
    return $null
}
foreach ($f in $files) {
    $local = Join-Path $PSScriptRoot $f.F
    $old = if (Test-Path -LiteralPath $local) { [IO.File]::ReadAllText($local) } else { '' }
    $new = Get-GhText $f.F
    if (-not $new) { if (-not $reached -and $f.F -eq 'S4C_Hub.html') { break }; continue }
    $new = $new.TrimStart([char]0xFEFF)
    if ($new.Length -lt 1000 -or $new -notmatch [regex]::Escape($f.M)) { continue }
    if ($f.Ps) { $e = $null; $t = $null; [void][Management.Automation.Language.Parser]::ParseInput($new, [ref]$t, [ref]$e); if ($e -and $e.Count) { continue } }
    $vn = V $new $f.R; $vo = V $old $f.R
    # GitHub is the master copy: replace whenever the content is different (line endings and trailing spaces do not count)
    $same = ((($new -replace '\s+', ' ').Trim()) -eq (($old -replace '\s+', ' ').Trim()))
    if ($same) { if ($f.F -eq 'S4C_Hub.ps1') { Remove-Item -LiteralPath ($local + '.new') -Force -ErrorAction SilentlyContinue }; continue }
    $lo = $(if ($vo) { [string]$vo } else { 'this PC' }); $ln = $(if ($vn) { [string]$vn } else { 'GitHub' })
    if ($CheckOnly) { $updated += ('available: ' + $f.F + ' ' + $lo + ' -> ' + $ln) }
    else {
        if ($old) { try { $pd = Join-Path $PSScriptRoot '_previous'; if (-not (Test-Path -LiteralPath $pd)) { [void](New-Item -ItemType Directory -Path $pd -Force) }; [IO.File]::WriteAllText((Join-Path $pd $f.F), $old, (New-Object Text.UTF8Encoding($false))) } catch {} }
        # the hub script itself is running right now: when S4C Tools.cmd started it, the new copy waits next to it as S4C_Hub.ps1.new
        # and the launcher puts it in place while the hub is stopped (replacing a running script is what breaks restarts on some PCs)
        if ($f.F -eq 'S4C_Hub.ps1' -and $env:S4C_FROM_CMD -eq '1') { [IO.File]::WriteAllText(($local + '.new'), $new, (New-Object Text.UTF8Encoding($false))) }
        else { [IO.File]::WriteAllText($local, $new, (New-Object Text.UTF8Encoding($false))) }
        $updated += ($f.F + ' ' + $lo + ' -> ' + $ln)
    }
}
# the team settings file (which tools are hidden): a plain data file, replaced only when GitHub has a valid, different one
try {
    $cl = Join-Path $PSScriptRoot 'S4C_Config.json'; $cnew = $null
    if ($reached) { $cnew = Get-GhText 'S4C_Config.json' }
    if ($cnew) {
        $cnew = $cnew.TrimStart([char]0xFEFF)
        $o = $cnew | ConvertFrom-Json
        $okNames = $true; foreach ($n in @($o.hiddenTools)) { if (([string]$n) -notmatch '^[A-Za-z0-9_]+\.ps1$') { $okNames = $false } }
        $cold = if (Test-Path -LiteralPath $cl) { [IO.File]::ReadAllText($cl) } else { '' }
        if ($o.message -and ([string]$o.message.text).Length -gt 400) { $okNames = $false }
        if ($okNames -and (-not $CheckOnly) -and (($cnew -replace '\s', '') -ne ($cold -replace '\s', ''))) { [IO.File]::WriteAllText($cl, $cnew, (New-Object Text.UTF8Encoding($false))); $updated += 'S4C_Config.json updated' }
    }
} catch {}
if ($env:S4C_SELF_STATUS) {
    $txt = $(if ($reached) { 'connected' } else { 'offline' }) + "`n" + ($updated -join "`n") + $(if (-not $reached -and $why) { "`nreason: " + ($why -replace '[\r\n]+', ' ') } else { '' })
    try { [IO.File]::WriteAllText($env:S4C_SELF_STATUS, $txt, (New-Object Text.UTF8Encoding($false))) } catch {}
}
