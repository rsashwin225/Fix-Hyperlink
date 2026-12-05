# S4C UPDATEALL SCRIPT - the "Check for updates" button: first the S4C Tools page files, then every tool.
# S4C-FILE-VERSION: 5.3
# Started (hidden) by S4C_Hub.ps1; its messages go to a file the hub reads. This is a normal file in the Tools folder
# (it is not written again each time), so security programs see the same file every time.
param([switch]$CheckOnly, [string]$SelfStatus = '', [string]$Tools = '')
$ProgressPreference = 'SilentlyContinue'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$sfile = Join-Path $here 'S4C_SelfUpdate.ps1'
$upd = Join-Path $here 'S4C_Update.ps1'
if ($SelfStatus) { $env:S4C_SELF_STATUS = $SelfStatus }
# read GitHub's own list of file fingerprints once (one small request); the page update and every tool use it to skip files that did not change
$mfile = Join-Path ([IO.Path]::GetTempPath()) ('s4c_manifest_' + $PID + '.json')
try {
    try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 } catch {}
    try { $px = [Net.WebRequest]::GetSystemWebProxy(); $px.Credentials = [Net.CredentialCache]::DefaultCredentials; [Net.WebRequest]::DefaultWebProxy = $px } catch {}
    $tu = $env:S4C_TREE_URL; if (-not $tu -and -not $env:S4C_BASE) { $tu = 'https://api.github.com/repos/rsashwin225/Fix-Hyperlink/git/trees/updated-hub' }
    if ($tu) {
        $r = Invoke-WebRequest -Uri $tu -UseBasicParsing -TimeoutSec 8 -Headers @{ 'User-Agent' = 'S4C-Tools'; 'Accept' = 'application/vnd.github+json' }
        $t = [string]$r.Content; $o = $t | ConvertFrom-Json
        if ($o.tree) { [IO.File]::WriteAllText($mfile, $t, (New-Object Text.UTF8Encoding($false))); $env:S4C_MANIFEST_FILE = $mfile }
    }
} catch {}
if (Test-Path -LiteralPath $sfile) {
    try { if ($CheckOnly) { & $sfile -CheckOnly *>&1 | Out-Null } else { & $sfile *>&1 | Out-Null } } catch { Write-Output ('page update: ' + $_.Exception.Message) }
}
Remove-Item Env:S4C_SELF_STATUS -ErrorAction SilentlyContinue
foreach ($t in ($Tools -split ',')) {
    $t = $t.Trim(); if (-not $t) { continue }
    '### ' + $t
    try { if ($CheckOnly) { & $upd -Tool $t -CheckOnly *>&1 | ForEach-Object { [string]$_ } } else { & $upd -Tool $t *>&1 | ForEach-Object { [string]$_ } } } catch { 'Could not reach GitHub' }
}
Remove-Item Env:S4C_MANIFEST_FILE -ErrorAction SilentlyContinue
Remove-Item -LiteralPath $mfile -Force -ErrorAction SilentlyContinue
