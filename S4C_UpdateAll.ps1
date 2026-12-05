# S4C UPDATEALL SCRIPT - the "Check for updates" button: first the S4C Tools page files, then every tool.
# S4C-FILE-VERSION: 5.1
# Started (hidden) by S4C_Hub.ps1; its messages go to a file the hub reads. This is a normal file in the Tools folder
# (it is not written again each time), so security programs see the same file every time.
param([switch]$CheckOnly, [string]$SelfStatus = '', [string]$Tools = '')
$ProgressPreference = 'SilentlyContinue'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$sfile = Join-Path $here 'S4C_SelfUpdate.ps1'
$upd = Join-Path $here 'S4C_Update.ps1'
if ($SelfStatus) { $env:S4C_SELF_STATUS = $SelfStatus }
if (Test-Path -LiteralPath $sfile) {
    try { if ($CheckOnly) { & $sfile -CheckOnly *>&1 | Out-Null } else { & $sfile *>&1 | Out-Null } } catch { Write-Output ('page update: ' + $_.Exception.Message) }
}
Remove-Item Env:S4C_SELF_STATUS -ErrorAction SilentlyContinue
foreach ($t in ($Tools -split ',')) {
    $t = $t.Trim(); if (-not $t) { continue }
    '### ' + $t
    try { if ($CheckOnly) { & $upd -Tool $t -CheckOnly *>&1 | ForEach-Object { [string]$_ } } else { & $upd -Tool $t *>&1 | ForEach-Object { [string]$_ } } } catch { 'Could not reach GitHub' }
}
