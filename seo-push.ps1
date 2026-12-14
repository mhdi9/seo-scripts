param([switch]$DryRun)
$ErrorActionPreference = 'Stop'
function Invoke-Git {
    & git -C $PSScriptRoot @args
    if ($LASTEXITCODE -ne 0) { throw 'Git failed. Check the message above.' }
}
if ((Invoke-Git branch --show-current) -ne 'main') { throw 'Switch to main first.' }
if ($DryRun) {
    Invoke-Git add --dry-run --all
    Invoke-Git push --dry-run origin main
    return
}
Invoke-Git add --all
if (Invoke-Git diff --cached --name-only) {
    Invoke-Git commit -m ('Update SEO scripts ' + (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'))
}
Invoke-Git fetch origin main
Invoke-Git rebase origin/main
Invoke-Git push origin main
