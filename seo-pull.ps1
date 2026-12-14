$ErrorActionPreference = 'Stop'
function Invoke-Git {
    & git -C $PSScriptRoot @args
    if ($LASTEXITCODE -ne 0) { throw 'Git failed. Check the message above.' }
}
if ((Invoke-Git branch --show-current) -ne 'main') { throw 'Switch to main first.' }
Invoke-Git pull --ff-only origin main
