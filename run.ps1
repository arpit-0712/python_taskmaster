# Native Windows PowerShell launcher.
# Usage: .\run.ps1 [--port 8000] [--no-browser]
$ErrorActionPreference = "Stop"

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$Python = Get-Command python -ErrorAction SilentlyContinue
if (-not $Python) { $Python = Get-Command py -ErrorAction SilentlyContinue }
if (-not $Python) {
    Write-Error "Python 3.11+ is required but was not found on PATH."
    exit 1
}

& $Python.Source (Join-Path $ScriptDir "run.py") @args
exit $LASTEXITCODE
