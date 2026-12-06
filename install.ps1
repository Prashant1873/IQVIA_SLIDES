$ErrorActionPreference = 'Stop'
$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path

if (Get-Command python -ErrorAction SilentlyContinue) {
    & python "$ScriptDir\install.py" @args
    exit $LASTEXITCODE
} elseif (Get-Command py -ErrorAction SilentlyContinue) {
    & py -3 "$ScriptDir\install.py" @args
    exit $LASTEXITCODE
} else {
    Write-Error "Python 3 is required to install iqvia-pitch-deck."
    exit 1
}
