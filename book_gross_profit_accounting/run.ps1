param([string]$PythonExe = '')
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'scripts\python.ps1')
$appPython = Resolve-AppPython $PythonExe $PSScriptRoot
& $appPython -X utf8 (Join-Path $PSScriptRoot 'main.py') @args
exit $LASTEXITCODE
