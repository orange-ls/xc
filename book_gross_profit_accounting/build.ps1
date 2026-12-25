param([string]$PythonExe = '', [switch]$Console, [switch]$PrepareOnly, [switch]$OneFile)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'scripts\python.ps1')
$appPython = Resolve-AppPython $PythonExe $PSScriptRoot
$buildArgs = @('-X', 'utf8', (Join-Path $PSScriptRoot 'scripts\build.py'))
if ($Console) { $buildArgs += '--console' }
if ($PrepareOnly) { $buildArgs += '--prepare-only' }
if ($OneFile) { $buildArgs += '--onefile' }
& $appPython @buildArgs
if ($LASTEXITCODE -ne 0) { throw "Build failed (exit $LASTEXITCODE)." }
