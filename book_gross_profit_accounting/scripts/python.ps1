# 定位项目 .venv 的解释器；未指定时要求先在项目根目录执行 uv sync
function Resolve-AppPython([string]$Requested, [string]$Root) {
    if ($Requested) {
        if (-not (Test-Path -LiteralPath $Requested -PathType Leaf)) { throw "Python not found: $Requested" }
        return (Resolve-Path -LiteralPath $Requested).Path
    }
    $candidate = Join-Path $Root '.venv\Scripts\python.exe'
    if (Test-Path -LiteralPath $candidate -PathType Leaf) { return $candidate }
    throw '.venv is missing. Run "uv sync" in the project root, or pass -PythonExe.'
}
