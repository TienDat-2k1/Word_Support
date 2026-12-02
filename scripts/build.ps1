param(
    [string]$Python,
    [string]$Wheelhouse,
    [string]$SourceCache
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$pythonArgs = @()
if (-not $Python) {
    $local = Join-Path $root '.venv/Scripts/python.exe'
    if (Test-Path -LiteralPath $local -PathType Leaf) {
        $Python = $local
    } else {
        $Python = 'py'
        $pythonArgs += '-3.15'
    }
}
$pythonArgs += @('-B', '-X', 'utf8', (Join-Path $PSScriptRoot 'build_portable.py'))
if ($Wheelhouse) { $pythonArgs += @('--wheelhouse', $Wheelhouse) }
if ($SourceCache) { $pythonArgs += @('--source-cache', $SourceCache) }
& $Python @pythonArgs
exit $LASTEXITCODE
