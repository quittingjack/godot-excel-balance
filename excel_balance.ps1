# Excel Balance PowerShell CLI wrapper (compatible with Windows PowerShell 5.1 and PowerShell 7+).
# Inside the Godot Editor, you can also use Project -> Tools -> Excel Balance.
param(
    [ValidateSet('export', 'check', 'apply')][string]$Action = 'check',
    [string]$Workbook = (Join-Path $PSScriptRoot 'demo/balance_workbook.xlsx'),
    [string]$Schema = '',
    [string]$Python = '',
    [string]$Godot = '',
    [switch]$Overwrite
)

$ErrorActionPreference = 'Stop'

$resolvedPython = $Python
if (-not $resolvedPython) { $resolvedPython = $env:EXCEL_BALANCE_PYTHON }
if (-not $resolvedPython) {
    foreach ($candidate in @('python', 'python3')) {
        $cmd = Get-Command $candidate -ErrorAction SilentlyContinue
        if ($cmd) {
            $resolvedPython = $cmd.Source
            break
        }
    }
}
if (-not $resolvedPython) {
    throw 'Python 3.10+ not found. Install Python or pass -Python <path> (no pip packages required).'
}

$scriptPath = Join-Path $PSScriptRoot 'addons/excel_balance/python/workbook.py'
$cliArgs = @(
    $scriptPath,
    $Action,
    '--workbook', $Workbook,
    '--project', $PSScriptRoot
)
if ($Schema) { $cliArgs += @('--schema', $Schema) }
if ($Godot) { $cliArgs += @('--godot', $Godot) }
if ($Overwrite) { $cliArgs += '--overwrite' }

& $resolvedPython @cliArgs
exit $LASTEXITCODE
