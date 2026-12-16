# Runs all automated Python and Godot 4.7 verification tests for Godot Excel Balance.
# Compatible with Windows PowerShell 5.1 and PowerShell 7+.
param(
    [string]$Godot = '',
    [string]$Python = ''
)

$ErrorActionPreference = 'Stop'
$projectRoot = Split-Path -Parent $PSScriptRoot

$resolvedPython = $Python
if (-not $resolvedPython) { $resolvedPython = $env:EXCEL_BALANCE_PYTHON }
if (-not $resolvedPython) {
    foreach ($candidate in @('python', 'python3')) {
        $cmd = Get-Command $candidate -ErrorAction SilentlyContinue
        if ($cmd) { $resolvedPython = $cmd.Source; break }
    }
}
if (-not $resolvedPython) { throw 'Python 3.10+ not found. Pass -Python <path>.' }

$resolvedGodot = $Godot
if (-not $resolvedGodot) { $resolvedGodot = $env:GODOT_BIN }
if (-not $resolvedGodot) {
    foreach ($candidate in @('godot', 'godot4')) {
        $cmd = Get-Command $candidate -ErrorAction SilentlyContinue
        if ($cmd) { $resolvedGodot = $cmd.Source; break }
    }
}
if (-not $resolvedGodot) { throw 'Godot executable not found. Pass -Godot <path> or set GODOT_BIN.' }

$env:GODOT_BIN = $resolvedGodot

function Invoke-GodotCheck {
    param(
        [string]$Label,
        [string[]]$GodotArgs
    )
    Write-Host $Label -ForegroundColor Cyan
    $prev = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    $output = & $resolvedGodot @GodotArgs 2>&1 | Out-String
    $exitCode = $LASTEXITCODE
    $ErrorActionPreference = $prev
    Write-Host $output
    if ($exitCode -ne 0 -or $output -match 'SCRIPT ERROR|Parse Error|FAIL:') {
        throw "$Label failed (exit code $exitCode)."
    }
}

Write-Host '=== [1/4] Python XLSX, OOXML, and E2E Godot CLI tests ===' -ForegroundColor Cyan
$prevPref = $ErrorActionPreference
$ErrorActionPreference = 'Continue'
& $resolvedPython -m unittest discover -s (Join-Path $projectRoot 'tests') -p 'test_*.py' -v
$pyExit = $LASTEXITCODE
$ErrorActionPreference = $prevPref
if ($pyExit -ne 0) { exit $pyExit }

Invoke-GodotCheck '=== [2/4] Godot headless BalanceModel unit tests ===' @(
    '--headless', '--path', $projectRoot, '--quit-after', '1200', 'res://tests/balance_model_test.tscn'
)

Invoke-GodotCheck '=== [3/4] Godot headless EditorPlugin load check ===' @(
    '--headless', '--editor', '--quit', '--quit-after', '600', '--path', $projectRoot
)

Invoke-GodotCheck '=== [4/4] Godot headless demo scene boot check ===' @(
    '--headless', '--path', $projectRoot, '--quit-after', '60', 'res://demo/demo_scene.tscn'
)

Write-Host 'ALL EXCEL BALANCE TESTS PASSED.' -ForegroundColor Green
