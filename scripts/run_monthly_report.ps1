param(
    [string]$OutputDir = "$env:USERPROFILE\Documents\ReportGeneratorOutput",
    [Parameter(ValueFromRemainingArguments = $true)]
    [string[]]$ExtraArgs
)

$ErrorActionPreference = "Stop"

$repoRoot = Split-Path -Parent $PSScriptRoot
$venvPython = Join-Path $repoRoot ".venv\Scripts\python.exe"
$python = if (Test-Path $venvPython) { $venvPython } else { "python" }

$env:PYTHONPATH = Join-Path $repoRoot "src"

$argsList = @(
    "-m",
    "report_generator.scheduled_run",
    "--only-on-day",
    "2",
    "--output-dir",
    $OutputDir
)

if ($ExtraArgs) {
    $argsList += $ExtraArgs
}

& $python @argsList
exit $LASTEXITCODE
