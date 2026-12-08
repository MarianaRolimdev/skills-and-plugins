param([Parameter(Mandatory = $true)][string] $InputPath)

$ErrorActionPreference = 'Stop'
$scanner = Join-Path $PSScriptRoot 'build_artifacts.py'
$python = Get-Command python -ErrorAction Stop
& $python.Source $scanner check-secrets --input $InputPath
if ($LASTEXITCODE -ne 0) { throw 'Input safety validation failed. Remove sensitive values before generating output.' }
