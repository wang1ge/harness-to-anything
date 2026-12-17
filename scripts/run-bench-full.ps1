param([string]$Out = "artifacts\bench-full35")
$repo = Split-Path -Parent $PSScriptRoot
& (Join-Path $PSScriptRoot 'bench.ps1') -Out (Join-Path $repo $Out)
exit $LASTEXITCODE