$ErrorActionPreference = "Stop"
. (Join-Path $PSScriptRoot "common.ps1")

# Task Scheduler can have a stale inherited environment after installation.
foreach ($entry in [Environment]::GetEnvironmentVariables("User").GetEnumerator()) {
    if ($entry.Key -like "BARCO_*") {
        [Environment]::SetEnvironmentVariable($entry.Key, $entry.Value, "Process")
    }
}
$config = Get-BarcoConfigPath "guardian_config.json"
if (-not (Test-Path -LiteralPath $config -PathType Leaf)) {
    throw "Run install_guardian.ps1 first. No guardian config found."
}
Write-Host "Starting Barco Guardian (this is not yet a readiness confirmation)..."
Write-Host "Wait for 'Uvicorn running on ...:8082' and 'API confirmed reachable'."
Write-Host "Keep this window open for a manual run. No projector commands are sent."
py -u -m barco.guardian.agent --config $config
Write-Host "Barco Guardian exited. Exit code: $LASTEXITCODE"
exit $LASTEXITCODE
