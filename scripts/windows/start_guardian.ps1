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
py -m barco.guardian.agent --config $config
exit $LASTEXITCODE
