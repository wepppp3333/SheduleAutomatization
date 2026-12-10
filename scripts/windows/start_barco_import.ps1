param([string]$CplId, [switch]$Batch, [switch]$Apply, [switch]$Status, [switch]$Watch, [switch]$Notify)
$ErrorActionPreference = "Stop"
. (Join-Path $PSScriptRoot "common.ps1")
$configPath = Get-BarcoConfigPath "ingest_report_config.json"
if (-not (Test-Path $configPath)) { throw "Configure ingest_report_config.json first." }
$config = Get-Content $configPath -Raw -Encoding UTF8 | ConvertFrom-Json
foreach ($name in @($config.qbit_username_env, $config.qbit_password_env, "BARCO_USERNAME", "BARCO_PASSWORD", "BARCO_URL")) {
    if (-not $name -or $name -notmatch '^[A-Z][A-Z0-9_]+$') { throw "Invalid environment variable name." }
    if (-not [Environment]::GetEnvironmentVariable($name, "Process")) {
        $value = [Environment]::GetEnvironmentVariable($name, "User")
        if ($value) { [Environment]::SetEnvironmentVariable($name, $value, "Process") }
    }
}
if ($Apply -and $Status) { throw "Choose Apply OR Status, not both." }
if (($Batch -and $CplId) -or (-not $Batch -and -not $CplId)) { throw "Choose Batch OR CplId." }
if (($Watch -or $Notify) -and -not $Batch) { throw "Watch/Notify require Batch." }
if ($Batch) {
    $arguments = @("-m", "barco.ingest.batch", "--config", $configPath)
} else {
    $arguments = @("-m", "barco.ingest.single", "--config", $configPath, "--cpl-id", $CplId)
}
if ($Apply) { $arguments += "--apply" }
if ($Status) { $arguments += "--status" }
if ($Watch) { $arguments += "--watch" }
if ($Notify) { $arguments += "--notify" }
py @arguments
exit $LASTEXITCODE
