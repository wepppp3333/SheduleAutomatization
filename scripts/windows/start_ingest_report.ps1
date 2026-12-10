param([switch]$Watch, [switch]$Notify, [switch]$ScanStorage)
$ErrorActionPreference = "Stop"
. (Join-Path $PSScriptRoot "common.ps1")
$configPath = Get-BarcoConfigPath "ingest_report_config.json"
if (-not (Test-Path $configPath)) {
    throw "Copy ingest_report_config.example.json to ingest_report_config.json and configure it first."
}
$config = Get-Content $configPath -Raw -Encoding UTF8 | ConvertFrom-Json
foreach ($name in @($config.qbit_username_env, $config.qbit_password_env, "BARCO_USERNAME", "BARCO_PASSWORD", "BARCO_URL")) {
    if (-not $name -or $name -notmatch '^[A-Z][A-Z0-9_]+$') {
        throw "Invalid credential environment variable name."
    }
    if (-not [Environment]::GetEnvironmentVariable($name, "Process")) {
        $value = [Environment]::GetEnvironmentVariable($name, "User")
        if ($value) { [Environment]::SetEnvironmentVariable($name, $value, "Process") }
    }
}
$reportArguments = @("-m", "barco.ingest.report", "--config", $configPath)
if ($Watch) { $reportArguments += "--watch" }
if ($Notify) { $reportArguments += "--notify" }
if ($ScanStorage) { $reportArguments += "--scan-storage" }
py @reportArguments
exit $LASTEXITCODE
