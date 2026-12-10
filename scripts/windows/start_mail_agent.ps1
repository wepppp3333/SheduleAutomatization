param([switch]$Apply, [switch]$Once, [switch]$CheckQbit)
$ErrorActionPreference = "Stop"
. (Join-Path $PSScriptRoot "common.ps1")
$configPath = Get-BarcoConfigPath "mail_agent_config.json"
if (-not (Test-Path $configPath)) {
    throw "Copy mail_agent_config.example.json to mail_agent_config.json and configure it first."
}
$config = Get-Content $configPath -Raw -Encoding UTF8 | ConvertFrom-Json
$credentialNames = @($config.imap_username_env, $config.imap_password_env,
    $config.qbit_username_env, $config.qbit_password_env,
    "BARCO_USERNAME", "BARCO_PASSWORD", "BARCO_URL")
foreach ($name in $credentialNames) {
    if (-not $name -or $name -notmatch '^[A-Z][A-Z0-9_]+$') {
        throw "Invalid credential environment variable name in mail agent config."
    }
    if (-not [Environment]::GetEnvironmentVariable($name, "Process")) {
        $value = [Environment]::GetEnvironmentVariable($name, "User")
        if ($value) { [Environment]::SetEnvironmentVariable($name, $value, "Process") }
    }
}
$agentArguments = @("-m", "barco.mail.agent", "--config", $configPath)
if ($Apply) { $agentArguments += "--apply" }
if ($Once) { $agentArguments += "--once" }
if ($CheckQbit) { $agentArguments += "--check-qbit" }
py @agentArguments
exit $LASTEXITCODE
