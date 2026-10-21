param([switch]$Apply, [switch]$Once, [switch]$CheckQbit)
$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot
$configPath = Join-Path $PSScriptRoot "mail_agent_config.json"
if (-not (Test-Path $configPath)) {
    throw "Copy mail_agent_config.example.json to mail_agent_config.json and configure it first."
}
$config = Get-Content $configPath -Raw -Encoding UTF8 | ConvertFrom-Json
foreach ($field in @("imap_username_env", "imap_password_env", "qbit_username_env", "qbit_password_env")) {
    $name = $config.$field
    if (-not $name -or $name -notmatch '^[A-Z][A-Z0-9_]+$') {
        throw "Invalid credential environment variable name in mail agent config."
    }
    if (-not [Environment]::GetEnvironmentVariable($name, "Process")) {
        $value = [Environment]::GetEnvironmentVariable($name, "User")
        if ($value) { [Environment]::SetEnvironmentVariable($name, $value, "Process") }
    }
}
$agentArguments = @("mail_agent.py", "--config", $configPath)
if ($Apply) { $agentArguments += "--apply" }
if ($Once) { $agentArguments += "--once" }
if ($CheckQbit) { $agentArguments += "--check-qbit" }
py @agentArguments
exit $LASTEXITCODE
