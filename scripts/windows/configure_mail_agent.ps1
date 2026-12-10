$ErrorActionPreference = "Stop"
. (Join-Path $PSScriptRoot "common.ps1")
$configPath = Get-BarcoConfigPath "mail_agent_config.json"
if (-not (Test-Path $configPath)) {
    Copy-Item (Join-Path $ProjectRoot "config/examples/mail_agent_config.example.json") $configPath
}
$config = Get-Content $configPath -Raw -Encoding UTF8 | ConvertFrom-Json

foreach ($spec in @(
    @{Field="imap_username_env"; Prompt="Full IMAP email address"; Secret=$false},
    @{Field="imap_password_env"; Prompt="IMAP app password"; Secret=$true},
    @{Field="qbit_username_env"; Prompt="qBittorrent username"; Secret=$false},
    @{Field="qbit_password_env"; Prompt="qBittorrent password"; Secret=$true}
)) {
    $name = $config.($spec.Field)
    if (-not $name -or $name -notmatch '^[A-Z][A-Z0-9_]+$') { throw "Invalid environment variable name." }
    if ($spec.Secret) {
        $secure = Read-Host $spec.Prompt -AsSecureString
        $pointer = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($secure)
        try { $value = [Runtime.InteropServices.Marshal]::PtrToStringBSTR($pointer) }
        finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($pointer) }
    } else {
        $value = Read-Host $spec.Prompt
    }
    if (-not $value) { throw "Empty value is not allowed. Run setup again." }
    [Environment]::SetEnvironmentVariable($name, $value, "User")
    $value = $null
}
Write-Host "Mail agent configuration saved for this Windows user."
Write-Host "Run Start Mail Agent Report.cmd first. Live mode must be started separately."
