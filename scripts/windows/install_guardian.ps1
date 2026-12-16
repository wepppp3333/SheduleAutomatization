param(
    [Parameter(Mandatory = $true)][string]$ControllerIp,
    [string]$ProjectorIp,
    [switch]$SkipProjectorProxy
)
$ErrorActionPreference = "Stop"
. (Join-Path $PSScriptRoot "common.ps1")

function Assert-TailscaleIp([string]$Address) {
    $ip = [Net.IPAddress]::Parse($Address)
    $bytes = $ip.GetAddressBytes()
    if ($bytes.Length -ne 4 -or $bytes[0] -ne 100 -or $bytes[1] -lt 64 -or $bytes[1] -gt 127) {
        throw "A Tailscale IPv4 address is required."
    }
}

$identity = [Security.Principal.WindowsIdentity]::GetCurrent()
$principal = New-Object Security.Principal.WindowsPrincipal($identity)
if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    throw "Run PowerShell as administrator under the normal cinema Windows account."
}
if (-not $ProjectRoot.StartsWith(($env:USERPROFILE + "\"), [StringComparison]::OrdinalIgnoreCase)) {
    throw "Pilot installation requires a checkout under the current cinema user's profile. Do not elevate as a different user."
}
Assert-TailscaleIp $ControllerIp
$tailscale = "C:\Program Files\Tailscale\tailscale.exe"
if (-not (Test-Path $tailscale)) { throw "Install and sign in to Tailscale first." }
$bindIp = (& $tailscale ip -4 | Select-Object -First 1).Trim()
Assert-TailscaleIp $bindIp
Get-Command py -ErrorAction Stop | Out-Null
py -c "import fastapi, httpx, uvicorn; import barco.guardian.agent"
if ($LASTEXITCODE -ne 0) { throw "Update Python requirements before installation." }
$apiToken = [Environment]::GetEnvironmentVariable("BARCO_API_TOKEN", "User")
if (-not $apiToken -or $apiToken.Length -lt 32) { throw "Configure BARCO_API_TOKEN first." }
if (Get-NetTCPConnection -LocalPort 8080 -State Listen -ErrorAction SilentlyContinue) {
    throw "API is running. Check it is idle, stop its existing window, then rerun this installer. It will NOT be killed automatically."
}
$taskName = "Barco Guardian"
$script = Join-Path $PSScriptRoot "start_guardian.ps1"
$existing = Get-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue
if ($existing) {
    if ($existing.State -eq "Running") { throw "Stop the existing guardian task before reinstalling, only while API is idle." }
    if ($existing.Actions.Arguments -notlike "*$script*") { throw "A guardian task from another checkout already exists." }
}
$startupLink = Join-Path ([Environment]::GetFolderPath("Startup")) "Barco Automation API.lnk"
if (Test-Path $startupLink) {
    $shell = New-Object -ComObject WScript.Shell
    $shortcut = $shell.CreateShortcut($startupLink)
    if ($shortcut.TargetPath -ne (Join-Path $ProjectRoot "Start Barco API.cmd")) {
        throw "Another API Startup shortcut exists. Resolve it manually before enabling guardian."
    }
}
if (-not $SkipProjectorProxy) {
    if (-not $ProjectorIp) { $ProjectorIp = Read-Host "Enter the projector LAN IPv4 (no URL); use -SkipProjectorProxy to omit web forwarding" }
    Write-Host "Web forwarding requested: ${bindIp}:43744 -> ${ProjectorIp}:43744, allowed Mac: $ControllerIp"
}
if ((Read-Host "Type INSTALL to enable managed API, autorun and the displayed Tailscale-only network rules") -cne "INSTALL") {
    throw "Cancelled without changes."
}
if (-not $SkipProjectorProxy) {
    & (Join-Path $PSScriptRoot 'configure_projector_proxy.ps1') -ControllerIp $ControllerIp -ProjectorIp $ProjectorIp -Confirmed
}
$artifacts = Join-Path $ProjectRoot "automation_artifacts\guardian"
New-Item -ItemType Directory -Force $artifacts | Out-Null
& icacls.exe $artifacts /grant ("*" + $identity.User.Value + ":(OI)(CI)M") /T
if ($LASTEXITCODE -ne 0) { throw "Unable to grant the cinema account access to guardian runtime files." }
$stamp = Get-Date -Format "yyyyMMdd-HHmmssfff"
if ($existing) { Export-ScheduledTask -TaskName $taskName | Set-Content (Join-Path $artifacts "task.backup-$stamp.xml") }
$token = [Environment]::GetEnvironmentVariable("BARCO_GUARDIAN_TOKEN", "User")
if (-not $token) {
    $token = py -c "import secrets; print(secrets.token_hex(32))"
    if ($LASTEXITCODE -ne 0 -or $token -notmatch '^[0-9a-f]{64}$') { throw "Token generation failed." }
    [Environment]::SetEnvironmentVariable("BARCO_GUARDIAN_TOKEN", $token.Trim(), "User")
}
if ($token -notmatch '^[0-9a-f]{64}$' -or $token -ceq $apiToken) { throw "A distinct 64-hex guardian token is required. Existing secrets were not changed." }
$configPath = Get-BarcoConfigPath "guardian_config.json"
New-Item -ItemType Directory -Force (Split-Path $configPath -Parent) | Out-Null
$cfg = if (Test-Path $configPath) {
    Copy-Item -LiteralPath $configPath -Destination ($configPath + ".backup-$stamp")
    Get-Content -LiteralPath $configPath -Raw -Encoding UTF8 | ConvertFrom-Json
} else { [PSCustomObject]@{} }
$cfg | Add-Member -NotePropertyName enabled -NotePropertyValue $true -Force
$cfg | Add-Member -NotePropertyName bind_host -NotePropertyValue $bindIp -Force
$cfg | Add-Member -NotePropertyName controller_ips -NotePropertyValue @($ControllerIp) -Force
[IO.File]::WriteAllText(($configPath + ".tmp"), ($cfg | ConvertTo-Json -Depth 10), [Text.UTF8Encoding]::new($false))
Move-Item -LiteralPath ($configPath + ".tmp") -Destination $configPath -Force

# Disable only this checkout's known Startup shortcut, with a reversible backup.
$startupLink = Join-Path ([Environment]::GetFolderPath("Startup")) "Barco Automation API.lnk"
if (Test-Path $startupLink) {
    $shell = New-Object -ComObject WScript.Shell
    $shortcut = $shell.CreateShortcut($startupLink)
    if ($shortcut.TargetPath -ne (Join-Path $ProjectRoot "Start Barco API.cmd")) {
        throw "Another API Startup shortcut exists. Resolve it manually before enabling guardian."
    }
    Move-Item -LiteralPath $startupLink -Destination (Join-Path $artifacts "api-startup.backup-$stamp.lnk")
}
foreach ($port in @(8080, 8082)) {
    $rule = "BarcoManaged-$port-Tailscale"
    if (Get-NetFirewallRule -Name $rule -ErrorAction SilentlyContinue) {
        Set-NetFirewallRule -Name $rule -Enabled True -Action Allow -Profile Any
        Get-NetFirewallRule -Name $rule | Get-NetFirewallAddressFilter | Set-NetFirewallAddressFilter -LocalAddress $bindIp -RemoteAddress $ControllerIp
    } else {
        New-NetFirewallRule -Name $rule -DisplayName "Barco managed port $port via Tailscale" -Direction Inbound -Action Allow -Protocol TCP -LocalPort $port -LocalAddress $bindIp -RemoteAddress $ControllerIp -Profile Any | Out-Null
    }
}
$action = New-ScheduledTaskAction -Execute "powershell.exe" -Argument "-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$script`"" -WorkingDirectory $ProjectRoot
$trigger = New-ScheduledTaskTrigger -AtLogOn -User $identity.Name
$settings = New-ScheduledTaskSettingsSet -RestartCount 3 -RestartInterval (New-TimeSpan -Minutes 1) -ExecutionTimeLimit ([TimeSpan]::Zero) -MultipleInstances IgnoreNew -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries
$taskPrincipal = New-ScheduledTaskPrincipal -UserId $identity.Name -LogonType Interactive -RunLevel Limited
Register-ScheduledTask -TaskName $taskName -Action $action -Trigger $trigger -Settings $settings -Principal $taskPrincipal -Force | Out-Null
Start-ScheduledTask -TaskName $taskName
Write-Host "Guardian installed for $($identity.Name), listening only on ${bindIp}:8082."
Write-Host "API starts after repeated failed checks, normally within 45 seconds."
Write-Host "No projector commands or old jobs are replayed. Keep Windows signed in and awake."
