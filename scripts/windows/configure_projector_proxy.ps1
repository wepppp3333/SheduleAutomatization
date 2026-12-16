param(
    [Parameter(Mandatory = $true)][string]$ControllerIp,
    [Parameter(Mandatory = $true)][string]$ProjectorIp,
    [switch]$Confirmed
)
$ErrorActionPreference = "Stop"
. (Join-Path $PSScriptRoot "common.ps1")

function Get-IPv4Bytes([string]$Address) {
    $ip = [Net.IPAddress]::Parse($Address)
    if ($ip.AddressFamily -ne [Net.Sockets.AddressFamily]::InterNetwork -or $ip.ToString() -ne $Address) {
        throw "Use an explicit canonical IPv4 address."
    }
    return $ip.GetAddressBytes()
}
function Assert-TailscaleAddress([string]$Address) {
    $bytes = Get-IPv4Bytes $Address
    if ($bytes[0] -ne 100 -or $bytes[1] -lt 64 -or $bytes[1] -gt 127) {
        throw "Controller and listener must use Tailscale IPv4 addresses."
    }
}
$identity = [Security.Principal.WindowsIdentity]::GetCurrent()
$principal = New-Object Security.Principal.WindowsPrincipal($identity)
if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    throw "Run PowerShell as administrator."
}
Assert-TailscaleAddress $ControllerIp
$bytes = Get-IPv4Bytes $ProjectorIp
if (-not ($bytes[0] -eq 10 -or ($bytes[0] -eq 192 -and $bytes[1] -eq 168) -or
    ($bytes[0] -eq 172 -and $bytes[1] -ge 16 -and $bytes[1] -le 31))) {
    throw "Projector IP must be a private LAN IPv4 address."
}
$tailscale = "C:\Program Files\Tailscale\tailscale.exe"
$bindIp = (& $tailscale ip -4 | Select-Object -First 1).Trim()
if ($LASTEXITCODE -ne 0) { throw "Unable to read Tailscale IP." }
Assert-TailscaleAddress $bindIp
$port = 43744
$registryPath = 'HKLM:\SYSTEM\CurrentControlSet\Services\PortProxy\v4tov4\tcp'
$propertyName = "$bindIp/$port"
$destination = "$ProjectorIp/$port"
$current = $null
if (Test-Path $registryPath) {
    $rules = Get-ItemProperty -LiteralPath $registryPath
    $current = $rules.PSObject.Properties[$propertyName]
    if ($rules.PSObject.Properties["0.0.0.0/$port"]) {
        throw "A wildcard proxy already uses this port. Review it manually; it was NOT changed."
    }
}
if ($current -and $current.Value -ne $destination) {
    throw "A different proxy target already exists for this address and port. It was NOT replaced."
}
$listeners = @(Get-NetTCPConnection -LocalPort $port -State Listen -ErrorAction SilentlyContinue |
    Where-Object { $_.LocalAddress -eq $bindIp -or $_.LocalAddress -eq '0.0.0.0' -or $_.LocalAddress -eq '::' })
if ($listeners.Count -gt 0 -and -not $current) {
    throw "Projector web port is already occupied without a matching proxy rule."
}
Write-Host "Projector web: https://${bindIp}:$port/ -> ${ProjectorIp}:$port; allowed Mac: $ControllerIp"
Write-Host "No projector commands or login requests will be sent."
if (-not $Confirmed -and (Read-Host "Type APPLY to configure this Tailscale-only proxy") -cne 'APPLY') {
    throw "Cancelled without changes."
}
$directory = Join-Path $ProjectRoot 'automation_artifacts\network'
New-Item -ItemType Directory -Force $directory | Out-Null
$stamp = Get-Date -Format 'yyyyMMdd-HHmmssfff'
$dump = & netsh.exe interface portproxy dump
if ($LASTEXITCODE -ne 0) { throw "Unable to back up portproxy configuration." }
$dump | Set-Content -LiteralPath (Join-Path $directory "portproxy.backup-$stamp.txt") -Encoding ASCII
$service = Get-CimInstance Win32_Service -Filter "Name='iphlpsvc'"
$service | Select-Object Name,StartMode,State | Export-Clixml (Join-Path $directory "iphlpsvc.backup-$stamp.xml")
$ruleName = 'BarcoWeb-Managed-Tailscale'
$existingRule = Get-NetFirewallRule -Name $ruleName -ErrorAction SilentlyContinue
if ($existingRule) {
    $existingRule | Export-Clixml (Join-Path $directory "firewall.backup-$stamp.xml")
    $existingRule | Get-NetFirewallAddressFilter | Export-Clixml (Join-Path $directory "firewall-address.backup-$stamp.xml")
    $existingRule | Get-NetFirewallPortFilter | Export-Clixml (Join-Path $directory "firewall-port.backup-$stamp.xml")
}
$configPath = Get-BarcoConfigPath 'projector_proxy_config.json'
New-Item -ItemType Directory -Force (Split-Path $configPath -Parent) | Out-Null
if (Test-Path $configPath) { Copy-Item -LiteralPath $configPath -Destination ($configPath + ".backup-$stamp") }
Set-Service iphlpsvc -StartupType Automatic
Start-Service iphlpsvc
if (-not $current) {
    & netsh.exe interface portproxy add v4tov4 "listenaddress=$bindIp" "listenport=$port" "connectaddress=$ProjectorIp" "connectport=$port" protocol=tcp
    if ($LASTEXITCODE -ne 0) { throw "Portproxy configuration failed. No automatic retries or reset performed." }
}
if ($existingRule) {
    Set-NetFirewallRule -Name $ruleName -Enabled True -Direction Inbound -Action Allow -Profile Any
    Get-NetFirewallRule -Name $ruleName | Get-NetFirewallAddressFilter | Set-NetFirewallAddressFilter -LocalAddress $bindIp -RemoteAddress $ControllerIp
    Get-NetFirewallRule -Name $ruleName | Get-NetFirewallPortFilter | Set-NetFirewallPortFilter -Protocol TCP -LocalPort $port -RemotePort Any
} else {
    New-NetFirewallRule -Name $ruleName -DisplayName 'Barco projector web via Tailscale' -Direction Inbound -Action Allow -Protocol TCP -LocalPort $port -LocalAddress $bindIp -RemoteAddress $ControllerIp -Profile Any | Out-Null
}
$cfg = @{ listen_ip = $bindIp; listen_port = $port; projector_ip = $ProjectorIp; controller_ip = $ControllerIp; web_url = "https://${bindIp}:$port/" }
[IO.File]::WriteAllText(($configPath + '.tmp'), ($cfg | ConvertTo-Json), [Text.UTF8Encoding]::new($false))
Move-Item -LiteralPath ($configPath + '.tmp') -Destination $configPath -Force
Write-Host "Proxy configured. Existing unrelated firewall/proxy rules were not changed."
Write-Host "This is configuration only, not proof that the projector is online."
