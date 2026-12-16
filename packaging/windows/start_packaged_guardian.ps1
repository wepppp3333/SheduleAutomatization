$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$directory = Join-Path $root 'automation_artifacts\guardian'
New-Item -ItemType Directory -Force $directory | Out-Null
$started = $false
$code = 1
try {
    Start-Transcript -Path (Join-Path $directory 'launcher.log') -Append -Force | Out-Null
    $started = $true
    $current = Get-Content (Join-Path $root 'current.json') -Raw -Encoding UTF8 | ConvertFrom-Json
    if ($current.schema -ne 1 -or $current.release_id -notmatch '^[a-zA-Z0-9][a-zA-Z0-9._-]{0,99}$') { throw 'Invalid current release pointer.' }
    $release = Join-Path $root ('releases\' + $current.release_id)
    $cfg = Get-Content (Join-Path $root 'config\workstation.json') -Raw -Encoding UTF8 | ConvertFrom-Json
    if ($cfg.owner_sid -ne [Security.Principal.WindowsIdentity]::GetCurrent().User.Value) { throw 'Wrong Windows user.' }
    foreach ($entry in [Environment]::GetEnvironmentVariables('User').GetEnumerator()) {
        if ($entry.Key -like 'BARCO_*') { [Environment]::SetEnvironmentVariable($entry.Key, $entry.Value, 'Process') }
    }
    $env:BARCO_DATA_ROOT = $root
    $env:BARCO_PACKAGED = '1'
    $env:BARCO_URL = 'https://' + $cfg.projector_ip + ':43744'
    Set-Location -LiteralPath $release
    Write-Host "Starting packaged guardian release $($current.release_id). No hardware commands are replayed."
    & (Join-Path $release 'runtime\python.exe') -B -u -m barco.guardian.agent --config (Join-Path $root 'config\guardian_config.json')
    $code = $LASTEXITCODE
} catch { Write-Host "Guardian launcher failed: $($_.Exception.Message)" }
finally { if ($started) { Stop-Transcript | Out-Null } }
exit $code
