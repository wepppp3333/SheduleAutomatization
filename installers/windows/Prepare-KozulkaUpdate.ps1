[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$Archive,
    [Parameter(Mandatory = $true)][ValidatePattern('^[0-9a-fA-F]{64}$')][string]$Sha256,
    [string]$InstallRoot = (Join-Path $env:LOCALAPPDATA 'BarcoAutomation')
)
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path -LiteralPath $InstallRoot).Path
$archivePath = (Resolve-Path -LiteralPath $Archive).Path
if ((Get-FileHash -LiteralPath $archivePath -Algorithm SHA256).Hash -ne $Sha256) {
    throw 'Archive SHA-256 mismatch.'
}
$configDir = Join-Path $root 'config'
$workstation = Get-Content -LiteralPath (Join-Path $configDir 'workstation.json') -Raw -Encoding UTF8 | ConvertFrom-Json
if ($workstation.owner_sid -ne [Security.Principal.WindowsIdentity]::GetCurrent().User.Value -or
    $workstation.bind_ip -ne '100.82.240.85') {
    throw 'Use the existing Kozulka installation and the original Windows account.'
}
$current = Get-Content -LiteralPath (Join-Path $root 'current.json') -Raw -Encoding UTF8 | ConvertFrom-Json
if ($current.schema -ne 1 -or $current.release_id -notmatch '^[a-zA-Z0-9][a-zA-Z0-9._-]{0,99}$') {
    throw 'Invalid current release pointer.'
}
$releaseDir = Join-Path $root ('releases\' + $current.release_id)
$python = Join-Path $releaseDir 'runtime\python.exe'
$guardianConfig = Join-Path $configDir 'guardian_config.json'
$guardian = Get-Content -LiteralPath $guardianConfig -Raw -Encoding UTF8 | ConvertFrom-Json
if ($guardian.bind_host -ne '100.82.240.85' -or $guardian.enabled -ne $true) {
    throw 'Kozulka Guardian is not configured.'
}

$temp = Join-Path ([System.IO.Path]::GetTempPath()) ('barco-update-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $temp | Out-Null
try {
    Expand-Archive -LiteralPath $archivePath -DestinationPath $temp
    $manifestPath = Join-Path $temp 'manifest.json'
    $manifest = Get-Content -LiteralPath $manifestPath -Raw -Encoding UTF8 | ConvertFrom-Json
    if ($manifest.schema -ne 1 -or $manifest.release_id -eq $current.release_id -or
        $manifest.release_id -notmatch '^[a-zA-Z0-9][a-zA-Z0-9._-]{0,99}$') {
        throw 'Invalid or already active update release.'
    }
    Push-Location -LiteralPath $releaseDir
    try {
        & $python -B -m barco.installer.package stage --payload $temp --root $root
        if ($LASTEXITCODE -ne 0) { throw 'Package staging failed.' }
    } finally { Pop-Location }

    $candidate = @{
        release_id = $manifest.release_id
        manifest_sha256 = (Get-FileHash -LiteralPath $manifestPath -Algorithm SHA256).Hash.ToLowerInvariant()
    }
    $encoding = [Text.UTF8Encoding]::new($false)
    $candidatePath = Join-Path $configDir 'update_candidate.json'
    $suffix = [guid]::NewGuid().ToString('N')
    if (Test-Path -LiteralPath $candidatePath) {
        Copy-Item -LiteralPath $candidatePath -Destination ($candidatePath + '.backup-' + $suffix)
    }
    [IO.File]::WriteAllText(($candidatePath + '.tmp-' + $suffix), ($candidate | ConvertTo-Json), $encoding)
    Move-Item -LiteralPath ($candidatePath + '.tmp-' + $suffix) -Destination $candidatePath -Force
    if ($guardian.kozulka_update_pilot -ne $true) {
        Copy-Item -LiteralPath $guardianConfig -Destination ($guardianConfig + '.backup-' + $suffix)
        $guardian | Add-Member -NotePropertyName kozulka_update_pilot -NotePropertyValue $true -Force
        [IO.File]::WriteAllText(($guardianConfig + '.tmp-' + $suffix), ($guardian | ConvertTo-Json -Depth 20), $encoding)
        Move-Item -LiteralPath ($guardianConfig + '.tmp-' + $suffix) -Destination $guardianConfig -Force
        Write-Host 'Pilot enabled in config; Guardian must reload config before the button can appear.'
    }
    Write-Host "Prepared $($manifest.release_id). Active release remains $($current.release_id)."
    Write-Host 'No update, restart, or projector commands were sent.'
} finally {
    Remove-Item -LiteralPath $temp -Recurse -Force
}
