$ErrorActionPreference = "Stop"
. (Join-Path $PSScriptRoot "common.ps1")

$launcher = Join-Path $ProjectRoot "Start Batch Import.cmd"
$configPath = Get-BarcoConfigPath "ingest_report_config.json"
foreach ($path in @($launcher, $configPath, (Join-Path $PSScriptRoot "start_barco_import.ps1"))) {
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) {
        throw "Required file was not found: $path"
    }
}

$config = Get-Content -LiteralPath $configPath -Raw -Encoding UTF8 | ConvertFrom-Json
if ($null -eq $config -or -not $config.cinema) { throw "Invalid ingest_report_config.json." }
if ($config.import_enabled -isnot [bool] -or $config.import_enabled -ne $true) {
    throw "Set import_enabled to true in ingest_report_config.json before installing LIVE autostart."
}
if ($config.PSObject.Properties.Name -contains "batch_import_interval_seconds") {
    $interval = $config.batch_import_interval_seconds
    if (($interval -isnot [int] -and $interval -isnot [long]) -or $interval -ne 7200) {
        throw "Set batch_import_interval_seconds to 7200 for the requested two-hour interval."
    }
}

$startup = [Environment]::GetFolderPath([Environment+SpecialFolder]::Startup)
if (-not $startup -or -not (Test-Path -LiteralPath $startup -PathType Container)) {
    throw "Windows Startup folder was not found for the current user."
}
$shortcutPath = Join-Path $startup "Barco Batch Import.lnk"
$shell = New-Object -ComObject WScript.Shell
$shortcut = $shell.CreateShortcut($shortcutPath)
if ((Test-Path -LiteralPath $shortcutPath) -and $shortcut.TargetPath -ne $launcher) {
    throw "A different Barco Batch Import shortcut already exists: $shortcutPath"
}
$shortcut.TargetPath = $launcher
$shortcut.Arguments = ""
$shortcut.WorkingDirectory = $ProjectRoot
$shortcut.WindowStyle = 7
$shortcut.Description = "LIVE Barco batch import checks every two hours after Windows sign-in"
$shortcut.Save()

Write-Host "LIVE batch import autostart installed for the current Windows user: $shortcutPath"
Write-Host "Runs after Windows sign-in, NOT before sign-in. The first check is immediate, then every 2 hours."
Write-Host "No import was started by this installer. Existing workers were not stopped or restarted."
Write-Host "To start now, run Start Batch Import.cmd. Keep the computer awake and the launcher running."
