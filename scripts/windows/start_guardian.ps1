$ErrorActionPreference = "Stop"
. (Join-Path $PSScriptRoot "common.ps1")
$logDirectory = Join-Path $ProjectRoot "automation_artifacts\guardian"
New-Item -ItemType Directory -Force $logDirectory | Out-Null
$transcribing = $false
$exitCode = 1
try {
    Start-Transcript -Path (Join-Path $logDirectory "launcher.log") -Append -Force | Out-Null
    $transcribing = $true
    Write-Host "Guardian launcher: $([Security.Principal.WindowsIdentity]::GetCurrent().Name)"
    Write-Host "Checkout: $ProjectRoot"

    # Task Scheduler can retain PATH and BARCO variables from before installation.
    $machinePath = [Environment]::GetEnvironmentVariable("Path", "Machine")
    $userPath = [Environment]::GetEnvironmentVariable("Path", "User")
    $env:Path = "$machinePath;$userPath;$env:Path"
    foreach ($entry in [Environment]::GetEnvironmentVariables("User").GetEnumerator()) {
        if ($entry.Key -like "BARCO_*") {
            [Environment]::SetEnvironmentVariable($entry.Key, $entry.Value, "Process")
        }
    }
    $config = Get-BarcoConfigPath "guardian_config.json"
    if (-not (Test-Path -LiteralPath $config -PathType Leaf)) {
        throw "Run install_guardian.ps1 first. No guardian config found."
    }
    $launcher = (Get-Command py -CommandType Application -ErrorAction Stop).Source
    $python = & $launcher -c "import sys; print(sys.executable)"
    if ($LASTEXITCODE -ne 0 -or -not $python -or -not (Test-Path -LiteralPath $python -PathType Leaf)) {
        throw "Python launcher did not resolve an installed interpreter."
    }
    Write-Host "Python: $python"
    Write-Host "Starting Barco Guardian (this is not yet a readiness confirmation)..."
    Write-Host "Wait for 'Uvicorn running on ...:8082' and 'API confirmed reachable'."
    Write-Host "Keep this window open for a manual run. No projector commands are sent."
    & $python -u -m barco.guardian.agent --config $config
    $exitCode = $LASTEXITCODE
    Write-Host "Barco Guardian exited. Exit code: $exitCode"
} catch {
    Write-Host "Guardian launcher FAILED: $($_.Exception.Message)"
    Write-Host "Location: $($_.InvocationInfo.PositionMessage)"
} finally {
    if ($transcribing) { Stop-Transcript | Out-Null }
}
exit $exitCode
