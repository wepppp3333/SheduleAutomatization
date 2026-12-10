$ProjectRoot = Split-Path (Split-Path $PSScriptRoot -Parent) -Parent
Set-Location -LiteralPath $ProjectRoot

function Get-BarcoConfigPath([string]$Name) {
    $legacy = Join-Path $ProjectRoot $Name
    if (Test-Path -LiteralPath $legacy -PathType Leaf) { return $legacy }
    return (Join-Path $ProjectRoot ("config/" + $Name))
}
