# Purpose: Build <name>setup.cmd, the double-click installer of one add-in, for a release
# Usage:   ./scripts/mksetup.ps1 -Product excelUI -Out rel/excelUIsetup.cmd
# Note:    The .cmd is scripts/setup.cmd (launcher) followed by scripts/setup.ps1 (the installer), so the
#          installer exists once. -From <folder or address> reads the two files from elsewhere: wordUI's release
#          uses https://github.com/therepos/excelUI/raw/main/scripts
param(
    [Parameter(Mandatory = $true)][string]$Product,
    [Parameter(Mandatory = $true)][string]$Out,
    [string]$From = $PSScriptRoot
)
$ErrorActionPreference = "Stop"

function Read-Part([string]$Name) {
    if ($From -match '^https://') {
        $ProgressPreference = "SilentlyContinue"
        return [string](Invoke-WebRequest -Uri "$From/$Name" -UseBasicParsing).Content
    }
    return [IO.File]::ReadAllText((Join-Path $From $Name))
}

$stub = (Read-Part "setup.cmd").Replace("__PRODUCT__", $Product)
$body = Read-Part "setup.ps1"
if ($body -notmatch "Name = '$([regex]::Escape($Product))'") { throw "setup.ps1 does not know the add-in '$Product'." }
$text = (($stub.TrimEnd() + "`n" + $body) -split "`r`n|`n|`r") -join "`r`n"
if ($text -match '[^\x00-\x7F]') { throw "The installer must be ASCII only." }
[IO.File]::WriteAllText($Out, $text, [Text.Encoding]::ASCII)
Write-Host "Built $Out ($Product)"
