<#
.SYNOPSIS
    Copies RoomStats data and settings to the OneDrive folder used by the Power BI report.

.DESCRIPTION
    Copies the settings file (RoomStats.settings.psd1 next to RoomStats.ps1, or -SettingsFile) to
    <Destination>\config\RoomStats.settings.psd1, the run
    folders from <OutDir> to <Destination>\out and the final months from <OutDir>\final to
    <Destination>\out\final. In run folders new and changed files are copied; Excel workbooks
    and archived run folders (*_old_*) are skipped. Final months are only added: a final month that already
    exists in OneDrive (for example from another computer) is never overwritten. Files deleted
    locally are NOT deleted in OneDrive.

.PARAMETER SettingsFile
    Settings file to use, for example one created by Initialize-Profile.ps1 for a second group of
    rooms. Default: RoomStats.settings.psd1 next to RoomStats.ps1. In the destination it is always
    saved as config\RoomStats.settings.psd1, the name the Power BI report reads.

.PARAMETER Destination
    Target folder (the folder read by the Power BI report). Default: PowerBIDir in
    the settings file (environment variables are expanded), otherwise
    <OneDrive for work>\PowerBI-Data\RoomStats, where OneDrive for work is %OneDriveCommercial%
    (or %OneDrive% if that is not defined).

.PARAMETER OutDir
    Output folder of RoomStats. Default: OutDir in the settings file (environment
    variables such as %OneDrive% are expanded), or 'out' next to RoomStats.ps1.

.EXAMPLE
    .\tools\Copy-PowerBI-Data.ps1

.EXAMPLE
    .\RoomStats.ps1 -All -From 2026-07-01 -To 2026-12-31; if ($LASTEXITCODE -eq 0) { .\tools\Copy-PowerBI-Data.ps1 }
    Copies only if the run completed every room and month (exit code 0).

.EXAMPLE
    .\RoomStats.ps1 -SettingsFile .\RoomStats.branch.settings.psd1 -All -From 2026-07-01 -To 2026-12-31 -Update; if ($LASTEXITCODE -eq 0) { .\tools\Copy-PowerBI-Data.ps1 -SettingsFile .\RoomStats.branch.settings.psd1 }
    The same with a second settings file.
#>
[CmdletBinding()]
param(
    [string]$SettingsFile,
    [string]$Destination,
    [string]$OutDir
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repo = Split-Path $PSScriptRoot -Parent          # folder with RoomStats.ps1
$settings = if ($SettingsFile) { (Resolve-Path -LiteralPath $SettingsFile).Path } else { Join-Path $repo 'RoomStats.settings.psd1' }
$cfg = if (Test-Path -LiteralPath $settings) { Import-PowerShellDataFile -LiteralPath $settings } else { @{} }
if (-not $OutDir) {
    # Same rule as RoomStats.ps1: OutDir from the settings file, otherwise 'out' next to the script
    $OutDir = if ($cfg.Contains('OutDir') -and $cfg['OutDir']) { [string]$cfg['OutDir'] } else { Join-Path $repo 'out' }
}
$OutDir = [Environment]::ExpandEnvironmentVariables($OutDir)

if (-not $Destination -and $cfg.Contains('PowerBIDir') -and $cfg['PowerBIDir']) {
    $Destination = [Environment]::ExpandEnvironmentVariables([string]$cfg['PowerBIDir'])
}
if (-not $Destination) {
    $oneDrive = if ($env:OneDriveCommercial) { $env:OneDriveCommercial } else { $env:OneDrive }
    if (-not $oneDrive) { throw 'OneDrive for work was not found (%OneDriveCommercial% and %OneDrive% are empty). Use -Destination.' }
    $Destination = Join-Path $oneDrive 'PowerBI-Data\RoomStats'
}
foreach ($path in @($OutDir, $Destination)) {
    if ($path -match '%[^%\\]+%') { throw ("'{0}' uses an environment variable that is not defined on this computer ({1})." -f $path, $Matches[0]) }
}
if (-not (Test-Path -LiteralPath $settings)) { throw "Settings file not found: $settings" }
if (-not (Test-Path -LiteralPath $OutDir)) { throw "Output folder not found: $OutDir" }

foreach ($d in @("$Destination\config", "$Destination\out")) {
    if (-not (Test-Path -LiteralPath $d)) { New-Item -ItemType Directory -Path $d | Out-Null }
}

Copy-Item -LiteralPath $settings -Destination "$Destination\config\RoomStats.settings.psd1" -Force
Write-Host "Settings copied to $Destination\config" -ForegroundColor Green

# Run folders: /E subfolders, /XD skip archived runs and the final store,
# /XF skip temporary files and Excel workbooks (Power BI does not need them)
robocopy $OutDir "$Destination\out" /E /XD '*_old_*' (Join-Path $OutDir 'final') /XF '*.tmp' '*.xlsx' /NFL /NDL /NJH /NP | Out-Host
if ($LASTEXITCODE -ge 8) { throw "robocopy failed (exit code $LASTEXITCODE)." }

# Final months: add new files only (/XC /XN /XO = never replace a file that exists in OneDrive)
$final = Join-Path $OutDir 'final'
if (Test-Path -LiteralPath $final) {
    robocopy $final "$Destination\out\final" /E /XC /XN /XO /XF '*.tmp' /NFL /NDL /NJH /NP | Out-Host
    if ($LASTEXITCODE -ge 8) { throw "robocopy failed (exit code $LASTEXITCODE)." }
}
Write-Host "Data copied to $Destination\out" -ForegroundColor Green
