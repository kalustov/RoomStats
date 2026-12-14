<#
.SYNOPSIS
    Prepares RoomStats for one organization or group of rooms from a profile file.

.DESCRIPTION
    A profile is a PowerShell data file (*.profile.psd1) with the settings of one organization
    or group of rooms. Initialize-Profile.ps1 reads it and creates the files that RoomStats
    uses, so a fresh copy of the repository is ready with one command:

      Settings   -> RoomStats.settings.psd1 next to RoomStats.ps1 (or -SettingsFile)
      PowerBI    -> used to prepare the Power BI report (when a report template is present)
      Publish    -> used only by tools\Test-PublicTree.ps1

    The files created are not part of the repository (see .gitignore), so 'git pull' never
    conflicts with them. After updating the repository, run this script again.

    An existing settings file with different content is kept as
    <name>.bak-<yyyyMMdd-HHmmss> before it is replaced.

    A profile can hold names, addresses and holidays of your organization: share it inside
    your organization only, never in a public repository.

.PARAMETER ProfileFile
    Path of the profile (*.profile.psd1). See profiles\example.profile.psd1.

.PARAMETER SettingsFile
    Settings file to create. Default: RoomStats.settings.psd1 next to RoomStats.ps1. Use another
    name for a second group of rooms, for example RoomStats.branch.settings.psd1, and run
    RoomStats.ps1 and tools\Copy-PowerBI-Data.ps1 with -SettingsFile.

.EXAMPLE
    .\Initialize-Profile.ps1 .\profiles\example.profile.psd1

.EXAMPLE
    .\Initialize-Profile.ps1 .\branch.profile.psd1 -SettingsFile .\RoomStats.branch.settings.psd1
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true, Position = 0)]
    [string]$ProfileFile,
    [string]$SettingsFile
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$scriptVersion = '1.5.0'
$repo = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$inv = [System.Globalization.CultureInfo]::InvariantCulture

# Settings known to RoomStats.ps1, in the order they are written.
$knownSettings = @('Pattern', 'Exclude', 'Unavailable', 'WorkStart', 'WorkEnd', 'HourFrom', 'HourTo', 'Holidays',
    'CacheDays', 'MaxRetries', 'FinalAfterDays', 'Upn', 'OutDir', 'PowerBIDir')
$knownSections = @('Settings', 'PowerBI', 'Publish')
# Key order inside small hashtables (Unavailable entries).
$preferredKeys = @('Room', 'From', 'To', 'Reason')

function Test-IsScalar {
    param($Value)
    return ($null -eq $Value -or $Value -is [string] -or $Value -is [bool] -or $Value -is [int] -or $Value -is [long] -or $Value -is [double] -or $Value -is [decimal])
}

function Format-Key {
    param([string]$Key)
    if ($Key -match '^[A-Za-z_][A-Za-z0-9_]*$') { return $Key }
    return "'" + ($Key -replace "'", "''") + "'"
}

function Get-SortedKeys {
    param([System.Collections.IDictionary]$Table)
    $keys = @($Table.Keys | ForEach-Object { [string]$_ })
    $first = @($preferredKeys | Where-Object { $keys -contains $_ })
    $rest = @($keys | Where-Object { $preferredKeys -notcontains $_ } | Sort-Object)
    return @($first + $rest)
}

function ConvertTo-Psd1Text {
    # Writes a value as PowerShell data file text. Hashtables with scalar values inside an array
    # are written on one line; other hashtables and long arrays on several lines.
    param($Value, [int]$Indent = 0, [switch]$Inline)
    $pad = ' ' * $Indent
    $inner = ' ' * ($Indent + 4)
    if ($null -eq $Value) { return '$null' }
    if ($Value -is [bool]) { if ($Value) { return '$true' } else { return '$false' } }
    if ($Value -is [string]) { return "'" + ($Value -replace "'", "''") + "'" }
    if ($Value -is [int] -or $Value -is [long] -or $Value -is [double] -or $Value -is [decimal]) { return ([string]::Format($inv, '{0}', $Value)) }
    if ($Value -is [System.Collections.IDictionary]) {
        $keys = Get-SortedKeys $Value
        if ($keys.Count -eq 0) { return '@{}' }
        $allScalar = @($keys | Where-Object { -not (Test-IsScalar $Value[$_]) }).Count -eq 0
        if ($Inline -and $allScalar) {
            $parts = foreach ($k in $keys) { '{0} = {1}' -f (Format-Key $k), (ConvertTo-Psd1Text $Value[$k]) }
            return '@{ ' + ($parts -join '; ') + ' }'
        }
        $lines = @('@{')
        foreach ($k in $keys) { $lines += ('{0}{1} = {2}' -f $inner, (Format-Key $k), (ConvertTo-Psd1Text $Value[$k] ($Indent + 4))) }
        $lines += ($pad + '}')
        return ($lines -join "`r`n")
    }
    if ($Value -is [System.Collections.IEnumerable]) {
        $items = @($Value)
        if ($items.Count -eq 0) { return '@()' }
        $allScalar = @($items | Where-Object { -not (Test-IsScalar $_) }).Count -eq 0
        if ($allScalar -and $items.Count -le 5) {
            return '@(' + ((@($items | ForEach-Object { ConvertTo-Psd1Text $_ })) -join ', ') + ')'
        }
        $lines = @('@(')
        foreach ($i in $items) { $lines += ($inner + (ConvertTo-Psd1Text $i ($Indent + 4) -Inline)) }
        $lines += ($pad + ')')
        return ($lines -join "`r`n")
    }
    throw ("Value of type {0} cannot be written to a settings file." -f $Value.GetType().FullName)
}

# ---- Read and check the profile ----
if (-not (Test-Path -LiteralPath $ProfileFile)) { throw "Profile not found: $ProfileFile" }
$profilePath = (Resolve-Path -LiteralPath $ProfileFile).Path
try { $data = Import-PowerShellDataFile -LiteralPath $profilePath }
catch { throw ("The profile {0} could not be read: {1}" -f $profilePath, $_.Exception.Message) }

foreach ($k in @($data.Keys)) {
    if ($knownSections -notcontains $k) { Write-Warning ("Unknown section '{0}' in the profile is ignored (known: {1})." -f $k, ($knownSections -join ', ')) }
}
if (-not $data.Contains('Settings') -or $data['Settings'] -isnot [System.Collections.IDictionary]) {
    throw "The profile has no Settings section. Write it as: Settings = @{ Pattern = @('...'); ... }"
}
$settings = $data['Settings']
foreach ($k in @($settings.Keys)) {
    if ($knownSettings -notcontains $k) { Write-Warning ("Unknown setting '{0}' in the profile: it is copied, but RoomStats ignores it." -f $k) }
}
if (-not $settings.Contains('Pattern') -or @($settings['Pattern'] | Where-Object { $_ }).Count -eq 0) {
    throw "Settings.Pattern is missing or empty in the profile: at least one room address mask is required."
}

# ---- Write the settings file ----
if (-not $SettingsFile) { $target = Join-Path $repo 'RoomStats.settings.psd1' }
elseif ([System.IO.Path]::IsPathRooted($SettingsFile)) { $target = $SettingsFile }
else { $target = [System.IO.Path]::GetFullPath((Join-Path (Get-Location).Path $SettingsFile)) }

$ordered = @($knownSettings | Where-Object { $settings.Contains($_) }) + @(@($settings.Keys | ForEach-Object { [string]$_ }) | Where-Object { $knownSettings -notcontains $_ } | Sort-Object)
$lines = @(
    ('# RoomStats settings, created by Initialize-Profile.ps1 {0} from {1}' -f $scriptVersion, (Split-Path $profilePath -Leaf)),
    '# Changes made here are lost when Initialize-Profile.ps1 runs again: change the profile instead.',
    '@{'
)
foreach ($k in $ordered) { $lines += ('    {0} = {1}' -f (Format-Key $k), (ConvertTo-Psd1Text $settings[$k] 4)) }
$lines += '}'
$text = ($lines -join "`r`n") + "`r`n"

$utf8 = New-Object System.Text.UTF8Encoding($true)
$tmp = "$target.tmp.psd1"
[System.IO.File]::WriteAllText($tmp, $text, $utf8)
try { [void](Import-PowerShellDataFile -LiteralPath $tmp) }
catch {
    Remove-Item -LiteralPath $tmp -Force
    throw ("The settings file could not be created (check the values in the profile): {0}" -f $_.Exception.Message)
}

$changed = $true
if (Test-Path -LiteralPath $target) {
    $old = [System.IO.File]::ReadAllText($target)
    # Ignore the first line (it names the profile and version).
    $strip = { param($t) (($t -replace "`r`n", "`n").Split("`n") | Select-Object -Skip 1) -join "`n" }
    if ((& $strip $old) -eq (& $strip $text)) { $changed = $false }
    else {
        $backup = '{0}.bak-{1}' -f $target, (Get-Date).ToString('yyyyMMdd-HHmmss', $inv)
        Copy-Item -LiteralPath $target -Destination $backup
        Write-Host ('Previous settings file kept as {0}' -f (Split-Path $backup -Leaf)) -ForegroundColor Yellow
    }
}
if ($changed) {
    Move-Item -LiteralPath $tmp -Destination $target -Force
    Write-Host ('Settings file written: {0}' -f $target) -ForegroundColor Green
} else {
    Remove-Item -LiteralPath $tmp -Force
    Write-Host ('Settings file is up to date: {0}' -f $target) -ForegroundColor Green
}

# ---- Power BI ----
if ($data.Contains('PowerBI') -and $null -ne $data['PowerBI']) {
    $template = Join-Path $repo 'powerbi\template'
    if (-not (Test-Path -LiteralPath $template)) {
        Write-Warning 'The profile has a PowerBI section, but this copy of RoomStats has no Power BI template (powerbi\template); the section is skipped.'
    } else {
        Write-Warning 'Preparing the Power BI report from the template is not available in this version yet; the PowerBI section is skipped.'
    }
}

Write-Host ''
Write-Host 'Next steps:' -ForegroundColor Cyan
$settingsArg = if ($SettingsFile) { " -SettingsFile '{0}'" -f $target } else { '' }
Write-Host ("  .\RoomStats.ps1{0} -ListRooms" -f $settingsArg)
Write-Host ("  .\RoomStats.ps1{0} -From 2026-01-01 -To 2026-03-31" -f $settingsArg)
