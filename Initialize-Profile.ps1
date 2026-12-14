<#
.SYNOPSIS
    Prepares RoomStats for one organization or group of rooms from a profile file.

.DESCRIPTION
    A profile is a PowerShell data file (*.profile.psd1) with the settings of one organization
    or group of rooms. Initialize-Profile.ps1 reads it and creates the files that RoomStats
    uses, so a fresh copy of the repository is ready with one command:

      Settings   -> RoomStats.settings.psd1 next to RoomStats.ps1 (or -SettingsFile)
      PowerBI    -> powerbi-local\<ReportTitle>\: a copy of the Power BI report template
                    (powerbi\template) with the SharePoint site, data folder, report title,
                    footnote and theme of the profile, ready to open in Power BI Desktop
      Publish    -> used only by tools\Test-PublicTree.ps1

    The files created are not part of the repository (see .gitignore), so 'git pull' never
    conflicts with them. After updating the repository, run this script again.

    An existing settings file with different content is kept as
    <name>.bak-<yyyyMMdd-HHmmss> before it is replaced.
    An existing Power BI copy is moved to powerbi-local\_backup\<name>-<yyyyMMdd-HHmmss>.

    The profile is a PowerShell data file. If it contains non-ASCII characters (for example in
    PowerBI.Footnote), save it as UTF-8 with BOM so that Windows PowerShell 5.1 reads it correctly.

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

$scriptVersion = '1.5.2'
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
        $keys = @(Get-SortedKeys $Value)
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
function Get-TemplateHash {
    # Fingerprint of a report template folder: the files' paths and contents, line endings
    # ignored. Caches and draft DAX queries do not count.
    param([string]$Folder)
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $root = (Resolve-Path -LiteralPath $Folder).Path.TrimEnd('\', '/')
        $files = @(Get-ChildItem -LiteralPath $root -Recurse -File -Force | ForEach-Object {
                [pscustomobject]@{ Rel = $_.FullName.Substring($root.Length + 1).Replace('\', '/'); Full = $_.FullName }
            } | Where-Object { $_.Rel -notmatch '(^|/)\.pbi/(cache\.abf|localSettings\.json)$' -and $_.Rel -notmatch '(^|/)DAXQueries/' } | Sort-Object Rel)
        $sb = New-Object System.Text.StringBuilder
        foreach ($f in $files) {
            $bytes = [System.IO.File]::ReadAllBytes($f.Full)
            if ($f.Rel -match '\.(json|pbip|pbir|pbism|platform|tmdl|dax)$') {
                $bytes = [System.Text.Encoding]::UTF8.GetBytes(([System.Text.Encoding]::UTF8.GetString($bytes) -replace "`r`n", "`n"))
            }
            [void]$sb.Append($f.Rel).Append(':').Append(([System.BitConverter]::ToString($sha.ComputeHash($bytes)) -replace '-', '')).Append("`n")
        }
        return ([System.BitConverter]::ToString($sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($sb.ToString()))) -replace '-', '')
    } finally { $sha.Dispose() }
}

function ConvertTo-JsonText {
    # Text as it must appear inside a JSON string (without the quotes).
    param([string]$Text)
    $j = ConvertTo-Json -InputObject $Text -Compress
    return $j.Substring(1, $j.Length - 2)
}

$reportFolder = $null
if ($data.Contains('PowerBI') -and $null -ne $data['PowerBI']) {
    $pb = $data['PowerBI']
    if ($pb -isnot [System.Collections.IDictionary]) { throw 'The PowerBI section of the profile must be a hashtable: PowerBI = @{ SiteUrl = ...; ... }' }
    foreach ($k in @($pb.Keys)) {
        if (@('SiteUrl', 'DataPath', 'ReportTitle', 'Footnote', 'ThemeFile') -notcontains $k) { Write-Warning ("Unknown key '{0}' in the PowerBI section is ignored." -f $k) }
    }
    foreach ($k in @('SiteUrl', 'DataPath', 'ReportTitle')) {
        if (-not $pb.Contains($k) -or -not ([string]$pb[$k]).Trim()) { throw ("PowerBI.{0} is missing in the profile." -f $k) }
    }
    $template = Join-Path (Join-Path $repo 'powerbi') 'template'
    if (-not (Test-Path -LiteralPath (Join-Path $template 'RoomStats.pbip'))) {
        Write-Warning ('Power BI template not found ({0}); the PowerBI section is skipped.' -f $template)
    } else {
        $title = ([string]$pb['ReportTitle']).Trim()
        $name = ($title -replace '[\\/:*?"<>|]', '-').Trim().TrimEnd('.')
        $footnote = if ($pb.Contains('Footnote') -and $null -ne $pb['Footnote']) { [string]$pb['Footnote'] } else { '' }
        $values = @{
            SiteUrl     = ([string]$pb['SiteUrl']).Trim()
            DataPath    = ([string]$pb['DataPath']).Trim().Trim('/')
            ReportTitle = $title
            ReportName  = $name
            Footnote    = $footnote
        }

        $localRoot = Join-Path $repo 'powerbi-local'
        $reportFolder = Join-Path $localRoot $name
        $pbBackup = $null
        if (Test-Path -LiteralPath $reportFolder) {
            if (Get-Process -Name 'PBIDesktop' -ErrorAction SilentlyContinue) {
                throw 'Power BI Desktop is running. Save your work, close Power BI Desktop and run this script again (the prepared report is replaced).'
            }
            # Keep the previous copy: it may hold changes made in Power BI Desktop.
            $backupRoot = Join-Path $localRoot '_backup'
            if (-not (Test-Path -LiteralPath $backupRoot)) { [void](New-Item -ItemType Directory -Path $backupRoot) }
            $pbBackup = Join-Path $backupRoot ('{0}-{1}' -f $name, (Get-Date).ToString('yyyyMMdd-HHmmss', $inv))
            Move-Item -LiteralPath $reportFolder -Destination $pbBackup
            Write-Host ('Previous Power BI copy moved to {0}' -f $pbBackup) -ForegroundColor Yellow
        }
        [void](New-Item -ItemType Directory -Path $reportFolder -Force)
        Copy-Item -Path (Join-Path $template 'RoomStats.Report') -Destination (Join-Path $reportFolder "$name.Report") -Recurse -Force
        Copy-Item -Path (Join-Path $template 'RoomStats.SemanticModel') -Destination (Join-Path $reportFolder "$name.SemanticModel") -Recurse -Force
        Copy-Item -LiteralPath (Join-Path $template 'RoomStats.pbip') -Destination (Join-Path $reportFolder "$name.pbip")
        # Draft DAX queries are not part of the template: keep the ones of the previous copy.
        if ($pbBackup) {
            $oldQueries = Join-Path (Join-Path $pbBackup "$name.SemanticModel") 'DAXQueries'
            if (Test-Path -LiteralPath $oldQueries) {
                Copy-Item -Path $oldQueries -Destination (Join-Path $reportFolder "$name.SemanticModel") -Recurse -Force
                Write-Host 'DAX queries of the previous copy kept.' -ForegroundColor Green
            }
        }

        $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
        $textExt = @('.json', '.pbip', '.pbir', '.pbism', '.platform', '.tmdl', '.dax')
        $left = @()
        foreach ($f in @(Get-ChildItem -LiteralPath $reportFolder -Recurse -File -Force)) {
            if ($textExt -notcontains $f.Extension.ToLowerInvariant()) { continue }
            $t = [System.IO.File]::ReadAllText($f.FullName, [System.Text.Encoding]::UTF8)
            if ($t.IndexOf('@@RS:') -lt 0) { continue }
            foreach ($k in $values.Keys) {
                $token = '@@RS:{0}@@' -f $k
                if ($t.IndexOf($token) -lt 0) { continue }
                # TMDL holds Power Query text literals ("" inside); the other files are JSON.
                $v = if ($f.Extension -ieq '.tmdl') { $values[$k] -replace '"', '""' } else { ConvertTo-JsonText $values[$k] }
                $t = $t.Replace($token, $v)
            }
            if ($t.IndexOf('@@RS:') -ge 0) { $left += $f.FullName }
            [System.IO.File]::WriteAllText($f.FullName, $t, $utf8NoBom)
        }
        if ($left.Count -gt 0) { throw ('Unknown placeholders left in: {0}' -f ($left -join ', ')) }

        if ($pb.Contains('ThemeFile') -and ([string]$pb['ThemeFile']).Trim()) {
            $theme = [string]$pb['ThemeFile']
            if (-not [System.IO.Path]::IsPathRooted($theme)) { $theme = Join-Path (Split-Path $profilePath -Parent) $theme }
            if (-not (Test-Path -LiteralPath $theme)) { throw ("PowerBI.ThemeFile not found: {0}" -f $theme) }
            try { [void]([System.IO.File]::ReadAllText($theme) | ConvertFrom-Json) }
            catch { throw ("PowerBI.ThemeFile is not a valid JSON theme: {0}" -f $_.Exception.Message) }
            $themeTarget = $reportFolder
            foreach ($part in @("$name.Report", 'StaticResources', 'RegisteredResources', 'RoomStats_theme.json')) { $themeTarget = Join-Path $themeTarget $part }
            Copy-Item -LiteralPath $theme -Destination $themeTarget -Force
            Write-Host ('Theme: {0}' -f (Split-Path $theme -Leaf)) -ForegroundColor Green
        }
        # Record which template this copy was made from (checked by tools\Save-PowerBITemplate.ps1).
        $stamp = [ordered]@{ TemplateHash = (Get-TemplateHash $template); CreatedAt = (Get-Date).ToString('yyyy-MM-ddTHH:mm:ss', $inv); Profile = (Split-Path $profilePath -Leaf); Version = $scriptVersion }
        [System.IO.File]::WriteAllText((Join-Path $reportFolder '.roomstats-template.json'), (ConvertTo-Json $stamp), $utf8NoBom)
        Write-Host ('Power BI report prepared: {0}' -f (Join-Path $reportFolder "$name.pbip")) -ForegroundColor Green
    }
}

Write-Host ''
Write-Host 'Next steps:' -ForegroundColor Cyan
$settingsArg = if ($SettingsFile) { " -SettingsFile '{0}'" -f $target } else { '' }
Write-Host ("  .\RoomStats.ps1{0} -ListRooms" -f $settingsArg)
Write-Host ("  .\RoomStats.ps1{0} -From 2026-01-01 -To 2026-03-31" -f $settingsArg)
if ($reportFolder) {
    Write-Host ('  Open {0} in Power BI Desktop, refresh and publish.' -f (Join-Path $reportFolder ((Split-Path $reportFolder -Leaf) + '.pbip')))
    Write-Host '  Changes to the report itself: save them back with .\tools\Save-PowerBITemplate.ps1 before the next run of this script.'
}
