#Requires -Version 5.1
<#
.SYNOPSIS
    Collects meeting data from Exchange Online meeting rooms (via classic Outlook)
    and builds an Excel workbook with raw data and formula-based utilization statistics.

.DESCRIPTION
    RoomStats reads the calendars of selected meeting rooms for a chosen period and
    produces RoomStats_<label>_<from>-<to>.xlsx with the sheets Summary, ByWeekday,
    ByHour, ByOrganizer, Meetings and Params. All statistics are Excel formulas that
    reference the raw data, so editing work hours or holidays on the Params sheet
    recalculates the whole workbook.

    How it works:
      1. Room list: Exchange Online (Get-Recipient), cached in rooms_cache.csv next to
         the script. While the cache is valid, Exchange Online is not contacted at all.
         The server is queried with a broad prefix; the exact masks (-Pattern) and the
         exclusions (Exclude in the settings file, -Exclude) are applied locally.
      2. Room selection: Out-GridView (multi-select) or a console menu; -All skips it.
      3. Meetings: classic Outlook COM, using the existing Outlook session (no extra
         sign-in). Recurring meetings are counted per occurrence, cancelled meetings
         are excluded. A meeting belongs to the month in which it starts.
      4. Checkpointing: the work is split into units of one room x one whole calendar
         month. Each room is read in one pass over its months, and every month is saved
         as soon as it is complete, so an interrupted run can be resumed without losing
         completed work.
      5. Final months: a month read at least FinalAfterDays days (settings file,
         default 3) after it ended is stored once in <OutDir>\final\v1 and is never
         read again, in any later run and for any period. Other months are stored in
         the run folder and read again by later runs.
      6. The workbook is built from the stored months only (-ReportOnly rebuilds it
         without reading Outlook again). Meetings are cut at the end of the period;
         meetings that started before the period are not included.

    Settings: RoomStats.settings.psd1 next to the script holds the room masks, exclusions,
    periods when rooms were unavailable (maintenance, not yet opened, closed), working day, the
    organization's holidays and technical defaults. -ListRooms shows the exclusions and the
    unavailability periods of every room. The resolved periods are also written to
    <OutDir>\unavailable.csv for the Power BI report. It is created with
    default values on the first run. Values given on the command line override it.

    Requirements: classic Outlook (not New Outlook) with a configured mail profile,
    Reviewer permission on the room calendars, modules ImportExcel and (for refreshing
    the room list) ExchangeOnlineManagement. No admin rights are needed and no data
    leaves the computer.

.PARAMETER Pattern
    One or more address masks for the rooms (wildcards * and ?). A mask without '@' is
    compared with the part of each SMTP address before '@'; a mask with '@' is compared
    with the full address. Primary and secondary addresses are both checked.
    Default: Pattern in the settings file (required: there is no built-in default).

.PARAMETER Exclude
    Additional masks of rooms to exclude, added to Exclude in the settings file. Compared
    with all SMTP addresses (same rules as -Pattern) and with the room display name.

.PARAMETER SettingsFile
    Path of the settings file. Default: RoomStats.settings.psd1 next to the script.

.PARAMETER RoomType
    Resource types to include: Room, Equipment, Workspace. Default: all three.

.PARAMETER MinCapacity
    Exclude rooms whose capacity is known and lower than this value. Default: 0 (off).

.PARAMETER ListRooms
    Show which rooms match the masks, which are excluded (and why) and the unavailability
    periods of each room, then exit. Does not read any calendar.

.PARAMETER From
    First day of the period (yyyy-MM-dd). Prompted if omitted (default: previous month).

.PARAMETER To
    Last day of the period, inclusive (yyyy-MM-dd). Prompted if omitted.

.PARAMETER All
    Use all matching rooms; skip the selection dialog.

.PARAMETER WorkStart
    Start of the working day (hour, 0-23). Default: WorkStart in the settings file (9).

.PARAMETER WorkEnd
    End of the working day (hour, 1-24). Default: WorkEnd in the settings file (18).

.PARAMETER RefreshRooms
    Ignore the room cache and read the room list from Exchange Online.

.PARAMETER CacheDays
    Lifetime of the room cache in days. Default: settings file (30).

.PARAMETER Resume
    If a run folder for the same masks and period exists, continue it without asking: read
    only the months that are missing (and months that can now be stored as final).

.PARAMETER Update
    If a run folder for the same masks and period exists, read again every month that is not
    final (for example the current month, failed and pending months) without asking. Final
    months are not read again.

.PARAMETER Restart
    Rarely needed. If a run folder for the same masks and period exists, archive it
    (..._old_<date-time>) and start a new one without asking. Final months are kept. Use it
    for a damaged run folder or one created by a version before 1.3.0.

.PARAMETER MaxRetries
    Attempts per room when the connection fails. A pass that saved at least one month does not
    count as a failed attempt. Default: settings file (3).

.PARAMETER ReportOnly
    Rebuild the workbook from the checkpoint data of an existing run; Outlook and
    Exchange Online are not used. Without -From/-To, the run is chosen from a list.

.PARAMETER Csv
    Also export the raw meeting data as CSV (UTF-8 with BOM, local list separator).

.PARAMETER OutlookProfile
    Outlook profile name, for users with several profiles. Used only if Outlook is not
    already running.

.PARAMETER Upn
    User principal name for Connect-ExchangeOnline (or Upn in the settings file). If empty,
    it is detected automatically
    (Windows sign-in, Office sign-in, then the Outlook account); you are asked only if all fail.

.PARAMETER OutDir
    Output folder for run folders, final months and workbooks. Default: settings file, or
    'out' next to the script. Windows environment variables can be used, for example
    '%OneDriveCommercial%\projects-data\RoomStats' (the same settings file then works on several computers).

.EXAMPLE
    .\RoomStats.ps1 -From 2026-01-01 -To 2026-03-31
    Select rooms in a dialog and build the report for the first quarter of 2026.

.EXAMPLE
    .\RoomStats.ps1 -All -From 2026-01-01 -To 2026-12-31 -Exclude 'HQ-Room_MB*'
    All rooms of the settings file except those starting with HQ-Room_MB, for the whole year.

.EXAMPLE
    .\RoomStats.ps1 -Pattern 'HQ-Room_*','BR-*' -ListRooms
    Check which rooms match the masks without reading any calendar.

.EXAMPLE
    .\RoomStats.ps1 -From 2026-01-01 -To 2026-03-31 -Resume
    Continue an interrupted run.

.EXAMPLE
    .\RoomStats.ps1 -All -From 2026-07-01 -To 2026-12-31 -Update
    Refresh the months that are not final yet (for example the current month).

.EXAMPLE
    .\RoomStats.ps1 -ReportOnly
    Rebuild the workbook of an existing run (choose it from a list).

.NOTES
    Version 1.5.1. Meeting subjects and organizers are personal data: share reports
    accordingly.
#>
[CmdletBinding()]
param(
    [string[]]$Pattern,
    [string[]]$Exclude = @(),
    [string]$SettingsFile,
    [ValidateSet('Room', 'Equipment', 'Workspace')]
    [string[]]$RoomType = @('Room', 'Equipment', 'Workspace'),
    [ValidateRange(0, 10000)]
    [int]$MinCapacity = 0,
    [switch]$ListRooms,
    [datetime]$From,
    [datetime]$To,
    [switch]$All,
    [ValidateRange(0, 23)]
    [int]$WorkStart,
    [ValidateRange(1, 24)]
    [int]$WorkEnd,
    [switch]$RefreshRooms,
    [ValidateRange(0, 3650)]
    [int]$CacheDays,
    [switch]$Resume,
    [switch]$Update,
    [switch]$Restart,
    [ValidateRange(1, 20)]
    [int]$MaxRetries,
    [switch]$ReportOnly,
    [switch]$Csv,
    [string]$OutlookProfile,
    [string]$Upn,
    [string]$OutDir
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------
$script:ScriptVersion = '1.5.1'
$script:ScriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$script:Inv = [System.Globalization.CultureInfo]::InvariantCulture
$script:IsPS7 = $PSVersionTable.PSVersion.Major -ge 6
$script:CacheFile = Join-Path $script:ScriptDir 'rooms_cache.csv'
$script:OldExcludeFile = Join-Path $script:ScriptDir 'rooms_exclude.txt'   # replaced by the settings file in 1.1.0
$script:MinRunVersion = [version]'1.3.0'    # run folders of older versions stored clipped months
$script:FinalIndex = @{}                     # unit key -> metadata of final months (see Initialize-FinalIndex)
$script:ReadThisRun = @{}                    # unit keys read and saved during this run
$script:LogFile = $null
$script:Settings = $null
$script:Bound = @{}
foreach ($k in $PSBoundParameters.Keys) { $script:Bound[$k] = $PSBoundParameters[$k] }
$script:TypeMap = @{ 'RoomMailbox' = 'Room'; 'EquipmentMailbox' = 'Equipment'; 'WorkspaceMailbox' = 'Workspace' }
$script:CheckpointColumns = @('Room', 'RoomAddress', 'Start', 'End', 'AllDay', 'Recurring', 'BusyStatus', 'Subject', 'Organizer', 'Attendees')
$script:Outlook = @{ App = $null; Ns = $null }

# HRESULT values (decimal, to avoid hex literal differences between PS versions)
$script:HR = @{
    ServerExecFailure = -2146959355   # 0x80080005 elevation mismatch (admin PowerShell vs. user Outlook)
    ClassNotReg       = -2147221164   # 0x80040154 Outlook COM class not registered
    AccessDenied      = -2147024891   # 0x80070005
    MapiNotFound      = -2147221233   # 0x8004010F
    MapiNoAccess      = -2147221239   # 0x80040109 (MAPI_E_NO_ACCESS)
}

# CSV switches that differ between Windows PowerShell 5.1 and PowerShell 7
$script:CsvArgs = @{}
if (-not $script:IsPS7) { $script:CsvArgs['NoTypeInformation'] = $true }

# ---------------------------------------------------------------------------
# Logging and console output
# ---------------------------------------------------------------------------
function Write-Log {
    param([string]$Message, [string]$Level = 'INFO')
    if (-not $script:LogFile) { return }
    $line = '{0} [{1}] {2}' -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss', $script:Inv), $Level, $Message
    try { Add-Content -LiteralPath $script:LogFile -Value $line -Encoding UTF8 } catch { }
}

function Write-Status {
    param([string]$Message, [ValidateSet('INFO', 'OK', 'WARN', 'ERROR', 'STEP')][string]$Level = 'INFO')
    $color = switch ($Level) {
        'OK' { 'Green' } 'WARN' { 'Yellow' } 'ERROR' { 'Red' } 'STEP' { 'Cyan' } default { 'Gray' }
    }
    $prefix = switch ($Level) {
        'OK' { '[ OK ]' } 'WARN' { '[WARN]' } 'ERROR' { '[FAIL]' } 'STEP' { '[====]' } default { '[    ]' }
    }
    Write-Host ('{0} {1}' -f $prefix, $Message) -ForegroundColor $color
    Write-Log -Message $Message -Level $Level
}

# ---------------------------------------------------------------------------
# General helpers
# ---------------------------------------------------------------------------
function Get-Prop {
    # Safe property read under StrictMode.
    param($Object, [string]$Name)
    if ($null -eq $Object) { return $null }
    if ($Object -is [System.Collections.IDictionary]) { return $Object[$Name] }
    $p = $Object.PSObject.Properties[$Name]
    if ($p) { return $p.Value }
    return $null
}

function ConvertTo-Hashtable {
    # Converts ConvertFrom-Json output to hashtables/arrays (PS 5.1 has no -AsHashtable).
    param($InputObject)
    if ($null -eq $InputObject) { return $null }
    if ($InputObject -is [System.Collections.IDictionary]) { return $InputObject }
    if ($InputObject -is [System.Management.Automation.PSCustomObject]) {
        $h = @{}
        foreach ($p in $InputObject.PSObject.Properties) { $h[$p.Name] = ConvertTo-Hashtable $p.Value }
        return $h
    }
    if ($InputObject -is [System.Collections.IEnumerable] -and $InputObject -isnot [string]) {
        $list = @()
        foreach ($i in $InputObject) { $list += , (ConvertTo-Hashtable $i) }
        return , $list
    }
    return $InputObject
}

function Move-FileAtomic {
    param([string]$Source, [string]$Destination)
    if (Test-Path -LiteralPath $Destination) {
        try {
            [System.IO.File]::Replace($Source, $Destination, [NullString]::Value)
            return
        } catch {
            # File.Replace is not supported on some file systems; fall back.
            Remove-Item -LiteralPath $Destination -Force
        }
    }
    [System.IO.File]::Move($Source, $Destination)
}

function Write-TextFileAtomic {
    param([string]$Path, [string]$Content)
    $tmp = "$Path.tmp"
    [System.IO.File]::WriteAllText($tmp, $Content, (New-Object System.Text.UTF8Encoding($true)))
    Move-FileAtomic -Source $tmp -Destination $Path
}

function Get-SafeName {
    param([string]$Text)
    $s = $Text -replace '[^A-Za-z0-9_\-\.]', ''
    if (-not $s) { $s = 'x' }
    return $s
}

function Get-ShortHash {
    param([string]$Text)
    $sha = [System.Security.Cryptography.SHA1]::Create()
    try {
        $bytes = $sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($Text))
        return (($bytes[0..1] | ForEach-Object { $_.ToString('x2') }) -join '')
    } finally { $sha.Dispose() }
}

function Format-IsoDate { param([datetime]$Date) return $Date.ToString('yyyy-MM-dd', $script:Inv) }
function Format-IsoDateTime { param([datetime]$Date) return $Date.ToString('yyyy-MM-ddTHH:mm:ss', $script:Inv) }
function ConvertTo-DateValue {
    # Accepts a [datetime] or an ISO 8601 string. Note: PowerShell 7 ConvertFrom-Json turns
    # ISO date strings into [datetime] automatically, Windows PowerShell 5.1 does not.
    param($Value, [string]$What = 'date')
    if ($Value -is [datetime]) { return [datetime]$Value }
    $text = [string]$Value
    $parsed = [datetime]::MinValue
    $formats = [string[]]@('yyyy-MM-ddTHH:mm:ss', 'yyyy-MM-dd', 'yyyy-MM-ddTHH:mm:ss.FFFFFFF', 'yyyy-MM-ddTHH:mm:ssK', 'yyyy-MM-ddTHH:mm:ss.FFFFFFFK')
    if ([datetime]::TryParseExact($text, $formats, $script:Inv, [System.Globalization.DateTimeStyles]::None, [ref]$parsed)) { return $parsed }
    throw ("Invalid {0} value '{1}' (expected yyyy-MM-dd or yyyy-MM-ddTHH:mm:ss)." -f $What, $text)
}

function ConvertFrom-IsoDateTime {
    param($Text)
    return (ConvertTo-DateValue -Value $Text -What 'date/time')
}

function Test-IsAdmin {
    try {
        $id = [System.Security.Principal.WindowsIdentity]::GetCurrent()
        return (New-Object System.Security.Principal.WindowsPrincipal($id)).IsInRole([System.Security.Principal.WindowsBuiltInRole]::Administrator)
    } catch { return $false }
}

function Read-Choice {
    param([string]$Prompt, [string[]]$Allowed)
    while ($true) {
        $answer = (Read-Host $Prompt).Trim().ToUpperInvariant()
        if ($answer.Length -gt 0 -and $Allowed -contains $answer.Substring(0, 1)) { return $answer.Substring(0, 1) }
        Write-Host ('Please answer one of: {0}' -f ($Allowed -join ', ')) -ForegroundColor Yellow
    }
}

function Read-DateFromHost {
    param([string]$Prompt, [datetime]$Default)
    while ($true) {
        $text = (Read-Host ('{0} [yyyy-MM-dd, Enter = {1}]' -f $Prompt, (Format-IsoDate $Default))).Trim()
        if (-not $text) { return $Default.Date }
        $parsed = [datetime]::MinValue
        if ([datetime]::TryParseExact($text, @('yyyy-MM-dd', 'yyyy-M-d'), $script:Inv, [System.Globalization.DateTimeStyles]::None, [ref]$parsed)) {
            return $parsed.Date
        }
        Write-Host 'Invalid date. Use the format yyyy-MM-dd, for example 2026-01-31.' -ForegroundColor Yellow
    }
}

# ---------------------------------------------------------------------------
# Settings file
# ---------------------------------------------------------------------------
function New-SettingsFile {
    # Writes a settings file with default values. Masks from the old rooms_exclude.txt are moved in.
    param([string]$Path)
    $excludeLines = @()
    if (Test-Path -LiteralPath $script:OldExcludeFile) {
        foreach ($line in [System.IO.File]::ReadAllLines($script:OldExcludeFile)) {
            $t = $line.Trim()
            if ($t.StartsWith('#')) { $excludeLines += ('        ' + $t) }
            elseif ($t) { $excludeLines += ("        '{0}'" -f ($t -replace "'", "''")) }
        }
    }
    if ($excludeLines.Count -eq 0) { $excludeLines = @("        # 'HQ-Room_MB*'") }
    $lines = @(
        "# RoomStats settings. Values given on the command line override the values in this file.",
        "# Format: PowerShell data file. Text goes in single quotes; a quote inside text is written twice.",
        "@{",
        "    # Room address masks (wildcards * and ?). A mask without '@' is compared with the part of",
        "    # the address before '@'; a mask with '@' with the full address.",
        "    # Required. Example: Pattern = @('HQ-Room_*')",
        "    Pattern    = @()",
        "",
        "    # Rooms to exclude: masks compared with the room addresses and display names.",
        "    Exclude    = @(")
    $lines += $excludeLines
    $lines += @(
        "    )",
        "",
        "    # Working day used for utilization (hours, 0-24).",
        "    WorkStart  = 9",
        "    WorkEnd    = 18",
        "",
        "    # Periods when a room could not be used (maintenance, not yet opened, closed). Working days",
        "    # of these periods are not counted as available, and meetings on them are not counted.",
        "    # Room = address mask, same rules as Exclude ('HQ-Room_1S_*' = a whole floor).",
        "    # From / To = first and last day, both included; leave one out for an open-ended period.",
        "    # Do not let periods of the same room overlap (the overlapping days would be counted twice).",
        "    Unavailable = @(",
        "        # Maintenance for two weeks:",
        "        # @{ Room = 'HQ-Room_0S_04'; From = '2027-03-01'; To = '2027-03-14'; Reason = 'Maintenance' }",
        "        # A single day:",
        "        # @{ Room = 'HQ-Room_5S_26'; From = '2027-02-10'; To = '2027-02-10'; Reason = 'Carpet cleaning' }",
        "        # Room opened on 1 October 2026 (no From = unavailable before):",
        "        # @{ Room = 'HQ-Room_1S_10'; To = '2026-09-30'; Reason = 'Opened on 1 Oct 2026' }",
        "        # Room closed from 1 June 2027 (no To = unavailable from then on):",
        "        # @{ Room = 'HQ-Room_2S_26'; From = '2027-06-01'; Reason = 'Closed' }",
        "        # A whole floor for one week:",
        "        # @{ Room = 'HQ-Room_1S_*'; From = '2027-04-12'; To = '2027-04-16'; Reason = 'Floor 1 painting' }",
        "    )",
        "",
        "    # Start-hour columns of the ByHour sheet. `$null = WorkStart .. WorkEnd-1.",
        "    HourFrom   = `$null",
        "    HourTo     = `$null",
        "",
        "    # Non-working days of the organization: 'yyyy-MM-dd' = 'description'. Weekends are always",
        "    # non-working. Several years can be kept here; only dates inside the report period are used.",
        "    Holidays   = @{",
        "        # '2026-01-01' = 'New Year''s Day'",
        "    }",
        "",
        "    # Room list cache lifetime (days) and attempts per room after connection errors.",
        "    CacheDays  = 30",
        "    MaxRetries = 3",
        "",
        "    # A month read at least this many days after it ended is stored as final and never read again.",
        "    FinalAfterDays = 3",
        "",
        "    # Exchange Online account (empty = detected automatically) and output folder",
        "    # (empty = 'out' next to the script; environment variables allowed, e.g. '%OneDriveCommercial%\RoomStats').",
        "    Upn        = ''",
        "    OutDir     = ''",
        "",
        "    # Folder read by the Power BI report (for tools\Copy-PowerBI-Data.ps1), for example a SharePoint",
        "    # folder added to OneDrive with 'Add shortcut to My files'. Environment variables allowed.",
        "    # Empty = <OneDrive for work>\PowerBI-Data\RoomStats.",
        "    PowerBIDir = ''",
        "}")
    Write-TextFileAtomic -Path $Path -Content (($lines -join "`r`n") + "`r`n")
}

function ConvertTo-IntSetting {
    param($Value, [string]$Name, [int]$Min, [int]$Max)
    $n = 0
    if ($null -eq $Value -or -not [int]::TryParse([string]$Value, [ref]$n) -or $n -lt $Min -or $n -gt $Max) {
        throw ("Setting {0} = '{1}' is not valid (expected a whole number from {2} to {3})." -f $Name, $Value, $Min, $Max)
    }
    return $n
}

function Get-SettingValue {
    param([System.Collections.IDictionary]$Data, [string]$Key, $Default)
    if ($Data.Contains($Key) -and $null -ne $Data[$Key]) { return $Data[$Key] }
    return $Default
}

function Initialize-Settings {
    # Loads the settings file and resolves every setting: command line > settings file > built-in default.
    $path = if ($script:Bound.ContainsKey('SettingsFile')) { $SettingsFile } else { Join-Path $script:ScriptDir 'RoomStats.settings.psd1' }
    if (-not (Test-Path -LiteralPath $path)) {
        New-SettingsFile -Path $path
        Write-Status ('Settings file created with default values: {0}' -f $path) 'INFO'
        if (Test-Path -LiteralPath $script:OldExcludeFile) {
            Write-Status 'The masks from rooms_exclude.txt were copied into it (Exclude); rooms_exclude.txt can be deleted.' 'INFO'
        }
    } elseif (Test-Path -LiteralPath $script:OldExcludeFile) {
        Write-Status 'rooms_exclude.txt is no longer used; exclusions are read from Exclude in the settings file.' 'WARN'
    }
    try { $data = Import-PowerShellDataFile -LiteralPath $path }
    catch { throw ("The settings file {0} could not be read: {1}" -f $path, $_.Exception.Message) }

    $known = @('Pattern', 'Exclude', 'Unavailable', 'WorkStart', 'WorkEnd', 'HourFrom', 'HourTo', 'Holidays', 'CacheDays', 'MaxRetries', 'FinalAfterDays', 'Upn', 'OutDir', 'PowerBIDir')
    foreach ($k in @($data.Keys)) {
        if ($known -notcontains $k) { Write-Status ("Unknown setting '{0}' in {1} is ignored." -f $k, (Split-Path $path -Leaf)) 'WARN' }
    }

    $cfg = @{ Path = $path }
    $cfg.Pattern = @(@(Get-SettingValue $data 'Pattern' @()) | ForEach-Object { [string]$_ } | Where-Object { $_ })
    $cfg.Exclude = @(@(Get-SettingValue $data 'Exclude' @()) | ForEach-Object { [string]$_ } | Where-Object { $_ })
    $cfg.WorkStart = ConvertTo-IntSetting (Get-SettingValue $data 'WorkStart' 9) 'WorkStart' 0 23
    $cfg.WorkEnd = ConvertTo-IntSetting (Get-SettingValue $data 'WorkEnd' 18) 'WorkEnd' 1 24
    $cfg.HourFrom = $null
    $cfg.HourTo = $null
    if ($null -ne (Get-SettingValue $data 'HourFrom' $null)) { $cfg.HourFrom = ConvertTo-IntSetting $data['HourFrom'] 'HourFrom' 0 23 }
    if ($null -ne (Get-SettingValue $data 'HourTo' $null)) { $cfg.HourTo = ConvertTo-IntSetting $data['HourTo'] 'HourTo' 0 23 }
    $cfg.CacheDays = ConvertTo-IntSetting (Get-SettingValue $data 'CacheDays' 30) 'CacheDays' 0 3650
    $cfg.MaxRetries = ConvertTo-IntSetting (Get-SettingValue $data 'MaxRetries' 3) 'MaxRetries' 1 20
    $cfg.FinalAfterDays = ConvertTo-IntSetting (Get-SettingValue $data 'FinalAfterDays' 3) 'FinalAfterDays' 0 60
    $cfg.Upn = [string](Get-SettingValue $data 'Upn' '')
    $cfg.OutDir = [string](Get-SettingValue $data 'OutDir' '')

    # Holidays: hashtable 'yyyy-MM-dd' = 'description' (a plain list of dates is accepted too).
    $list = @()
    $raw = Get-SettingValue $data 'Holidays' @{}
    $pairs = @()
    if ($raw -is [System.Collections.IDictionary]) { foreach ($k in @($raw.Keys)) { $pairs += , @([string]$k, [string]$raw[$k]) } }
    else { foreach ($d in @($raw)) { $pairs += , @([string]$d, '') } }
    foreach ($pair in $pairs) {
        $d = [datetime]::MinValue
        if (-not [datetime]::TryParseExact($pair[0].Trim(), 'yyyy-MM-dd', $script:Inv, [System.Globalization.DateTimeStyles]::None, [ref]$d)) {
            throw ("Holidays in {0}: '{1}' is not a valid date (use yyyy-MM-dd, for example '2026-12-24')." -f (Split-Path $path -Leaf), $pair[0])
        }
        $list += [pscustomobject]@{ Date = $d.Date; Name = $pair[1] }
    }
    $cfg.Holidays = @($list | Sort-Object Date)

    # Unavailable: list of @{ Room = '<mask>'; From = 'yyyy-MM-dd'; To = 'yyyy-MM-dd'; Reason = '...' }
    $cfg.Unavailable = @()
    $leaf = Split-Path $path -Leaf
    $n = 0
    foreach ($u in @(Get-SettingValue $data 'Unavailable' @())) {
        $n++
        if ($u -isnot [System.Collections.IDictionary]) {
            throw ("Unavailable in {0}, entry {1}: write each entry as @{{ Room = '...'; From = 'yyyy-MM-dd'; To = 'yyyy-MM-dd'; Reason = '...' }}." -f $leaf, $n)
        }
        foreach ($k in @($u.Keys)) {
            if (@('Room', 'From', 'To', 'Reason') -notcontains $k) { throw ("Unavailable in {0}, entry {1}: unknown key '{2}' (allowed: Room, From, To, Reason)." -f $leaf, $n, $k) }
        }
        $room = [string](Get-SettingValue $u 'Room' '')
        if (-not $room.Trim()) { throw ("Unavailable in {0}, entry {1}: Room is missing." -f $leaf, $n) }
        $dates = @{}
        foreach ($k in @('From', 'To')) {
            $dates[$k] = $null
            $text = [string](Get-SettingValue $u $k '')
            if ($text.Trim()) {
                $d = [datetime]::MinValue
                if (-not [datetime]::TryParseExact($text.Trim(), 'yyyy-MM-dd', $script:Inv, [System.Globalization.DateTimeStyles]::None, [ref]$d)) {
                    throw ("Unavailable in {0}, entry {1} ({2}): {3} = '{4}' is not a valid date (use yyyy-MM-dd)." -f $leaf, $n, $room, $k, $text)
                }
                $dates[$k] = $d.Date
            }
        }
        if ($null -eq $dates['From'] -and $null -eq $dates['To']) {
            throw ("Unavailable in {0}, entry {1} ({2}): give From, To or both. A room that is never used belongs in Exclude." -f $leaf, $n, $room)
        }
        if ($null -ne $dates['From'] -and $null -ne $dates['To'] -and $dates['To'] -lt $dates['From']) {
            throw ("Unavailable in {0}, entry {1} ({2}): To is before From." -f $leaf, $n, $room)
        }
        $cfg.Unavailable += [pscustomobject]@{ Mask = $room.Trim(); From = $dates['From']; To = $dates['To']; Reason = [string](Get-SettingValue $u 'Reason' '') }
    }

    # Command line overrides the file.
    if ($script:Bound.ContainsKey('Pattern')) { $cfg.Pattern = @($Pattern) }
    if ($script:Bound.ContainsKey('WorkStart')) { $cfg.WorkStart = $WorkStart }
    if ($script:Bound.ContainsKey('WorkEnd')) { $cfg.WorkEnd = $WorkEnd }
    if ($script:Bound.ContainsKey('CacheDays')) { $cfg.CacheDays = $CacheDays }
    if ($script:Bound.ContainsKey('MaxRetries')) { $cfg.MaxRetries = $MaxRetries }
    if ($script:Bound.ContainsKey('Upn')) { $cfg.Upn = $Upn }
    if ($script:Bound.ContainsKey('OutDir')) { $cfg.OutDir = $OutDir }
    if (@($cfg.Pattern).Count -eq 0) { throw ('No room mask: set Pattern in {0} (for example @(''HQ-Room_*'')) or use -Pattern.' -f $path) }
    if ($cfg.WorkEnd -le $cfg.WorkStart) { throw ('WorkEnd ({0}) must be greater than WorkStart ({1}).' -f $cfg.WorkEnd, $cfg.WorkStart) }
    if (-not $cfg.OutDir) { $cfg.OutDir = Join-Path $script:ScriptDir 'out' }
    # Windows environment variables are allowed in the path, e.g. '%OneDriveCommercial%\RoomStats\out'.
    $expanded = [Environment]::ExpandEnvironmentVariables($cfg.OutDir)
    if ($expanded -match '%[^%\\]+%') {
        throw ("OutDir '{0}' uses an environment variable that is not defined on this computer ({1})." -f $cfg.OutDir, $Matches[0])
    }
    $cfg.OutDir = $expanded

    # Publish the resolved values in the script variables used by the rest of the script.
    $script:Pattern = @($cfg.Pattern)
    $script:WorkStart = $cfg.WorkStart
    $script:WorkEnd = $cfg.WorkEnd
    $script:CacheDays = $cfg.CacheDays
    $script:MaxRetries = $cfg.MaxRetries
    $script:FinalAfterDays = $cfg.FinalAfterDays
    $script:Upn = $cfg.Upn
    $script:OutDir = $cfg.OutDir
    $script:Settings = $cfg
}

function Get-ByHourRange {
    # Start-hour columns of the ByHour sheet: from the settings, or derived from the working day.
    param([int]$WorkStartHour, [int]$WorkEndHour)
    $from = if ($null -ne $script:Settings.HourFrom) { $script:Settings.HourFrom } else { $WorkStartHour }
    $to = if ($null -ne $script:Settings.HourTo) { $script:Settings.HourTo } else { [Math]::Max($WorkEndHour - 1, $from) }
    if ($to -lt $from) { throw ('HourTo ({0}) must not be smaller than HourFrom ({1}).' -f $to, $from) }
    return [pscustomobject]@{ From = $from; To = $to }
}

function Get-PeriodHolidays {
    # Holidays from the settings file inside the period; warns for years without any holiday defined.
    param([datetime]$PeriodFrom, [datetime]$PeriodTo)
    $all = @($script:Settings.Holidays)
    $missingYears = @()
    foreach ($y in $PeriodFrom.Year..$PeriodTo.Year) {
        if (@($all | Where-Object { $_.Date.Year -eq $y }).Count -eq 0) { $missingYears += $y }
    }
    foreach ($y in $missingYears) {
        Write-Status ('No holidays defined for {0} in the settings file: all weekdays of {0} are counted as working days.' -f $y) 'WARN'
    }
    return [pscustomobject]@{
        Dates        = @($all | Where-Object { $_.Date -ge $PeriodFrom.Date -and $_.Date -le $PeriodTo.Date })
        MissingYears = $missingYears
    }
}

# ---------------------------------------------------------------------------
# Modules
# ---------------------------------------------------------------------------
function Assert-Module {
    param([string]$Name, [string]$Purpose)
    if (-not (Get-Module -ListAvailable -Name $Name)) {
        throw ("Module '{0}' is not installed (needed for {1}). Install it once with:`n    Install-Module {0} -Scope CurrentUser" -f $Name, $Purpose)
    }
}

# ---------------------------------------------------------------------------
# Room masks, cache and Exchange Online
# ---------------------------------------------------------------------------
function Get-ServerPrefix {
    # Text before the first wildcard; used for the broad server-side filter.
    param([string]$Mask)
    $idx = $Mask.IndexOfAny([char[]]@('*', '?', '['))
    if ($idx -lt 0) { return $Mask }
    return $Mask.Substring(0, $idx)
}

function Get-RequiredPrefixes {
    param([string[]]$Masks)
    $prefixes = @($Masks | ForEach-Object { Get-ServerPrefix $_ } | Sort-Object -Unique)
    if ($prefixes -contains '') { return @('') }
    # Drop prefixes already covered by a shorter one.
    $result = @()
    foreach ($p in ($prefixes | Sort-Object Length)) {
        $covered = $false
        foreach ($r in $result) { if ($p.StartsWith($r, [System.StringComparison]::OrdinalIgnoreCase)) { $covered = $true; break } }
        if (-not $covered) { $result += $p }
    }
    return $result
}

function Get-UpnFromOffice {
    # Work account signed in to Microsoft 365 Apps (Office identity in the user registry).
    $root = 'HKCU:\Software\Microsoft\Office\16.0\Common\Identity\Identities'
    if (-not (Test-Path -LiteralPath $root)) { return $null }
    $found = @()
    foreach ($k in @(Get-ChildItem -LiteralPath $root -ErrorAction SilentlyContinue)) {
        $props = Get-ItemProperty -LiteralPath $k.PSPath -ErrorAction SilentlyContinue
        $mail = [string](Get-Prop $props 'EmailAddress')
        $provider = [string](Get-Prop $props 'ProviderId')
        if ($mail -match '@' -and ($provider -eq '' -or $provider -eq 'AD')) { $found += $mail.Trim().ToLowerInvariant() }
    }
    $found = @($found | Sort-Object -Unique)
    if ($found.Count -eq 1) { return $found[0] }
    return $null
}

function Get-UpnFromOutlook {
    # Primary SMTP address of the Exchange account of the running Outlook profile.
    try {
        Connect-Outlook
        $entry = $script:Outlook.Ns.CurrentUser.AddressEntry
        $exUser = $entry.GetExchangeUser()
        if ($null -ne $exUser -and $exUser.PrimarySmtpAddress -match '@') { return ([string]$exUser.PrimarySmtpAddress).Trim() }
    } catch {
        Write-Log ('Could not read the account from Outlook: {0}' -f $_.Exception.Message) 'WARN'
    }
    return $null
}

function Resolve-Upn {
    if ($Upn) { return $Upn }
    try {
        $u = (& whoami.exe /upn 2>$null)
        if ($LASTEXITCODE -eq 0 -and $u -and ($u -match '@')) { Write-Log 'UPN from whoami /upn.'; return ([string]$u).Trim() }
    } catch { }
    $u = Get-UpnFromOffice
    if ($u) { Write-Log 'UPN from the Office sign-in.'; return $u }
    $u = Get-UpnFromOutlook
    if ($u) { Write-Log 'UPN from the Outlook account.'; return $u }
    return (Read-Host 'Your user principal name for Exchange Online (e.g. name@contoso.com)').Trim()
}

function Connect-ExchangeIfNeeded {
    Assert-Module -Name 'ExchangeOnlineManagement' -Purpose 'reading the room list from Exchange Online'
    Import-Module ExchangeOnlineManagement -ErrorAction Stop -Verbose:$false
    $active = @()
    try {
        $active = @(Get-ConnectionInformation -ErrorAction Stop | Where-Object {
                (Get-Prop $_ 'State') -eq 'Connected' -and ((Get-Prop $_ 'TokenStatus') -eq 'Active' -or $null -eq (Get-Prop $_ 'TokenStatus'))
            })
    } catch { $active = @() }
    if ($active.Count -gt 0) {
        Write-Status ('Using the existing Exchange Online session ({0}).' -f (Get-Prop $active[0] 'UserPrincipalName')) 'OK'
        return
    }
    $user = Resolve-Upn
    Write-Status ('Connecting to Exchange Online as {0} ...' -f $user) 'STEP'
    Connect-ExchangeOnline -UserPrincipalName $user -ShowBanner:$false -ErrorAction Stop
    Write-Status 'Connected to Exchange Online.' 'OK'
}

function ConvertTo-RoomRecord {
    param($Recipient)
    $smtp = @()
    foreach ($a in @(Get-Prop $Recipient 'EmailAddresses')) {
        $s = [string]$a
        if ($s -match '^smtp:(.+)$') { $smtp += $Matches[1] }
    }
    $primary = [string](Get-Prop $Recipient 'PrimarySmtpAddress')
    if ($primary -and -not ($smtp -contains $primary)) { $smtp = @($primary) + $smtp }
    $cap = Get-Prop $Recipient 'ResourceCapacity'
    return [pscustomobject]@{
        DisplayName          = [string](Get-Prop $Recipient 'DisplayName')
        PrimarySmtpAddress   = $primary
        SmtpAddresses        = ($smtp -join ';')
        RecipientTypeDetails = [string](Get-Prop $Recipient 'RecipientTypeDetails')
        ResourceCapacity     = $(if ($null -ne $cap -and "$cap" -ne '') { [string]$cap } else { '' })
    }
}

function Get-RoomsFromExchange {
    param([string[]]$Prefixes)
    Connect-ExchangeIfNeeded
    $found = @{}
    foreach ($p in $Prefixes) {
        $recipients = @()
        if ($p -eq '') {
            Write-Status 'Mask starts with a wildcard: reading all resource mailboxes (this may take a while) ...' 'STEP'
            foreach ($t in $script:TypeMap.Keys) {
                try { $recipients += @(Get-Recipient -RecipientTypeDetails $t -ResultSize Unlimited -ErrorAction Stop) }
                catch { Write-Log ('Get-Recipient -RecipientTypeDetails {0} failed: {1}' -f $t, $_.Exception.Message) 'WARN' }
            }
        } else {
            $safe = $p -replace "'", "''"
            Write-Status ("Reading rooms from Exchange Online (EmailAddresses -like 'smtp:{0}*') ..." -f $p) 'STEP'
            $recipients = @(Get-Recipient -ResultSize Unlimited -Filter ("EmailAddresses -like 'smtp:{0}*'" -f $safe) -ErrorAction Stop)
        }
        foreach ($r in $recipients) {
            $rec = ConvertTo-RoomRecord $r
            if ($script:TypeMap.ContainsKey($rec.RecipientTypeDetails) -and $rec.PrimarySmtpAddress) {
                $found[$rec.PrimarySmtpAddress.ToLowerInvariant()] = $rec
            }
        }
    }
    return @($found.Values | Sort-Object DisplayName)
}

function Get-CachedRooms {
    param([string[]]$Prefixes)
    if ($RefreshRooms) { return $null }
    if (-not (Test-Path -LiteralPath $script:CacheFile)) { return $null }
    try { $rows = @(Import-Csv -LiteralPath $script:CacheFile) } catch { return $null }
    if ($rows.Count -eq 0) { return $null }
    try { $cachedAt = ConvertFrom-IsoDateTime $rows[0].CachedAt } catch { return $null }
    $age = ((Get-Date) - $cachedAt).TotalDays
    if ($age -gt $CacheDays) {
        Write-Status ('Room cache is {0:N0} days old (limit {1}); refreshing.' -f $age, $CacheDays) 'INFO'
        return $null
    }
    $cachedPrefixes = @(([string](Get-Prop $rows[0] 'CacheKey')).Split('|'))
    foreach ($p in $Prefixes) {
        $ok = $false
        foreach ($c in $cachedPrefixes) { if ($p.StartsWith($c, [System.StringComparison]::OrdinalIgnoreCase)) { $ok = $true; break } }
        if (-not $ok) {
            Write-Status ("Room cache does not cover the mask prefix '{0}'; refreshing." -f $p) 'INFO'
            return $null
        }
    }
    Write-Status ('Using the room cache from {0} ({1} rooms). Use -RefreshRooms to reload.' -f $cachedAt.ToString('yyyy-MM-dd HH:mm', $script:Inv), $rows.Count) 'OK'
    return @($rows | Select-Object DisplayName, PrimarySmtpAddress, SmtpAddresses, RecipientTypeDetails, ResourceCapacity)
}

function Save-RoomCache {
    param([object[]]$Rooms, [string[]]$Prefixes)
    if (@($Rooms).Count -eq 0) { return }
    $key = $Prefixes -join '|'
    $now = Format-IsoDateTime (Get-Date)
    $rows = foreach ($r in $Rooms) {
        [pscustomobject]@{
            CacheKey = $key; CachedAt = $now
            DisplayName = $r.DisplayName; PrimarySmtpAddress = $r.PrimarySmtpAddress
            SmtpAddresses = $r.SmtpAddresses; RecipientTypeDetails = $r.RecipientTypeDetails
            ResourceCapacity = $r.ResourceCapacity
        }
    }
    $text = ($rows | ConvertTo-Csv @script:CsvArgs) -join "`r`n"
    Write-TextFileAtomic -Path $script:CacheFile -Content $text
}

function Get-ExcludeMasks {
    $masks = @()
    foreach ($m in @($script:Settings.Exclude)) { $masks += [pscustomobject]@{ Mask = $m; Source = 'settings' } }
    foreach ($m in $Exclude) { if ($m) { $masks += [pscustomobject]@{ Mask = $m; Source = '-Exclude' } } }
    return $masks
}

function Test-AddressMask {
    param([string[]]$Addresses, [string]$Mask)
    foreach ($a in $Addresses) {
        if ($Mask.Contains('@')) { if ($a -like $Mask) { return $true } }
        else { if (($a.Split('@')[0]) -like $Mask) { return $true } }
    }
    return $false
}

function Get-RoomUnavailability {
    # Unavailability periods from the settings file whose mask matches one of the room's SMTP
    # addresses or its display name (same rules as Exclude).
    param([string[]]$Addresses, [string]$Name)
    return @(@($script:Settings.Unavailable) | Where-Object {
            (Test-AddressMask -Addresses $Addresses -Mask $_.Mask) -or ($Name -and $Name -like $_.Mask)
        })
}

function Format-Unavailability {
    param([object[]]$Periods)
    # A room without periods passes $null; @($null) would be one element.
    $parts = foreach ($u in @($Periods | Where-Object { $null -ne $_ })) {
        $from = if ($null -ne $u.From) { Format-IsoDate $u.From } else { '' }
        $to = if ($null -ne $u.To) { Format-IsoDate $u.To } else { '' }
        $text = if ($from -eq $to) { $from } else { '{0}..{1}' -f $from, $to }
        if ($u.Reason) { $text += (' ' + $u.Reason) }
        $text
    }
    return (@($parts) -join '; ')
}

function Get-KnownRoomAddresses {
    # Primary address (lower case) -> all SMTP addresses, from the room cache (no Exchange call).
    $map = @{}
    if (Test-Path -LiteralPath $script:CacheFile) {
        try {
            foreach ($r in @(Import-Csv -LiteralPath $script:CacheFile)) {
                if ($r.PrimarySmtpAddress) { $map[([string]$r.PrimarySmtpAddress).ToLowerInvariant()] = @(([string]$r.SmtpAddresses).Split(';') | Where-Object { $_ }) }
            }
        } catch { Write-Log ('Room cache could not be read: {0}' -f $_.Exception.Message) 'WARN' }
    }
    return $map
}

function Resolve-Unavailability {
    # One row per room and matching period: RoomAddress, Room, From, To, Reason (dates or $null).
    param([object[]]$Rooms)   # objects or hashtables with Name and Address
    $known = Get-KnownRoomAddresses
    $rows = @()
    foreach ($room in @($Rooms)) {
        $address = [string](Get-Prop $room 'Address'); $name = [string](Get-Prop $room 'Name')
        $addresses = @($address)
        if ($known.ContainsKey($address.ToLowerInvariant())) { $addresses = @($known[$address.ToLowerInvariant()]) + $address }
        foreach ($u in (Get-RoomUnavailability -Addresses $addresses -Name $name)) {
            $rows += [pscustomobject]@{ RoomAddress = $address; Room = $name; From = $u.From; To = $u.To; Reason = $u.Reason }
        }
    }
    return $rows
}

function Save-UnavailableFile {
    # <OutDir>\unavailable.csv: the resolved unavailability periods, read by the Power BI report.
    param([object[]]$Rooms)
    $rows = @(Resolve-Unavailability -Rooms $Rooms | ForEach-Object {
            [pscustomobject]@{
                RoomAddress = $_.RoomAddress; Room = $_.Room
                From = $(if ($null -ne $_.From) { Format-IsoDate $_.From } else { '' })
                To = $(if ($null -ne $_.To) { Format-IsoDate $_.To } else { '' })
                Reason = $_.Reason
            }
        })
    $path = Join-Path $OutDir 'unavailable.csv'
    if ($rows.Count -eq 0) { $text = '"RoomAddress","Room","From","To","Reason"' }
    else { $text = ($rows | ConvertTo-Csv @script:CsvArgs) -join "`r`n" }
    Write-TextFileAtomic -Path $path -Content $text
    Write-Log ('unavailable.csv written: {0} period(s).' -f $rows.Count)
}

function Get-FilteredRooms {
    # Returns all candidate rooms with an Included flag and the reason for exclusion.
    param([object[]]$Candidates)
    $excludeMasks = @(Get-ExcludeMasks)
    $result = @()
    foreach ($c in $Candidates) {
        $addresses = @(([string]$c.SmtpAddresses).Split(';') | Where-Object { $_ })
        $matched = $false
        foreach ($m in $Pattern) { if (Test-AddressMask -Addresses $addresses -Mask $m) { $matched = $true; break } }
        if (-not $matched) { continue }
        $type = $script:TypeMap[[string]$c.RecipientTypeDetails]
        $cap = $null
        if ([string]$c.ResourceCapacity -match '^\d+$') { $cap = [int]$c.ResourceCapacity }
        $reason = ''
        if ($RoomType -notcontains $type) { $reason = ('type {0} (-RoomType)' -f $type) }
        elseif ($MinCapacity -gt 0 -and $null -ne $cap -and $cap -lt $MinCapacity) { $reason = ('capacity {0} < {1} (-MinCapacity)' -f $cap, $MinCapacity) }
        else {
            foreach ($x in $excludeMasks) {
                if ((Test-AddressMask -Addresses $addresses -Mask $x.Mask) -or ($c.DisplayName -like $x.Mask)) {
                    $reason = ("'{0}' ({1})" -f $x.Mask, $x.Source); break
                }
            }
        }
        $result += [pscustomobject]@{
            Name        = [string]$c.DisplayName
            Address     = [string]$c.PrimarySmtpAddress
            Type        = $type
            Capacity    = $cap
            Included    = ($reason -eq '')
            Reason      = $reason
            Addresses   = ($addresses -join ';')
            Unavailable = Format-Unavailability (Get-RoomUnavailability -Addresses $addresses -Name ([string]$c.DisplayName))
        }
    }
    return @($result | Sort-Object Name)
}

function Get-Rooms {
    $prefixes = @(Get-RequiredPrefixes -Masks $Pattern)
    $candidates = Get-CachedRooms -Prefixes $prefixes
    if ($null -eq $candidates) {
        $candidates = @(Get-RoomsFromExchange -Prefixes $prefixes)
        Save-RoomCache -Rooms $candidates -Prefixes $prefixes
        Write-Status ('Room list loaded from Exchange Online: {0} resource mailboxes; cache saved.' -f $candidates.Count) 'OK'
    }
    return @(Get-FilteredRooms -Candidates $candidates)
}

function Select-Rooms {
    param([object[]]$Rooms)
    if ($All) { return $Rooms }
    $view = $Rooms | Select-Object Name, Address, Type, Capacity
    $useGrid = $null -ne (Get-Command Out-GridView -ErrorAction SilentlyContinue)
    if ($useGrid) {
        try {
            $picked = @($view | Out-GridView -Title 'Select rooms (Ctrl/Shift+click for several), then click OK' -PassThru)
            $addresses = @($picked | ForEach-Object { $_.Address })
            return @($Rooms | Where-Object { $addresses -contains $_.Address })
        } catch {
            Write-Status ('Out-GridView is not available ({0}); using the console menu.' -f $_.Exception.Message) 'WARN'
        }
    }
    Write-Host ''
    for ($i = 0; $i -lt $Rooms.Count; $i++) {
        $capText = if ($null -ne $Rooms[$i].Capacity) { 'cap {0}' -f $Rooms[$i].Capacity } else { 'cap ?' }
        Write-Host ('  [{0,3}] {1}  <{2}>  {3}' -f ($i + 1), $Rooms[$i].Name, $Rooms[$i].Address, $capText)
    }
    while ($true) {
        $text = (Read-Host "`nRooms to include (e.g. 1,3,5-8), 'all', or Enter to cancel").Trim()
        if (-not $text) { return @() }
        if ($text -ieq 'all') { return $Rooms }
        $idx = New-Object System.Collections.Generic.List[int]
        $valid = $true
        foreach ($part in $text.Split(',')) {
            $p = $part.Trim()
            if ($p -match '^(\d+)\s*-\s*(\d+)$') { foreach ($n in ([int]$Matches[1])..([int]$Matches[2])) { $idx.Add($n) } }
            elseif ($p -match '^\d+$') { $idx.Add([int]$p) }
            elseif ($p) { $valid = $false }
        }
        $bad = @($idx | Where-Object { $_ -lt 1 -or $_ -gt $Rooms.Count })
        if ($valid -and $bad.Count -eq 0 -and $idx.Count -gt 0) {
            return @($idx | Sort-Object -Unique | ForEach-Object { $Rooms[$_ - 1] })
        }
        Write-Host ('Invalid selection. Use numbers between 1 and {0}.' -f $Rooms.Count) -ForegroundColor Yellow
    }
}

# ---------------------------------------------------------------------------
# Period and work units
# ---------------------------------------------------------------------------
function Get-MonthUnits {
    # Whole calendar months touched by the period. A unit always covers its whole month, so
    # the stored data of a month is the same whatever period it was read for.
    param([datetime]$PeriodStart, [datetime]$PeriodEnd)   # PeriodEnd exclusive
    $units = @()
    $m = New-Object DateTime ($PeriodStart.Year, $PeriodStart.Month, 1)
    while ($m -lt $PeriodEnd) {
        $next = $m.AddMonths(1)
        $units += [pscustomobject]@{ Month = $m.ToString('yyyy-MM', $script:Inv); Start = $m; End = $next }
        $m = $next
    }
    return $units
}

# ---------------------------------------------------------------------------
# Run folder and progress
# ---------------------------------------------------------------------------
function Get-RunLabel {
    $first = Get-SafeName ($Pattern[0] -replace '[\*\?\[\]]', '')
    $hash = Get-ShortHash ((@($Pattern | ForEach-Object { $_.ToLowerInvariant() }) | Sort-Object) -join '|')
    return ('{0}_{1}' -f $first.TrimEnd('_', '-', '.'), $hash)
}

function Get-RunDir {
    param([datetime]$PeriodFrom, [datetime]$PeriodTo)
    $name = 'run_{0}_{1}-{2}' -f (Get-RunLabel), $PeriodFrom.ToString('yyyyMMdd', $script:Inv), $PeriodTo.ToString('yyyyMMdd', $script:Inv)
    return (Join-Path $OutDir $name)
}

function Read-Progress {
    param([string]$RunDir)
    $file = Join-Path $RunDir 'progress.json'
    if (-not (Test-Path -LiteralPath $file)) { return $null }
    $json = [System.IO.File]::ReadAllText($file)
    $p = ConvertTo-Hashtable (ConvertFrom-Json $json)
    if ($null -eq $p['Units']) { $p['Units'] = @{} }
    if ($null -eq $p['Rooms']) { $p['Rooms'] = @() }
    # Keep the period as yyyy-MM-dd strings regardless of the PowerShell version.
    foreach ($k in @('From', 'To')) {
        if ($null -ne $p[$k]) { $p[$k] = Format-IsoDate (ConvertTo-DateValue -Value $p[$k] -What ('progress.json ' + $k)) }
    }
    return $p
}

function Save-Progress {
    param([string]$RunDir, [hashtable]$Progress)
    $Progress['UpdatedAt'] = Format-IsoDateTime (Get-Date)
    Write-TextFileAtomic -Path (Join-Path $RunDir 'progress.json') -Content (ConvertTo-Json $Progress -Depth 8)
}

function Get-UnitKey { param([string]$Address, [string]$Month) return ('{0}|{1}' -f $Address.ToLowerInvariant(), $Month) }

function Get-UnitFile {
    param([string]$RunDir, [string]$Address, [string]$Month)
    return (Join-Path (Join-Path $RunDir 'data') ('{0}_{1}.csv' -f (Get-SafeName $Address.Split('@')[0]), $Month))
}

function Save-UnitRows {
    param([string]$Path, [object[]]$Rows)
    $header = ($script:CheckpointColumns | ForEach-Object { '"{0}"' -f $_ }) -join ','
    if (@($Rows).Count -eq 0) { $text = $header }
    else { $text = (@($Rows) | Select-Object $script:CheckpointColumns | ConvertTo-Csv @script:CsvArgs) -join "`r`n" }
    Write-TextFileAtomic -Path $Path -Content $text
}

# ---------------------------------------------------------------------------
# Final months: <OutDir>\final\v1\<room>_<yyyy-MM>.csv + .json (written once, never changed)
# ---------------------------------------------------------------------------
function Get-FinalDir { return (Join-Path (Join-Path $OutDir 'final') 'v1') }

function Get-FinalBase {
    param([string]$Address, [string]$Month)
    return (Join-Path (Get-FinalDir) ('{0}_{1}' -f (Get-SafeName $Address.Split('@')[0]), $Month))
}

function Test-FinalEligible {
    # True if a month read at $At can be stored as final: it ended FinalAfterDays days before.
    param([string]$Month, [datetime]$At)
    $first = [datetime]::ParseExact($Month + '-01', 'yyyy-MM-dd', $script:Inv)
    return ($At -ge $first.AddMonths(1).AddDays($script:FinalAfterDays))
}

function Test-VersionAtLeast {
    param($Value, [version]$Minimum)
    $v = $null
    if (-not [version]::TryParse([string]$Value, [ref]$v)) { return $false }
    return ($v -ge $Minimum)
}

function Initialize-FinalIndex {
    # Loads the metadata of all final months. A month counts as final only if both its .json
    # and its .csv exist (the .json is written last).
    $script:FinalIndex = @{}
    $dir = Get-FinalDir
    if (-not (Test-Path -LiteralPath $dir)) { return }
    foreach ($f in @(Get-ChildItem -LiteralPath $dir -Filter '*.json' -File)) {
        if ($f.BaseName -notmatch '_\d{4}-\d{2}$') { continue }
        if (-not (Test-Path -LiteralPath ([System.IO.Path]::ChangeExtension($f.FullName, '.csv')))) { continue }
        try {
            $meta = ConvertTo-Hashtable (ConvertFrom-Json ([System.IO.File]::ReadAllText($f.FullName)))
            $script:FinalIndex[(Get-UnitKey ([string]$meta['RoomAddress']) ([string]$meta['Month']))] = $meta
        } catch {
            Write-Status ('Final month file {0} could not be read and is ignored: {1}' -f $f.Name, $_.Exception.Message) 'WARN'
        }
    }
}

function Test-UnitFinal { param([string]$Address, [string]$Month) return $script:FinalIndex.ContainsKey((Get-UnitKey $Address $Month)) }

function Save-FinalUnit {
    # Stores one room-month as final. An existing final month is never overwritten.
    param($Room, [string]$Month, [object[]]$Rows, [datetime]$ReadAt)
    $dir = Get-FinalDir
    if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
    $base = Get-FinalBase -Address $Room.Address -Month $Month
    if ((Test-Path -LiteralPath "$base.json") -and (Test-Path -LiteralPath "$base.csv")) {
        Write-Log ('{0} {1}: already stored as final; the existing data is kept.' -f $Room.Address, $Month) 'WARN'
        return
    }
    Save-UnitRows -Path "$base.csv" -Rows $Rows
    $meta = [ordered]@{
        RoomAddress = $Room.Address; Room = $Room.Name; Month = $Month; Rows = @($Rows).Count
        ReadAt = (Format-IsoDateTime $ReadAt); ScriptVersion = $script:ScriptVersion; Computer = $env:COMPUTERNAME
    }
    Write-TextFileAtomic -Path "$base.json" -Content (ConvertTo-Json $meta)
    $script:FinalIndex[(Get-UnitKey $Room.Address $Month)] = $meta
}

function Get-UnitState {
    # 'final' = stored as final; 'done' = stored in this run folder and not yet final;
    # 'todo' = to read (also a month stored here before it could be final, once it can be).
    param([hashtable]$Progress, [string]$Address, [string]$Month, [datetime]$Now)
    if (Test-UnitFinal $Address $Month) { return 'final' }
    $st = $Progress['Units'][(Get-UnitKey $Address $Month)]
    if ($null -ne $st -and $st['Status'] -eq 'done' -and -not (Test-FinalEligible -Month $Month -At $Now)) { return 'done' }
    return 'todo'
}

# ---------------------------------------------------------------------------
# Outlook COM
# ---------------------------------------------------------------------------
function Clear-ComObject {
    param($Object)
    if ($null -ne $Object -and [System.Runtime.InteropServices.Marshal]::IsComObject($Object)) {
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Object) } catch { }
    }
}

function Get-HResults {
    param($ErrorRecord)
    $list = @()
    $ex = $ErrorRecord.Exception
    while ($null -ne $ex) { $list += $ex.HResult; $ex = $ex.InnerException }
    return $list
}

function Get-ErrorClass {
    # Fatal: stop the run. Room: skip the room. Transient: retry.
    param($ErrorRecord)
    $hr = @(Get-HResults $ErrorRecord)
    $msg = $ErrorRecord.Exception.Message
    $ex = $ErrorRecord.Exception
    while ($null -ne $ex.InnerException) { $ex = $ex.InnerException; $msg += ' | ' + $ex.Message }
    if ($msg -match '\[ROOM\]') { return 'Room' }
    if ($hr -contains $script:HR.ServerExecFailure -or $hr -contains $script:HR.ClassNotReg) { return 'Fatal' }
    if ($msg -match '80080005|80040154|Cannot load COM type') { return 'Fatal' }
    if ($hr -contains $script:HR.AccessDenied -or $hr -contains $script:HR.MapiNotFound -or $hr -contains $script:HR.MapiNoAccess) { return 'Room' }
    if ($msg -match 'do not have (sufficient )?permission|access is denied|not have access|cannot open the folder') { return 'Room' }
    return 'Transient'
}

function Get-FatalOutlookMessage {
    param($ErrorRecord)
    $hr = @(Get-HResults $ErrorRecord)
    $msg = $ErrorRecord.Exception.Message
    if ($hr -contains $script:HR.ServerExecFailure -or $msg -match '80080005') {
        return ("Outlook could not be reached (0x80080005). This usually means PowerShell runs 'as Administrator' " +
            "while Outlook runs as a normal user. Close this window and start PowerShell normally (not as Administrator).")
    }
    if ($hr -contains $script:HR.ClassNotReg -or $msg -match '80040154|Cannot load COM type') {
        return ("Outlook COM is not available (0x80040154). Classic Outlook must be installed; New Outlook does not " +
            "support automation. Switch to classic Outlook and try again.")
    }
    return $ErrorRecord.Exception.Message
}

function Connect-Outlook {
    if ($null -ne $script:Outlook.Ns) { return }
    Write-Status 'Connecting to Outlook (the first start of Outlook can take a minute) ...' 'STEP'
    $app = New-Object -ComObject Outlook.Application
    $ns = $app.GetNamespace('MAPI')
    try {
        if ($OutlookProfile) { $ns.Logon($OutlookProfile, [Type]::Missing, $false, $false) }
        else { $ns.Logon([Type]::Missing, [Type]::Missing, $false, $false) }
    } catch {
        Write-Log ('Namespace.Logon: {0} (ignored, Outlook session already active)' -f $_.Exception.Message) 'INFO'
    }
    $script:Outlook.App = $app
    $script:Outlook.Ns = $ns
    Write-Log 'Outlook COM session created.'
}

function Disconnect-Outlook {
    # Releases COM references only; Outlook itself keeps running.
    Clear-ComObject $script:Outlook.Ns
    Clear-ComObject $script:Outlook.App
    $script:Outlook.Ns = $null
    $script:Outlook.App = $null
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}

function Get-BusyStatusText {
    param([int]$Value)
    switch ($Value) { 0 { 'Free' } 1 { 'Tentative' } 2 { 'Busy' } 3 { 'OutOfOffice' } 4 { 'WorkingElsewhere' } default { [string]$Value } }
}

function Format-OutlookFilterDate {
    # Outlook Restrict() parses dates with the Windows regional settings.
    param([datetime]$Date)
    return $Date.ToString('g', [System.Globalization.CultureInfo]::CurrentCulture)
}

function Get-OrganizerName {
    # Reads the organizer's display name stored on the item. The Organizer property looks the
    # organizer up in the address book first; for some organizers (for example accounts that no
    # longer exist) this lookup waits about 40 seconds per meeting. The stored name needs no lookup.
    param($Item)
    $accessor = $null
    try {
        $accessor = $Item.PropertyAccessor
        # PR_SENT_REPRESENTING_NAME, then PR_SENDER_NAME
        foreach ($tag in @('http://schemas.microsoft.com/mapi/proptag/0x0042001F', 'http://schemas.microsoft.com/mapi/proptag/0x0C1A001F')) {
            try {
                $value = [string]$accessor.GetProperty($tag)
                if ($value.Trim()) { return $value.Trim() }
            } catch { }
        }
    } catch { }
    finally { Clear-ComObject $accessor }
    return ''
}

function Get-AttendeeCount {
    # Number of required + optional attendees, read from the display strings stored on the item
    # (PR_DISPLAY_TO, PR_DISPLAY_CC). Rooms and equipment are kept in PR_DISPLAY_BCC (the
    # Resources field), so they are not counted. The RequiredAttendees / OptionalAttendees
    # properties give the same names but resolve every recipient in the address book first.
    # Note: for some recurring series Outlook still needs about 50 seconds for the first read of
    # attendee or organizer data of each occurrence, whichever property is used. This is accepted:
    # the data is correct, only slower to read.
    # Returns '' if the value cannot be read.
    param($Item)
    $accessor = $null
    try {
        $accessor = $Item.PropertyAccessor
        $n = 0
        foreach ($tag in @('http://schemas.microsoft.com/mapi/proptag/0x0E04001F', 'http://schemas.microsoft.com/mapi/proptag/0x0E03001F')) {
            $value = ''
            try { $value = [string]$accessor.GetProperty($tag) } catch { }   # missing = nobody in this field
            if ($value) { foreach ($name in $value.Split(';')) { if ($name.Trim()) { $n++ } } }
        }
        return [string]$n
    } catch { return '' }
    finally { Clear-ComObject $accessor }
}

function Complete-Unit {
    # Saves the rows of one room-month: as final if the month had ended FinalAfterDays days
    # before the pass started ($ReadAt), otherwise in the run folder. Records it in progress.json.
    param([string]$RunDir, [hashtable]$Progress, $Room, [string]$Month, $Rows, [int]$Attempt, [double]$Seconds, [datetime]$ReadAt)
    $data = @($Rows)
    $isFinal = Test-FinalEligible -Month $Month -At $ReadAt
    if ($isFinal) { Save-FinalUnit -Room $Room -Month $Month -Rows $data -ReadAt $ReadAt }
    else { Save-UnitRows -Path (Get-UnitFile -RunDir $RunDir -Address $Room.Address -Month $Month) -Rows $data }
    $Progress['Units'][(Get-UnitKey $Room.Address $Month)] = @{
        Room = $Room.Name; Address = $Room.Address; Month = $Month; Status = $(if ($isFinal) { 'final' } else { 'done' }); Rows = $data.Count
        Attempts = $Attempt; Error = $null; CompletedAt = (Format-IsoDateTime (Get-Date))
    }
    Save-Progress -RunDir $RunDir -Progress $Progress
    $script:ReadThisRun[(Get-UnitKey $Room.Address $Month)] = $true
    Write-Status ('{0}  {1}: {2} meeting(s)  ({3:N0} s){4}' -f $Room.Name, $Month, $data.Count, $Seconds, $(if ($isFinal) { '  [final]' } else { '' })) 'OK'
}

function Read-RoomPeriod {
    # Reads one room in a single pass over consecutive calendar months ($Units, sorted).
    # One filter for the whole range is used; months are recognised while the sorted items
    # are walked.
    # A month with ToRead = $true is saved as soon as all its meetings have been read, so a
    # dropped connection keeps every month completed so far. A month holds the meetings that
    # start in it, with their real start and end (not cut to the period).
    param($Room, [object[]]$Units, [string]$RunDir, [hashtable]$Progress, [int]$Attempt, [hashtable]$Counter)
    $readAt = Get-Date
    $ns = $script:Outlook.Ns
    $recip = $null; $folder = $null; $items = $null; $restricted = $null
    $rangeStart = $Units[0].Start
    $rangeEnd = $Units[$Units.Count - 1].End
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $unitWatch = [System.Diagnostics.Stopwatch]::StartNew()
    $tOpen = 0; $tFilter = 0; $tFirst = 0; $scanned = 0; $kept = 0
    $idx = 0
    $buffer = New-Object System.Collections.Generic.List[object]
    $Counter.Room = $Room.Name
    try {
        $recip = $ns.CreateRecipient($Room.Address)
        [void]$recip.Resolve()
        if (-not $recip.Resolved) { throw ('[ROOM] The address {0} could not be resolved in the address book.' -f $Room.Address) }
        try { $folder = $ns.GetSharedDefaultFolder($recip, 9) }   # 9 = olFolderCalendar
        catch {
            $cls = Get-ErrorClass $_
            if ($cls -eq 'Room') { throw ('[ROOM] Cannot open the calendar of {0}: {1}' -f $Room.Address, $_.Exception.Message) }
            throw
        }
        $tOpen = $sw.Elapsed.TotalSeconds
        $items = $folder.Items
        $items.Sort('[Start]')
        $items.IncludeRecurrences = $true
        $filter = "[Start] < '{0}' AND [End] > '{1}'" -f (Format-OutlookFilterDate $rangeEnd), (Format-OutlookFilterDate $rangeStart)
        try { $restricted = $items.Restrict($filter) }
        catch {
            Write-Log ('Restrict failed ({0}); scanning the sorted calendar instead.' -f $_.Exception.Message) 'WARN'
            $restricted = $items
        }
        $tFilter = $sw.Elapsed.TotalSeconds - $tOpen
        $item = $restricted.GetFirst()
        $tFirst = $sw.Elapsed.TotalSeconds - $tOpen - $tFilter
        while ($null -ne $item) {
            $scanned++
            if ($scanned -gt 200000) { Write-Log 'Item limit reached (200000); stopping this room.' 'WARN'; Clear-ComObject $item; break }
            $stop = $false
            try {
                if ($item.Class -eq 26) {   # 26 = olAppointment
                    $s = [datetime]$item.Start
                    $e = [datetime]$item.End
                    if ($s -ge $rangeEnd) { $stop = $true }
                    else {
                        # Items come sorted by start: when a meeting starts in a later month, every
                        # month before it is complete and can be saved.
                        while ($s -ge $Units[$idx].End) {
                            if ($Units[$idx].ToRead) {
                                Complete-Unit -RunDir $RunDir -Progress $Progress -Room $Room -Month $Units[$idx].Month -Rows $buffer.ToArray() -Attempt $Attempt -Seconds $unitWatch.Elapsed.TotalSeconds -ReadAt $readAt
                                $Counter.Done++
                            }
                            $buffer = New-Object System.Collections.Generic.List[object]
                            $unitWatch.Restart()
                            $idx++
                        }
                        $u = $Units[$idx]
                        $status = [int]$item.MeetingStatus
                        # A meeting belongs to the month in which it starts; meetings that started
                        # before the first month (and are still running) are skipped.
                        $belongs = ($s -ge $u.Start)
                        if ($u.ToRead -and $belongs -and $status -ne 5 -and $status -ne 7) {   # 5, 7 = cancelled
                            $attendees = Get-AttendeeCount $item
                            $organizer = Get-OrganizerName $item
                            if (-not $organizer) { $organizer = '(unknown)' }
                            $subject = ''
                            try { $subject = [string]$item.Subject } catch { }
                            $buffer.Add([pscustomobject]@{
                                    Room        = $Room.Name
                                    RoomAddress = $Room.Address
                                    Start       = Format-IsoDateTime $s
                                    End         = Format-IsoDateTime $e
                                    AllDay      = $(if ([bool]$item.AllDayEvent) { '1' } else { '0' })
                                    Recurring   = $(if ([bool]$item.IsRecurring) { '1' } else { '0' })
                                    BusyStatus  = Get-BusyStatusText ([int]$item.BusyStatus)
                                    Subject     = $subject
                                    Organizer   = $organizer
                                    Attendees   = $attendees
                                })
                            $kept++
                        }
                        $Counter.Month = $u.Month
                    }
                }
            } finally { Clear-ComObject $item }
            $Counter.Read++
            Write-Progress -Activity 'Reading room calendars' `
                -Status ('{0} ({1} of {2}) - {3}: {4} meeting(s) read' -f $Room.Name, $Counter.RoomIndex, $Counter.RoomCount, $Counter.Month, $Counter.Read) `
                -PercentComplete ([int](100 * $Counter.Done / [Math]::Max($Counter.Total, 1)))
            if ($scanned % 50 -eq 0) { Write-Log ('{0}: {1} item(s) read so far ({2}, {3:N0} s).' -f $Room.Address, $scanned, $Counter.Month, $sw.Elapsed.TotalSeconds) }
            if ($stop) { break }
            $item = $restricted.GetNext()
        }
        # The current month and any later months without further meetings are complete now.
        while ($idx -lt $Units.Count) {
            if ($Units[$idx].ToRead) {
                Complete-Unit -RunDir $RunDir -Progress $Progress -Room $Room -Month $Units[$idx].Month -Rows $buffer.ToArray() -Attempt $Attempt -Seconds $unitWatch.Elapsed.TotalSeconds -ReadAt $readAt
                $Counter.Done++
            }
            $buffer = New-Object System.Collections.Generic.List[object]
            $unitWatch.Restart()
            $idx++
        }
    } finally {
        if ($null -ne $restricted -and -not [object]::ReferenceEquals($restricted, $items)) { Clear-ComObject $restricted }
        Clear-ComObject $items
        Clear-ComObject $folder
        Clear-ComObject $recip
        Write-Log ('{0} {1}..{2}: open calendar {3:N1} s, filter {4:N1} s, first item {5:N1} s, total {6:N1} s; {7} item(s) scanned, {8} kept. Filter: [Start] < {9} AND [End] > {10}' -f
            $Room.Address, $Units[0].Month, $Units[$Units.Count - 1].Month, $tOpen, $tFilter, $tFirst, $sw.Elapsed.TotalSeconds, $scanned, $kept,
            (Format-OutlookFilterDate $rangeEnd), (Format-OutlookFilterDate $rangeStart))
    }
}

function Disable-QuickEdit {
    # In a classic console window, selecting text (QuickEdit) pauses the script until Esc is
    # pressed. QuickEdit is turned off while calendars are read and restored afterwards.
    # Returns the previous console mode, or $null if nothing was changed.
    if ($env:WT_SESSION) { return $null }   # Windows Terminal: selecting text does not pause the script
    try {
        if (-not ('RoomStats.ConsoleMode' -as [type])) {
            Add-Type -Namespace RoomStats -Name ConsoleMode -MemberDefinition @'
[DllImport("kernel32.dll", SetLastError = true)] public static extern IntPtr GetStdHandle(int nStdHandle);
[DllImport("kernel32.dll", SetLastError = true)] public static extern bool GetConsoleMode(IntPtr hConsoleHandle, out uint lpMode);
[DllImport("kernel32.dll", SetLastError = true)] public static extern bool SetConsoleMode(IntPtr hConsoleHandle, uint dwMode);
'@
        }
        $handle = [RoomStats.ConsoleMode]::GetStdHandle(-10)   # STD_INPUT_HANDLE
        [uint32]$mode = 0
        if (-not [RoomStats.ConsoleMode]::GetConsoleMode($handle, [ref]$mode)) { return $null }
        # Clear ENABLE_QUICK_EDIT_MODE (0x40), set ENABLE_EXTENDED_FLAGS (0x80).
        $newMode = [uint32](([long]$mode -band 4294967231L) -bor 128)
        if ($newMode -eq $mode) { return $null }
        if ([RoomStats.ConsoleMode]::SetConsoleMode($handle, $newMode)) {
            Write-Log 'QuickEdit mode turned off for this run.'
            return $mode
        }
    } catch {
        Write-Log ('QuickEdit mode could not be changed: {0}' -f $_.Exception.Message) 'WARN'
    }
    return $null
}

function Restore-ConsoleMode {
    param($Mode)
    if ($null -eq $Mode) { return }
    try { [void][RoomStats.ConsoleMode]::SetConsoleMode([RoomStats.ConsoleMode]::GetStdHandle(-10), [uint32]$Mode) } catch { }
}

# ---------------------------------------------------------------------------
# Report (Excel workbook)
# ---------------------------------------------------------------------------
function Import-ReportRows {
    param([string]$RunDir, [hashtable]$Progress)
    $rows = New-Object System.Collections.Generic.List[object]
    $missing = 0
    $periodFrom = (ConvertTo-DateValue -Value $Progress['From'] -What 'period start').Date
    $periodTo = (ConvertTo-DateValue -Value $Progress['To'] -What 'period end').Date
    $months = @(Get-MonthUnits -PeriodStart $periodFrom -PeriodEnd $periodTo.AddDays(1))
    $periodStart = $periodFrom
    $periodEnd = $periodTo.AddDays(1)
    foreach ($room in @($Progress['Rooms'])) {
        foreach ($u in $months) {
            # Final months first, then months stored in this run folder.
            $file = $null
            if (Test-UnitFinal $room['Address'] $u.Month) { $file = (Get-FinalBase -Address $room['Address'] -Month $u.Month) + '.csv' }
            else {
                $unit = $Progress['Units'][(Get-UnitKey $room['Address'] $u.Month)]
                if ($null -ne $unit -and $unit['Status'] -eq 'done') { $file = Get-UnitFile -RunDir $RunDir -Address $room['Address'] -Month $u.Month }
            }
            if ($null -eq $file -or -not (Test-Path -LiteralPath $file)) { $missing++; continue }
            foreach ($r in @(Import-Csv -LiteralPath $file -Encoding UTF8)) {
                $s = ConvertFrom-IsoDateTime $r.Start
                $e = ConvertFrom-IsoDateTime $r.End
                # Months are stored whole: keep the meetings that start inside the period and cut
                # those that end after it.
                if ($s -lt $periodStart -or $s -ge $periodEnd) { continue }
                if ($e -gt $periodEnd) { $e = $periodEnd }
                $att = $null
                if ($r.Attendees -match '^\d+$') { $att = [int]$r.Attendees }
                $rows.Add([pscustomobject]@{
                        Room        = $room['Name']
                        RoomAddress = $room['Address']
                        Date        = $s.Date
                        Weekday     = $s.DayOfWeek.ToString()
                        StartHour   = $s.Hour
                        Start       = $s
                        End         = $e
                        DurationH   = [Math]::Round(($e - $s).TotalHours, 4)
                        AllDay      = ($r.AllDay -eq '1')
                        Recurring   = ($r.Recurring -eq '1')
                        BusyStatus  = $r.BusyStatus
                        Subject     = $r.Subject
                        Organizer   = $r.Organizer
                        Attendees   = $att
                    })
            }
        }
    }
    $sorted = @($rows | Sort-Object Room, Start)
    return [pscustomobject]@{ Rows = $sorted; MissingUnits = $missing; PeriodFrom = $periodFrom; PeriodTo = $periodTo }
}

function Get-OverlapCount {
    # Number of timed (non all-day) meetings that overlap another meeting in the same room.
    param([object[]]$Rows)
    $timed = @($Rows | Where-Object { -not $_.AllDay } | Sort-Object Start)
    $flag = New-Object bool[] ($timed.Count)
    for ($i = 0; $i -lt $timed.Count; $i++) {
        for ($j = $i + 1; $j -lt $timed.Count -and $timed[$j].Start -lt $timed[$i].End; $j++) {
            $flag[$i] = $true; $flag[$j] = $true
        }
    }
    return @($flag | Where-Object { $_ }).Count
}

function Get-TopOrganizer {
    param([object[]]$Rows)
    $groups = @($Rows | Where-Object { $_.Organizer -and $_.Organizer -ne '(unknown)' } | Group-Object Organizer |
            Sort-Object @{ Expression = 'Count'; Descending = $true }, @{ Expression = 'Name'; Descending = $false })
    if ($groups.Count -eq 0) { return [pscustomobject]@{ Unique = 0; Top = '' } }
    return [pscustomobject]@{ Unique = $groups.Count; Top = ('{0} ({1})' -f $groups[0].Name, $groups[0].Count) }
}

function Get-FreeReportPath {
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) { return $Path }
    try {
        $fs = [System.IO.File]::Open($Path, 'Open', 'ReadWrite', 'None')
        $fs.Close()
        return $Path
    } catch {
        $alt = [System.IO.Path]::Combine([System.IO.Path]::GetDirectoryName($Path),
            ('{0}_{1}{2}' -f [System.IO.Path]::GetFileNameWithoutExtension($Path), (Get-Date).ToString('HHmmss', $script:Inv), [System.IO.Path]::GetExtension($Path)))
        Write-Status ('The workbook {0} is open or locked (close it in Excel). Saving as {1} instead.' -f (Split-Path $Path -Leaf), (Split-Path $alt -Leaf)) 'WARN'
        return $alt
    }
}

function Get-ColumnLetter {
    param([int]$Number)
    $s = ''
    while ($Number -gt 0) { $m = ($Number - 1) % 26; $s = ([string][char](65 + $m)) + $s; $Number = [int][Math]::Floor(($Number - $m) / 26) }
    return $s
}

function Set-HeaderStyle {
    param($Range)
    $Range.Style.Font.Bold = $true
    $Range.Style.Fill.PatternType = [OfficeOpenXml.Style.ExcelFillStyle]::Solid
    $Range.Style.Fill.BackgroundColor.SetColor([System.Drawing.Color]::FromArgb(221, 235, 247))
}

function Set-TotalStyle {
    param($Range)
    $Range.Style.Font.Bold = $true
    $Range.Style.Border.Top.Style = [OfficeOpenXml.Style.ExcelBorderStyle]::Thin
    $Range.Style.Fill.PatternType = [OfficeOpenXml.Style.ExcelFillStyle]::Solid
    $Range.Style.Fill.BackgroundColor.SetColor([System.Drawing.Color]::FromArgb(242, 242, 242))
}

function Set-EditableStyle {
    param($Range)
    $Range.Style.Fill.PatternType = [OfficeOpenXml.Style.ExcelFillStyle]::Solid
    $Range.Style.Fill.BackgroundColor.SetColor([System.Drawing.Color]::FromArgb(255, 242, 204))
}

function Add-HeatMap {
    param($Worksheet, [string]$Address)
    $cf = $Worksheet.ConditionalFormatting.AddTwoColorScale($Worksheet.Cells[$Address])
    $cf.LowValue.Color = [System.Drawing.Color]::White
    $cf.HighValue.Color = [System.Drawing.Color]::FromArgb(99, 142, 198)
}

function Build-Report {
    param([string]$RunDir, [hashtable]$Progress)
    Assert-Module -Name 'ImportExcel' -Purpose 'creating the Excel workbook'
    Import-Module ImportExcel -ErrorAction Stop -Verbose:$false
    try { Add-Type -AssemblyName System.Drawing } catch { }

    Write-Status 'Building the Excel workbook from the checkpoint data ...' 'STEP'
    $data = Import-ReportRows -RunDir $RunDir -Progress $Progress
    $rows = @($data.Rows)
    $rooms = @(@($Progress['Rooms']) | Sort-Object { $_['Name'] })
    # Unavailability periods of the report's rooms; meetings on those days are flagged and not counted.
    $unavailable = @(Resolve-Unavailability -Rooms @($rooms | ForEach-Object { [pscustomobject]@{ Name = $_['Name']; Address = $_['Address'] } }))
    foreach ($r in $rows) {
        $flag = $false
        foreach ($u in $unavailable) {
            if ($u.RoomAddress -eq $r.RoomAddress -and ($null -eq $u.From -or $r.Date -ge $u.From) -and ($null -eq $u.To -or $r.Date -le $u.To)) { $flag = $true; break }
        }
        $r | Add-Member -NotePropertyName Unavailable -NotePropertyValue $flag -Force
    }
    $countedRows = @($rows | Where-Object { -not $_.Unavailable })
    $nRooms = $rooms.Count
    $label = Get-SafeName (([string]@($Progress['Patterns'])[0]) -replace '[\*\?\[\]]', '')
    $label = $label.TrimEnd('_', '-', '.')
    $fileName = 'RoomStats_{0}_{1}-{2}.xlsx' -f $label, $data.PeriodFrom.ToString('yyyyMMdd', $script:Inv), $data.PeriodTo.ToString('yyyyMMdd', $script:Inv)
    $path = Get-FreeReportPath (Join-Path $OutDir $fileName)

    $pkg = New-Object OfficeOpenXml.ExcelPackage
    try {
        $wb = $pkg.Workbook
        $wsSum = $wb.Worksheets.Add('Summary')
        $wsDay = $wb.Worksheets.Add('ByWeekday')
        $wsHour = $wb.Worksheets.Add('ByHour')
        $wsOrg = $wb.Worksheets.Add('ByOrganizer')
        $wsM = $wb.Worksheets.Add('Meetings')
        $wsP = $wb.Worksheets.Add('Params')

        # ---------------- Params ----------------
        # Work hours and holidays come from the settings file (or the command line).
        $workStartValue = $WorkStart
        $workEndValue = $WorkEnd
        $hourRange = Get-ByHourRange -WorkStartHour $workStartValue -WorkEndHour $workEndValue
        $holidayInfo = Get-PeriodHolidays -PeriodFrom $data.PeriodFrom -PeriodTo $data.PeriodTo

        $wsP.Cells['A1'].Value = 'Parameter'; $wsP.Cells['B1'].Value = 'Value'; $wsP.Cells['C1'].Value = 'Notes'
        $params = @(
            @('PeriodStart', $data.PeriodFrom, 'First day of the period (informational; data was collected for this period).'),
            @('PeriodEnd', $data.PeriodTo, 'Last day of the period, inclusive (informational).'),
            @('WorkStartHour', $workStartValue, 'Start of the working day (hour). From the settings file; edit here only for what-if analysis.'),
            @('WorkEndHour', $workEndValue, 'End of the working day (hour). From the settings file; edit here only for what-if analysis.'),
            @('HoursPerDay', $null, 'WorkEndHour - WorkStartHour.'),
            @('WorkingDays', $null, 'Monday-Friday in the period, minus the holidays in column E.'),
            @('AvailableWorkH', $null, 'Working hours per room = WorkingDays x HoursPerDay, before unavailable days (Summary subtracts those, see column H).')
        )
        for ($i = 0; $i -lt $params.Count; $i++) {
            $r = $i + 2
            $wsP.Cells[$r, 1].Value = $params[$i][0]
            if ($null -ne $params[$i][1]) { $wsP.Cells[$r, 2].Value = $params[$i][1] }
            $wsP.Cells[$r, 3].Value = $params[$i][2]
            [void]$wb.Names.Add($params[$i][0], $wsP.Cells[$r, 2])
        }
        $wsP.Cells['B2:B3'].Style.Numberformat.Format = 'yyyy-mm-dd'
        $wsP.Cells['B6'].Formula = 'WorkEndHour-WorkStartHour'
        $wsP.Cells['B7'].Formula = 'NETWORKDAYS(PeriodStart,PeriodEnd,Holidays)'
        $wsP.Cells['B8'].Formula = 'WorkingDays*HoursPerDay'
        Set-EditableStyle $wsP.Cells['B4:B5']

        $missingText = if ($data.MissingUnits -eq 0) { 'Yes' } else { 'No - {0} room-month unit(s) missing; resume the run to complete' -f $data.MissingUnits }
        $info = @(
            @('Generated', (Get-Date).ToString('yyyy-MM-dd HH:mm', $script:Inv)),
            @('Patterns', (@($Progress['Patterns']) -join ', ')),
            @('Rooms', $nRooms),
            @('DataComplete', $missingText),
            @('RunFolder', $RunDir),
            @('ScriptVersion', $script:ScriptVersion),
            @('SettingsFile', $script:Settings.Path)
        )
        for ($i = 0; $i -lt $info.Count; $i++) {
            $wsP.Cells[(10 + $i), 1].Value = $info[$i][0]
            $wsP.Cells[(10 + $i), 2].Value = $info[$i][1]
        }
        if ($data.MissingUnits -gt 0) { $wsP.Cells['B13'].Style.Font.Color.SetColor([System.Drawing.Color]::Red) }

        $wsP.Cells['E1'].Value = 'Holidays'; $wsP.Cells['F1'].Value = 'Description'
        $holidays = @($holidayInfo.Dates)
        if ($holidays.Count -gt 100) { Write-Status ('{0} holidays in the period; only the first 100 fit on the Params sheet.' -f $holidays.Count) 'WARN' }
        for ($i = 0; $i -lt $holidays.Count -and $i -lt 100; $i++) {
            $wsP.Cells[(2 + $i), 5].Value = $holidays[$i].Date
            $wsP.Cells[(2 + $i), 6].Value = $holidays[$i].Name
        }
        $wsP.Cells['E2:E101'].Style.Numberformat.Format = 'yyyy-mm-dd'
        Set-EditableStyle $wsP.Cells['E2:F101']
        [void]$wb.Names.Add('Holidays', $wsP.Cells['E2:E101'])

        # Unavailability periods (settings file: Unavailable), one row per room and period.
        # H:L editable; M:O formulas. Empty From/To = open-ended.
        $wsP.Cells['H4'].Value = 'UnavailableRoom'; $wsP.Cells['I4'].Value = 'Room'; $wsP.Cells['J4'].Value = 'From'
        $wsP.Cells['K4'].Value = 'To'; $wsP.Cells['L4'].Value = 'Reason'; $wsP.Cells['M4'].Value = 'FromEff'
        $wsP.Cells['N4'].Value = 'ToEff'; $wsP.Cells['O4'].Value = 'WorkDaysInPeriod'
        if ($unavailable.Count -gt 100) { Write-Status ('{0} unavailability rows; only the first 100 fit on the Params sheet.' -f $unavailable.Count) 'WARN' }
        for ($i = 0; $i -lt $unavailable.Count -and $i -lt 100; $i++) {
            $u = $unavailable[$i]; $r = 5 + $i
            $wsP.Cells[$r, 8].Value = $u.RoomAddress
            $wsP.Cells[$r, 9].Value = $u.Room
            if ($null -ne $u.From) { $wsP.Cells[$r, 10].Value = $u.From }
            if ($null -ne $u.To) { $wsP.Cells[$r, 11].Value = $u.To }
            $wsP.Cells[$r, 12].Value = $u.Reason
        }
        $wsP.Cells['M5:M104'].Formula = 'IF(H5="","",IF(J5="",DATE(1900,1,1),J5))'
        $wsP.Cells['N5:N104'].Formula = 'IF(H5="","",IF(K5="",DATE(9999,12,31),K5))'
        $wsP.Cells['O5:O104'].Formula = 'IF(H5="",0,MAX(0,NETWORKDAYS(MAX(PeriodStart,M5),MIN(PeriodEnd,N5),Holidays)))'
        $wsP.Cells['J5:K104'].Style.Numberformat.Format = 'yyyy-mm-dd'
        $wsP.Cells['M5:N104'].Style.Numberformat.Format = 'yyyy-mm-dd'
        Set-EditableStyle $wsP.Cells['H5:L104']
        Set-HeaderStyle $wsP.Cells['H4:O4']
        [void]$wb.Names.Add('Unav_Room', $wsP.Cells['H5:H104'])
        [void]$wb.Names.Add('Unav_FromEff', $wsP.Cells['M5:M104'])
        [void]$wb.Names.Add('Unav_ToEff', $wsP.Cells['N5:N104'])
        [void]$wb.Names.Add('Unav_WorkDays', $wsP.Cells['O5:O104'])
        $wsP.Cells['H3'].Value = 'Unavailable rooms (settings file: Unavailable). Room address in H, empty From/To = open-ended. Working days in these periods are not available, meetings on them are not counted.'
        $wsP.Column(8).Width = 34; $wsP.Column(9).Width = 22; $wsP.Column(10).Width = 11; $wsP.Column(11).Width = 11
        $wsP.Column(12).Width = 24; $wsP.Column(13).Width = 11; $wsP.Column(14).Width = 11; $wsP.Column(15).Width = 10
        $wsP.Cells['H1'].Value = 'Work hours and holidays come from the settings file (RoomStats.settings.psd1). Yellow cells can be edited here for what-if analysis; the next build overwrites them.'
        if (@($holidayInfo.MissingYears).Count -gt 0) {
            $wsP.Cells['H2'].Value = ('No holidays defined in the settings file for: {0}. All weekdays of these years are counted as working days.' -f (@($holidayInfo.MissingYears) -join ', '))
            $wsP.Cells['H2'].Style.Font.Color.SetColor([System.Drawing.Color]::Red)
        }
        Set-HeaderStyle $wsP.Cells['A1:C1']
        Set-HeaderStyle $wsP.Cells['E1:F1']
        Set-HeaderStyle $wsP.Cells['A10:A16']
        $wsP.Column(1).Width = 18; $wsP.Column(2).Width = 22; $wsP.Column(3).Width = 70
        $wsP.Column(5).Width = 12; $wsP.Column(6).Width = 30

        # ---------------- Meetings ----------------
        $headers = @('Room', 'RoomAddress', 'Date', 'Weekday', 'StartHour', 'Start', 'End', 'DurationH', 'WorkHoursH', 'AllDay', 'Recurring', 'BusyStatus', 'Subject', 'Organizer', 'Attendees', 'Unavailable')
        $list = New-Object 'System.Collections.Generic.List[object[]]'
        $list.Add([object[]]$headers)
        foreach ($r in $rows) {
            $list.Add([object[]]@($r.Room, $r.RoomAddress, $r.Date, $r.Weekday, $r.StartHour, $r.Start, $r.End,
                    $r.DurationH, $null, $r.AllDay, $r.Recurring, $r.BusyStatus, $r.Subject, $r.Organizer, $r.Attendees, $null))
        }
        [void]$wsM.Cells['A1'].LoadFromArrays($list)
        $nData = $rows.Count
        $last = [Math]::Max($nData + 1, 2)
        if ($nData -gt 0) {
            # WorkHoursH: part of the meeting inside working hours on working days (Mon-Fri, not a holiday).
            $wd = 'AND(WEEKDAY({0},2)<6,COUNTIF(Holidays,INT({0}))=0)'
            $wdF = $wd -f 'F2'; $wdG = $wd -f 'G2'
            $formula = ('ROUND(24*IF(INT(F2)=INT(G2),' +
                'IF({0},MAX(0,MIN(G2-INT(G2),WorkEndHour/24)-MAX(F2-INT(F2),WorkStartHour/24)),0),' +
                'IF({0},MAX(0,WorkEndHour/24-MAX(F2-INT(F2),WorkStartHour/24)),0)' +
                '+IF({1},MAX(0,MIN(G2-INT(G2),WorkEndHour/24)-WorkStartHour/24),0)' +
                '+IF(INT(G2)-INT(F2)>=2,NETWORKDAYS(INT(F2)+1,INT(G2)-1,Holidays)*(WorkEndHour-WorkStartHour)/24,0)),4)') -f $wdF, $wdG
            $wsM.Cells["I2:I$last"].Formula = $formula
            # Unavailable: the room was unavailable on the meeting's date (Params, columns H:O)
            $wsM.Cells["P2:P$last"].Formula = 'COUNTIFS(Unav_Room,B2,Unav_FromEff,"<="&C2,Unav_ToEff,">="&C2)>0'
            $tbl = $wsM.Tables.Add($wsM.Cells["A1:P$last"], 'MeetingsTable')
            $tbl.TableStyle = [OfficeOpenXml.Table.TableStyles]::Medium2
        } else {
            $wsM.Cells['A1:P1'].AutoFilter = $true
            Set-HeaderStyle $wsM.Cells['A1:P1']
        }
        $wsM.Cells["C2:C$last"].Style.Numberformat.Format = 'yyyy-mm-dd'
        $wsM.Cells["F2:G$last"].Style.Numberformat.Format = 'yyyy-mm-dd hh:mm'
        $wsM.Cells["H2:I$last"].Style.Numberformat.Format = '0.00'
        $wsM.View.FreezePanes(2, 1)
        $widths = @(28, 34, 11, 11, 9, 16, 16, 10, 11, 8, 9, 12, 50, 28, 9, 11)
        for ($c = 0; $c -lt $widths.Count; $c++) { $wsM.Column($c + 1).Width = $widths[$c] }

        $colNames = @{ Room = 1; Address = 2; Date = 3; Weekday = 4; StartHour = 5; Start = 6; End = 7; DurationH = 8; WorkHoursH = 9;
            AllDay = 10; Recurring = 11; BusyStatus = 12; Organizer = 14; Attendees = 15; Unavailable = 16 }
        foreach ($k in $colNames.Keys) {
            [void]$wb.Names.Add("Mtg_$k", $wsM.Cells[2, $colNames[$k], $last, $colNames[$k]])
        }

        # ---------------- ByWeekday ----------------
        $days = @('Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday')
        $wsDay.Cells['A1'].Value = 'Room'; $wsDay.Cells['B1'].Value = 'RoomAddress'
        for ($d = 0; $d -lt 7; $d++) { $wsDay.Cells[1, (3 + $d)].Value = $days[$d] }
        $wsDay.Cells['J1'].Value = 'Total'
        $totalRow = $nRooms + 2
        for ($i = 0; $i -lt $nRooms; $i++) {
            $r = $i + 2
            $wsDay.Cells[$r, 1].Value = $rooms[$i]['Name']
            $wsDay.Cells[$r, 2].Value = $rooms[$i]['Address']
            $wsDay.Cells["C${r}:I${r}"].Formula = ('COUNTIFS(Mtg_Address,$B{0},Mtg_Weekday,C$1,Mtg_Unavailable,FALSE)' -f $r)
            $wsDay.Cells[$r, 10].Formula = ('SUM(C{0}:I{0})' -f $r)
        }
        $wsDay.Cells[$totalRow, 1].Value = 'TOTAL'
        $wsDay.Cells["C${totalRow}:J${totalRow}"].Formula = ('SUM(C2:C{0})' -f ($totalRow - 1))
        Set-HeaderStyle $wsDay.Cells['A1:J1']
        Set-TotalStyle $wsDay.Cells["A${totalRow}:J${totalRow}"]
        if ($nRooms -gt 0) { Add-HeatMap $wsDay ("C2:I{0}" -f ($totalRow - 1)) }
        $wsDay.Column(1).Width = 28; $wsDay.Column(2).Width = 34
        for ($c = 3; $c -le 10; $c++) { $wsDay.Column($c).Width = 11 }
        $wsDay.View.FreezePanes(2, 3)

        # ---------------- ByHour ----------------
        $hourFrom = $hourRange.From
        $hourTo = $hourRange.To
        $hourCols = $hourTo - $hourFrom + 1
        $colBefore = 3
        $colFirstHour = 4
        $colAfter = $colFirstHour + $hourCols
        $colTotalH = $colAfter + 1
        $letter = { param($n) Get-ColumnLetter $n }
        $LBefore = & $letter $colBefore; $LAfter = & $letter $colAfter; $LTotal = & $letter $colTotalH
        $wsHour.Cells['A1'].Value = 'Room'; $wsHour.Cells['B1'].Value = 'RoomAddress'
        $wsHour.Cells[1, $colBefore].Value = ('Before {0:00}' -f $hourFrom)
        for ($h = 0; $h -lt $hourCols; $h++) { $wsHour.Cells[1, ($colFirstHour + $h)].Value = $hourFrom + $h }
        $wsHour.Cells[1, $colAfter].Value = ('After {0:00}' -f $hourTo)
        $wsHour.Cells[1, $colTotalH].Value = 'Total'
        $LFirstH = & $letter $colFirstHour; $LLastH = & $letter ($colAfter - 1)
        $wsHour.Cells["${LFirstH}1:${LLastH}1"].Style.Numberformat.Format = '00":00"'
        for ($i = 0; $i -lt $nRooms; $i++) {
            $r = $i + 2
            $wsHour.Cells[$r, 1].Value = $rooms[$i]['Name']
            $wsHour.Cells[$r, 2].Value = $rooms[$i]['Address']
            $wsHour.Cells[$r, $colBefore].Formula = ('COUNTIFS(Mtg_Address,$B{0},Mtg_AllDay,FALSE,Mtg_Unavailable,FALSE,Mtg_StartHour,"<{1}")' -f $r, $hourFrom)
            $wsHour.Cells["${LFirstH}${r}:${LLastH}${r}"].Formula = ('COUNTIFS(Mtg_Address,$B{0},Mtg_AllDay,FALSE,Mtg_Unavailable,FALSE,Mtg_StartHour,{1}$1)' -f $r, $LFirstH)
            $wsHour.Cells[$r, $colAfter].Formula = ('COUNTIFS(Mtg_Address,$B{0},Mtg_AllDay,FALSE,Mtg_Unavailable,FALSE,Mtg_StartHour,">{1}")' -f $r, $hourTo)
            $wsHour.Cells[$r, $colTotalH].Formula = ('SUM({0}{1}:{2}{1})' -f $LBefore, $r, $LAfter)
        }
        $wsHour.Cells[$totalRow, 1].Value = 'TOTAL'
        $wsHour.Cells["${LBefore}${totalRow}:${LTotal}${totalRow}"].Formula = ('SUM({0}2:{0}{1})' -f $LBefore, ($totalRow - 1))
        $wsHour.Cells[($totalRow + 2), 1].Value = 'Start hour of each meeting; all-day events are not counted. Columns follow the working day in the settings file (or HourFrom/HourTo).'
        $wsHour.Cells[($totalRow + 2), 1].Style.Font.Italic = $true
        Set-HeaderStyle $wsHour.Cells["A1:${LTotal}1"]
        Set-TotalStyle $wsHour.Cells["A${totalRow}:${LTotal}${totalRow}"]
        if ($nRooms -gt 0) { Add-HeatMap $wsHour ("{0}2:{1}{2}" -f $LBefore, $LAfter, ($totalRow - 1)) }
        $wsHour.Column(1).Width = 28; $wsHour.Column(2).Width = 34
        for ($c = 3; $c -le $colTotalH; $c++) { $wsHour.Column($c).Width = 9 }
        $wsHour.Column($colBefore).Width = 11; $wsHour.Column($colAfter).Width = 11
        $wsHour.View.FreezePanes(2, 3)

        # ---------------- ByOrganizer ----------------
        $orgGroups = @($countedRows | Group-Object Organizer | Sort-Object @{ Expression = 'Count'; Descending = $true }, @{ Expression = 'Name'; Descending = $false })
        $wsOrg.Cells['A1'].Value = 'Organizer'; $wsOrg.Cells['B1'].Value = 'Meetings'
        $wsOrg.Cells['C1'].Value = 'BusyHours'; $wsOrg.Cells['D1'].Value = 'RoomsUsed'
        $crit = 'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE($A{0},"~","~~"),"*","~*"),"?","~?")'
        for ($i = 0; $i -lt $orgGroups.Count; $i++) {
            $r = $i + 2
            $wsOrg.Cells[$r, 1].Value = $orgGroups[$i].Name
            $wsOrg.Cells[$r, 2].Formula = ('COUNTIFS(Mtg_Organizer,{0},Mtg_Unavailable,FALSE)' -f ($crit -f $r))
            $wsOrg.Cells[$r, 3].Formula = ('SUMIFS(Mtg_DurationH,Mtg_Organizer,{0},Mtg_Unavailable,FALSE)' -f ($crit -f $r))
            $wsOrg.Cells[$r, 4].Value = @($orgGroups[$i].Group | Select-Object -ExpandProperty RoomAddress -Unique).Count
        }
        $wsOrg.Cells["C2:C$([Math]::Max($orgGroups.Count + 1, 2))"].Style.Numberformat.Format = '0.0'
        Set-HeaderStyle $wsOrg.Cells['A1:D1']
        $wsOrg.Cells['F1'].Value = 'Sorted by number of meetings when the report was built. RoomsUsed is a value computed by the script.'
        $wsOrg.Cells['F1'].Style.Font.Italic = $true
        $wsOrg.Column(1).Width = 36; $wsOrg.Column(2).Width = 10; $wsOrg.Column(3).Width = 11; $wsOrg.Column(4).Width = 11
        $wsOrg.View.FreezePanes(2, 1)

        # ---------------- Summary ----------------
        $sumHeaders = @('Room', 'RoomAddress', 'Capacity', 'Meetings', 'RecurringMeetings', 'AllDayEvents', 'BusyHours', 'BusyWorkHours',
            'AvailableWorkH', 'Utilization', 'AvgDurationH', 'MeetingsPerDay', 'AvgAttendees', 'MaxAttendees', 'BusiestWeekday',
            'BusiestHour', 'OverlapMeetings', 'UniqueOrganizers', 'TopOrganizer')
        for ($c = 0; $c -lt $sumHeaders.Count; $c++) { $wsSum.Cells[1, ($c + 1)].Value = $sumHeaders[$c] }
        $hourRangeHdr = ('ByHour!${0}$1:${1}$1' -f $LBefore, $LAfter)
        for ($i = 0; $i -lt $nRooms; $i++) {
            $r = $i + 2
            $room = $rooms[$i]
            $roomRows = @($countedRows | Where-Object { $_.RoomAddress -eq $room['Address'] })
            $org = Get-TopOrganizer -Rows $roomRows
            $wsSum.Cells[$r, 1].Value = $room['Name']
            $wsSum.Cells[$r, 2].Value = $room['Address']
            if ($null -ne $room['Capacity'] -and "$($room['Capacity'])" -ne '') { $wsSum.Cells[$r, 3].Value = [int]$room['Capacity'] }
            $wsSum.Cells[$r, 4].Formula = ('COUNTIFS(Mtg_Address,$B{0},Mtg_Unavailable,FALSE)' -f $r)
            $wsSum.Cells[$r, 5].Formula = ('COUNTIFS(Mtg_Address,$B{0},Mtg_Recurring,TRUE,Mtg_Unavailable,FALSE)' -f $r)
            $wsSum.Cells[$r, 6].Formula = ('COUNTIFS(Mtg_Address,$B{0},Mtg_AllDay,TRUE,Mtg_Unavailable,FALSE)' -f $r)
            $wsSum.Cells[$r, 7].Formula = ('SUMIFS(Mtg_DurationH,Mtg_Address,$B{0},Mtg_Unavailable,FALSE)' -f $r)
            $wsSum.Cells[$r, 8].Formula = ('SUMIFS(Mtg_WorkHoursH,Mtg_Address,$B{0},Mtg_Unavailable,FALSE)' -f $r)
            $wsSum.Cells[$r, 9].Formula = ('MAX(0,WorkingDays-SUMIFS(Unav_WorkDays,Unav_Room,$B{0}))*HoursPerDay' -f $r)
            $wsSum.Cells[$r, 10].Formula = ('IF(I{0}>0,H{0}/I{0},0)' -f $r)
            $wsSum.Cells[$r, 11].Formula = ('IF(D{0}>0,G{0}/D{0},0)' -f $r)
            $wsSum.Cells[$r, 12].Formula = ('IF(I{0}>0,D{0}/(I{0}/HoursPerDay),0)' -f $r)
            $wsSum.Cells[$r, 13].Formula = ('IFERROR(AVERAGEIFS(Mtg_Attendees,Mtg_Address,$B{0},Mtg_AllDay,FALSE,Mtg_Unavailable,FALSE),0)' -f $r)
            $wsSum.Cells[$r, 14].Formula = ('SUMPRODUCT(MAX((Mtg_Address=$B{0})*(Mtg_Unavailable=FALSE)*Mtg_Attendees))' -f $r)
            $wsSum.Cells[$r, 15].Formula = ('IF(SUM(ByWeekday!$C{0}:$I{0})=0,"-",INDEX(ByWeekday!$C$1:$I$1,MATCH(MAX(ByWeekday!$C{0}:$I{0}),ByWeekday!$C{0}:$I{0},0)))' -f $r)
            $wsSum.Cells[$r, 16].Formula = ('IF(SUM(ByHour!${1}{0}:${2}{0})=0,"-",INDEX({3},MATCH(MAX(ByHour!${1}{0}:${2}{0}),ByHour!${1}{0}:${2}{0},0)))' -f $r, $LBefore, $LAfter, $hourRangeHdr)
            $wsSum.Cells[$r, 17].Value = Get-OverlapCount -Rows $roomRows
            $wsSum.Cells[$r, 18].Value = $org.Unique
            $wsSum.Cells[$r, 19].Value = $org.Top
        }
        $tr = $totalRow
        $lr = $tr - 1
        $allOrg = Get-TopOrganizer -Rows $countedRows
        $wsSum.Cells[$tr, 1].Value = 'TOTAL'
        if ($nRooms -gt 0) {
            $wsSum.Cells[$tr, 3].Formula = ('SUM(C2:C{0})' -f $lr)
            foreach ($col in @('D', 'E', 'F', 'G', 'H', 'I', 'Q')) { $wsSum.Cells["$col$tr"].Formula = ('SUM({0}2:{0}{1})' -f $col, $lr) }
            $wsSum.Cells[$tr, 14].Formula = ('MAX(N2:N{0})' -f $lr)
        } else {
            foreach ($col in @('C', 'D', 'E', 'F', 'G', 'H', 'I', 'N', 'Q')) { $wsSum.Cells["$col$tr"].Value = 0 }
        }
        $wsSum.Cells[$tr, 10].Formula = ('IF(I{0}>0,H{0}/I{0},0)' -f $tr)
        $wsSum.Cells[$tr, 11].Formula = ('IF(D{0}>0,G{0}/D{0},0)' -f $tr)
        $wsSum.Cells[$tr, 12].Formula = ('IF(I{0}>0,D{0}/(I{0}/HoursPerDay),0)' -f $tr)
        $wsSum.Cells[$tr, 13].Formula = 'IFERROR(AVERAGEIFS(Mtg_Attendees,Mtg_AllDay,FALSE,Mtg_Unavailable,FALSE),0)'
        $wsSum.Cells[$tr, 15].Formula = ('IF(SUM(ByWeekday!$C{0}:$I{0})=0,"-",INDEX(ByWeekday!$C$1:$I$1,MATCH(MAX(ByWeekday!$C{0}:$I{0}),ByWeekday!$C{0}:$I{0},0)))' -f $tr)
        $wsSum.Cells[$tr, 16].Formula = ('IF(SUM(ByHour!${1}{0}:${2}{0})=0,"-",INDEX({3},MATCH(MAX(ByHour!${1}{0}:${2}{0}),ByHour!${1}{0}:${2}{0},0)))' -f $tr, $LBefore, $LAfter, $hourRangeHdr)
        $wsSum.Cells[$tr, 18].Value = $allOrg.Unique
        $wsSum.Cells[$tr, 19].Value = $allOrg.Top

        $wsSum.Cells["G2:I$tr"].Style.Numberformat.Format = '0.0'
        $wsSum.Cells["J2:J$tr"].Style.Numberformat.Format = '0.0%'
        $wsSum.Cells["K2:M$tr"].Style.Numberformat.Format = '0.0'
        $wsSum.Cells["P2:P$tr"].Style.Numberformat.Format = '00":00"'
        $wsSum.Cells["O2:P$tr"].Style.HorizontalAlignment = [OfficeOpenXml.Style.ExcelHorizontalAlignment]::Center
        Set-HeaderStyle $wsSum.Cells['A1:S1']
        Set-TotalStyle $wsSum.Cells["A${tr}:S${tr}"]
        if ($nRooms -gt 0) {
            [void]$wsSum.ConditionalFormatting.AddThreeColorScale($wsSum.Cells["J2:J$lr"])
            [void]$wsSum.ConditionalFormatting.AddDatabar($wsSum.Cells["G2:G$lr"], [System.Drawing.Color]::FromArgb(99, 142, 198))
        }
        $sumWidths = @(28, 34, 9, 10, 10, 10, 10, 12, 12, 11, 11, 13, 12, 12, 14, 11, 12, 13, 34)
        for ($c = 0; $c -lt $sumWidths.Count; $c++) { $wsSum.Column($c + 1).Width = $sumWidths[$c] }
        $wsSum.Row(1).Style.WrapText = $true
        $wsSum.View.FreezePanes(2, 2)
        $wsSum.Cells[($tr + 2), 1].Value = ('Utilization = BusyWorkHours / AvailableWorkH. Working hours, holidays and unavailable rooms: see Params; meetings on unavailable days are not counted. Period {0} to {1}.' -f (Format-IsoDate $data.PeriodFrom), (Format-IsoDate $data.PeriodTo))
        $wsSum.Cells[($tr + 2), 1].Style.Font.Italic = $true
        if ($data.MissingUnits -gt 0) {
            $wsSum.Cells[($tr + 3), 1].Value = ('INCOMPLETE: {0} room-month unit(s) are missing. Resume the run to complete the data.' -f $data.MissingUnits)
            $wsSum.Cells[($tr + 3), 1].Style.Font.Bold = $true
            $wsSum.Cells[($tr + 3), 1].Style.Font.Color.SetColor([System.Drawing.Color]::Red)
        }

        # Workbook opens on Summary; Excel recalculates everything when the file is opened.
        foreach ($ws in $wb.Worksheets) { $ws.View.TabSelected = $false }
        $wsSum.View.TabSelected = $true
        $wb.View.ActiveTab = 0
        try { $wb.FullCalcOnLoad = $true } catch { Write-Log ('FullCalcOnLoad not supported: {0}' -f $_.Exception.Message) 'WARN' }
        # Calculate() is a C# extension method in EPPlus; PowerShell must call it through its class.
        try { [OfficeOpenXml.CalculationExtension]::Calculate($wb) } catch {
            Write-Status ('Pre-calculation of formulas failed ({0}); Excel will calculate them when the file is opened.' -f $_.Exception.Message) 'WARN'
        }
        $pkg.SaveAs((New-Object System.IO.FileInfo $path))
    } finally {
        $pkg.Dispose()
    }
    Write-Status ('Workbook saved: {0}  ({1} meetings, {2} rooms)' -f $path, $rows.Count, $nRooms) 'OK'
    if ($data.MissingUnits -gt 0) {
        Write-Status ('The workbook is INCOMPLETE: {0} room-month unit(s) are missing.' -f $data.MissingUnits) 'WARN'
    }

    if ($Csv) {
        $csvPath = [System.IO.Path]::ChangeExtension($path, $null).TrimEnd('.') + '_Meetings.csv'
        $enc = if ($script:IsPS7) { 'utf8BOM' } else { 'UTF8' }
        $rows | Select-Object Room, RoomAddress, Date, Weekday, StartHour, Start, End, DurationH, AllDay, Recurring, BusyStatus, Subject, Organizer, Attendees, Unavailable |
            Export-Csv -LiteralPath $csvPath -Encoding $enc -UseCulture @script:CsvArgs
        Write-Status ('Raw data CSV saved: {0}' -f $csvPath) 'OK'
    }
    return $path
}

# ---------------------------------------------------------------------------
# Summary and resume hint
# ---------------------------------------------------------------------------
function Get-UnitCounts {
    param([hashtable]$Progress, [object[]]$Months)
    $c = [ordered]@{ Done = 0; Failed = 0; Pending = 0 }
    foreach ($room in @($Progress['Rooms'])) {
        foreach ($u in $Months) {
            $unit = $Progress['Units'][(Get-UnitKey $room['Address'] $u.Month)]
            if (Test-UnitFinal $room['Address'] $u.Month) { $c.Done++ }
            elseif ($null -eq $unit) { $c.Pending++ }
            elseif ($unit['Status'] -eq 'done') { $c.Done++ }
            elseif ($unit['Status'] -eq 'failed') { $c.Failed++ }
            else { $c.Pending++ }
        }
    }
    return $c
}

function Get-ResumeCommand {
    param([datetime]$PeriodFrom, [datetime]$PeriodTo)
    $p = (@($Pattern | ForEach-Object { "'{0}'" -f ($_ -replace "'", "''") })) -join ','
    $cmd = ".\RoomStats.ps1 -Pattern {0} -From {1} -To {2} -Resume" -f $p, (Format-IsoDate $PeriodFrom), (Format-IsoDate $PeriodTo)
    if ($script:OutDirSet) { $cmd += (" -OutDir '{0}'" -f $OutDir) }
    return $cmd
}

function Show-Summary {
    param([hashtable]$Progress, [object[]]$Months, [datetime]$PeriodFrom, [datetime]$PeriodTo)
    $c = Get-UnitCounts -Progress $Progress -Months $Months
    Write-Host ''
    Write-Status ('Units (room x month): {0} completed, {1} failed, {2} pending.' -f $c.Done, $c.Failed, $c.Pending) 'STEP'
    $failedRooms = @($Progress['Units'].Values | Where-Object { $_['Status'] -eq 'failed' } | ForEach-Object { '{0}: {1}' -f $_['Room'], $_['Error'] } | Sort-Object -Unique)
    foreach ($f in $failedRooms) { Write-Status $f 'ERROR' }
    if ($c.Failed -gt 0 -or $c.Pending -gt 0) {
        Write-Status 'To retry the missing units, run:' 'WARN'
        Write-Host ('    {0}' -f (Get-ResumeCommand -PeriodFrom $PeriodFrom -PeriodTo $PeriodTo)) -ForegroundColor White
    }
    return $c
}

# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
$script:OutDirSet = $PSBoundParameters.ContainsKey('OutDir')

function Invoke-ReportOnly {
    $runDir = $null
    if ($script:FromSet) {
        if (-not $script:ToSet) { throw '-ReportOnly with -From also needs -To.' }
        $runDir = Get-RunDir -PeriodFrom $From.Date -PeriodTo $To.Date
        if (-not (Test-Path -LiteralPath (Join-Path $runDir 'progress.json'))) { throw ('No run found for these masks and period: {0}' -f $runDir) }
    } else {
        $runs = @()
        if (Test-Path -LiteralPath $OutDir) {
            $runs = @(Get-ChildItem -LiteralPath $OutDir -Directory -Filter 'run_*' | Where-Object { $_.Name -notmatch '_old_\d{8}-\d{6}$' -and (Test-Path -LiteralPath (Join-Path $_.FullName 'progress.json')) } | Sort-Object LastWriteTime -Descending)
        }
        if ($runs.Count -eq 0) { throw ('No runs found in {0}.' -f $OutDir) }
        if ($runs.Count -eq 1) { $runDir = $runs[0].FullName }
        else {
            for ($i = 0; $i -lt $runs.Count; $i++) { Write-Host ('  [{0,2}] {1}   ({2})' -f ($i + 1), $runs[$i].Name, $runs[$i].LastWriteTime.ToString('yyyy-MM-dd HH:mm', $script:Inv)) }
            while ($true) {
                $t = (Read-Host 'Run to rebuild (number, Enter to cancel)').Trim()
                if (-not $t) { return 0 }
                if ($t -match '^\d+$' -and [int]$t -ge 1 -and [int]$t -le $runs.Count) { $runDir = $runs[[int]$t - 1].FullName; break }
            }
        }
    }
    $script:LogFile = Join-Path $runDir 'run.log'
    Write-Log ('=== RoomStats {0}: -ReportOnly ===' -f $script:ScriptVersion)
    $progress = Read-Progress -RunDir $runDir
    Assert-RunVersion -Progress $progress -RunDir $runDir
    # unavailable.csv for Power BI: rooms of the cache (any age, no Exchange call) and of this run
    $rooms = @{}
    if (Test-Path -LiteralPath $script:CacheFile) {
        try { foreach ($r in @(Get-FilteredRooms -Candidates @(Import-Csv -LiteralPath $script:CacheFile))) { $rooms[$r.Address.ToLowerInvariant()] = $r } } catch { }
    }
    foreach ($r in @($progress['Rooms'])) {
        if (-not $rooms.ContainsKey(([string]$r['Address']).ToLowerInvariant())) { $rooms[([string]$r['Address']).ToLowerInvariant()] = [pscustomobject]@{ Name = $r['Name']; Address = $r['Address'] } }
    }
    Save-UnavailableFile -Rooms @($rooms.Values)
    [void](Build-Report -RunDir $runDir -Progress $progress)
    return 0
}

function Assert-RunVersion {
    # Run folders of versions before 1.3.0 stored months cut to the period; they cannot be mixed
    # with whole months.
    param([hashtable]$Progress, [string]$RunDir)
    if (Test-VersionAtLeast $Progress['Version'] $script:MinRunVersion) { return }
    $template = 'The run folder {0} was created by RoomStats {1}, which stored months cut to the period. ' +
        'Data of versions before {2} cannot be used any more: start the run over with -Restart (or delete the folder).'
    $old = if ($Progress['Version']) { $Progress['Version'] } else { '(unknown)' }
    throw ($template -f (Split-Path $RunDir -Leaf), $old, $script:MinRunVersion)
}

function Invoke-Main {
    # ---- Settings and validation ----
    if (@($Resume, $Update, $Restart | Where-Object { $_ }).Count -gt 1) { throw 'Use only one of -Resume, -Update and -Restart.' }
    Initialize-Settings
    if ($script:FromSet -and $script:ToSet -and $To.Date -lt $From.Date) { throw ('-To ({0}) is before -From ({1}).' -f (Format-IsoDate $To), (Format-IsoDate $From)) }
    if (-not $ListRooms) { Assert-Module -Name 'ImportExcel' -Purpose 'creating the Excel workbook' }
    if (-not (Test-Path -LiteralPath $OutDir)) { [void](New-Item -ItemType Directory -Path $OutDir) }
    Initialize-FinalIndex

    if ($ReportOnly) { return (Invoke-ReportOnly) }

    # ---- Rooms ----
    $allRooms = @(Get-Rooms)
    Save-UnavailableFile -Rooms $allRooms
    $included = @($allRooms | Where-Object { $_.Included })
    $excluded = @($allRooms | Where-Object { -not $_.Included })
    Write-Status ("Masks {0}: {1} rooms matched, {2} excluded, {3} available." -f ($Pattern -join ', '), $allRooms.Count, $excluded.Count, $included.Count) 'INFO'

    if ($ListRooms) {
        $allRooms | Select-Object Name, Address, Type, Capacity, @{ n = 'Status'; e = { if ($_.Included) { 'included' } else { 'excluded: ' + $_.Reason } } }, Unavailable |
            Format-Table -AutoSize -Wrap | Out-Host
        $unavailableCount = @($script:Settings.Unavailable).Count
        if ($unavailableCount -gt 0) {
            $unmatched = @(@($script:Settings.Unavailable) | Where-Object { $m = $_.Mask; -not @($allRooms | Where-Object { (Test-AddressMask -Addresses (([string]$_.Addresses).Split(';')) -Mask $m) -or ($_.Name -like $m) }).Count })
            foreach ($u in $unmatched) { Write-Status ("Unavailable: the mask '{0}' matches no room." -f $u.Mask) 'WARN' }
        }
        return 0
    }
    if ($included.Count -eq 0) {
        throw ("No rooms left. Masks: {0}. Check Pattern and Exclude in the settings file, -Pattern, -Exclude, -RoomType and -MinCapacity (use -ListRooms to see details), or refresh the cache with -RefreshRooms." -f ($Pattern -join ', '))
    }

    # ---- Period ----
    if (-not $script:FromSet -or -not $script:ToSet) {
        $firstOfThisMonth = New-Object DateTime ((Get-Date).Year, (Get-Date).Month, 1)
        $defFrom = if ($script:FromSet) { $From.Date } else { $firstOfThisMonth.AddMonths(-1) }
        $pFrom = if ($script:FromSet) { $From.Date } else { Read-DateFromHost -Prompt 'Period start' -Default $defFrom }
        $defTo = if ($script:ToSet) { $To.Date } else { (New-Object DateTime ($pFrom.Year, $pFrom.Month, 1)).AddMonths(1).AddDays(-1) }
        $pTo = if ($script:ToSet) { $To.Date } else { Read-DateFromHost -Prompt 'Period end (inclusive)' -Default $defTo }
    } else { $pFrom = $From.Date; $pTo = $To.Date }
    if ($pTo -lt $pFrom) { throw ('Period end ({0}) is before period start ({1}).' -f (Format-IsoDate $pTo), (Format-IsoDate $pFrom)) }
    $periodStart = $pFrom
    $periodEnd = $pTo.AddDays(1)
    $months = @(Get-MonthUnits -PeriodStart $periodStart -PeriodEnd $periodEnd)

    # ---- Run folder: new / resume / change rooms / start over ----
    $runDir = Get-RunDir -PeriodFrom $pFrom -PeriodTo $pTo
    $progress = Read-Progress -RunDir $runDir
    $mode = 'new'
    if ($null -ne $progress -and -not $Restart) { Assert-RunVersion -Progress $progress -RunDir $runDir }
    if ($null -ne $progress) {
        if ($Restart) { $mode = 'restart' }
        elseif ($Resume) { $mode = 'resume' }
        elseif ($Update) { $mode = 'update' }
        else {
            $c = Get-UnitCounts -Progress $progress -Months $months
            Write-Host ''
            Write-Status ('An earlier run exists for these masks and period: {0} of {1} units completed.' -f $c.Done, ($c.Done + $c.Failed + $c.Pending)) 'WARN'
            Write-Host '  Resume = read only what is missing.  Update = read again every month that is not final.'
            $answer = Read-Choice -Prompt '[R]esume  /  [U]pdate  /  [A]dd or change rooms (keep completed units)  /  [C]ancel' -Allowed @('R', 'U', 'A', 'C')
            switch ($answer) { 'R' { $mode = 'resume' } 'U' { $mode = 'update' } 'A' { $mode = 'change' } 'C' { return 0 } }
        }
    }
    if ($mode -eq 'restart') {
        $archive = '{0}_old_{1}' -f $runDir, (Get-Date).ToString('yyyyMMdd-HHmmss', $script:Inv)
        Move-Item -LiteralPath $runDir -Destination $archive
        Write-Status ('Earlier run archived as {0}.' -f (Split-Path $archive -Leaf)) 'INFO'
        $progress = $null
        $mode = 'new'
    }

    $updateAll = ($mode -eq 'update')   # read again every month that is not final
    if ($mode -eq 'resume' -or $mode -eq 'update') {
        if ($All) {
            $selected = $included
        } else {
            $selected = @(foreach ($r in @($progress['Rooms'])) {
                    [pscustomobject]@{ Name = $r['Name']; Address = $r['Address']; Type = $r['Type']; Capacity = $r['Capacity']; Included = $true; Reason = '' }
                })
        }
    } else {
        $selected = @(Select-Rooms -Rooms $included)
    }
    if ($selected.Count -eq 0) { Write-Status 'No rooms selected; nothing to do.' 'WARN'; return 0 }

    foreach ($d in @($runDir, (Join-Path $runDir 'data'))) { if (-not (Test-Path -LiteralPath $d)) { [void](New-Item -ItemType Directory -Path $d) } }
    $script:LogFile = Join-Path $runDir 'run.log'
    Write-Log ('=== RoomStats {0} started (PowerShell {1}, mode {2}) ===' -f $script:ScriptVersion, $PSVersionTable.PSVersion, $mode)

    if ($null -eq $progress) {
        $progress = @{
            Version = $script:ScriptVersion; Patterns = @($Pattern); From = (Format-IsoDate $pFrom); To = (Format-IsoDate $pTo)
            CreatedAt = (Format-IsoDateTime (Get-Date)); Units = @{}; Rooms = @()
        }
    }
    $progress['Rooms'] = @(foreach ($r in $selected) { @{ Name = $r.Name; Address = $r.Address; Type = $r.Type; Capacity = $r.Capacity } })
    $progress['WorkStart'] = $WorkStart   # informational; the workbook uses the current settings
    $progress['WorkEnd'] = $WorkEnd
    Save-Progress -RunDir $runDir -Progress $progress

    if (Test-IsAdmin) {
        Write-Status ('PowerShell is running as Administrator. If Outlook runs as a normal user, Outlook COM fails with 0x80080005. ' +
            'If that happens, start PowerShell normally.') 'WARN'
    }

    # ---- Work plan: per room, the months still to read ----
    $planTime = Get-Date
    $isDone = {
        param($address, $month)
        $state = Get-UnitState -Progress $progress -Address $address -Month $month -Now $planTime
        if ($state -eq 'final' -or $script:ReadThisRun.ContainsKey((Get-UnitKey $address $month))) { return $true }
        if ($updateAll) { return $false }
        return ($state -ne 'todo')
    }
    $plan = @()
    $finalCount = 0
    foreach ($room in ($selected | Sort-Object Name)) {
        $todo = @($months | Where-Object { -not (& $isDone $room.Address $_.Month) })
        if ($todo.Count -gt 0) { $plan += [pscustomobject]@{ Room = $room; Months = $todo } }
        foreach ($m in $months) { if (Test-UnitFinal $room.Address $m.Month) { $finalCount++ } }
    }
    $toRead = 0
    foreach ($p in $plan) { $toRead += $p.Months.Count }
    $totalUnits = $selected.Count * $months.Count
    Write-Status ('{0} room(s) x {1} month(s) = {2} units; {3} to read, {4} already completed ({5} of them final).' -f $selected.Count, $months.Count, $totalUnits, $toRead, ($totalUnits - $toRead), $finalCount) 'STEP'

    $counter = @{ Done = 0; Total = $toRead; Read = 0; Room = ''; Month = ''; RoomIndex = 0; RoomCount = $plan.Count }
    $counts = $null
    $loopCompleted = $false
    $loopFailed = $false
    $savedConsoleMode = $null
    if ($plan.Count -gt 0) {
        $savedConsoleMode = Disable-QuickEdit
        if ($null -eq $savedConsoleMode -and -not $env:WT_SESSION) {
            Write-Status 'Tip: do not click inside this window while the script runs. If the title bar shows "Select", press Esc to continue.' 'INFO'
        }
    }
    try {
        foreach ($p in $plan) {
            $counter.RoomIndex++
            $counter.Read = 0
            $room = $p.Room
            $attempt = 0
            $lastError = ''
            while ($true) {
                $pending = @($p.Months | Where-Object { -not (& $isDone $room.Address $_.Month) })
                if ($pending.Count -eq 0) { break }
                if ($attempt -ge $MaxRetries) {
                    foreach ($u in $pending) {
                        $progress['Units'][(Get-UnitKey $room.Address $u.Month)] = @{ Room = $room.Name; Address = $room.Address; Month = $u.Month; Status = 'pending'; Rows = 0; Attempts = $attempt; Error = $lastError; CompletedAt = $null }
                    }
                    Save-Progress -RunDir $runDir -Progress $progress
                    Write-Status ('{0}: still failing after {1} attempts; {2} month(s) left as pending.' -f $room.Name, $MaxRetries, $pending.Count) 'WARN'
                    break
                }
                $attempt++
                # One pass from the first to the last month still to read; months already done in
                # between are passed over without being saved again.
                $firstMonth = $pending[0].Month
                $lastMonth = $pending[$pending.Count - 1].Month
                $range = @(foreach ($m in $months) {
                        if ($m.Month -ge $firstMonth -and $m.Month -le $lastMonth) {
                            [pscustomobject]@{ Month = $m.Month; Start = $m.Start; End = $m.End; ToRead = -not (& $isDone $room.Address $m.Month) }
                        }
                    })
                $doneBefore = $counter.Done
                try {
                    Connect-Outlook
                    Read-RoomPeriod -Room $room -Units $range -RunDir $runDir -Progress $progress -Attempt $attempt -Counter $counter
                } catch {
                    $cls = Get-ErrorClass $_
                    $lastError = ($_.Exception.Message -replace '\[ROOM\]\s*', '')
                    Write-Log ('{0} attempt {1}: {2} error: {3}' -f $room.Address, $attempt, $cls, $_.Exception.Message) 'ERROR'
                    if ($cls -eq 'Fatal') { throw (Get-FatalOutlookMessage $_) }
                    if ($cls -eq 'Room') {
                        foreach ($u in $pending) {
                            $progress['Units'][(Get-UnitKey $room.Address $u.Month)] = @{ Room = $room.Name; Address = $room.Address; Month = $u.Month; Status = 'failed'; Rows = 0; Attempts = $attempt; Error = $lastError; CompletedAt = $null }
                        }
                        Save-Progress -RunDir $runDir -Progress $progress
                        Write-Status ('{0}: {1} The room is skipped (check Reviewer permission on its calendar).' -f $room.Name, $lastError) 'ERROR'
                        break
                    }
                    Disconnect-Outlook
                    # A pass that completed at least one month made progress and is not counted as a failed attempt.
                    if ($counter.Done -gt $doneBefore) { $attempt = 0 }
                    if ($attempt -lt $MaxRetries) {
                        $delay = [int](5 * [Math]::Pow(3, [Math]::Max($attempt, 1) - 1))
                        Write-Status ('{0}: connection problem ({1}). Retrying in {2} s ...' -f $room.Name, $lastError, $delay) 'WARN'
                        Start-Sleep -Seconds $delay
                    }
                }
            }
        }
        $loopCompleted = $true
    } catch {
        $loopFailed = $true
        throw
    } finally {
        Write-Progress -Activity 'Reading room calendars' -Completed
        Restore-ConsoleMode $savedConsoleMode
        Disconnect-Outlook
        if (-not $loopCompleted -and -not $loopFailed) {
            Write-Status 'The run was interrupted (Ctrl+C). Completed units are saved; resume with the command below.' 'WARN'
        }
        $counts = Show-Summary -Progress $progress -Months $months -PeriodFrom $pFrom -PeriodTo $pTo
    }

    if ($counts.Done -gt 0) { [void](Build-Report -RunDir $runDir -Progress $progress) }
    else { Write-Status 'No completed units yet; the workbook was not created.' 'WARN' }
    if ($counts.Failed -gt 0 -or $counts.Pending -gt 0) { return 2 }
    return 0
}

$script:FromSet = $PSBoundParameters.ContainsKey('From')
$script:ToSet = $PSBoundParameters.ContainsKey('To')

try {
    $result = @(Invoke-Main)
    $exitCode = 0
    if ($result.Count -gt 0 -and $result[-1] -is [int]) { $exitCode = $result[-1] }
    exit $exitCode
} catch {
    Write-Status $_.Exception.Message 'ERROR'
    Write-Log ($_ | Out-String) 'ERROR'
    exit 1
}
