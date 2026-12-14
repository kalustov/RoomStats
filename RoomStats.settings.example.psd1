# RoomStats settings - EXAMPLE. Copy to RoomStats.settings.psd1 next to RoomStats.ps1 and edit.
# (If RoomStats.settings.psd1 does not exist, the script creates one with default values.)
# Values given on the command line override the values in this file.
# Format: PowerShell data file. Text goes in single quotes; a quote inside text is written twice.
@{
    # Room address masks (wildcards * and ?). A mask without '@' is compared with the part of
    # the address before '@'; a mask with '@' with the full address.
    # Required. Example: Pattern = @('HQ-Room_*')
    Pattern    = @()

    # Rooms to exclude: masks compared with the room addresses and display names.
    Exclude    = @(
        # 'HQ-Room_MB*'
    )

    # Periods when a room could not be used (maintenance, not yet opened, closed). Working days
    # of these periods are not counted as available, and meetings on them are not counted.
    # Room = address mask, same rules as Exclude ('HQ-Room_1S_*' = a whole floor).
    # From / To = first and last day, both included; leave one out for an open-ended period.
    # Do not let periods of the same room overlap (the overlapping days would be counted twice).
    Unavailable = @(
        # Maintenance for two weeks:
        # @{ Room = 'HQ-Room_0S_04'; From = '2027-03-01'; To = '2027-03-14'; Reason = 'Maintenance' }
        # A single day:
        # @{ Room = 'HQ-Room_5S_26'; From = '2027-02-10'; To = '2027-02-10'; Reason = 'Carpet cleaning' }
        # Room opened on 1 October 2026 (no From = unavailable before):
        # @{ Room = 'HQ-Room_1S_10'; To = '2026-09-30'; Reason = 'Opened on 1 Oct 2026' }
        # Room closed from 1 June 2027 (no To = unavailable from then on):
        # @{ Room = 'HQ-Room_2S_26'; From = '2027-06-01'; Reason = 'Closed' }
        # A whole floor for one week:
        # @{ Room = 'HQ-Room_1S_*'; From = '2027-04-12'; To = '2027-04-16'; Reason = 'Floor 1 painting' }
    )

    # Working day used for utilization (hours, 0-24).
    WorkStart  = 9
    WorkEnd    = 18

    # Start-hour columns of the ByHour sheet. $null = WorkStart .. WorkEnd-1.
    HourFrom   = $null
    HourTo     = $null

    # Non-working days of the organization: 'yyyy-MM-dd' = 'description'. Weekends are always
    # non-working. Several years can be kept here; only dates inside the report period are used.
    Holidays   = @{
        '2026-01-01' = 'New Year''s Day'
        '2026-03-20' = 'Eid al-Fitr'
        '2026-04-06' = 'Easter Monday'
        '2026-05-01' = 'Labour Day'
        '2026-05-27' = 'Eid al-Adha'
        '2026-08-14' = 'Assumption Day'
        '2026-11-02' = 'All Saint''s Day'
        '2026-12-25' = 'Christmas Day'
        '2026-12-28' = 'Santo Stefano/Boxing Day'
    }

    # Room list cache lifetime (days) and attempts per room after connection errors.
    CacheDays  = 30
    MaxRetries = 3

    # A month read at least this many days after it ended is stored as final and never read again.
    FinalAfterDays = 3

    # Exchange Online account (empty = detected automatically) and output folder
    # (empty = 'out' next to the script; environment variables allowed, e.g. '%OneDriveCommercial%\projects-data\RoomStats').
    Upn        = ''
    OutDir     = ''

    # Folder read by the Power BI report (for tools\Copy-PowerBI-Data.ps1), for example a SharePoint
    # folder added to OneDrive with 'Add shortcut to My files'. Environment variables allowed.
    # Empty = <OneDrive for work>\PowerBI-Data\RoomStats.
    PowerBIDir = ''
}
