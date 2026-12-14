# RoomStats profile - EXAMPLE for the fictional organization Contoso.
# Copy this file, rename it (for example contoso-hq.profile.psd1), fill in your values and run:
#     .\Initialize-Profile.ps1 .\contoso-hq.profile.psd1
# A profile holds names, addresses and holidays of your organization: keep your own profiles
# outside public repositories and share them inside your organization only.
@{
    # Everything that goes into RoomStats.settings.psd1. Same keys and rules as the settings file.
    Settings = @{
        # Room address masks (wildcards * and ?). Required.
        Pattern        = @('HQ-Room_*')

        # Rooms to leave out (masks on address or display name).
        Exclude        = @('HQ-Room_MB*')

        # Periods when a room could not be used. Room = mask; From/To = first and last day,
        # both included; leave one out for an open-ended period.
        Unavailable    = @(
            @{ Room = 'HQ-Room_0S_04'; From = '2027-03-01'; To = '2027-03-14'; Reason = 'Maintenance' }
            @{ Room = 'HQ-Room_1S_10'; To = '2026-09-30'; Reason = 'Opened on 1 Oct 2026' }
        )

        # Working day (hours).
        WorkStart      = 9
        WorkEnd        = 18

        # Non-working days of the organization: 'yyyy-MM-dd' = 'description'.
        Holidays       = @{
            '2026-01-01' = 'New Year''s Day'
            '2026-12-25' = 'Christmas Day'
        }

        CacheDays      = 30
        MaxRetries     = 3
        FinalAfterDays = 3

        # Exchange Online account (empty = detected automatically).
        Upn            = ''

        # Working folder of the script and folder read by the Power BI report.
        OutDir         = '%OneDriveCommercial%\projects-data\RoomStats'
        PowerBIDir     = '%OneDriveCommercial%\PowerBI-Data\RoomStats'
    }

    # Only for the person who publishes the Power BI report: Initialize-Profile.ps1 prepares a
    # copy of the report in powerbi-local\<ReportTitle>. SiteUrl = SharePoint site of the data
    # folder; DataPath = path of the folder inside the site (library name first).
    PowerBI = @{
        SiteUrl     = 'https://contoso.sharepoint.com/sites/Facilities'
        DataPath    = 'Shared Documents/PowerBI-Data/RoomStats'
        ReportTitle = 'Contoso HQ - Meeting Room Utilization'
        # Text at the start of the footnote on every page; the "Data as of" date follows it.
        Footnote    = 'Contoso Headquarters | Meeting room utilization | Source: Exchange Online room calendars (RoomStats) | '
        # Optional Power BI theme (JSON), path relative to this profile. Empty = neutral theme.
        ThemeFile   = ''
    }

    # Only for tools\Test-PublicTree.ps1: words that must not appear in a public copy of the
    # repository (case is ignored). Your own profile would list your organization's names here.
    Publish = @{
        ForbiddenWords = @('contoso.sharepoint.com')
    }
}
