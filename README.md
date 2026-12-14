# RoomStats

Meeting room utilization reports for Microsoft 365. RoomStats reads the calendars of meeting rooms
through classic Outlook and builds an Excel workbook that shows how much each room is really used:
number of meetings, busy working hours, utilization in percent, busiest weekday and hour, top
organizers. All statistics in the workbook are Excel formulas, so changing working hours or
holidays recalculates everything. The same data can feed a Power BI report.

- **No admin rights, no Microsoft Graph, no app registration.** Rooms are listed with
  `Get-Recipient` (Exchange Online PowerShell); meetings are read through your own Outlook session
  with Reviewer permission on the room calendars.
- **Resumable.** Work is saved per room and month; an interrupted run continues where it stopped.
  Months that can no longer change are stored once and never read again.
- **Accurate.** Recurring meetings are counted per occurrence, cancelled meetings are excluded,
  rooms and equipment are not counted as attendees, unavailable periods (maintenance, closures)
  are taken into account.
- **Everything stays on your computer.**

## Documentation

- [User Guide](docs/UserGuide.md) ([PDF](docs/UserGuide.pdf)): setup, profiles, rooms and period,
  interrupted runs, the workbook, Power BI updates, parameters, troubleshooting.
- [Power BI Guide](docs/PowerBIGuide.md) ([PDF](docs/PowerBIGuide.pdf)): preparing and publishing
  the report, the Power BI service, the data model, changing the report.

## Requirements

- Windows 10 or 11, PowerShell 7 (recommended) or Windows PowerShell 5.1
- Classic Outlook (not New Outlook) with your mail profile
- Reviewer permission on the room calendars
- Modules `ImportExcel` and `ExchangeOnlineManagement`:

  ```powershell
  Install-Module ImportExcel -Scope CurrentUser
  Install-Module ExchangeOnlineManagement -Scope CurrentUser
  ```

## Quick start

```powershell
git clone https://github.com/kalustov/RoomStats.git
cd RoomStats
Get-ChildItem -Recurse -Include *.ps1 | Unblock-File

# Settings for your organization: from a profile (see below) ...
.\Initialize-Profile.ps1 .\path\to\your.profile.psd1
# ... or copy RoomStats.settings.example.psd1 to RoomStats.settings.psd1 and set Pattern.

.\RoomStats.ps1 -ListRooms                         # which rooms will be used
.\RoomStats.ps1 -From 2026-01-01 -To 2026-03-31    # report for a quarter
```

The workbook is saved in the output folder (`out` next to the script unless `OutDir` says
otherwise). Full help: `Get-Help .\RoomStats.ps1 -Full`.

## Profiles

Everything specific to an organization (room address masks, excluded and unavailable rooms,
working day, holidays, folders, Power BI data source) lives in a **profile**, a PowerShell data
file outside this repository. `Initialize-Profile.ps1` turns a profile into the settings file the
script uses; see [`profiles/example.profile.psd1`](profiles/example.profile.psd1).

Share profiles inside your organization only: they contain names and addresses. Created
settings files and your own profiles are ignored by git (see `.gitignore`).

A second group of rooms uses its own settings file:

```powershell
.\Initialize-Profile.ps1 .\branch.profile.psd1 -SettingsFile .\RoomStats.branch.settings.psd1
.\RoomStats.ps1 -SettingsFile .\RoomStats.branch.settings.psd1 -ListRooms
```

## Power BI

`powerbi/template` holds a Power BI report (PBIP) on the collected data: overview, patterns,
organizers and details pages, utilization per room and day, a "Data as of" footnote. When the
profile has a `PowerBI` section, `Initialize-Profile.ps1` prepares a copy in
`powerbi-local\<ReportTitle>\` with your SharePoint site, data folder, report title, footnote and
theme. Open the `.pbip` file in Power BI Desktop, refresh and publish.

The report reads the data from a SharePoint folder. `tools\Copy-PowerBI-Data.ps1` copies the
collected data there (`PowerBIDir` in the settings, for example a SharePoint folder added to
OneDrive with "Add shortcut to My files"). A regular update:

```powershell
.\RoomStats.ps1 -All -From 2026-07-01 -To 2026-12-31 -Update; if ($LASTEXITCODE -eq 0) { .\tools\Copy-PowerBI-Data.ps1 }
```

The data is copied only when every room and month was read.

Changed the report in Power BI Desktop (pages, visuals, measures)? Save it, close Desktop and
bring the changes back into the template, without your organization's values. The script stops
without changing anything if Desktop is still running or if the template changed since your copy
was prepared (after `git pull`, run `Initialize-Profile.ps1` again before editing the report):

```powershell
.\tools\Save-PowerBITemplate.ps1 ..\profiles\my.profile.psd1
```

## Before publishing a fork

`tools\Test-PublicTree.ps1` checks that no file git would publish contains words listed in
`Publish.ForbiddenWords` of your profile:

```powershell
.\tools\Test-PublicTree.ps1 -ProfileFile ..\profiles\my.profile.psd1
```

## Privacy

Meeting subjects and organizer names are personal data. Share workbooks and data folders only
with people who need them.

## License

[MIT](LICENSE)
