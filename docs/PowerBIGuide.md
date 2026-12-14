# RoomStats — Power BI Guide

Version 1.5.2

This guide is for the person who publishes and maintains the RoomStats Power BI report: how the
report gets its data, how to prepare and publish it, how its data model works and how to change
it. Everyday updates of the data are described in the User Guide, section 9.

All examples use the fictional organization Contoso.

## 1. What the report shows

| Page | Contents |
|---|---|
| **Overview** | Meetings, busy and available working hours, utilization; utilization per room and per month |
| **Patterns** | Meetings per room and weekday, per start hour, per room and start hour (heat maps) |
| **Organizers** | Each organizer with meetings, busy hours and rooms used |
| **Details** | Every meeting: room, start, end, duration, working hours, organizer, attendees, recurring, all-day |

Slicers for month and room are on every page. The footnote at the bottom of every page shows the
text from the profile (`PowerBI.Footnote`) followed by **Data as of** — the date when RoomStats last
read the calendars (section 6).

The report never loads meeting subjects. It does show organizer names: give access to the report
through a Power BI workspace or app, not by sharing the data folder.

## 2. Where the data comes from

The report reads a folder on a SharePoint site, filled by `tools\Copy-PowerBI-Data.ps1`:

```
<report folder>\
    config\RoomStats.settings.psd1     working day (WorkStart, WorkEnd) and holidays
    out\run_*\progress.json            which rooms and months a run has read
    out\run_*\data\*.csv               meetings, one file per room and month
    out\final\v1\*.csv + *.json        final months: read after they ended, never read again
    out\unavailable.csv                periods when rooms could not be used
```

Because the data is in SharePoint (cloud), the Power BI service refreshes the report on a schedule
without a gateway.

Rules the queries follow:

- archived run folders (`..._old_...`) and runs of RoomStats versions before 1.3.0 are ignored;
- a final month from `out\final\v1` wins over the same month in a run folder; among run folders,
  the newest file wins;
- a meeting belongs to the month and day it starts;
- working hours of a meeting and available hours are calculated as in the Excel workbook: Monday
  to Friday, inside the working day, without the holidays of the settings file; an all-day event
  counts as a full working day;
- days when a room was unavailable count neither as available hours nor as use.

## 3. Preparing and publishing the report

### The PowerBI section of the profile

```powershell
PowerBI = @{
    SiteUrl     = 'https://contoso.sharepoint.com/sites/Facilities'
    DataPath    = 'Shared Documents/PowerBI-Data/RoomStats'
    ReportTitle = 'Contoso HQ - Meeting Room Utilization'
    Footnote    = 'Contoso Headquarters | Meeting room utilization | Source: Exchange Online room calendars (RoomStats) | '
    ThemeFile   = ''
}
```

| Key | Meaning |
|---|---|
| `SiteUrl` | Address of the SharePoint site that holds the report folder, without a trailing `/` |
| `DataPath` | Path of the report folder inside the site, separated by `/`, starting with the library as it appears in the site's URL (often `Shared Documents`) |
| `ReportTitle` | Name of the report and of the semantic model in Power BI. Publishing again with the same title replaces the published report |
| `Footnote` | Text at the start of the footnote on every page; "Data as of …" follows it |
| `ThemeFile` | Optional Power BI theme (JSON), path relative to the profile. Empty = the neutral theme of the template |

How to find `SiteUrl` and `DataPath`: open the report folder in the browser. In an address like
`https://contoso.sharepoint.com/sites/Facilities/Shared%20Documents/PowerBI-Data/RoomStats`,
everything up to the site name is `SiteUrl`; the rest, with `%20` written as a space, is `DataPath`.

The profile is a PowerShell data file. If the footnote contains characters outside ASCII (such as
`·`), save the profile as UTF-8 with BOM so that Windows PowerShell 5.1 reads it correctly.

### Preparing the report

```powershell
.\Initialize-Profile.ps1 <path>\contoso-hq.profile.psd1
```

The report is prepared in `powerbi-local\<ReportTitle>\` (not part of git). An earlier copy is
moved to `powerbi-local\_backup\<ReportTitle>-<date-time>` first. Power BI Desktop must be closed.

### First refresh in Power BI Desktop

1. Open `powerbi-local\<ReportTitle>\<ReportTitle>.pbip` in Power BI Desktop.
2. **Home → Refresh.** The first time, Power BI asks how to sign in to the SharePoint site: choose
   **Organizational account → Sign in** and the level of the site.
3. Check that the pages show data and that the footnote ends with "Data as of <date>".

If queries show empty tables although the files are on the site, open **Transform data** and use
**Home → Refresh** there: the preview of Power Query is not refreshed by itself.

### Publishing

1. Before publishing, clear the slicers you used while checking: the report is published with the
   filter state it has when saved.
2. **Home → Publish**, choose the workspace. If a report with the same title exists, confirm
   **Replace**.
3. If the report is part of a Power BI app, update the app (**Update app** in the workspace) so
   that readers see the new version.

## 4. Setting up the Power BI service (once, after the first publication)

1. Workspace → semantic model of the report → **…** → **Settings**.
2. **Data source credentials → Edit credentials**: authentication **OAuth2**, privacy level
   **Organizational** → **Sign in** with your work account. Refreshes run with these credentials.
3. **Refresh → Configure a refresh schedule**: on, for example daily at 07:00 in your time zone;
   send failure notifications to the semantic model owner.
4. No gateway is needed: the data source is in the cloud.

Who refreshes: the stored sign-in belongs to whoever entered it, usually the owner of the semantic
model. If that person leaves or loses access to the site, another workspace member with sufficient
rights can **Take over** the semantic model in its **Settings** and enter their own credentials.

Readers who reopen the report may see their own last filter state (persistent filters). They can
return to the published state with **Reset to default** in the report's toolbar; as the report
owner you can turn persistent filters off in the report settings.

## 5. The data model

### Parameters

| Parameter | Value |
|---|---|
| `SiteUrl` | From `PowerBI.SiteUrl` of the profile |
| `DataPath` | From `PowerBI.DataPath` of the profile |

Do not change the parameters in Power BI Desktop: change the profile and prepare the report again
(section 7).

### Queries

Queries marked "not loaded" only help other queries.

| Query | Loaded | What it does |
|---|---|---|
| `DataRoot` | no | Opens the report folder with `SharePoint.Contents(SiteUrl)` and follows `DataPath` folder by folder (faster than listing every file of the site) |
| `Runs` | no | Run folders `out\run_*` with their `progress.json`; skips `_old_` folders and runs of versions before 1.3.0 |
| `Final` | no | Final months: pairs `<room>_<yyyy-MM>.json` + `.csv` in `out\final\v1`, with the time each month was read. Months without both files and OneDrive conflict copies are ignored |
| `Settings_Lines` | no | Lines of `config\RoomStats.settings.psd1` |
| `WorkStart`, `WorkEnd` | no | Working day from the settings (defaults 9 and 18) |
| `Holidays` | no | Lines `'yyyy-MM-dd' = 'name'` of the settings |
| `RoomUnits` | no | Which rooms were read for which months: final months first, then months marked done in the runs |
| `Unavailable` | no | Periods from `out\unavailable.csv` (empty table if the file is missing) |
| `IsUnavailable` | no | Function: was the room unavailable on that day? |
| `Rooms` | yes | One row per room |
| `Calendar` | yes | Every day from the first to the last month read, with year, month, weekday, holiday and working-day flags |
| `RoomDays` | yes | One row per working day of every room and month read, except unavailable days, with the available hours of that day |
| `Meetings` | yes | Meetings of all months: final month first, otherwise the newest run file; without subjects; with date, start hour, duration and working hours; meetings on unavailable days removed |
| `DataAsOf` | yes | One row: the latest time the script read a month (final months' `ReadAt`, runs' `CompletedAt`) |
| `_Measures` | yes | Empty table that holds the measures |

### Relationships

All many-to-one, single filter direction:

| From (many) | To (one) |
|---|---|
| `Meetings[Date]` | `Calendar[Date]` |
| `RoomDays[Date]` | `Calendar[Date]` |
| `Meetings[RoomAddress]` | `Rooms[RoomAddress]` |
| `RoomDays[RoomAddress]` | `Rooms[RoomAddress]` |

`Calendar` is marked as the date table; `Weekday` is sorted by `WeekdayNo` and `MonthName` by
`Month`. `DataAsOf` has no relationships.

### Measures

| Measure | Definition | Format |
|---|---|---|
| Meetings | `COUNTROWS ( Meetings )` | 0 |
| Recurring Meetings | Meetings where `Recurring` is true | 0 |
| All-day Events | Meetings where `AllDay` is true | 0 |
| Busy Hours | `SUM ( Meetings[DurationH] )` | 0.0 |
| Busy Work Hours | `SUM ( Meetings[WorkHoursH] )` | 0.0 |
| Available Work Hours | `SUM ( RoomDays[AvailableH] )` | 0.0 |
| Utilization | `DIVIDE ( [Busy Work Hours], [Available Work Hours] )` | 0.0% |
| Avg Duration (h) | `DIVIDE ( [Busy Hours], [Meetings] )` | 0.0 |
| Meetings per Room-Day | `DIVIDE ( [Meetings], COUNTROWS ( RoomDays ) )` | 0.0 |
| Avg Attendees | Average of `Attendees`, all-day events excluded | 0.0 |
| Max Attendees | `MAX ( Meetings[Attendees] )` | 0 |
| Unique Organizers | `DISTINCTCOUNT ( Meetings[Organizer] )` | 0 |
| Rooms Used | `DISTINCTCOUNT ( Meetings[RoomAddress] )` | 0 |
| Data As Of | `"Data as of " & FORMAT ( MAX ( DataAsOf[DataAsOf] ), "d mmm yyyy" )` | text |

Utilization in the report and in the Excel workbook agree when both cover the same rooms, months,
working day and holidays.

## 6. Data as of and last refresh

The footnote's **Data as of** is the latest time RoomStats read a month of any room, taken from
the data files: the time on the computer that ran the script. It changes only when the script ran
and the data was copied. The **last refresh** of the report (Power BI service → semantic model →
**Refresh history**) is when Power BI read the files; it follows the refresh schedule. See the User
Guide, section 9, for how to tell what went wrong when the two disagree.

## 7. Changing the report

The report lives in the repository as a template (`powerbi\template`) with placeholders instead of
your organization's values. To change pages, visuals, measures or queries:

1. Prepare a fresh copy: `.\Initialize-Profile.ps1 <profile>` (Power BI Desktop closed).
2. Open the copy in Power BI Desktop, make the changes, save, and **close Power BI Desktop**.
3. Publish from Desktop if the change should go live now (section 3).
4. Bring the changes back into the template:
   ```powershell
   .\tools\Save-PowerBITemplate.ps1 <profile>
   ```
5. Review with `git status` and `git diff --stat`, then commit.

`Save-PowerBITemplate.ps1`:

- replaces the profile's values (site, data folder, report title, footnote) by placeholders;
- keeps the neutral theme of the template and leaves out caches (`.pbi\cache.abf`,
  `.pbi\localSettings.json`) and draft DAX queries;
- writes CRLF line endings, like the template;
- checks the result for the words in `Publish.ForbiddenWords` of the profile, the site, the data
  folder and the report title;
- changes nothing if Power BI Desktop is running, if forbidden words are found, if a parameter or
  the report title was changed in Desktop, if a different theme was imported, or if the template
  changed after the copy was prepared (`-Force` skips only the last check).

Keep in the profile, not in the report: the site and data folder (parameters), the report title,
the footnote text and the theme. Text of your organization typed elsewhere in the report (a title,
a text box, a measure) is caught by the forbidden-word check: change it in Desktop and save again.

To use your organization's theme, put the theme file next to the profile and set
`PowerBI.ThemeFile`. Do not use **Import theme** in Power BI Desktop: the template expects its own
theme file.

## 8. Notes and limitations

- Months are always read and stored whole, so available hours are counted per whole month, even
  if a RoomStats run covered only part of it.
- A multi-day event belongs to the day it starts; its working hours are counted over all its days.
- A final month is never read again. To read it again (for example after calendar entries were
  changed afterwards), delete its pair `<room>_<yyyy-MM>.csv` and `.json` in `out\final\v1` both in
  the working folder and in the report folder, and run the script again.
- Room capacity is not loaded.
- Unavailable periods come from `Unavailable` in the settings, through `out\unavailable.csv`. The
  script writes this file on every run (also `-ListRooms` and `-ReportOnly`); copy it with
  `Copy-PowerBI-Data.ps1` and refresh the report.
- The copy script never deletes anything in the report folder. Delete old `out\run_…` folders there
  by hand; never delete `out\final`.
