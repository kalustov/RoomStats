# RoomStats — User Guide

Version 1.5.2

## 1. What RoomStats does

RoomStats shows how much your meeting rooms are actually used. You choose the rooms and a period,
and the script reads their calendars through your classic Outlook. It then builds one Excel
workbook with every meeting and ready-made statistics: how many meetings each room had, how many
working hours it was busy, its utilization in percent, the busiest weekday and hour, and who books
the room most often. All statistics are Excel formulas, so if you change the working hours or the
holidays in the workbook, every figure is recalculated. The same data can feed a Power BI report
(section 9).

Example of the **Summary** sheet (shortened):

| Room | Meetings | BusyWorkHours | AvailableWorkH | Utilization | BusiestWeekday | BusiestHour |
|---|---|---|---|---|---|---|
| HQ Room 0S 04 | 112 | 141.5 | 1,134.0 | 12.5% | Tuesday | 10:00 |
| HQ Room 6S 26 | 201 | 298.0 | 1,134.0 | 26.3% | Monday | 14:00 |
| **TOTAL** | 313 | 439.5 | 2,268.0 | 19.4% | Monday | 10:00 |

The script needs no administrator rights and does not use Microsoft Graph or any cloud service of
its own. Everything it collects stays on your computer, unless you copy it for a Power BI report.

All examples in this guide use the fictional organization Contoso, with rooms named
`HQ-Room_...@contoso.com`. Use your own room addresses instead.

## 2. Requirements

| Requirement | How to check |
|---|---|
| Windows 10 or 11 | — |
| PowerShell 7 (recommended) or Windows PowerShell 5.1 | In PowerShell, type `$PSVersionTable.PSVersion` |
| **Classic Outlook** with your mail profile, signed in. New Outlook cannot be used: it does not allow other programs to read calendars | In Outlook, the **New Outlook** switch in the top right corner must be **off**, and the **File** menu must be present |
| **Reviewer** permission (or higher) on the calendars of the rooms | In Outlook: **File → Open & Export → Other User's Folder**, enter the room address, choose **Calendar**. If the calendar opens with meetings, you have access |
| Module **ImportExcel** (creates the workbook; Excel itself is not needed for that) | `Get-Module -ListAvailable ImportExcel` |
| Module **ExchangeOnlineManagement** (reads the list of rooms) | `Get-Module -ListAvailable ExchangeOnlineManagement` |

If one of the modules is missing, the script stops and shows the command that installs it.

## 3. One-time setup

1. **Install the modules** for your user only (no administrator rights needed):

   ```powershell
   Install-Module ImportExcel -Scope CurrentUser
   Install-Module ExchangeOnlineManagement -Scope CurrentUser
   ```

   If you are asked whether to trust the repository "PSGallery", answer **Y**.

2. **Get RoomStats.** With git:

   ```powershell
   cd C:\Users\<you>\projects
   git clone https://github.com/kalustov/RoomStats.git
   cd RoomStats
   ```

   Without git: on the GitHub page choose **Code → Download ZIP**, extract it to a folder of its
   own and open PowerShell in that folder.

3. **Unblock the scripts.** Windows marks files downloaded from the internet as untrusted, and
   PowerShell then refuses to run them ("is not digitally signed"):

   ```powershell
   Get-ChildItem -Recurse -Include *.ps1 | Unblock-File
   ```

   If your computer still refuses to run scripts, allow them for the current window only:

   ```powershell
   Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
   ```

   This setting ends when you close the window and does not change anything for other users.

4. **Create the settings file** (section 5). If someone in your organization gave you a profile:

   ```powershell
   .\Initialize-Profile.ps1 <path>\<your>.profile.psd1
   ```

   Otherwise copy `RoomStats.settings.example.psd1` to `RoomStats.settings.psd1`, open it in
   Notepad and set at least `Pattern` (your room addresses) and `Holidays`.

5. Start PowerShell **normally**, not "as Administrator". Outlook runs as a normal user, and an
   administrator window cannot talk to it.

## 4. Quick start

```powershell
# 1. Check which rooms the script will use (does not read any calendar)
.\RoomStats.ps1 -ListRooms

# 2. Report for one quarter; you choose the rooms in a window
.\RoomStats.ps1 -From 2026-01-01 -To 2026-03-31

# 3. Report for all rooms for a whole year, without the selection window
.\RoomStats.ps1 -All -From 2026-01-01 -To 2026-12-31
```

The workbook is saved in the output folder (`OutDir`; by default `out` next to the script), for
example `out\RoomStats_HQ-Room_20260101-20260331.xlsx`.

Reading takes time: usually a few seconds per room and month. Some rooms are much slower (see
section 11, "The script is very slow for one room"). Do not click inside the PowerShell window while
the script runs: in a classic console window, selecting text pauses the script.

## 5. Settings and profiles

### The settings file

`RoomStats.settings.psd1` next to the script holds the values you do not want to type every time.
It is a PowerShell data file: text goes in single quotes, and a quote inside text is written twice.

| Setting | Meaning |
|---|---|
| `Pattern` | Room address masks. **Required**: there is no built-in default |
| `Exclude` | Rooms to leave out (masks on address or display name) |
| `Unavailable` | Periods when a room could not be used (section 6) |
| `WorkStart`, `WorkEnd` | The working day, default 9 to 18 |
| `HourFrom`, `HourTo` | Hour columns on the ByHour sheet; `$null` = follow the working day |
| `Holidays` | Your organization's non-working days, one line per day: `'2026-12-25' = 'Christmas Day'` |
| `FinalAfterDays` | Days after the end of a month from which it is stored as final (default 3) |
| `CacheDays`, `MaxRetries` | Room list lifetime (days) and attempts after connection errors |
| `Upn` | Your sign-in name for Exchange Online; empty = detected automatically |
| `OutDir` | Output folder; empty = `out` next to the script. Windows environment variables are allowed, for example `'%OneDriveCommercial%\projects-data\RoomStats'` |
| `PowerBIDir` | Folder read by the Power BI report, used by `tools\Copy-PowerBI-Data.ps1` (section 9); empty = `<OneDrive for work>\PowerBI-Data\RoomStats` |

A value given on the command line always wins over the file. Weekends are always non-working.
Holidays of several years can stay in the file; only those inside the period are used. If a year
of the period has no holidays at all, the script warns you, and the Params sheet shows the warning
too. Enter the holidays of a new year before the first run for January.

### Profiles

A **profile** (`*.profile.psd1`) holds everything that belongs to one organization or group of
rooms: the settings above, and optionally the data source and look of the Power BI report. It
lives **outside** the RoomStats folder, for example in a OneDrive folder of your team, so that
colleagues can share it and an update of RoomStats never touches it.

`Initialize-Profile.ps1` turns a profile into the files RoomStats uses:

```powershell
.\Initialize-Profile.ps1 <path>\contoso-hq.profile.psd1
```

- It writes `RoomStats.settings.psd1`. If the file existed with different content, the old one is
  kept as `RoomStats.settings.psd1.bak-<date-time>`.
- If the profile has a `PowerBI` section, it also prepares the Power BI report (section 9).

See `profiles\example.profile.psd1` for all keys. A profile can hold names, addresses and holidays
of your organization: share it inside your organization only, never in a public repository.

When you work with a profile, **change the profile, not `RoomStats.settings.psd1`**: the settings
file is written again every time `Initialize-Profile.ps1` runs. After changing the profile, or after
updating RoomStats (`git pull`), run `Initialize-Profile.ps1` again.

Tip: keep the path of your profile in a variable in your PowerShell profile (`notepad $PROFILE`),
for example `$roomstats_profile = "$env:OneDriveCommercial\projects-data\profiles\contoso-hq.profile.psd1"`,
and use `.\Initialize-Profile.ps1 $roomstats_profile`.

### A second group of rooms

Another office or another group of rooms gets its own profile and its own settings file, with its
own `OutDir` and `PowerBIDir`:

```powershell
.\Initialize-Profile.ps1 <path>\contoso-branch.profile.psd1 -SettingsFile .\RoomStats.branch.settings.psd1
.\RoomStats.ps1 -SettingsFile .\RoomStats.branch.settings.psd1 -ListRooms
.\tools\Copy-PowerBI-Data.ps1 -SettingsFile .\RoomStats.branch.settings.psd1
```

## 6. Selecting rooms and the period

### Which rooms

Rooms are found by their e-mail address, primary or secondary. A mask without `@` is compared with
the part of the address before `@`; a mask with `@` with the full address. The mask `HQ-Room_*`
finds every room whose address begins with `HQ-Room_`, for example
`HQ-Room_0S_04@contoso.com`. Several masks can be given:

```powershell
.\RoomStats.ps1 -Pattern 'HQ-Room_*','BR-*' -ListRooms
```

To leave out rooms you never want in the report, add masks to **Exclude** in the settings (or the
profile). To leave out rooms for one run only, use `-Exclude`:

```powershell
.\RoomStats.ps1 -All -From 2026-01-01 -To 2026-06-30 -Exclude 'HQ-Room_MB*'
```

`-ListRooms` shows every matching room and, for excluded ones, the reason.

The list of rooms is kept in `rooms_cache.csv` next to the script for 30 days. While the list is
fresh, the script does not connect to Exchange Online at all. If a room was added or renamed, use
`-RefreshRooms`. When the script does connect, it signs in with your account automatically. It
reuses an existing session, so you are normally not asked to sign in again.

Without `-All`, a window lists the rooms. Select several with **Ctrl+click** or **Shift+click**,
then click **OK**. If the window is not available, a numbered list appears in the console
instead; type for example `1,3,5-8` or `all`.

### Rooms that could not be used

If a room was closed for maintenance, opened in the middle of the period or closed for good, add a
period to **Unavailable**. The working days of that period are not counted as available hours of
the room, and meetings on those days (for example a booking that blocks the room for the works) are
not counted as use:

```powershell
Unavailable = @(
    @{ Room = 'HQ-Room_0S_04'; From = '2027-03-01'; To = '2027-03-14'; Reason = 'Maintenance' }
    @{ Room = 'HQ-Room_1S_10'; To = '2026-09-30'; Reason = 'Opened on 1 Oct 2026' }
    @{ Room = 'HQ-Room_2S_26'; From = '2027-06-01'; Reason = 'Closed' }
    @{ Room = 'HQ-Room_1S_*'; From = '2027-04-12'; To = '2027-04-16'; Reason = 'Floor 1 painting' }
)
```

- `Room` is a mask with the same rules as `Exclude`: `HQ-Room_1S_*` means all rooms of floor 1.
- `From` and `To` are the first and last day, both included. Without `From` the room is unavailable
  until `To` (not yet opened); without `To` from `From` on (closed).
- Periods of the same room must not overlap.
- A room that should never appear in the report belongs in `Exclude`, not here: an excluded room is
  not read at all, while an unavailable room stays in the report with fewer available hours.

`-ListRooms` shows the exclusion and the unavailability periods of every room and warns about masks
that match no room. A change takes effect without reading the calendars again: rebuild the workbook
with `-ReportOnly`.

### Which period

`-From` is the first day and `-To` the last day of the period; both days are included. Dates are
always written as `yyyy-MM-dd`. If you leave them out, the script asks for them and offers the
previous month.

## 7. Interrupted runs

The connection to Outlook or Exchange can drop during a long run, and you can also stop the script
with **Ctrl+C**. No completed work is lost.

The work is divided into units of **one room × one calendar month**. Each finished month is saved
immediately in the run folder:

```
out\run_HQ-Room_1a2b_20260101-20261231\
    progress.json      what has been done (rooms, months, number of meetings)
    data\              one file per room and month with the meetings
    run.log            log with times, warnings and errors
```

### Final months

A month that is read at least 3 days after it ended (setting `FinalAfterDays`) is stored once in
`out\final\v1` and is never read again: not in this run, not in later runs and not for other
periods. A report for a longer period therefore reads only the months that are new or may still
change:

```
out\final\v1\
    HQ-Room_0S_04_2026-07.csv    the meetings of that room and month
    HQ-Room_0S_04_2026-07.json   when and on which computer the month was read
```

Months that had not ended yet (or ended less than 3 days before) when they were read are stored in
the run folder; **Update** (see below) reads them again. A month is always read and stored whole,
even if the period starts or ends inside it.

If the connection drops, the script waits and tries again (first after 5, then after 15 seconds),
with a fresh connection to Outlook each time. A pass that saved at least one month does not count
as a failed attempt. If a room still fails, its remaining months are marked **pending** and the
script continues with the other rooms. A room you have no permission for is marked **failed** and
skipped.

At the end, the script shows how many units are completed, failed and pending. If something is
missing, it prints the exact command to continue. When you start the script again with the same
room masks and period, it asks:

```
[R]esume  /  [U]pdate  /  [A]dd or change rooms (keep completed units)  /  [C]ancel
```

- **Resume** reads only what is missing (and months that can now be stored as final).
- **Update** reads again every month that is not final: the current month, months not yet final,
  failed and pending ones. Use it to refresh the data, for example once a week.
- **Add or change rooms** lets you choose the rooms again; months already read are kept.

Final months are read by none of these. To read a final month again (for example after its meetings
were changed afterwards), delete its two files in `out\final\v1` and run the script again.

`-Resume` and `-Update` give the same answers without the question, for example in a scheduled
task. `-Restart` (rarely needed) archives the run folder as `..._old_<date-time>` and starts a new
one, for example if the run folder is damaged; final months are kept.

A workbook built from an incomplete run says so in red on the Summary and Params sheets. To build
the workbook again from the saved data, without reading Outlook, use:

```powershell
.\RoomStats.ps1 -ReportOnly
```

The exit code tells scripts how the run ended: 0 = everything was read, 2 = some units failed or
are pending, 1 = error.

## 8. Understanding the workbook

The workbook opens on **Summary**. Its sheets:

| Sheet | Contents |
|---|---|
| **Summary** | One row per room and a TOTAL row |
| **ByWeekday** | Number of meetings per room and weekday |
| **ByHour** | Number of meetings per room by start hour; columns for the working day plus "Before" and "After". All-day events are not counted here |
| **ByOrganizer** | Each organizer with number of meetings, busy hours and number of rooms used |
| **Meetings** | Every meeting as a table with filters; the source of all statistics |
| **Params** | Period, working day, working days, holidays, unavailable rooms and information about the run |

### Summary columns

| Column | Meaning |
|---|---|
| Room, RoomAddress, Capacity | The room; capacity as entered in Exchange (may be empty) |
| Meetings | Number of meetings. A recurring meeting counts once per occurrence |
| RecurringMeetings | How many of them belong to a recurring series |
| AllDayEvents | How many are all-day events |
| BusyHours | Total length of all meetings, in hours, at any time of day |
| BusyWorkHours | The part of the meetings inside working hours on working days |
| AvailableWorkH | Working hours available per room: (working days − its unavailable working days) × hours per day |
| **Utilization** | BusyWorkHours ÷ AvailableWorkH (coloured from low to high) |
| AvgDurationH | Average meeting length in hours |
| MeetingsPerDay | Meetings per working day |
| AvgAttendees | Average number of invited people (all-day events not included) |
| MaxAttendees | Largest number of invited people |
| BusiestWeekday, BusiestHour | Weekday and start hour with the most meetings |
| OverlapMeetings | Meetings that overlap another meeting in the same room |
| UniqueOrganizers, TopOrganizer | Number of different organizers; the most frequent one with their count |

Attendees are the required and optional people in the invitation; rooms and equipment are not
counted.

### How utilization is calculated

For each meeting, the script takes only the part that falls inside working hours on a working day
(Monday to Friday, not a holiday). For example, a meeting from 17:00 to 19:00 counts 1 hour if the
working day ends at 18:00. An all-day event counts as a full working day. A meeting counts on the
day it starts. Meetings that end after the period are cut at its end; meetings that started before
the period are not included.

Overlapping meetings are added up. If a room is double-booked, its busy hours are counted twice,
so utilization can be higher than the real occupancy. The OverlapMeetings column shows how often
this happens. Cancelled meetings are not counted; tentative and free bookings are. Meetings on days
when the room was unavailable are not counted either; on the Meetings sheet they are marked in the
Unavailable column.

### Editing work hours and holidays

On the **Params** sheet, the yellow cells can be changed: the start and end of the working day and
the list of holidays. All sheets recalculate immediately. This is useful for a quick "what if", for
example a working day from 8 to 17. The table of unavailable rooms (columns H–L) can be edited the
same way: one row per room and period, the room address in column H, empty From or To for an
open-ended period.

These changes stay only in this workbook. The next time the workbook is built, the values come
again from the settings. For a permanent change, edit the profile (or `RoomStats.settings.psd1` if
you do not use a profile) and rebuild with `-ReportOnly`; there is no need to read the calendars
again.

## 9. The Power BI report

RoomStats includes a Power BI report (`powerbi\template`) that reads the collected data from a
SharePoint folder and is refreshed by the Power BI service on a schedule. This section covers the
everyday tasks; the **Power BI Guide** (`docs\PowerBIGuide.md`) explains how the report works and
how to publish it.

### How the data reaches the report

```
RoomStats.ps1           reads the calendars  -> working folder (OutDir)
Copy-PowerBI-Data.ps1   copies the data      -> report folder on the SharePoint site (PowerBIDir)
OneDrive                uploads the files    -> SharePoint site
Power BI service        reads the site       -> on schedule
```

The report shows only what is in the report folder on the site. Until new data has been copied there
and uploaded by OneDrive, the report does not change. The copy script also copies the settings file
(`config\RoomStats.settings.psd1`): the report takes the working day and holidays from it.

### One-time setup

1. **Permissions:** Edit (or higher) on the report folder on the SharePoint site. To start a refresh
   by hand (**Refresh now**) you also need the Contributor role (or higher) in the Power BI
   workspace; the scheduled refresh needs nothing from you.
2. **Folder on your computer:** on the SharePoint site, select the report folder → **…** → **Add
   shortcut to My files**. The folder then appears in File Explorer inside your OneDrive.
3. **Settings:** in the profile (or the settings file), set the working folder and the report
   folder, for example:
   ```powershell
   OutDir     = '%OneDriveCommercial%\projects-data\RoomStats'
   PowerBIDir = '%OneDriveCommercial%\PowerBI-Data\RoomStats'
   ```
   Keep the two folders apart, and keep your profiles outside both.
4. **Ask the report owner** for the link to the report and the time of the scheduled refresh.

### Regular update

For example once a week (adjust the period):

```powershell
.\RoomStats.ps1 -All -From 2026-07-01 -To 2026-12-31 -Update; if ($LASTEXITCODE -eq 0) { .\tools\Copy-PowerBI-Data.ps1 }
```

- `-Update` reads again every month that is not final (section 7). For a new period, run without it.
- The data is copied only if every room and month was read (exit code 0). Otherwise fix the problem
  (section 11) and run the command again.
- Wait until OneDrive has uploaded the files: in File Explorer the report folder shows green ticks,
  not blue arrows.
- The report is refreshed at the next scheduled time. To refresh it at once: Power BI service →
  workspace → the report's semantic model → **Refresh now**.

### Is the report up to date?

Two different times:

| What | Where | Meaning |
|---|---|---|
| **Data as of** | Footnote at the bottom of every report page | When the script last read the calendars |
| **Last refresh** | Power BI service: workspace → semantic model → **…** → **Refresh history** (the report header also shows when the data was updated) | When Power BI last read the files from the site |

Last refresh recent but Data as of old: the script was not run or the data was not copied. Data as of
recent but the report unchanged: Power BI has not refreshed yet, or the refresh failed (see Refresh
history).

### Changes that affect the report

- **Holidays, working hours, unavailable rooms:** change the profile, then run
  ```powershell
  .\Initialize-Profile.ps1 <profile>; .\RoomStats.ps1 -ListRooms; .\tools\Copy-PowerBI-Data.ps1
  ```
  `-ListRooms` rewrites the list of unavailable rooms; the calendars need not be read again.
- **Old runs:** the copy script never deletes anything on the site. Delete old run folders
  (`out\run_…`) there by hand when they are no longer needed. Never delete `out\final`.

### Preparing and changing the report

If the profile has a `PowerBI` section (SharePoint site, data folder, report title, footnote,
theme), `Initialize-Profile.ps1` prepares the report in `powerbi-local\<report title>\`. Open the
`.pbip` file there in Power BI Desktop, refresh and publish. An earlier copy is moved to
`powerbi-local\_backup` first; your draft DAX queries are carried over.

If you change the report itself in Power BI Desktop (pages, visuals, measures, queries), bring the
changes back into the template so they are not lost the next time the report is prepared:

1. Save the report in Power BI Desktop and **close Power BI Desktop**.
2. Run:
   ```powershell
   .\tools\Save-PowerBITemplate.ps1 <profile>
   ```
3. Check the changes with `git status` and `git diff --stat`, then commit them.

`Save-PowerBITemplate.ps1` replaces your organization's values by placeholders again, keeps the
neutral theme of the template, leaves out caches and draft DAX queries, and checks the result for
the words in `Publish.ForbiddenWords` of the profile. It changes nothing if Power BI Desktop is
running, if forbidden words are found, or if the template changed after your copy was prepared (for
example after `git pull`): in that case run `Initialize-Profile.ps1` to get a fresh copy and make
your changes there again.

Change the theme only in the profile (`ThemeFile`), not with **Import theme** in Power BI Desktop.

### If the report is not updated

| Symptom | Cause | Fix |
|---|---|---|
| Refresh history shows an error about credentials | The stored sign-in for the SharePoint site has expired. It belongs to whoever entered it, usually the owner of the semantic model | Ask the owner to enter it again (**Settings → Data source credentials → Edit credentials**, OAuth2, Organizational), or **Take over** the semantic model (in its **Settings**, if your workspace role allows it) and enter your own; refreshes then run under your account |
| The report did not change after copying | OneDrive has not finished uploading, the data was copied to another folder, or the scheduled refresh has not run yet | Check the ticks in File Explorer, check `PowerBIDir`, use **Refresh now** |
| Meetings counted twice; files like `…-<computer name>.csv` on the site | Conflict copies made by OneDrive | Delete these copies on the site |
| A room or a month is missing in the report | Its files are not on the site, or the room is in `Exclude` or `Unavailable` | Run the update and the copy again; check the rooms with `-ListRooms` |

The report folder contains organizer names: do not share it. Readers of the report do not need
access to the folder.

## 10. Parameters and tools

### RoomStats.ps1

| Parameter | Description | Default |
|---|---|---|
| `-Pattern` | Room address masks, several allowed | settings (`Pattern`, required) |
| `-Exclude` | Extra masks of rooms to leave out, added to the settings | — |
| `-SettingsFile` | Another settings file | `RoomStats.settings.psd1` next to the script |
| `-RoomType` | `Room`, `Equipment`, `Workspace` | all three |
| `-MinCapacity` | Leave out rooms with a known capacity below this number | 0 (off) |
| `-ListRooms` | Show matching and excluded rooms, then stop | — |
| `-From`, `-To` | First and last day of the period (`yyyy-MM-dd`), both included | asked |
| `-All` | All matching rooms, no selection window | — |
| `-WorkStart`, `-WorkEnd` | Working day (hours) | settings (9, 18) |
| `-RefreshRooms` | Read the room list from Exchange Online again | — |
| `-CacheDays` | Days the room list is kept | settings (30) |
| `-Resume` | Continue an earlier run without asking | — |
| `-Update` | Read again every month of an earlier run that is not final, without asking | — |
| `-Restart` | Rarely needed: archive an earlier run folder and start a new one | — |
| `-MaxRetries` | Attempts per room after connection errors | settings (3) |
| `-ReportOnly` | Rebuild the workbook from saved data only | — |
| `-Csv` | Also save all meetings as a CSV file | — |
| `-OutlookProfile` | Outlook profile, if you have several and Outlook is not running | — |
| `-Upn` | Sign-in name for Exchange Online | detected automatically |
| `-OutDir` | Output folder | settings, or `out` next to the script |

Full help in PowerShell: `Get-Help .\RoomStats.ps1 -Full`.

### Other scripts

| Script | What it does | Main parameters |
|---|---|---|
| `Initialize-Profile.ps1` | Creates the settings file (and the Power BI report) from a profile | profile path; `-SettingsFile` |
| `tools\Copy-PowerBI-Data.ps1` | Copies the data and the settings to the Power BI report folder | `-SettingsFile`, `-Destination`, `-OutDir` |
| `tools\Save-PowerBITemplate.ps1` | Brings changes made in Power BI Desktop back into the template | profile path; `-Source`, `-Force` |
| `tools\Test-PublicTree.ps1` | Checks a copy of RoomStats for words that must stay private before it is published | `-ProfileFile`, `-Words`, `-Path` |

Each script has its own help: `Get-Help .\Initialize-Profile.ps1 -Full`, and so on.

## 11. Troubleshooting

| Symptom | Cause | Fix |
|---|---|---|
| "RoomStats.ps1 is not digitally signed" or "running scripts is disabled" | The files came from the internet, or scripts are blocked | `Get-ChildItem -Recurse -Include *.ps1 \| Unblock-File`; if needed also `Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass` |
| "No room mask: set Pattern in …" | The settings have no `Pattern` | Run `Initialize-Profile.ps1` with your profile, or set `Pattern` in `RoomStats.settings.psd1` |
| "Outlook could not be reached (0x80080005)" | PowerShell runs as Administrator, Outlook as a normal user | Close the window and start PowerShell normally |
| "Outlook COM is not available (0x80040154)" | New Outlook is in use, or classic Outlook is not installed | Switch the **New Outlook** toggle off and use classic Outlook |
| A room is "skipped (check Reviewer permission)" | You have no access to its calendar, or the address is not found | Ask the room owner or the helpdesk for Reviewer permission; check the room with `-ListRooms` |
| 0 meetings although the room has meetings | No real access to the calendar (only free/busy), or the wrong period | Open the room calendar in Outlook (section 2) and check that meetings are visible with their details; check `-From`/`-To` |
| Subject shows the organizer's name instead of the title | The room is set to replace the subject (`DeleteSubject`, `AddOrganizerToSubject`) | This is a room setting, not an error. Check with `Get-CalendarProcessing <room> \| fl DeleteSubject,AddOrganizerToSubject`; only an Exchange administrator can change it |
| Subject is "Private Appointment" | The organizer marked the meeting as private | Expected; the meeting is still counted |
| Past meetings are missing | Outlook in Cached mode keeps only recent items of shared calendars | In Outlook account settings, enable **Download shared folders** or the full mail period, or work in Online mode |
| Outlook shows "A program is trying to access…" | Outlook security check for programs | Choose **Allow** (for example for 10 minutes); if it appears often, ask the helpdesk about the antivirus status that Outlook checks |
| "The workbook … is open or locked" | The workbook is open in Excel | The script saves under a new name with the time added; close Excel and use `-ReportOnly` to build it under the normal name |
| "connection problem … Retrying" or units left "pending" | The connection to Outlook or Exchange dropped | Nothing is lost. Run the command shown at the end (with `-Resume`) |
| The script seems to stop, and the window title shows "Select" | Text was selected in a classic console window | Press **Esc** |
| The script is very slow for one room (minutes per month) | For some recurring series, Outlook needs about 50 seconds for each occurrence | Known limitation, the data is correct. Let it run; the work is saved month by month |
| "The run folder … was created by RoomStats 1.2.x" | The run folder was made by a version before 1.3.0, which stored months differently | Start the run over with `-Restart`, or delete the old run folders |
| No holidays warning | The settings have no holidays for a year of the period | Add the holidays to the profile (or settings file), run `Initialize-Profile.ps1` and rebuild with `-ReportOnly` |
| Changes in `RoomStats.settings.psd1` disappeared | `Initialize-Profile.ps1` wrote the file again from the profile | Make the changes in the profile; the overwritten file is kept as `.bak-<date-time>` |
| "Power BI Desktop is running" | `Initialize-Profile.ps1` or `Save-PowerBITemplate.ps1` would replace files Desktop may still write | Save your work, close Power BI Desktop and run the script again |
| "The template changed after this copy was made" | The template was updated (for example by `git pull`) after your report copy was prepared | Run `Initialize-Profile.ps1` for a fresh copy (yours is kept in `powerbi-local\_backup`) and make your changes there again; use `-Force` only if your copy should replace the template |
| `Save-PowerBITemplate.ps1` lists forbidden words | The report contains text of your organization outside the profile's values (for example in a title) | Remove or change that text in Power BI Desktop, save, close and run the script again |

When asking for help, send the `run.log` file from the run folder: it shows what happened, with
times and error messages.

## 12. Privacy

The workbook, the run folders, the final months and the Power BI report folder contain meeting
subjects and organizer names. These are personal data. Share them only with people who need them.
The Power BI report does not show subjects, but the data files in its folder contain them.

For a wider audience:

- **Subjects:** clear the contents of the Subject column on the Meetings sheet. No formula uses it.
- **Organizer names:** do not delete the Meetings sheet or its Organizer column, because the
  statistics are calculated from them. Instead, copy the Summary, ByWeekday and ByHour sheets into a
  new workbook with **Paste Special → Values**. Then delete the UniqueOrganizers and TopOrganizer
  columns in the copy.

Delete old run folders when they are no longer needed. Profiles contain your organization's room
addresses and holidays: keep them inside your organization.
