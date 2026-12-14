# Changelog

## Documentation — 2026-12-14

- New `docs/UserGuide.md` and `docs/PowerBIGuide.md` (English, with PDF versions), written for
  1.5.2: profiles, `Initialize-Profile.ps1`, the Power BI template and
  `Save-PowerBITemplate.ps1`; all examples use the fictional organization Contoso.

## 1.5.2 — 2026-12-14

- `tools\Save-PowerBITemplate.ps1` is safe to run at any time; it changes nothing when:
  - Power BI Desktop is running;
  - the template changed after the prepared copy was made (for example after `git pull` or a
    new release), so the copy would undo the newer template. `-Force` skips this check.
- `Initialize-Profile.ps1` records in the prepared copy (`.roomstats-template.json`) which
  template it was made from; copies made by earlier versions must be prepared again. It refuses to
  replace a prepared copy while Power BI Desktop is running.
- Draft DAX queries (DAXQueries) are no longer part of the template: `Save-PowerBITemplate.ps1`
  leaves them out, and `Initialize-Profile.ps1` keeps those of the previous copy.
- `Save-PowerBITemplate.ps1` writes line endings as CRLF, like the template (Power BI Desktop
  sometimes writes LF, which showed files as changed in `git status`).
- `Save-PowerBITemplate.ps1` keeps the old template until the new one is in place and restores it
  if copying fails.

## 1.5.1 — 2026-12-14

- Power BI report template in `powerbi/template` (PBIP): pages Overview, Patterns, Organizers and
  Details, utilization per room and day, unavailable periods, "Data as of" footnote, neutral theme.
- `Initialize-Profile.ps1`: the `PowerBI` section of a profile (`SiteUrl`, `DataPath`,
  `ReportTitle`, `Footnote`, `ThemeFile`) prepares a copy of the report in
  `powerbi-local\<ReportTitle>\`; an earlier copy is moved to `powerbi-local\_backup`.
- New `tools\Save-PowerBITemplate.ps1`: brings changes made in Power BI Desktop back into the
  template, replacing the profile's values by placeholders and checking the result with
  `Test-PublicTree.ps1` before the template is changed.
- Fixed: `Initialize-Profile.ps1` stopped on an empty hashtable in a profile (for example
  `Holidays = @{}`).

## 1.5.0 — 2026-12-14

First public release.

- Room list from Exchange Online (`Get-Recipient`), matched on primary and secondary SMTP
  addresses with one or more masks; exclusions, room types and minimum capacity; cached room list.
- Meetings read through classic Outlook COM: recurring meetings per occurrence, cancelled meetings
  excluded, resources not counted as attendees.
- Work saved per room and calendar month; Resume, Update and Add/change rooms for earlier runs;
  retries with fresh COM objects after connection errors. Months read some days after they ended
  are stored once as final and never read again.
- Excel workbook with the sheets Summary, ByWeekday, ByHour, ByOrganizer, Meetings and Params;
  statistics are formulas, so working hours, holidays and unavailable periods can be edited in the
  workbook.
- Settings file with room masks, exclusions, unavailable periods, working day and holidays;
  environment variables in folders.
- Profiles: `Initialize-Profile.ps1` creates the settings file from an organization profile.
- `tools\Copy-PowerBI-Data.ps1` copies the data for a Power BI report;
  `tools\Test-PublicTree.ps1` checks a copy of the repository for words that must stay private.
