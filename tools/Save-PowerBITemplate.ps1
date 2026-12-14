<#
.SYNOPSIS
    Saves changes made to a prepared Power BI report back into the report template.

.DESCRIPTION
    Initialize-Profile.ps1 prepares powerbi-local\<ReportTitle>\ from powerbi\template by filling in
    the values of a profile (SharePoint site, data folder, report title, footnote, theme). After
    the report was changed in Power BI Desktop (pages, visuals, measures, queries), this script
    turns the changed copy back into the template:

      - the values of the profile are replaced by placeholders again;
      - the theme of the template is kept (the profile's theme is not copied into the template);
      - Power BI caches (.pbi\cache.abf, .pbi\localSettings.json) and draft DAX queries
        (DAXQueries) are left out; line endings are written as CRLF, like the template;
      - the result is checked with tools\Test-PublicTree.ps1 (Publish.ForbiddenWords of the profile)
        before powerbi\template is replaced. If anything is found, the template is not changed.

    The script refuses to run (nothing is changed) when:
      - Power BI Desktop is running: save your work and close it first;
      - the template changed after the prepared copy was made (for example after 'git pull' or
        a new release): changes in the copy would undo the newer template. Run
        Initialize-Profile.ps1 to get a fresh copy and make your changes there again, or use
        -Force if you are sure the copy should replace the template.

    The old template is kept until the new one is in place; if copying fails it is restored.

.PARAMETER Force
    Skip the check for a newer template. Power BI Desktop must
    still be closed, and the check for private words always runs.

.PARAMETER ProfileFile
    The profile used to prepare the report.

.PARAMETER Source
    Folder of the prepared report. Default: powerbi-local\<ReportTitle of the profile>.

.EXAMPLE
    .\tools\Save-PowerBITemplate.ps1 ..\profiles\myorg.profile.psd1
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true, Position = 0)]
    [string]$ProfileFile,
    [string]$Source,
    [switch]$Force
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repo = Split-Path $PSScriptRoot -Parent
$template = Join-Path (Join-Path $repo 'powerbi') 'template'
$profilePath = (Resolve-Path -LiteralPath $ProfileFile).Path
$data = Import-PowerShellDataFile -LiteralPath $profilePath
if (-not $data.Contains('PowerBI') -or $data['PowerBI'] -isnot [System.Collections.IDictionary]) { throw 'The profile has no PowerBI section.' }
$pb = $data['PowerBI']
foreach ($k in @('SiteUrl', 'DataPath', 'ReportTitle')) {
    if (-not $pb.Contains($k) -or -not ([string]$pb[$k]).Trim()) { throw ("PowerBI.{0} is missing in the profile." -f $k) }
}
$title = ([string]$pb['ReportTitle']).Trim()
$name = ($title -replace '[\\/:*?"<>|]', '-').Trim().TrimEnd('.')
$footnote = if ($pb.Contains('Footnote') -and $null -ne $pb['Footnote']) { [string]$pb['Footnote'] } else { '' }
$siteUrl = ([string]$pb['SiteUrl']).Trim()
$dataPath = ([string]$pb['DataPath']).Trim().Trim('/')

if (-not $Source) { $Source = Join-Path (Join-Path $repo 'powerbi-local') $name }
if (-not (Test-Path -LiteralPath (Join-Path $Source "$name.pbip"))) { throw ("Prepared report not found: {0}" -f (Join-Path $Source "$name.pbip")) }

function ConvertTo-JsonText {
    param([string]$Text)
    $j = ConvertTo-Json -InputObject $Text -Compress
    return $j.Substring(1, $j.Length - 2)
}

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

# ---- Checks before anything is changed ----
if (Get-Process -Name 'PBIDesktop' -ErrorAction SilentlyContinue) {
    throw 'Power BI Desktop is running. Save your work, close Power BI Desktop and run this script again.'
}
$stampFile = Join-Path $Source '.roomstats-template.json'
if (-not $Force) {
    if (-not (Test-Path -LiteralPath $stampFile)) {
        throw ("{0} was not made by Initialize-Profile.ps1 1.5.2 or later, so it is not known which template it came from. Run Initialize-Profile.ps1 (your copy is kept in powerbi-local\_backup), or use -Force." -f $Source)
    }
    $stamp = [System.IO.File]::ReadAllText($stampFile) | ConvertFrom-Json
    if ($stamp.TemplateHash -ne (Get-TemplateHash $template)) {
        throw ("The template changed after this copy was made ({0}), for example by 'git pull' or a new release. Saving the copy would undo those changes. Run Initialize-Profile.ps1 to get a fresh copy (yours is kept in powerbi-local\_backup) and make your changes there again; or use -Force if the copy should replace the template." -f $stamp.CreatedAt)
    }
}

# ---- Copy to a temporary folder, without caches ----
$work = Join-Path ([System.IO.Path]::GetTempPath()) ('RoomStats-template-' + [guid]::NewGuid().ToString('N'))
$new = Join-Path $work 'template'
[void](New-Item -ItemType Directory -Path $new -Force)
try {
    Copy-Item -Path (Join-Path $Source "$name.Report") -Destination (Join-Path $new 'RoomStats.Report') -Recurse -Force
    Copy-Item -Path (Join-Path $Source "$name.SemanticModel") -Destination (Join-Path $new 'RoomStats.SemanticModel') -Recurse -Force
    Copy-Item -LiteralPath (Join-Path $Source "$name.pbip") -Destination (Join-Path $new 'RoomStats.pbip')
    Get-ChildItem -LiteralPath $new -Recurse -File -Force |
        Where-Object { $_.Name -in @('cache.abf', 'localSettings.json') -and $_.Directory.Name -eq '.pbi' } |
        Remove-Item -Force
    $queries = Join-Path (Join-Path $new 'RoomStats.SemanticModel') 'DAXQueries'
    if (Test-Path -LiteralPath $queries) { Remove-Item -LiteralPath $queries -Recurse -Force }

    # ---- Values back to placeholders ----
    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    $count = @{ ReportName = 0; ReportTitle = 0; SiteUrl = 0; DataPath = 0; Footnote = 0 }
    $replace = {
        param([string]$Text, [string]$Old, [string]$New, [string]$Key)
        $n = ([regex]::Matches($Text, [regex]::Escape($Old))).Count
        if ($n -gt 0) { $count[$Key] += $n; return $Text.Replace($Old, $New) }
        return $Text
    }
    foreach ($f in @(Get-ChildItem -LiteralPath $new -Recurse -File -Force)) {
        $ext = $f.Extension.ToLowerInvariant()
        if (@('.json', '.pbip', '.pbir', '.pbism', '.platform', '.tmdl', '.dax') -notcontains $ext) { continue }
        $t = [System.IO.File]::ReadAllText($f.FullName, [System.Text.Encoding]::UTF8)
        $orig = $t
        if ($ext -eq '.tmdl') {
            $t = & $replace $t ('expression SiteUrl = "{0}"' -f ($siteUrl -replace '"', '""')) 'expression SiteUrl = "@@RS:SiteUrl@@"' 'SiteUrl'
            $t = & $replace $t ('expression DataPath = "{0}"' -f ($dataPath -replace '"', '""')) 'expression DataPath = "@@RS:DataPath@@"' 'DataPath'
        } else {
            $jn = ConvertTo-JsonText $name
            $t = & $replace $t ('"path": "{0}.Report"' -f $jn) '"path": "@@RS:ReportName@@.Report"' 'ReportName'
            $t = & $replace $t ('"path": "../{0}.SemanticModel"' -f $jn) '"path": "../@@RS:ReportName@@.SemanticModel"' 'ReportName'
            $t = & $replace $t ('"displayName": "{0}"' -f (ConvertTo-JsonText $title)) '"displayName": "@@RS:ReportTitle@@"' 'ReportTitle'
            if ($footnote) { $t = & $replace $t ('"value": "{0}"' -f (ConvertTo-JsonText $footnote)) '"value": "@@RS:Footnote@@"' 'Footnote' }
        }
        # Same line endings as the template (Power BI Desktop sometimes writes LF).
        $t = $t -replace '\r?\n', "`r`n"
        if ($t -ne $orig) { [System.IO.File]::WriteAllText($f.FullName, $t, $utf8NoBom) }
    }
    $expected = @{ ReportName = 2; ReportTitle = 2; SiteUrl = 1; DataPath = 1 }
    foreach ($k in $expected.Keys) {
        if ($count[$k] -ne $expected[$k]) {
            throw ("{0}: found {1} time(s), expected {2}. Was it changed in Power BI Desktop (parameter value, report name)? Set it back to the profile value, or change the profile." -f $k, $count[$k], $expected[$k])
        }
    }
    if ($footnote -and $count['Footnote'] -eq 0) { Write-Warning 'The footnote text of the profile was not found in any visual; footnotes are saved as they are.' }

    # ---- Theme: the template keeps its own ----
    $reportJson = Join-Path (Join-Path (Join-Path $new 'RoomStats.Report') 'definition') 'report.json'
    $themeName = ([System.IO.File]::ReadAllText($reportJson) | ConvertFrom-Json).themeCollection.customTheme.name
    if ($themeName -ne 'RoomStats_theme.json') {
        throw ("The report now uses the theme '{0}'. The template expects RoomStats_theme.json: put your theme in the profile (PowerBI.ThemeFile) instead of importing it in Power BI Desktop." -f $themeName)
    }
    $themeRel = 'RoomStats.Report', 'StaticResources', 'RegisteredResources', 'RoomStats_theme.json'
    $themeFrom = $template; $themeTo = $new
    foreach ($part in $themeRel) { $themeFrom = Join-Path $themeFrom $part; $themeTo = Join-Path $themeTo $part }
    Copy-Item -LiteralPath $themeFrom -Destination $themeTo -Force

    # ---- Check for private words ----
    & (Join-Path $PSScriptRoot 'Test-PublicTree.ps1') -ProfileFile $profilePath -Words @($siteUrl, $dataPath, $title) -Path $new
    if ($LASTEXITCODE -ne 0) { throw 'The template was NOT changed: remove the words listed above from the report (or check the profile) and run this script again.' }

    # ---- Replace the template ----
    # Keep the old template until the new one is complete. Copy, not move: the temporary
    # folder may be on another drive.
    $old = '{0}.old-{1}' -f $template, (Get-Date).ToString('yyyyMMdd-HHmmss')
    Rename-Item -LiteralPath $template -NewName (Split-Path $old -Leaf)
    try {
        Copy-Item -Path $new -Destination $template -Recurse -Force
    } catch {
        if (Test-Path -LiteralPath $template) { Remove-Item -LiteralPath $template -Recurse -Force }
        Rename-Item -LiteralPath $old -NewName (Split-Path $template -Leaf)
        throw ('Copying the new template failed; the old template was restored. {0}' -f $_.Exception.Message)
    }
    Remove-Item -LiteralPath $old -Recurse -Force

    # The copy now matches the template.
    $newStamp = [ordered]@{ TemplateHash = (Get-TemplateHash $template); CreatedAt = (Get-Date).ToString('yyyy-MM-ddTHH:mm:ss'); Profile = (Split-Path $profilePath -Leaf); Version = '1.5.2' }
    [System.IO.File]::WriteAllText($stampFile, (ConvertTo-Json $newStamp), (New-Object System.Text.UTF8Encoding($false)))
    Write-Host ('Template updated: {0}' -f $template) -ForegroundColor Green
    Write-Host 'Review the changes with: git status; git diff --stat' -ForegroundColor Cyan
} finally {
    if (Test-Path -LiteralPath $work) { Remove-Item -LiteralPath $work -Recurse -Force }
}
