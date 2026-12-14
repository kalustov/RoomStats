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
      - Power BI caches (.pbi\cache.abf, .pbi\localSettings.json) are left out;
      - the result is checked with tools\Test-PublicTree.ps1 (Publish.ForbiddenWords of the profile)
        before powerbi\template is replaced. If anything is found, the template is not changed.

    Save the report in Power BI Desktop and close it before running this script.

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
    [string]$Source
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
    # Copy, not move: the temporary folder may be on another drive.
    Remove-Item -LiteralPath $template -Recurse -Force
    Copy-Item -Path $new -Destination $template -Recurse -Force
    Write-Host ('Template updated: {0}' -f $template) -ForegroundColor Green
    Write-Host 'Review the changes with: git status; git diff --stat' -ForegroundColor Cyan
} finally {
    if (Test-Path -LiteralPath $work) { Remove-Item -LiteralPath $work -Recurse -Force }
}
