<#
.SYNOPSIS
    Checks that no file of a repository mentions words that must stay private.

.DESCRIPTION
    Run this before publishing a copy of RoomStats. The words come from the Publish.ForbiddenWords
    list of a profile (-ProfileFile) and/or from -Words; case is ignored.

    In a git repository the files checked are the ones git would publish: tracked files plus new
    files that are not ignored. Outside git, all files of the folder are checked. File names are
    checked too.

    Text files are searched line by line (UTF-8, UTF-16 and other encodings). Other files are
    searched as raw bytes. PDF page text is usually compressed and cannot be searched this way:
    the PDF metadata is checked, but check the sources the PDF was built from as well.

    Exit code: 0 = nothing found, 1 = forbidden words found, 2 = error.

.PARAMETER ProfileFile
    Profile whose Publish.ForbiddenWords are used. Keep it outside the folder that is checked.

.PARAMETER Words
    Additional words to look for.

.PARAMETER Path
    Folder to check. Default: the repository folder (the parent of this tools folder).

.EXAMPLE
    .\tools\Test-PublicTree.ps1 -ProfileFile ..\private\myorg.profile.psd1 -Path ..\RoomStats-public
#>
[CmdletBinding()]
param(
    [string]$ProfileFile,
    [string[]]$Words = @(),
    [string]$Path
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

try {
    if (-not $Path) { $Path = Split-Path $PSScriptRoot -Parent }
    $root = (Resolve-Path -LiteralPath $Path).Path

    $list = @($Words | Where-Object { $_ })
    if ($ProfileFile) {
        $data = Import-PowerShellDataFile -LiteralPath $ProfileFile
        if ($data.Contains('Publish') -and $data['Publish'] -is [System.Collections.IDictionary] -and $data['Publish'].Contains('ForbiddenWords')) {
            $list += @($data['Publish']['ForbiddenWords'] | Where-Object { $_ } | ForEach-Object { [string]$_ })
        }
    }
    $list = @($list | Sort-Object -Unique)
    if ($list.Count -eq 0) { throw 'No words to look for: use -ProfileFile (Publish.ForbiddenWords) or -Words.' }

    # Files to check
    $files = @()
    $git = Get-Command git -ErrorAction SilentlyContinue
    if ($git -and (Test-Path -LiteralPath (Join-Path $root '.git'))) {
        $names = @(& git -c core.quotepath=off -C $root ls-files --cached --others --exclude-standard)
        if ($LASTEXITCODE -ne 0) { throw 'git ls-files failed.' }
        $files = @($names | Where-Object { $_ } | ForEach-Object { Join-Path $root ($_ -replace '/', [System.IO.Path]::DirectorySeparatorChar) } | Where-Object { Test-Path -LiteralPath $_ -PathType Leaf })
        Write-Host ('Checking {0} file(s) that git would publish in {1}' -f $files.Count, $root) -ForegroundColor Cyan
    } else {
        $files = @(Get-ChildItem -LiteralPath $root -Recurse -File -Force | Where-Object { $_.FullName -notmatch '[\\/]\.git[\\/]' } | ForEach-Object { $_.FullName })
        Write-Host ('Checking all {0} file(s) in {1} (not a git repository)' -f $files.Count, $root) -ForegroundColor Cyan
    }

    # The profile lists the words itself: never report it.
    if ($ProfileFile) {
        $profileFull = (Resolve-Path -LiteralPath $ProfileFile).Path
        $files = @($files | Where-Object { $_ -ne $profileFull })
    }

    $latin1 = [System.Text.Encoding]::GetEncoding(28591)
    $cmp = [System.StringComparison]::OrdinalIgnoreCase
    $found = 0
    foreach ($file in $files) {
        $rel = $file.Substring($root.Length).TrimStart('\', '/')
        foreach ($w in $list) {
            if ($rel.IndexOf($w, $cmp) -ge 0) { Write-Host ('{0}: file name contains "{1}"' -f $rel, $w) -ForegroundColor Red; $found++ }
        }
        $bytes = [System.IO.File]::ReadAllBytes($file)
        if ($bytes.Length -eq 0) { continue }
        # Text or binary: a NUL byte outside UTF-16 means binary.
        $isUtf16 = $bytes.Length -ge 2 -and (($bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE) -or ($bytes[0] -eq 0xFE -and $bytes[1] -eq 0xFF))
        $probe = [Math]::Min($bytes.Length, 8000)
        $isBinary = -not $isUtf16 -and ([Array]::IndexOf($bytes, [byte]0, 0, $probe) -ge 0)
        if ($rel -match '\.pdf$') { $isBinary = $true }
        if (-not $isBinary) {
            $text = if ($isUtf16) { [System.Text.Encoding]::Unicode.GetString($bytes) } else { [System.Text.Encoding]::UTF8.GetString($bytes) }
            if ($isUtf16 -and $bytes[0] -eq 0xFE) { $text = [System.Text.Encoding]::BigEndianUnicode.GetString($bytes) }
            $n = 0
            foreach ($line in ($text -split "`r?`n")) {
                $n++
                foreach ($w in $list) {
                    if ($line.IndexOf($w, $cmp) -ge 0) {
                        $show = $line.Trim()
                        if ($show.Length -gt 120) { $show = $show.Substring(0, 117) + '...' }
                        Write-Host ('{0}:{1}: "{2}"  {3}' -f $rel, $n, $w, $show) -ForegroundColor Red
                        $found++
                    }
                }
            }
        } else {
            $raw = $latin1.GetString($bytes)
            $wide = [System.Text.Encoding]::Unicode.GetString($bytes)
            foreach ($w in $list) {
                if ($raw.IndexOf($w, $cmp) -ge 0 -or $wide.IndexOf($w, $cmp) -ge 0) {
                    Write-Host ('{0}: binary file contains "{1}"' -f $rel, $w) -ForegroundColor Red
                    $found++
                }
            }
        }
    }

    if ($found -gt 0) {
        Write-Host ('{0} occurrence(s) found. Do not publish this folder yet.' -f $found) -ForegroundColor Red
        exit 1
    }
    Write-Host ('No forbidden words found ({0} word(s) checked).' -f $list.Count) -ForegroundColor Green
    if (@($files | Where-Object { $_ -match '\.pdf$' }).Count -gt 0) {
        Write-Host 'Note: PDF page text is compressed; only its metadata was checked. Check the sources of each PDF too.' -ForegroundColor Yellow
    }
    exit 0
} catch {
    Write-Host $_.Exception.Message -ForegroundColor Red
    exit 2
}
