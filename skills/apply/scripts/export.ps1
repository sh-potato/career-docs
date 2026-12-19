# career-docs: export a .docx or .pptx to PDF with Word/PowerPoint, count pages,
# and (docx only) report on which page each probe text starts.
#
#   powershell -NoProfile -ExecutionPolicy Bypass -File export.ps1 -Path <file> [-Pdf <out.pdf>] [-ProbeFile <probes.txt>]
#
# Works on a temporary copy, so the original file is never opened or changed.
# Closes only what it opened. Prints one JSON object (UTF-8).
# probes.txt: UTF-8, one text per line (keep each under 200 characters).
# This file is ASCII only on purpose: Windows PowerShell 5.1 misreads UTF-8 without BOM.
# There is no time limit inside: if Word hangs, the caller stops this command and
# ends only the Office processes that started after the command began.
# PowerPoint has one instance per user: if the user already has it open, the
# export runs inside that window and this script will not quit it.

param(
    [Parameter(Mandatory = $true)][string]$Path,
    [string]$Pdf,
    [string]$ProbeFile
)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

function Out-Result($obj) {
    $obj | ConvertTo-Json -Depth 4 -Compress | Write-Output
}

function Release($o) {
    if ($null -ne $o) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($o) } catch {} }
}

$src = [string](Resolve-Path -LiteralPath $Path).Path
$ext = [System.IO.Path]::GetExtension($src).ToLower()
if ($ext -ne '.docx' -and $ext -ne '.pptx') { Out-Result @{ ok = $false; error = "only .docx and .pptx: $src" }; exit 1 }
if (-not $Pdf) { $Pdf = [System.IO.Path]::ChangeExtension($src, '.pdf') }
if (-not [System.IO.Path]::IsPathRooted($Pdf)) { $Pdf = Join-Path (Get-Location).Path $Pdf }
$Pdf = [string][System.IO.Path]::GetFullPath([string]$Pdf)

$tmpDir = Join-Path $env:TEMP ("career-docs-" + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $tmpDir | Out-Null
# Paths go to COM as [string]: a Join-Path result is a wrapped object, and
# Word's ExportAsFixedFormat was seen to hang forever when given one.
$copy = [string](Join-Path $tmpDir ("source" + $ext))
Copy-Item -LiteralPath $src -Destination $copy
$tmpPdf = [string](Join-Path $tmpDir 'out.pdf')

$probes = @()
if ($ProbeFile) {
    $probes = @(Get-Content -LiteralPath $ProbeFile -Encoding UTF8 | Where-Object { $_.Trim() -ne '' } | ForEach-Object { [string]$_ })
}

$app = $null; $doc = $null; $pages = $null; $probeOut = @()
try {
    if ($ext -eq '.docx') {
        $app = New-Object -ComObject Word.Application
        $app.Visible = $false
        $app.DisplayAlerts = 0
        # Open(FileName, ConfirmConversions, ReadOnly, AddToRecentFiles)
        $doc = $app.Documents.Open($copy, $false, $true, $false)
        $doc.Repaginate()
        $pages = $doc.ComputeStatistics(2)          # wdStatisticPages
        foreach ($t in $probes) {
            $needle = [string]$t.Trim()
            if ($needle.Length -gt 200) { $needle = $needle.Substring(0, 200) }
            $rng = $doc.Content
            $f = $rng.Find
            $f.ClearFormatting()
            $f.MatchWildcards = $false
            $page = $null
            if ($f.Execute($needle)) { $page = $rng.Information(3) }   # wdActiveEndPageNumber
            $probeOut += @{ text = $t; page = $page }
            Release $f; Release $rng
        }
        # ExportAsFixedFormat(OutputFileName, ExportFormat=PDF, OpenAfterExport, OptimizeFor=Print,
        #   Range=AllDocument, From, To, Item=DocumentContent, IncludeDocProps=True)
        # IncludeDocProps is off by default, which leaves the PDF title and author empty.
        $doc.ExportAsFixedFormat($tmpPdf, 17, $false, 0, 0, 1, 1, 0, $true)
        $doc.Close(0)                                 # wdDoNotSaveChanges
        Release $doc; $doc = $null
        if ($app.Documents.Count -eq 0) { $app.Quit() }
    }
    else {
        $app = New-Object -ComObject PowerPoint.Application
        # Open(FileName, ReadOnly, Untitled, WithWindow)
        $doc = $app.Presentations.Open($copy, -1, 0, 0)
        $pages = $doc.Slides.Count
        $doc.SaveAs($tmpPdf, 32)                      # ppSaveAsPDF
        $doc.Close()
        Release $doc; $doc = $null
        if ($app.Presentations.Count -eq 0) { $app.Quit() }
    }

    $backup = $null
    if (Test-Path -LiteralPath $Pdf) {
        $bdir = Join-Path (Split-Path -Parent $Pdf) 'backup'
        New-Item -ItemType Directory -Force -Path $bdir | Out-Null
        $stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
        $backup = Join-Path $bdir ([System.IO.Path]::GetFileNameWithoutExtension($Pdf) + "_$stamp.pdf")
        try { Move-Item -LiteralPath $Pdf -Destination $backup -Force }
        catch { throw "The PDF is open in another program. Close it and try again: $Pdf" }
    }
    New-Item -ItemType Directory -Force -Path (Split-Path -Parent $Pdf) | Out-Null
    Move-Item -LiteralPath $tmpPdf -Destination $Pdf
    Out-Result @{ ok = $true; pdf = $Pdf; pages = $pages; probes = $probeOut; backup = $backup }
}
catch {
    $msg = $_.Exception.Message
    if ($msg -match '80040154|Class not registered') { $msg = "Word or PowerPoint is not installed (COM class missing). Export the PDF from Office yourself. $msg" }
    Out-Result @{ ok = $false; error = $msg }
    if ($null -ne $doc) { try { $doc.Close(0) } catch { try { $doc.Close() } catch {} } }
    # Quit the app only if nothing else is open in it (PowerPoint may be the user's own window).
    if ($null -ne $app) {
        try {
            if ($ext -eq '.docx') { if ($app.Documents.Count -eq 0) { $app.Quit() } }
            elseif ($app.Presentations.Count -eq 0) { $app.Quit() }
        } catch {}
    }
    exit 1
}
finally {
    Release $doc; Release $app
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    Remove-Item -LiteralPath $tmpDir -Recurse -Force -ErrorAction SilentlyContinue
}
