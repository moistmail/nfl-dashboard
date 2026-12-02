<#
.SYNOPSIS
    Non-destructive folder organizer for NFL Model.
    Archives backups, legacy workbooks, and design mockups; organizes VBA scripts;
    preserves every active flagship file at the project root. Zero files are deleted.
#>
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot

$archiveBackups = Join-Path $root "archive\backups"
$archiveLegacy  = Join-Path $root "archive\legacy_models"
$archiveMockups = Join-Path $root "archive\design_mockups"
$vbaDir         = Join-Path $root "VBA"

New-Item -ItemType Directory -Force -Path $archiveBackups, $archiveLegacy, $archiveMockups, $vbaDir | Out-Null

function Safe-Move($srcName, $dstDir) {
    $src = Join-Path $root $srcName
    if (Test-Path $src) {
        $leaf = Split-Path -Leaf $src
        $dst = Join-Path $dstDir $leaf
        if (-not (Test-Path $dst)) {
            Move-Item -Path $src -Destination $dst
            Write-Host "  Moved: $srcName -> $dst" -ForegroundColor Green
        } else {
            Write-Host "  Already archived: $leaf" -ForegroundColor DarkGray
        }
    }
}

Write-Host "Backing up original dashboard and Power Query file before edits..." -ForegroundColor Cyan
$origHtml = Join-Path $root "nfl-prediction-model.html"
$htmlBackup = Join-Path $archiveBackups "nfl-prediction-model (backup 2026-11-26).html"
if ((Test-Path $origHtml) -and -not (Test-Path $htmlBackup)) {
    Copy-Item -Path $origHtml -Destination $htmlBackup
    Write-Host "  Backed up original nfl-prediction-model.html" -ForegroundColor Green
}

$origPq = Join-Path $root "Power Query\qRatingsWeekly (paste into Advanced Editor).pq"
$pqBackup = Join-Path $archiveBackups "qRatingsWeekly (backup 2026-11-26).pq"
if ((Test-Path $origPq) -and -not (Test-Path $pqBackup)) {
    Copy-Item -Path $origPq -Destination $pqBackup
    Write-Host "  Backed up original qRatingsWeekly.pq" -ForegroundColor Green
}

Write-Host "`nArchiving dated backup workbooks..." -ForegroundColor Cyan
Safe-Move "NFL Model - Clean Build (backup 2026-10-27).xlsm" $archiveBackups
Safe-Move "NFL Model - Rebuild v2 (model vs odds) - backup 2026-11-20.xlsx" $archiveBackups
Safe-Move "NFL Model - Rebuild v2 (model vs odds) - backup 2026-11-21.xlsx" $archiveBackups
Safe-Move "NFL Model - Rebuild v2 (model vs odds) - revised - backup 2026-11-20.xlsx" $archiveBackups

Write-Host "`nArchiving superseded legacy workbooks..." -ForegroundColor Cyan
Safe-Move "NFL Model.xlsx" $archiveLegacy
Safe-Move "NFL Model - Master.xlsx" $archiveLegacy
Safe-Move "NFL Model - nflverse.xlsx" $archiveLegacy
Safe-Move "NFL Model - Clean Build.xlsx" $archiveLegacy
Safe-Move "NFL Model - Clean Build.xlsm" $archiveLegacy

Write-Host "`nOrganizing VBA modules..." -ForegroundColor Cyan
Safe-Move "BuildThisWeek.bas" $vbaDir
Safe-Move "FormatNFLModel.bas" $vbaDir
$snapSrc = Join-Path $root "Rebuild v2 files\Snapshot.bas"
if (Test-Path $snapSrc) {
    $snapDst = Join-Path $vbaDir "Snapshot.bas"
    if (-not (Test-Path $snapDst)) {
        Copy-Item -Path $snapSrc -Destination $snapDst
        Write-Host "  Copied: Rebuild v2 files\Snapshot.bas -> VBA\Snapshot.bas" -ForegroundColor Green
    }
}

Write-Host "`nArchiving Claude outputs / design mockups..." -ForegroundColor Cyan
$claudeDir = Join-Path $root "Claude outputs"
if (Test-Path $claudeDir) {
    Get-ChildItem -Path $claudeDir | ForEach-Object {
        $dst = Join-Path $archiveMockups $_.Name
        if (-not (Test-Path $dst)) {
            Move-Item -Path $_.FullName -Destination $dst
            Write-Host "  Moved: Claude outputs\$($_.Name) -> archive\design_mockups\" -ForegroundColor Green
        }
    }
    if ((Get-ChildItem -Path $claudeDir -Force | Measure-Object).Count -eq 0) {
        try { Remove-Item -Path $claudeDir -ErrorAction Stop; Write-Host "  Removed empty Claude outputs folder" -ForegroundColor DarkGray }
        catch { Write-Host "  Note: empty Claude outputs folder locked by OneDrive; safe to delete manually." -ForegroundColor DarkYellow }
    }
}

Write-Host "`nFolder organization complete! Zero files deleted." -ForegroundColor Green
