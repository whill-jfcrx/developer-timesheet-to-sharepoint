<#
.SYNOPSIS
  Rebuilds "Hours Report.xlsx" in the synced SharePoint Developer Time folder.

.DESCRIPTION
  Runs hours_report.py. Safe to run as often as you like - it rebuilds the
  generated tabs and keeps everything on the Edits tab.

  Default folder: %OneDriveCommercial%\JFCRx-Development - Developer Time
  (the "Add shortcut to OneDrive" folder for SharePoint > Developer Time).
#>
param(
    [string]$SyncFolder = (Join-Path $env:OneDriveCommercial 'JFCRx-Development - Developer Time'),
    [string]$ReposRoot
)

$ErrorActionPreference = 'Stop'
$logDir = Join-Path $env:LOCALAPPDATA 'hours-report'
New-Item -ItemType Directory -Force $logDir | Out-Null
Start-Transcript -Path (Join-Path $logDir 'last-run.log') -Force | Out-Null
$script = Join-Path $PSScriptRoot 'hours_report.py'
$argList = @($script, '--out-folder', $SyncFolder)
if ($ReposRoot) { $argList += @('--repos-root', $ReposRoot) }

& python @argList
if ($LASTEXITCODE -ne 0) { throw "hours_report.py failed (exit $LASTEXITCODE)." }
Stop-Transcript | Out-Null
