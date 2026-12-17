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
    [string]$ReposRoot,
    [switch]$Force   # run even if a run finished in the last hour
)

$ErrorActionPreference = 'Stop'
$logDir = Join-Path $env:LOCALAPPDATA 'hours-report'
New-Item -ItemType Directory -Force $logDir | Out-Null

# The scheduled task also fires on sign-in and unlock (catch-up after sleep). Skip those when a run
# finished within the last hour, so unlocking the laptop does not rebuild the workbook every time.
$stamp = Join-Path $logDir 'last-success.txt'
if (-not $Force -and (Test-Path $stamp) -and ((Get-Date) - (Get-Item $stamp).LastWriteTime).TotalMinutes -lt 60) { exit 0 }

Start-Transcript -Path (Join-Path $logDir 'last-run.log') -Force | Out-Null
$script = Join-Path $PSScriptRoot 'hours_report.py'
$argList = @($script, '--out-folder', $SyncFolder, '--history', (Join-Path $logDir 'edits-history.log'))
if ($ReposRoot) { $argList += @('--repos-root', $ReposRoot) }

# Right after sign-in or wake the network is often not up yet, and the gh calls time out. Wait for
# GitHub (up to 5 minutes), and retry the run up to 3 times.
function Wait-ForGitHub {
    for ($i = 0; $i -lt 10; $i++) {
        try { $c = New-Object System.Net.Sockets.TcpClient; $c.Connect('api.github.com', 443); $c.Close(); return }
        catch { Start-Sleep -Seconds 30 }
    }
}
for ($try = 1; $try -le 3; $try++) {
    Wait-ForGitHub
    & python @argList
    if ($LASTEXITCODE -eq 0) { break }
    if ($try -lt 3) { Start-Sleep -Seconds 60 }
}
if ($LASTEXITCODE -ne 0) { throw "hours_report.py failed (exit $LASTEXITCODE)." }
Set-Content -Path $stamp -Value (Get-Date -Format 's') -Encoding ASCII
Stop-Transcript | Out-Null
