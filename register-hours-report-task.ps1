<#
.SYNOPSIS
  Creates (or replaces) a Windows Task Scheduler job that rebuilds Hours Report.xlsx every weekday evening.

.DESCRIPTION
  Copies hours_report.py and the wrapper to %LOCALAPPDATA%\hours-report so the job keeps working when
  you switch git branches, then registers the task "Hours Report" for the current user.
  It runs only while you are signed in (OneDrive and the gh login need your session), and "run as soon
  as possible after a missed start" is on, so a laptop that was off at the scheduled time catches up
  the next time it is on.

  Re-run this script after the scripts change. Remove with:  Unregister-ScheduledTask "Hours Report" -Confirm:$false
#>
param(
    [string]$At = '6:00PM',
    [string]$ReposRoot = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
)

$ErrorActionPreference = 'Stop'
$taskName = 'Hours Report'
$dest = Join-Path $env:LOCALAPPDATA 'hours-report'
New-Item -ItemType Directory -Force $dest | Out-Null
Copy-Item (Join-Path $PSScriptRoot 'hours_report.py') $dest -Force
Copy-Item (Join-Path $PSScriptRoot 'publish-hours-report.ps1') $dest -Force

$wrapper = Join-Path $dest 'publish-hours-report.ps1'
# conhost --headless starts PowerShell with no console window at all (-WindowStyle Hidden still flashes one,
# and closing that window kills the run).
$arg = "--headless powershell.exe -NoProfile -ExecutionPolicy Bypass -File `"$wrapper`" -ReposRoot `"$ReposRoot`""
$action = New-ScheduledTaskAction -Execute 'conhost.exe' -Argument $arg
$me = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
$daily = New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday, Tuesday, Wednesday, Thursday, Friday -At $At
# Catch-up after a sleeping laptop: also run at sign-in and at unlock. The wrapper skips these when a
# run finished in the last hour.
$logon = New-ScheduledTaskTrigger -AtLogOn -User $me
$cls = Get-CimClass -ClassName MSFT_TaskSessionStateChangeTrigger -Namespace Root/Microsoft/Windows/TaskScheduler
$unlock = New-CimInstance -CimClass $cls -ClientOnly -Property @{ StateChange = 8; UserId = $me; Enabled = $true }
$triggers = @($daily, $logon, $unlock)
# WakeToRun wakes the laptop for the daily run (Windows must allow wake timers, often on AC power only).
$settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -WakeToRun -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries `
    -ExecutionTimeLimit (New-TimeSpan -Minutes 30)

Register-ScheduledTask -TaskName $taskName -Action $action -Trigger $triggers -Settings $settings `
    -Description 'Rebuilds Hours Report.xlsx in the synced SharePoint Developer Time folder.' -Force | Out-Null
Write-Host "Registered '$taskName' (weekdays $At). Scripts copied to $dest. Log: $dest\last-run.log"
Write-Host "Run it now with:  Start-ScheduledTask -TaskName '$taskName'"
