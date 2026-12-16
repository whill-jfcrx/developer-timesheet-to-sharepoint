# Hours report

Builds `Hours Report.xlsx` (hours per developer per project, by week and month) for Accounting.

| Tab | Owner | Purpose |
|---|---|---|
| Summary | formulas | Hours per developer and project: prior month, current month, by week |
| Current Month / Prior Month | script | One row per developer, day and project. Rebuilt on every run |
| Edits | people | Add or change hours (Project drop-down). Kept on every run |

Only the current and prior month are kept. Edits older than the prior month are dropped.
Edits are added to the generated hours. By default they come out of that day's 8 generated hours (4 h of PTO leaves 4 h of project work); "On top of the 8 h day? = Yes" adds extra hours, so days over 8 h and weeks over 40 h are fine.

## Project rules

- Project = the branch the ticket branch was created from (PR base; fork point when there is no PR).
  `main` and `hotfix/*` = **Cadence 1.0 Hot Fixes**, `rel/1.1` = **Cadence 1.1 Development**, `development` = 1.0 Hot Fixes
  before 2026-12-07 and 1.1 Development after.
- `pouch_client` and `pouch_models` = Cadence (versioned). `pouch` = Pouch. `emulator` = Emulator.
- **Support** and **PTO** cannot be detected from git: enter them on the Edits tab. **Holiday** is filled in
  automatically (8 h per developer on each weekday company holiday).
- Nobody here is an EnLite developer, so EnLite is not a project.
- Each working day (Mon-Fri, not a company holiday) is 8 h split by commit count, in quarter hours. Headers use the Cadence brand green (#00694B).
  A working day with no commits shows 0 h and a note; nothing is guessed.
- Company holidays for 2026 and 2027 are in `HOLIDAYS` in `hours_report.py`; add 2028 before it starts.

## Run

```powershell
pwsh ./publish-hours-report.ps1
# or: python hours_report.py --out-folder "<folder>"
```

Needs `python` with `openpyxl`, the `gh` CLI signed in, and clones of `pouch_client`, `pouch`,
`pouch_models` and `emulator` side by side. The default output folder is the synced
`JFCRx-Development - Developer Time` shortcut.

## Schedule (Windows Task Scheduler)

```powershell
pwsh ./register-hours-report-task.ps1      # weekdays 6:00 PM; -At '7:30PM' to change
Start-ScheduledTask -TaskName 'Hours Report'
Unregister-ScheduledTask 'Hours Report' -Confirm:$false
```

The task runs a copy of the scripts in `%LOCALAPPDATA%\hours-report` (log: `last-run.log` there), so
re-run the register script after changing the scripts. It runs only while the user is signed in and
catches up after a missed start. Before a run, make sure OneDrive has finished syncing the workbook:
the script keeps whatever is on the local copy's Edits tab.
