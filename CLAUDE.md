# CLAUDE.md

Developer hours-by-project report for Accounting. **Not part of Cadence.** Do not add it to `pouch_client` or its guides.

## How to work
- Think first; ask when a request has several readings. Simplest thing that works. Surgical changes.
- American English. `.ps1` files are ASCII only; validate with `powershell.exe` (Windows PowerShell 5.1 parses them).
- Anything that creates a repo, needs admin consent, an Entra app or a token needs the owner's approval first.
- Publishing writes into a shared SharePoint folder. Check the Edits tab of the local copy first (see Gotchas).

## What this is
Bill (2026-12-08) asked every developer to log daily Date, Project+version and Hours, collected monthly for an Accounting work-allocation report. Everyone is salaried, so it is an allocation, not a timesheet. This tool builds the workbook from git and GitHub history so developers only correct it.

Developers: Wendell Hill (`whill@jfcrx.com`), Joe Hans (`jhans@jfcrx.com`), Megan Weaver (`mweaver@jfcrx.com`), Ron Weaver (`rweaver@jfcrx.com`). The author emails are in `DEVELOPERS` in `hours_report.py`.

## Output
ONE workbook, `Hours Report.xlsx`, in the synced SharePoint folder
`C:\Users\WendellHill\OneDrive - Jon Chudy\JFCRx-Development - Developer Time`
(SharePoint site JFCRx-Development, Documents / Developer Time, added with "Add shortcut to OneDrive": no Entra app, no admin, no tokens).

| Tab | Owner | Content |
|---|---|---|
| Summary | formulas | Current Month, then Prior Month: one row per developer, projects as columns, Total. Then By Week, grouped by week (shaded "Week of" row with week totals, developers beneath) |
| Current Month / Prior Month | script | Developer, Date, Week of, Project, Generated hours, Commits, Note, Taken by Edits, Hours. Rebuilt every run |
| Edits | developers | Developer, Date, Project (drop-down), Hours, On top of the 8 h day?, Note, Week of. Kept every run |

Only the current and prior month are kept so the file never accumulates. Edits older than the prior month are dropped.
Headers use the Cadence brand green `#00694B` (`JfcColors.greenBrand` in pouch_client); week bands are pale green `#E0EDE8`.

## Rules
- **Project** = the branch the ticket branch was created from (PR base via `gh`, else fork point):
  - `main` and `hotfix/*` = **Cadence 1.0 Hot Fixes**.
  - `rel/1.1` = **Cadence 1.1 Development**.
  - `development` = 1.0 Hot Fixes before 2026-12-07 and 1.1 Development after (the rel/1.1 merge-back, PR #1306; `rel/1.1` is deleted, last commit tag `rel-1.1-final`).
  - Ports count toward the line they target. Squash-merge commits `(#123)` map to their PR and are dropped when the branch commits still exist.
- **Repos:** `pouch_client` and `pouch_models` = Cadence (versioned); `pouch` = **Pouch** (no version); `emulator` = **Emulator**. Cloned side by side with this repo.
- **No EnLite.** Nobody on this team is an EnLite developer.
- **Other categories:** **Support** and **PTO** cannot be detected from git, so they are entered on Edits. **Holiday** is automatic: 8 h per developer on each weekday company holiday. Holiday rows are not reduced by edits.
- **Hours:** each working day (Mon-Fri, not a holiday) is 8 h, split across projects by commit count in quarter hours. A working day with no commits shows 0 h with a highlighted note; nothing is guessed. Weekend and holiday commits are not counted.
- **Edits are added, never replacing.** By default an Edits row comes out of that day's 8 generated hours (4 h of PTO leaves 4 h of project work; moving 3 h to another project works the same way). "On top of the 8 h day? = Yes" adds extra hours. A day may exceed 8 h and a week may exceed 40 h. Several rows per day are fine.
- `r@r.com` (GitHub `uccoins`) is Bill's automation (version bumps, release pages, merges); it is not one of the four developers, so it is never counted. Not yet confirmed with Bill.
- Company holidays 2026 and 2027 are in `HOLIDAYS`; add 2028 before January 2028.

## Scheduling
Windows Task Scheduler job "Hours Report", weekdays 6:00 PM, from Wendell's laptop (`register-hours-report-task.ps1`). It runs a copy of the scripts in `%LOCALAPPDATA%\hours-report`, so re-run the register script after any script change. It runs only while the user is signed in and catches up after a missed start. Because the laptop sleeps by 6:00 PM, the task has three triggers (weekdays 6:00 PM, sign-in, session unlock) and "wake to run"; `publish-hours-report.ps1` skips a run when one succeeded in the last hour (`last-success.txt`; `-Force` overrides). Wake timers are enabled on AC power only on Wendell's laptop, so a sleeping laptop on battery waits for the next unlock. Log: `%LOCALAPPDATA%\hours-report\last-run.log`.

Wendell does not want it to depend on his laptop long term. Options, in order of simplicity: an always-on Windows PC running the same register script; or GitHub Actions plus the Graph API, which needs a tenant-admin Entra app (`Sites.Selected`) and a read-only token for the four repos. A pre-push hook was rejected (per-PC setup, OneDrive conflicts, Bill can't trigger it). A full run takes about 2 minutes.

## Gotchas
- The script reads the Edits tab from the LOCAL synced copy. If OneDrive has not downloaded edits made on SharePoint, a run writes the old (empty) Edits tab back and the edits only survive in SharePoint version history. It happened once on 2026-12-15 and was fixed by opening the file so it synced. Whether the local copy updates on its own (Files On-Demand placeholder) is still unverified; "Always keep on this device" on the folder is the likely fix. A guard that refuses to run when Edits has fewer rows than last run is possible but not built (Wendell: "not sure yet").
- Every run reports what happened to each Edits row (read / kept / expired / skipped, plus warnings for an unknown developer or project, which Summary will not count). Each run also appends a line to `%LOCALAPPDATA%\hours-report\edits-history.log` (the run log is overwritten each time, this one is not) and prints a NOTE when fewer rows are kept than last run. Use it to reconcile: compare the counts, then restore the earlier version from SharePoint Version History if rows vanished. This is the "empty-Edits guard" in report-only form; it does not stop a run.
- `read_edits` reads the earlier Edits layout (Note in column E) as well as the current one.
- `gh pr list --json commits` exceeds GitHub's GraphQL node limit; commits per PR are fetched with the REST API instead.
- Formulas were never recalculated by the author (no Excel or LibreOffice on the machine): Wendell verifies Summary in Excel. Test with 4 h PTO and a blank "On top" cell (the day must still total 8 h), then 2 h with Yes (10 h).
- The workbook is built in the system temp folder and then copied over the existing file IN PLACE (like Pouch Client's `Copy-Item -Force`). Do NOT go back to a temp file plus rename inside the synced folder: on 2026-12-16 that made OneDrive lose the file's cloud marker (`ReparsePoint` attribute gone, Explorer stuck on "syncing"), and nothing reached SharePoint for over an hour. Fix was to move the file out, let OneDrive restore SharePoint's copy, and re-run. Check `(Get-Item "Hours Report.xlsx").Attributes` after a run: it should include `ReparsePoint`.
- The scheduled task starts PowerShell through `conhost.exe --headless`, so no console window appears. `-WindowStyle Hidden` still flashes a window, and closing that window kills the run.
- Summary A2 holds "Last updated" (run start time): use it to confirm the schedule ran. To test the schedule, register a temporary repeating task for the same wrapper and remove it afterwards.

## Open items
- Decide on the empty-Edits guard once sync behavior is known.
- Confirm with Bill that `r@r.com` is his automation (non-blocking).
- Always-on PC or Graph + Actions, if the laptop dependency must go.
- Delete the old remote branch `developer-timesheet-to-sharepoint` in `pouch_client` once this works (ask first; deleting a head branch closes its PR).
- The repo is under the personal account `whill-jfcrx`, not the `holycitysoftware` org; transfer if wanted.
