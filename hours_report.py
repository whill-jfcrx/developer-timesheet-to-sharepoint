#!/usr/bin/env python3
"""Developer hours-by-project report for Accounting.

Builds ONE workbook, "Hours Report.xlsx", with these tabs:
  Summary        hours per developer per project, by month and by week (formulas)
  Current Month  generated rows (developer, date, project, hours) - script-owned
  Prior Month    same, for the previous month                     - script-owned
  Edits          add / change hours by hand (Project drop-down)   - human-owned

Only the current and prior month are kept, so the file never accumulates. On a
new month, Current becomes Prior and the old Prior drops off. Rows on Edits
older than the prior month are dropped at the same time.

Edits rows are ADDED to the generated hours. By default an Edits row is taken out
of that day's 8 generated hours (the generated project hours shrink to make room),
so half a day of PTO or two hours of Support leaves the rest of the day on the
projects worked. Mark "On top of the 8 h day" = Yes for extra hours beyond 8. A day
may exceed 8 h and a week may exceed 40 h.

The script reads git history of the sibling clones (pouch_client, pouch,
pouch_models, emulator) and GitHub pull requests through the `gh` CLI. Run it as
often as you like: it rebuilds the generated tabs and carries Edits forward.

Hours rule: every working day (Mon-Fri, not a company holiday) is 8 h, split
across projects by commit count. A working day with no commits is listed with
0 h and a note so someone fills it in on Edits - nothing is guessed.
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import shutil
import subprocess
import sys
import tempfile
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

ORG = "holycitysoftware"
WORKBOOK_NAME = "Hours Report.xlsx"
DAY_HOURS = 8.0
QUARTER = 0.25

# Developers: display name -> commit author emails (lower case).
DEVELOPERS = {
    "Wendell Hill": ["whill@jfcrx.com"],
    "Joe Hans": ["jhans@jfcrx.com"],
    "Megan Weaver": ["mweaver@jfcrx.com"],
    "Ron Weaver": ["rweaver@jfcrx.com"],
}

# Repo -> project. "cadence" repos take the version from the branch rules below.
REPOS = {
    "pouch_client": "cadence",
    "pouch_models": "cadence",
    "pouch": "Pouch",
    "emulator": "Emulator",
}

CADENCE_10, CADENCE_11 = "Cadence 1.0 Hot Fixes", "Cadence 1.1 Development"
PROJECTS = [CADENCE_10, CADENCE_11, "Pouch", "Emulator", "Support", "PTO", "Holiday"]

# development was the 1.0 line until the rel/1.1 merge-back (PR #1306).
DEVELOPMENT_IS_1_1_FROM = dt.date(2026, 12, 7)
REL_TAG = "rel-1.1-final"  # last commit of the deleted rel/1.1 branch

# Company holidays.
HOLIDAYS = {
    dt.date(2026, 1, 1), dt.date(2026, 5, 25), dt.date(2026, 7, 4), dt.date(2026, 9, 7),
    dt.date(2026, 11, 26), dt.date(2026, 11, 27), dt.date(2026, 12, 25),
    # 2027 (July 4 is a Sunday and no observed day is listed)
    dt.date(2027, 1, 1), dt.date(2027, 5, 31), dt.date(2027, 7, 4), dt.date(2027, 9, 6),
    dt.date(2027, 11, 25), dt.date(2027, 11, 26), dt.date(2027, 12, 24),
}
HOLIDAYS_KNOWN_THROUGH = 2027

SHEET_SUMMARY, SHEET_CUR, SHEET_PRI, SHEET_EDITS = "Summary", "Current Month", "Prior Month", "Edits"


def run(cmd, cwd=None, check=True):
    r = subprocess.run(cmd, cwd=cwd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    if check and r.returncode != 0:
        raise RuntimeError(f"{' '.join(cmd)}\n{r.stderr.strip()}")
    return r


def month_start(d):
    return d.replace(day=1)


def prior_month_start(d):
    return month_start(month_start(d) - dt.timedelta(days=1))


def monday(d):
    return d - dt.timedelta(days=d.weekday())


# ---------------------------------------------------------------- project rules
def line_from_base(base, day, in_rel):
    """Map the branch a ticket branch was created from to a Cadence version."""
    if base == "main" or base.startswith("hotfix/"):
        return "1.0"
    if base.startswith("rel/"):
        return "1.1"
    if base == "development":
        if in_rel:
            return "1.1"
        return "1.1" if day >= DEVELOPMENT_IS_1_1_FROM else "1.0"
    return None


class Repo:
    def __init__(self, root, name, since):
        self.name = name
        self.since = since
        self.path = root / name
        if not (self.path / ".git").exists():
            raise SystemExit(f"Missing clone: {self.path}. Clone {ORG}/{name} next to pouch_client.")
        run(["git", "fetch", "--all", "--prune", "--tags", "-q"], cwd=self.path)
        self.has_rel = run(["git", "rev-parse", "-q", "--verify", f"refs/tags/{REL_TAG}"], self.path, False).returncode == 0
        self.prs = self._load_prs()
        self.pr_by_sha = {}
        for pr in self.prs.values():
            for oid in pr["oids"]:
                self.pr_by_sha.setdefault(oid, pr)

    def _load_prs(self):
        # The commit list is fetched per PR through the REST API: asking `gh pr list`
        # for commits exceeds GitHub's GraphQL node limit.
        out = run(["gh", "pr", "list", "-R", f"{ORG}/{self.name}", "--state", "all", "--limit", "600",
                   "--search", f"created:>={self.since.isoformat()}",
                   "--json", "number,baseRefName,headRefName"]).stdout
        prs = {p["number"]: {"number": p["number"], "base": p["baseRefName"], "head": p["headRefName"], "oids": []}
               for p in json.loads(out)}

        def commits(n):
            r = run(["gh", "api", "--paginate", f"repos/{ORG}/{self.name}/pulls/{n}/commits", "--jq", ".[].sha"])
            return n, r.stdout.split()

        with ThreadPoolExecutor(max_workers=8) as pool:
            for n, oids in pool.map(commits, list(prs)):
                prs[n]["oids"] = oids
        return prs

    def git(self, *args):
        return run(["git", *args], cwd=self.path, check=False)

    def in_rel(self, sha):
        return self.has_rel and self.git("merge-base", "--is-ancestor", sha, REL_TAG).returncode == 0

    def fork_base(self, sha):
        """Closest long-lived branch this commit's branch was cut from."""
        best = None
        for cand in ("origin/main", "origin/development", REL_TAG):
            if cand == REL_TAG and not self.has_rel:
                continue
            mb = self.git("merge-base", sha, cand).stdout.strip()
            if not mb:
                continue
            t = int(self.git("show", "-s", "--format=%ct", mb).stdout.strip() or 0)
            if best is None or t > best[0] or (t == best[0] and cand == "origin/development"):
                best = (t, cand)
        if best is None:
            return "development"
        return {"origin/main": "main", "origin/development": "development", REL_TAG: "rel/1.1"}[best[1]]

    def cadence_line(self, sha, subject, day):
        pr = self.pr_by_sha.get(sha)
        if pr is None:  # squash-merge commits end in "(#123)"
            m = re.search(r"\(#(\d+)\)\s*$", subject)
            if m:
                pr = self.prs.get(int(m.group(1)))
        in_rel = self.in_rel(sha)
        if pr is not None:
            line = line_from_base(pr["base"], day, in_rel)
            if line:
                return line
        contained = [b.strip() for b in self.git("branch", "-r", "--contains", sha).stdout.splitlines()]
        if any(b in ("origin/main",) or b.startswith("origin/hotfix/") for b in contained):
            return "1.0"
        if "origin/development" in contained:
            return line_from_base("development", day, in_rel)
        return line_from_base(self.fork_base(sha), day, in_rel) or "1.0"


# ---------------------------------------------------------------- gather commits
def gather(root, window_start, today):
    """Returns {(developer, date): {project: commit_count}} and a skipped count."""
    email_to_dev = {e: d for d, es in DEVELOPERS.items() for e in es}
    since = (window_start - dt.timedelta(days=2)).isoformat()
    per_day = defaultdict(lambda: defaultdict(int))
    non_working = 0
    for name, kind in REPOS.items():
        repo = Repo(root, name, window_start - dt.timedelta(days=60))
        log = repo.git("log", "--branches", "--remotes", "--no-merges", f"--since={since}",
                       "--format=%H%x09%ae%x09%aI%x09%s").stdout.splitlines()
        rows, seen_oids = [], set()
        for ln in log:
            sha, email, adate, subject = (ln.split("\t", 3) + [""])[:4]
            dev = email_to_dev.get(email.lower())
            day = dt.date.fromisoformat(adate[:10])
            if dev is None or day < window_start or day > today:
                continue
            rows.append((sha, dev, day, subject))
            seen_oids.add(sha)
        dedup = set()
        for sha, dev, day, subject in rows:
            # A squash-merge commit duplicates the branch commits when those still exist.
            m = re.search(r"\(#(\d+)\)\s*$", subject)
            if m and sha not in repo.pr_by_sha:
                pr = repo.prs.get(int(m.group(1)))
                if pr and any(o in seen_oids for o in pr["oids"]):
                    continue
            if day.weekday() >= 5 or day in HOLIDAYS:
                non_working += 1
                continue
            if kind == "cadence":
                project = CADENCE_11 if repo.cadence_line(sha, subject, day) == "1.1" else CADENCE_10
            else:
                project = kind
            key = (name, dev, day.isoformat(), subject, project)  # rebased copies keep author date
            if key in dedup:
                continue
            dedup.add(key)
            per_day[(dev, day)][project] += 1
    return per_day, non_working


def split_hours(counts):
    """Split 8 h across projects by commit count, in quarter-hour steps."""
    units = int(DAY_HOURS / QUARTER)
    total = sum(counts.values())
    raw = {p: units * c / total for p, c in counts.items()}
    base = {p: int(v) for p, v in raw.items()}
    left = units - sum(base.values())
    for p in sorted(raw, key=lambda p: (raw[p] - base[p], counts[p]), reverse=True)[:left]:
        base[p] += 1
    return {p: base[p] * QUARTER for p in base if base[p]}


def working_days(start, end):
    d = start
    while d <= end:
        if d.weekday() < 5 and d not in HOLIDAYS:
            yield d
        d += dt.timedelta(days=1)


def all_weekdays(start, end):
    d = start
    while d <= end:
        if d.weekday() < 5:
            yield d
        d += dt.timedelta(days=1)


def month_rows(per_day, start, end):
    rows = []
    for dev in DEVELOPERS:
        for day in all_weekdays(start, end):
            counts = per_day.get((dev, day))
            if day in HOLIDAYS:
                rows.append((dev, day, monday(day), "Holiday", DAY_HOURS, 0, "Company holiday"))
            elif counts:
                n = sum(counts.values())
                for proj, hrs in sorted(split_hours(counts).items()):
                    rows.append((dev, day, monday(day), proj, hrs, counts[proj], f"{counts[proj]} of {n} commits"))
            else:
                rows.append((dev, day, monday(day), "", 0.0, 0, "No commits - enter the hours on the Edits tab"))
    return rows


# ---------------------------------------------------------------- workbook
HEAD_FILL = PatternFill("solid", fgColor="00694B")
HEAD_FONT = Font(bold=True, color="FFFFFF")
FLAG_FILL = PatternFill("solid", fgColor="FFF2CC")
HOURS_FMT = '0.00;-0.00;;@'  # zero shows blank


def header(ws, row, labels):
    for i, text in enumerate(labels, 1):
        c = ws.cell(row=row, column=i, value=text)
        c.fill, c.font = HEAD_FILL, HEAD_FONT
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def widths(ws, ws_widths):
    for i, w in enumerate(ws_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def month_sheet(wb, title, rows):
    ws = wb.create_sheet(title)
    header(ws, 1, ["Developer", "Date", "Week of", "Project", "Generated hours", "Commits", "Note", "Taken by Edits", "Hours"])
    for r, (dev, day, wk, proj, hrs, n, note) in enumerate(rows, 2):
        ws.cell(r, 1, dev)
        ws.cell(r, 2, day).number_format = "ddd mm/dd/yyyy"
        ws.cell(r, 3, wk).number_format = "mm/dd/yyyy"
        ws.cell(r, 4, proj)
        ws.cell(r, 5, hrs).number_format = "0.00"
        ws.cell(r, 6, n)
        ws.cell(r, 7, note)
        ws.cell(r, 8, f'=SUMIFS({SHEET_EDITS}!$D:$D,{SHEET_EDITS}!$A:$A,A{r},{SHEET_EDITS}!$B:$B,B{r},{SHEET_EDITS}!$E:$E,"<>Yes")').number_format = HOURS_FMT
        ws.cell(r, 9, f'=IF(OR(D{r}="",D{r}="Holiday"),E{r},E{r}*MAX(0,{DAY_HOURS:g}-H{r})/{DAY_HOURS:g})').number_format = "0.00"
    last = max(len(rows) + 1, 2)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:I{last}"
    widths(ws, [16, 17, 12, 24, 11, 9, 46, 12, 9])
    ws.conditional_formatting.add(f"A2:I{last}", FormulaRule(formula=['$D2=""'], fill=FLAG_FILL))
    return ws


def edits_sheet(wb, kept):
    ws = wb.create_sheet(SHEET_EDITS)
    header(ws, 1, ["Developer", "Date", "Project", "Hours", "On top of the 8 h day?", "Note", "Week of"])
    for r, (dev, day, proj, hrs, top, note) in enumerate(kept, 2):
        ws.cell(r, 1, dev)
        ws.cell(r, 2, day).number_format = "mm/dd/yyyy"
        ws.cell(r, 3, proj)
        ws.cell(r, 4, hrs)
        ws.cell(r, 5, top)
        ws.cell(r, 6, note)
    for r in range(2, max(len(kept) + 1, 400) + 1):
        ws.cell(r, 2).number_format = "mm/dd/yyyy"
        ws.cell(r, 7, f'=IF(B{r}="","",B{r}-WEEKDAY(B{r},3))').number_format = "mm/dd/yyyy"
    dv_dev = DataValidation(type="list", formula1='"' + ",".join(DEVELOPERS) + '"', allow_blank=True)
    dv_proj = DataValidation(type="list", formula1='"' + ",".join(PROJECTS) + '"', allow_blank=True)
    dv_hrs = DataValidation(type="decimal", operator="between", formula1="0", formula2="24", allow_blank=True,
                            errorTitle="Hours", error="Enter hours between 0 and 24.")
    dv_date = DataValidation(type="date", operator="greaterThan", formula1="43831", allow_blank=True,
                             errorTitle="Date", error="Enter a date.")
    dv_top = DataValidation(type="list", formula1='"Yes,No"', allow_blank=True)
    for dv, col in ((dv_dev, "A"), (dv_date, "B"), (dv_proj, "C"), (dv_hrs, "D"), (dv_top, "E")):
        ws.add_data_validation(dv)
        dv.add(f"{col}2:{col}2000")
    ws["I1"] = "How to use this tab"
    ws["I1"].font = Font(bold=True)
    notes = [
        "Add one row per project per day, with the hours you actually spent.",
        "Leave 'On top of the 8 h day?' blank and the hours come out of that day's generated hours (e.g. 4 h PTO leaves 4 h of project work).",
        "Choose Yes when the hours are extra, beyond the 8 h day. A day can be over 8 h and a week over 40 h.",
        "Use Project = PTO or Support for time off or support work. Holidays are filled in automatically.",
        "Only the current and prior month are kept; older rows are removed automatically.",
    ]
    for i, t in enumerate(notes, 2):
        ws[f"I{i}"] = t
    ws.freeze_panes = "A2"
    widths(ws, [16, 13, 14, 8, 14, 40, 12, 3, 100])
    return ws


def summary_sheet(wb, prior_start, cur_start, today):
    ws = wb.create_sheet(SHEET_SUMMARY, 0)
    prior_end = cur_start - dt.timedelta(days=1)
    ncols = len(PROJECTS)
    ws["A1"] = "Hours by Project"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = f"Last updated: {dt.datetime.now():%m/%d/%Y %I:%M %p}. Entries on the Edits tab are added to the generated hours."
    ws["A2"].font = Font(italic=True)
    ws["A2"].alignment = Alignment(horizontal="left", vertical="top", indent=0, wrap_text=True)
    ws.row_dimensions[2].height = 30

    # Month bounds used by the formulas (right of the tables).
    bcol = get_column_letter(ncols + 5)
    lcol = get_column_letter(ncols + 4)
    bounds = {"prior_start": 1, "prior_end": 2, "cur_start": 3, "cur_end": 4}
    for (label, val), (key, row) in zip(
            (("Prior start", prior_start), ("Prior end", prior_end), ("Current start", cur_start), ("Current end", today)),
            bounds.items()):
        ws[f"{lcol}{row}"], ws[f"{bcol}{row}"] = label, val
        ws[f"{bcol}{row}"].number_format = "mm/dd/yyyy"
        for c in (f"{lcol}{row}", f"{bcol}{row}"):
            ws[c].font = Font(color="808080", size=8)
    B = {k: f"${bcol}${row}" for k, row in bounds.items()}

    def month_block(r, title, sheet, start, end, month_first):
        ws.cell(r, 1, title).font = Font(bold=True, size=12)
        r += 1
        # Full calendar month, Mon-Fri at 8 h (40 h a week); holidays are not subtracted.
        nxt = (month_first.replace(day=28) + dt.timedelta(days=4)).replace(day=1)
        work_days = sum(1 for k in range((nxt - month_first).days)
                        if (month_first + dt.timedelta(days=k)).weekday() < 5)
        header(ws, r, [f"Developer ({work_days * DAY_HOURS:g} h in month, Mon-Fri)"] + PROJECTS + ["Total"])
        ws.row_dimensions[r].height = 32
        hdr, first = r, r + 1
        r += 1
        for dev in DEVELOPERS:
            ws.cell(r, 1, dev)
            for i in range(ncols):
                col = get_column_letter(2 + i)
                gen = f'SUMIFS(\'{sheet}\'!$I:$I,\'{sheet}\'!$A:$A,$A{r},\'{sheet}\'!$D:$D,{col}${hdr})'
                edt = (f'SUMIFS({SHEET_EDITS}!$D:$D,{SHEET_EDITS}!$A:$A,$A{r},{SHEET_EDITS}!$C:$C,{col}${hdr},'
                       f'{SHEET_EDITS}!$B:$B,">="&{start},{SHEET_EDITS}!$B:$B,"<="&{end})')
                ws.cell(r, 2 + i, f"={gen}+{edt}").number_format = HOURS_FMT
            tcol = get_column_letter(2 + ncols)
            ws.cell(r, 2 + ncols, f"=SUM(B{r}:{get_column_letter(1 + ncols)}{r})").number_format = "0.00"
            r += 1
        ws.cell(r, 1, "All developers").font = Font(bold=True)
        for i in range(ncols + 1):
            col = get_column_letter(2 + i)
            cell = ws.cell(r, 2 + i, f"=SUM({col}{first}:{col}{r - 1})")
            cell.font, cell.number_format = Font(bold=True), "0.00"
        return r + 2

    r = month_block(4, f"Current Month - {cur_start:%B %Y} (through {today:%m/%d/%Y})", SHEET_CUR, B["cur_start"], B["cur_end"], cur_start)
    r = month_block(r, f"Prior Month - {prior_start:%B %Y}", SHEET_PRI, B["prior_start"], B["prior_end"], prior_start)

    # By week: one row per developer per week.
    weeks, w = [], monday(prior_start)
    while w <= today:
        weeks.append(w)
        w += dt.timedelta(days=7)
    ws.cell(r, 1, "By Week").font = Font(bold=True, size=12)
    r += 1
    header(ws, r, ["Developer"] + PROJECTS + ["Total"])
    ws.row_dimensions[r].height = 32
    hdr = r
    r += 1
    band_fill = PatternFill("solid", fgColor="E0EDE8")
    last_col = ncols + 2
    for wk in reversed(weeks):
        band = r
        c = ws.cell(band, 1, wk)
        c.number_format = '"Week of "mm/dd/yyyy'
        c.alignment = Alignment(horizontal="left")
        for col in range(1, last_col + 1):
            ws.cell(band, col).fill = band_fill
            ws.cell(band, col).font = Font(bold=True)
        r += 1
        first = r
        for dev in DEVELOPERS:
            ws.cell(r, 1, dev).alignment = Alignment(indent=1)
            wref = f"$A${band}"
            for i in range(ncols):
                col = get_column_letter(2 + i)
                gen = "+".join(
                    f'SUMIFS(\'{sh}\'!$I:$I,\'{sh}\'!$A:$A,$A{r},\'{sh}\'!$D:$D,{col}${hdr},\'{sh}\'!$C:$C,{wref})'
                    for sh in (SHEET_CUR, SHEET_PRI))
                edt = (f"SUMIFS({SHEET_EDITS}!$D:$D,{SHEET_EDITS}!$A:$A,$A{r},{SHEET_EDITS}!$C:$C,{col}${hdr},"
                       f"{SHEET_EDITS}!$G:$G,{wref})")
                ws.cell(r, 2 + i, f"={gen}+{edt}").number_format = HOURS_FMT
            ws.cell(r, 2 + ncols, f"=SUM(B{r}:{get_column_letter(1 + ncols)}{r})").number_format = "0.00"
            r += 1
        # Week total goes on the band row so each week is one tidy block.
        for i in range(ncols + 1):
            col = get_column_letter(2 + i)
            cell = ws.cell(band, 2 + i, f"=SUM({col}{first}:{col}{r - 1})")
            cell.number_format = HOURS_FMT if i < ncols else "0.00"
        r += 1
    widths(ws, [54] + [13] * ncols + [9])
    ws.freeze_panes = "B4"
    return ws


def read_edits(path, keep_from):
    """Return (kept, report). report = {"read": n, "expired": [...], "skipped": [...], "warnings": [...]}.

    Rows are never dropped silently: expired rows (older than the prior month) are expected; skipped rows
    (missing or unreadable Developer/Date/Hours) are not, and warnings flag rows that are kept but will not
    add up in Summary (unknown developer or project)."""
    report = {"read": 0, "expired": [], "skipped": [], "warnings": []}
    if not path.exists():
        return [], report
    wb = load_workbook(path, data_only=True)
    if SHEET_EDITS not in wb.sheetnames:
        return [], report
    kept = []
    ws = wb[SHEET_EDITS]
    # Earlier layout: Developer, Date, Project, Hours, Note, Week of (no "On top" column).
    old_layout = str(ws.cell(1, 5).value or "").strip().lower().startswith("note")
    for rownum, row in enumerate(ws.iter_rows(min_row=2, max_col=7, values_only=True), 2):
        dev, day, proj, hrs = row[:4]
        top, note = ("", row[4]) if old_layout else (row[4], row[5])
        # Column G is a formula, so only A-F decide whether a row has content.
        shown = [v for v in (row[:4] + (top, note)) if v not in (None, "")]
        if not shown:
            continue
        report["read"] += 1
        shown_day = day.strftime("%m/%d/%Y") if isinstance(day, (dt.date, dt.datetime)) else (day if day is not None else "?")
        label = f"row {rownum}: {dev or '?'} | {shown_day} | {proj or '?'} | {hrs if hrs is not None else '?'} h"
        missing = [n for n, v in (("Developer", dev), ("Date", day), ("Hours", hrs)) if v in (None, "")]
        if missing:
            report["skipped"].append(f"{label}: missing {', '.join(missing)}")
            continue
        if isinstance(day, dt.datetime):
            day = day.date()
        if not isinstance(day, dt.date):
            report["skipped"].append(f"{label}: Date is not a date")
            continue
        if day < keep_from:
            report["expired"].append(f"{label}: older than {keep_from:%m/%d/%Y}")
            continue
        if not isinstance(hrs, (int, float)):
            report["warnings"].append(f"{label}: Hours is not a number, so it will not add up")
        if dev not in DEVELOPERS:
            report["warnings"].append(f"{label}: Developer not in the drop-down, so Summary will not count it")
        if proj and proj not in PROJECTS:
            report["warnings"].append(f"{label}: Project not in the drop-down, so Summary will not count it")
        kept.append((dev, day, proj or "", hrs, top or "", note or ""))
    return kept, report


def log_edits(report, kept, history, today):
    """Print what happened to every Edits row, and append a line to the history log (if given)."""
    print(f"  Edits tab: {report['read']} row(s) read, {len(kept)} kept, {len(report['expired'])} expired, "
          f"{len(report['skipped'])} skipped")
    for kind in ("skipped", "warnings", "expired"):
        for line in report[kind]:
            print(f"    {kind.upper()} {line}")
    if not history:
        return
    history = Path(history)
    previous = None
    if history.exists():
        for line in reversed(history.read_text(encoding="utf-8").splitlines()):
            m = re.search(r"kept=(\d+)", line)
            if m and not line.startswith(" "):
                previous = int(m.group(1))
                break
    # Rows that expired this run are an expected drop (month rollover); anything beyond that is not.
    if previous is not None and len(kept) + len(report["expired"]) < previous:
        print(f"    NOTE: Edits has {previous - len(kept) - len(report['expired'])} fewer row(s) than the last run ({previous} kept). "
              f"If nobody deleted them, restore the earlier version in SharePoint Version History.")
    stamp = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    lines = [f"{stamp} read={report['read']} kept={len(kept)} expired={len(report['expired'])} "
             f"skipped={len(report['skipped'])} warnings={len(report['warnings'])}"]
    lines += [f"  {kind} {x}" for kind in ("skipped", "warnings", "expired") for x in report[kind]]
    with history.open("a", encoding="utf-8") as fh:
        fh.write("\n".join(lines) + "\n")


def main():
    here = Path(__file__).resolve()
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--out-folder", required=True, help="Folder that holds Hours Report.xlsx (the synced Developer Time folder).")
    ap.add_argument("--repos-root", default=str(here.parents[1]), help="Folder holding the repo clones (default: the folder that holds this repo).")
    ap.add_argument("--today", help="Override today (YYYY-MM-DD), for testing.")
    ap.add_argument("--history", help="File that gets one appended line per run with the Edits row counts, "
                                      "plus any skipped rows (kept outside the synced folder).")
    args = ap.parse_args()

    today = dt.date.fromisoformat(args.today) if args.today else dt.date.today()
    cur_start, prior_start = month_start(today), prior_month_start(today)
    if today.year > HOLIDAYS_KNOWN_THROUGH:
        print(f"WARNING: no company holidays configured for {today.year}; add them to HOLIDAYS.", file=sys.stderr)

    out_dir = Path(args.out_folder)
    if not out_dir.is_dir():
        raise SystemExit(f"Output folder not found: {out_dir}")
    target = out_dir / WORKBOOK_NAME

    kept_edits, edits_report = read_edits(target, prior_start)
    per_day, non_working = gather(Path(args.repos_root), prior_start, today)

    wb = Workbook()
    wb.remove(wb.active)
    month_sheet(wb, SHEET_CUR, month_rows(per_day, cur_start, today))
    month_sheet(wb, SHEET_PRI, month_rows(per_day, prior_start, cur_start - dt.timedelta(days=1)))
    edits_sheet(wb, kept_edits)
    summary_sheet(wb, prior_start, cur_start, today)
    wb.move_sheet(SHEET_EDITS, offset=0)
    wb._sheets = [wb[n] for n in (SHEET_SUMMARY, SHEET_CUR, SHEET_PRI, SHEET_EDITS)]
    wb.active = 0

    # Build outside the synced folder, then overwrite the existing file IN PLACE (as Copy-Item -Force does
    # for the Pouch Client guides). A temp file plus rename inside the synced folder made OneDrive lose
    # track of the workbook, so changes stopped reaching SharePoint.
    with tempfile.TemporaryDirectory() as tmpdir:
        tmp = Path(tmpdir) / WORKBOOK_NAME
        wb.save(tmp)
        shutil.copyfile(tmp, target)
    flagged = sum(1 for dev in DEVELOPERS for d in working_days(prior_start, today) if (dev, d) not in per_day)
    print(f"Wrote {target}")
    print(f"  edits kept: {len(kept_edits)}; working days with no commits: {flagged}; "
          f"commits on weekends/holidays not counted: {non_working}")
    log_edits(edits_report, kept_edits, args.history, today)


if __name__ == "__main__":
    main()
