# 0003: Automatic activity reports for every workbook

- **Status:** Accepted
- **Date:** 2026-12-13

## Context
Owners won't mark every sheet that matters, and the sheet that matters is often one nobody
thought of (e.g. a salary sheet handed to a clerk). Zayn must notice manipulation of
**existing** data in any workbook, without setup, while staying quiet about ordinary work
such as filling in a blank sheet.

## Decision
Track every workbook from open to close (`Activity/ActivityTracker`):

1. **Baseline on first sight.** When a sheet becomes active, remember its existing contents
   (values and formulas). Lazy: only sheets the user actually views, captured before they can
   type. Sheets over 100,000 cells: counts only.
2. **Classify each edit against the baseline.** Empty → value is data entry (counted, never
   reported). Changing, clearing or overwriting existing content is a finding.
3. **Report once per session, at close**, in business language using the column header and
   row label ("Net Pay for John Moyo: 450 → 650 (+44%)"). Net change per cell, so
   "changed then changed back" is caught.
4. **Risk score → level.** Base risk by kind (formula overwritten / changed back = 5,
   formula edited = 3, modified / cleared = 2, bulk = 4, sheet removed = 4), +2 for money
   headers, +2 for changes of 20%+, +1 outside 06:00–20:00. Max ≥5 Alert, ≥2 Review,
   otherwise Info.
5. **Saved or not** is read from the file's timestamp on disk, not from Excel.
6. **Who sees it:** the owner's dashboard only. Clerks never see reports (Debug builds show
   them on screen for development).
7. **Values are recorded** for changed existing cells in any workbook. Staff must be told
   monitoring is on; owners will be able to exclude folders from the dashboard.

`ZAYN_` protected ranges (Protect cells) remain for instant, per-edit alerts.

## Consequences
- ✅ Zero setup: the salary-sheet scenario is covered automatically.
- ✅ Quiet by default: blank sheets and new entries never raise findings.
- ❌ Excel-DNA's AutoClose isn't guaranteed to run when Excel exits, so sessions open at exit
  may be lost until step 7 persists session state to the journal.
- ❌ Values from personal files on work PCs may be captured; needs a staff notice and the
  folder-exclusion setting.
