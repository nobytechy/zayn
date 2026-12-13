# Zayn threat model: how a spreadsheet can be manipulated to hide a loss

A living document. Every new manipulation idea goes in here **before** we decide whether
and how to handle it. Status: ✅ covered · 🟡 partial · 🔜 planned (step) · ⛔ out of reach
for an add-in (with the mitigation we offer instead).

Two levels of coverage:
- **Every workbook, automatically** (`Activity/`, ADR 0003): changes to *existing* data are
  summarised per session when the workbook closes, with before → after values.
- **Protected ranges** (`ZAYN_…`, via *Protect cells*): instant alerts per edit, plus the
  settings checks below. "Watched" below means inside such a range.

## 1. Changing the numbers

| # | Manipulation | How Zayn sees it | Status |
|---|---|---|---|
| 1.1 | Type a new value over a watched cell | Live `SheetChange` + snapshot gives before/after, who, when | ✅ step 6 |
| 1.2 | Replace a formula with a typed number (fake total) | `FormulaReplacedByValue` flag on the record | ✅ step 6 |
| 1.3 | Edit a formula to skip rows (`=SUM(B2:B40)` → `=SUM(B2:B39)`) | Formula text compared, not just value | ✅ step 6 |
| 1.4 | Point a formula at a different or hidden cell | Formula text changes → recorded | ✅ step 6 |
| 1.5 | Change an *unwatched* input that feeds a watched total | Total's formula unchanged, so not flagged; value change visible on dashboard trend | 🟡 advise watching inputs too; backend compares totals over time (step 8) |
| 1.6 | Paste / fill / clear a block | One **Bulk** record with the count | ✅ step 6 |
| 1.7 | Sort a watched range (moves amounts between rows/people) | Many cell changes → **Bulk** | ✅ step 6 |
| 1.8 | Find & Replace across a sheet | Fires change events → Cell/Bulk | ✅ step 6 |
| 1.9 | Change, then Undo to cover tracks | Undo fires a change too; both recorded | ✅ step 6 |
| 1.9b | Change a value, print / send it, change it back | Session report: **changed back** finding (Alert) | ✅ activity |
| 1.12 | Edit existing data in a workbook nobody protected (e.g. salaries) | Session report on close, header + row label context | ✅ activity |
| 1.13 | Delete a whole sheet of data | Session report: **sheet removed** | ✅ activity |
| 1.14 | Make edits, then close without saving (after printing) | Save status read from the file on disk: "closed WITHOUT saving" | ✅ activity |
| 1.10 | Many small edits instead of one big one | Each recorded; backend rules look at frequency and sums | 🔜 backend rules |
| 1.15 | Misspell a name so a row escapes a filter or total ("Masasa" instead of "Msasa") | Check my sheet: possible misspelling / typed differently / extra spaces | ✅ check |
| 1.16 | Shorten a SUM range so the last rows drop out of the total | "Total in E14 leaves out 3 rows: 82 missing" → fix extends the range | ✅ check |
| 1.17 | Type a total instead of a formula (and make it smaller) | Typed total compared with the rows above → fix puts =SUM back | ✅ check |
| 1.18 | Change one row's amount so Sales ≠ Qty × Price | Row rule learned from the other rows → odd rows listed, fixed with a formula | ✅ check |
| 1.19 | Sell at a lower price than everyone else (discount, or pocketing the difference) | "Different prices for the same item": owner decides ("use the usual prices") | ✅ check |
| 1.21 | Bank less cash than was sold | "compare with Sales": every day short or over, with the SUMIFS check to keep in Excel | ✅ reconcile |
| 1.22 | Stock going missing (sold but not rung up, taken) | Opening + Received − Sold vs the count, valued at cost | ✅ check |
| 1.20 | Shrink a total with a negative amount, or record sales on a wrong date | Negative values / future dates / dates far from the rest | ✅ check |
| 1.11 | Backdated rows inserted into a closed period | Recorded as edits; "closed period" rules on dashboard | 🔜 backend rules |

## 2. Hiding numbers without changing them

| # | Manipulation | How Zayn sees it | Status |
|---|---|---|---|
| 2.1 | Number format `;;;` (cell looks empty) | Reconciliation compares watched range **number format** | 🟡 step 6 (per range; "mixed" when cells differ) |
| 2.2 | White font on white background | Reconciliation compares **font colour** | 🟡 step 6 (per range) |
| 2.3 | Hide rows / columns inside a watched range | Reconciliation compares **hidden rows/columns** | ✅ step 6 |
| 2.4 | Hide or "very hide" the sheet | Sheet **visibility** check | ✅ step 6 |
| 2.5 | Filter rows out so totals in view look different | Not yet detected | 🔜 add `AutoFilter` state check |
| 2.6 | Conditional formatting that hides values | Not yet detected | 🔜 later check |
| 2.7 | Switch calculation to **Manual** so totals stay stale | **Calculation mode** check | ✅ step 6 |

## 3. Changing the structure

| # | Manipulation | How Zayn sees it | Status |
|---|---|---|---|
| 3.1 | Delete or insert rows/columns through watched data | **Structural** record, then re-baseline | ✅ step 6 |
| 3.2 | Delete the sheet holding watched cells | Watch range becomes `#REF!` → **WatchDefinition** | ✅ step 6 |
| 3.3 | Rename the sheet | Named range follows automatically; addresses stay valid | ✅ |
| 3.4 | Copy data to a new sheet and keep working there | Old watch shows no activity; dashboard "watched range went quiet" | 🔜 backend rule |
| 3.6 | Copy the whole FILE (or Save As) and keep working in the copy | Workbook ID travels with the file: "Saved as a new file" / "This file is a copy of …" in the report; dashboard follows the ID | ✅ workbook ID · 🔜 dashboard |
| 3.5 | Remove workbook / sheet protection | **Protection** checks | ✅ step 6 |

## 4. Evading the monitor itself

| # | Manipulation | How Zayn sees it | Status |
|---|---|---|---|
| 4.1 | Delete or shrink a `ZAYN_` name (Name Manager) | **WatchDefinition** record: before/after definition | ✅ step 6 |
| 4.2 | Macro sets `Application.EnableEvents = False`, then edits | Live events stop, but reconciliation finds **Unreported** changes and records the **Events enabled** setting | ✅ step 6 |
| 4.3 | Edit the file with Zayn not loaded (disable add-in, another PC, Excel on phone, LibreOffice, Python) | File SHA-256 + cell snapshot compared on next open → every changed cell "while Zayn wasn't watching" | ✅ journal (files Zayn saw close on this PC) |
| 4.4 | Delete or edit Zayn's local journal | HMAC chain + registry head copy locally; the server re-checks every line it receives, so a changed line, a gap or a restarted chain is an alert on the dashboard | ✅ local · ✅ cloud anchor |
| 4.5 | Change the PC clock | Sequence numbers in the signed chain + the server's own receive time on every line | ✅ sync |
| 4.11 | Edit Zayn's saved fingerprint of a file to hide an outside change | Encrypted (DPAPI): any edit makes it unreadable → "Zayn's record of this file was edited" (Alert) | ✅ journal |
| 4.6 | Stay offline to delay reporting | Records wait in the journal and sync when back online; the dashboard flags PCs quiet for over a day | ✅ sync |
| 4.7 | Uninstall / disable Zayn, or kill Excel | Kill Excel: report rebuilt from the journal at next start ("closed abnormally"). Disable/uninstall: heartbeat missing on dashboard | ✅ kill · ✅ heartbeat (quiet PCs on the dashboard) |
| 4.10 | Close Excel itself straight after editing | Every edit is journaled as it happens; the report is finished on close or rebuilt at next start | ✅ journal |
| 4.8 | Edit between two reconciliation scans, then change it back | Live events still catch both edits; only an events-off macro that restores within 2 min escapes | 🟡 shorter scan interval for high-risk clients |
| 4.9 | Save As a new file and abandon the watched one | Same workbook ID + `saved-as` journal entry; new file keeps the `ZAYN_` names → watched | ✅ workbook ID |

## 5. Outside Excel's reach

| # | Manipulation | Mitigation | Status |
|---|---|---|---|
| 5.1 | Replace the whole file with an older copy | Fingerprint mismatch on next open → every rolled-back cell listed | ✅ journal · 🔜 cross-PC in step 8 |
| 5.2 | Shared login: can't tell which person edited | Zayn records Windows user + PC; recommend one login per person | ⛔ advise client |
| 5.3 | Fraud in a system that feeds Excel (POS, bank export) | Out of scope for the add-in; future Zayn ERP/POS | ⛔ roadmap |
| 5.4 | Over 20,000 watched cells per workbook | Cap recorded as a Setting change; advise narrower ranges | 🟡 |

## Design principles

1. **Two independent layers.** Live events (fast, detailed) plus periodic reconciliation
   (catches what events miss). Defeating one doesn't defeat the other.
2. **Absence is evidence.** A watch that disappears, events that stop, a PC that stops
   syncing: each is recorded or flagged, never silently ignored.
3. **Record, don't block.** Zayn never prevents edits (that would break real work and push
   people to bypass it). It records them and lets the owner judge.
4. **Values stay private.** Logs hold actions only; values live in the journal and are sent
   only to the owner's dashboard.
