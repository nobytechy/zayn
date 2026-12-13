# Zayn desktop add-in (Excel 2013 → Microsoft 365, Windows)

C# · .NET Framework 4.8 · [Excel-DNA](https://excel-dna.net)

## Build

From the repo root:

```powershell
dotnet build Zayn.slnx
```

Output goes to `desktop-addin/src/Zayn.ExcelAddin/bin/Debug/net48/`. Excel-DNA produces
two add-in files, one per Excel bitness:

| File | Load it in |
|---|---|
| `Zayn.ExcelAddin-AddIn64.xll` | 64-bit Excel |
| `Zayn.ExcelAddin-AddIn.xll` | 32-bit Excel |

Check your Excel: File → Account → About Excel.

## Test

```
dotnet test Zayn.slnx
```

Runs 200+ checks of Zayn's logic in a few seconds, without Excel: questions → exact totals,
dates, spelling, edits that must ask first, and attacks on the evidence journal (edited lines,
deleted lines, a crash mid-write). Run before every commit; a failing test means something
that used to work is broken. Add a test whenever you fix a bug, so it can't come back.

## Run in Excel (development)

1. Close Excel completely.
2. Double-click the `.xll` that matches your Excel bitness (or Excel: File → Options →
   Add-ins → Manage: Excel Add-ins → Go… → Browse…).
3. If Excel asks, choose **Enable this add-in for this session only**. (Unsigned
   development builds always ask; production builds will be code-signed.)
4. Opening an `.xll` starts Excel with no workbook. Press **Ctrl+N** for a blank one.
5. In any cell: `=ZAYN.HELLO("Noby")` → `Hello Noby, from Zayn`
   and `=ZAYN.VERSION()` → the version from the `.csproj`.
6. The **Zayn** tab appears first on the ribbon (right after File) with two buttons:
   **Ask Zayn** opens the chat beside the sheet; **Help** holds WhatsApp support, Protect
   selected cells, About this workbook and Open logs.

If the Zayn tab doesn't appear: File → Options → Advanced → General → tick
**Show add-in user interface errors**, reload the add-in, and read the error Excel shows.

Rebuilding while Excel has the add-in loaded fails ("file in use"). Close Excel first.

## Structure

```
desktop-addin/
├─ tests/Zayn.ExcelAddin.Tests/   automated tests (xUnit v3): `dotnet test`
└─ src/Zayn.ExcelAddin/
   ├─ Zayn.ExcelAddin.csproj   project: framework, packages, version
   ├─ AddIn.cs                 lifecycle: AutoOpen / AutoClose, safety nets
   ├─ AppInfo.cs               version and bitness, reported consistently
   ├─ Functions.cs             worksheet functions (=ZAYN.*)
   ├─ Excel/                   the ONLY place that talks COM to Excel
   │  ├─ ComScope.cs           tracks and releases every COM object we obtain
   │  ├─ ExcelBusy.cs          recognises "Excel is busy" errors
   │  ├─ WorkbookInspector.cs  reads workbook facts into plain .NET values
   │  ├─ ExcelEvents.cs        hooks Excel's SheetChange / WorkbookActivate events
   │  └─ CellText.cs           culture-independent text for values and addresses
   ├─ Activity/
   │  ├─ ActivityTracker.cs    follows every workbook open → close (ADR 0003)
   │  ├─ ChangeClassifier.cs   judges changes → findings + risk (live and recovered alike)
   │  ├─ FileSnapshots.cs      file fingerprints: "changed while Zayn wasn't watching" (ADR 0004)
   │  ├─ Recovery.cs           rebuilds reports of sessions an earlier Excel never closed
   │  ├─ WorkbookIdentity.cs   permanent ID inside each workbook; copies and Save As (ADR 0005)
   │  └─ SessionReport.cs      findings, risk levels, plain-language report
   ├─ Evidence/
   │  ├─ JournalStore.cs       append-only, HMAC-chained journal on disk (ADR 0004)
   │  ├─ Journal.cs            start/verify/write; DPAPI key; registry head copy
   │  └─ Sync.cs               pairing + background sync to the owner's dashboard (ADR 0006)
   ├─ Smart/
   │  ├─ Assistant.cs          routes chat messages to skills (AI brain next)
   │  ├─ ColumnProfiler.cs     what each column means; what kind of sheet this is
   │  ├─ PhoneTools.cs         Zimbabwe numbers: check, find repeats, format to 263
   │  ├─ EditCommands.cs       "change A3 to 300", "change 50 to 3.5"
   │  ├─ SheetEditor.cs        the ONLY writer: preview, confirm, undo, attribution
   │  ├─ SheetLanguage.cs      the sheet's own words: column names + values → meaning
   │  ├─ Fuzzy.cs              typo tolerance (edit distance): Masasa → Msasa
   │  ├─ DateWords.cs          "this week", "November", 13/12/2026 (day first), per day/week/month
   │  ├─ BrainClient.cs        asks the backend's AI for a plan (background thread)
   │  ├─ SheetReader.cs        active sheet → Grid (3 bulk COM reads, shared by skills)
   │  ├─ SheetChecker.cs       "Check my sheet": deterministic mistake finder (+ how to fix each)
   │  ├─ SheetFixer.cs         "Fix my sheet": safe fixes after yes; the rest explained
   │  ├─ NumberChecks.cs       totals that don't add up, row maths, slips, odd prices, impossible values, stock variance
   │  ├─ Reconciler.cs         "compare with Cash": two sheets matched by day/branch, short and over
   │  ├─ Comparer.cs           this week vs last week, Msasa vs Avondale, "why did sales drop?"
   │  ├─ Insights.cs           "summarise this sheet": what an analyst would tell the owner first
   │  ├─ FunctionGuide.cs      offline guide to ~90 Excel functions: plain words, example, versions, tips
   │  ├─ FormulaExplainer.cs   "explain D6": a formula in plain words + the traps it falls into
   │  ├─ Builder.cs            summary sheets, charts, lookup columns, calculated columns, total rows (live formulas)
   │  ├─ Answers.cs            short answers: details after a marker, shown on "how?"
   │  ├─ Decisions.cs          what if, which needs attention, what to reorder
   │  ├─ Suggestions.cs        buttons and "what can you do?" that fit the sheet
   │  ├─ Layout.cs             finds the real table on messy sheets: titles, blank rows, several tables, report-style columns
   │  └─ QueryEngine.cs        plans + exact calculations (+ the matching Excel formula)
   ├─ Polyfills/               lets modern C# compile on .NET Framework 4.8
   ├─ Watching/
   │  ├─ ChangeRecord.cs       one observed change (plain data)
   │  └─ ChangeWatcher.cs      live events + 2-minute reconciliation of ZAYN_ ranges
   ├─ Diagnostics/Log.cs       file logger (see docs/decisions/0002)
   ├─ Resources/zayn-logo.png  logo, embedded into the DLL (placeholder; replace freely)
   └─ Ui/
      ├─ ZaynRibbon.cs         the Zayn ribbon tab and its buttons
      ├─ TaskPaneManager.cs    one side panel per workbook window
      ├─ ZaynPane.cs           the chat panel: header, chips, conversation, input
      ├─ ChatView.cs           owner-drawn chat: names + times, formatted answers, Copy, thinking
      ├─ ChatHeader.cs         painted brand bar with live status (DPI-safe)
      └─ Brand.cs              colours, fonts, logo in one place
```

## Logs

`%LOCALAPPDATA%\Zayn\logs\zayn-YYYYMMDD.log` (ribbon: Zayn → Help → **Open logs**).
One file per day, kept 14 days. Debug builds log more detail than Release builds.
Logs never contain cell contents, only actions, addresses and errors.

## COM rules (read before touching Excel/)

1. Every COM object you ask Excel for goes through `ComScope.Track()` and is released.
2. No "two dots": `wb.Worksheets.Count` hides an object you can't release. One step at a time.
3. Never release `ExcelDnaUtil.Application`; Excel-DNA owns it.
4. COM objects never leave `Excel/`: return plain .NET values (records, strings, numbers).
5. Call COM only on Excel's main thread.
6. "Excel is busy" (`ExcelBusy.IsBusy`) is normal: tell the user, or retry later. Never crash.

Leak test: close Excel, then check Task Manager → Details. `EXCEL.EXE` must disappear within
a few seconds. If it stays, something wasn't released.

## Watching cells

Name any range with a name starting `ZAYN_` (Name Box → `ZAYN_Cash` → Enter). Zayn records
edits, formula overwrites, structural changes and the settings that can hide numbers.
The ribbon's status button shows **Not watching / Watching / N changes**.
Full list of covered manipulations: [`docs/threat-model.md`](../docs/threat-model.md).

## Activity reports (every workbook, no setup)

When any workbook closes, Zayn summarises changes to data that **already existed** when it
was opened: modified, cleared, formulas overwritten, changed-then-changed-back, rows and
sheets removed, and whether the file was saved. Filling in blank cells is normal data entry
and is only counted. Debug builds show the report on screen; release builds send it to the
owner only.
