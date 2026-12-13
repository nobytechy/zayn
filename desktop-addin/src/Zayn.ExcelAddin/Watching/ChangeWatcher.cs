using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using ExcelDna.Integration;
using Zayn.ExcelAddin.Diagnostics;
using Zayn.ExcelAddin.Excel;

namespace Zayn.ExcelAddin.Watching;

/// <summary>
/// Watches every range whose name starts with ZAYN_ and records anything that could hide a loss.
/// </summary>
/// <remarks>
/// Two layers, because Excel's own change event can be switched off or bypassed:
///
/// 1. LIVE: Excel's SheetChange event tells us the moment a watched cell is edited. We compare
///    with our snapshot to get the "before" value, which Excel doesn't give us.
///
/// 2. RECONCILIATION: every 2 minutes (and whenever a workbook is re-activated) we re-read all
///    watched cells, the watch definitions themselves, and the settings that can hide numbers,
///    then compare with the snapshot. Anything that differs but was never reported live is
///    recorded as Unreported: the signature of a macro running with events disabled.
///
/// Threading: everything here runs on Excel's main thread (events, QueueAsMacro, ribbon), so
/// no locks are needed. The timer thread only *queues* work; it never touches Excel.
///
/// See docs/threat-model.md for the full list of manipulations and how each is covered.
/// </remarks>
internal static class ChangeWatcher
{
    public const string Prefix = "ZAYN_";

    private const int MaxCellsPerWorkbook = 20_000;
    private const int MaxDetailedPerEvent = 50;
    private const int RecentLimit = 200;
    private const int ExcelRows = 1_048_576;
    private const int ExcelColumns = 16_384;
    private static readonly TimeSpan ScanInterval = TimeSpan.FromMinutes(2);

    private static readonly Dictionary<string, BookState> Books = new(StringComparer.OrdinalIgnoreCase);
    private static readonly List<ChangeRecord> Recent = new();
    private static Timer? _timer;

    /// <summary>Raised for every recorded change. Step 7's journal subscribes to this.</summary>
    public static event Action<ChangeRecord>? Recorded;

    /// <summary>Raised when the ribbon status should be redrawn.</summary>
    public static event Action? StatusChanged;

    public static int ActiveWatchedRanges { get; private set; }

    public static int ChangesThisSession { get; private set; }

    public static IReadOnlyList<ChangeRecord> RecentChanges => Recent;

    // ───────────────────────────── lifecycle ─────────────────────────────

    /// <summary>Call on Excel's main thread (from QueueAsMacro).</summary>
    public static void Start()
    {
        // Each layer starts independently: if live events can't be hooked, the reconciliation
        // scan must still run. Two layers only protect us if one failing doesn't stop the other.
        try
        {
            ExcelEvents.Connect();
        }
        catch (Exception ex)
        {
            Log.Error("Could not hook Excel events; relying on reconciliation scans only", ex);
        }

        _timer = new Timer(_ => ExcelAsyncUtil.QueueAsMacro(SafeReconcile), null, ScanInterval, ScanInterval);
        SafeReconcile();
        Log.Info("Change watcher started");
    }

    /// <summary>Checks all open workbooks right now (main thread), e.g. when the user clicks the status button.</summary>
    public static void RefreshNow() => SafeReconcile();

    public static void Stop()
    {
        _timer?.Dispose();
        _timer = null;
        ExcelEvents.Disconnect();
        Log.Info("Change watcher stopped");
    }

    // ───────────────────────────── Excel events ─────────────────────────────

    public static void OnWorkbookActivate(object workbook)
    {
        // Rule for event handlers: never throw back into Excel.
        try
        {
            // The event sink owns and releases `workbook`; we must not release it here.
            using var com = new ComScope();
            Reconcile(com, workbook);
            UpdateActiveCount(com);
        }
        catch (Exception ex)
        {
            Log.Error("WorkbookActivate handling failed", ex);
        }
    }

    public static void OnSheetChange(object sheetObject, object targetObject)
    {
        try
        {
            // The event sink owns and releases sheetObject/targetObject; we must not release them.
            using var com = new ComScope();
            dynamic sheet = sheetObject;
            dynamic target = targetObject;

            var wb = com.Track(sheet.Parent);
            string book = wb.FullName;
            string sheetName = sheet.Name;

            if (!Books.TryGetValue(book, out var state))
            {
                // First time we see this workbook and it's already changing: take the baseline now.
                Books[book] = Capture(com, (object)wb);
                return;
            }

            var rows = com.Track(target.Rows);
            var columns = com.Track(target.Columns);
            int rowCount = rows.Count;
            int columnCount = columns.Count;
            string targetAddress = ((string)target.Address).Replace("$", string.Empty);
            var structural = rowCount >= ExcelRows || columnCount >= ExcelColumns;

            var changes = new List<ChangeRecord>();
            dynamic app = ExcelDnaUtil.Application;

            foreach (var watched in ReadWatched(com, (object)wb))
            {
                if (watched.Range == null)
                {
                    continue;
                }

                dynamic watchedRange = watched.Range;
                var watchedSheet = com.Track(watchedRange.Worksheet);
                if (!string.Equals((string)watchedSheet.Name, sheetName, StringComparison.OrdinalIgnoreCase))
                {
                    continue;   // Intersect across different sheets throws, so check first
                }

                var hit = com.Track(app.Intersect(targetObject, watched.Range));
                if (hit == null || structural)
                {
                    if (hit != null)
                    {
                        changes.Add(NewRecord(ChangeKind.Structural, book, sheetName, targetAddress,
                            watched.Name, $"{rowCount} rows × {columnCount} columns", string.Empty));
                    }

                    continue;
                }

                var fresh = new Dictionary<string, CellState>(StringComparer.OrdinalIgnoreCase);
                var budget = MaxCellsPerWorkbook;
                // `!` = "I know this isn't null": we `continue`d above when hit was null, but the
                // compiler can't follow null checks through `dynamic`, so we state it explicitly.
                ReadCells(com, (object)hit!, fresh, ref budget);

                foreach (var pair in fresh)
                {
                    state.Cells.TryGetValue(pair.Key, out var before);
                    if (before != null && !Differs(before, pair.Value))
                    {
                        continue;
                    }

                    var address = pair.Key.Substring(pair.Key.IndexOf('!') + 1);
                    changes.Add(NewRecord(ChangeKind.Cell, book, sheetName, address, watched.Name,
                        before?.Value ?? "(unknown)", pair.Value.Value,
                        before?.Formula ?? "(unknown)", pair.Value.Formula));
                    state.Cells[pair.Key] = pair.Value;
                }
            }

            if (structural && changes.Count > 0)
            {
                // Rows/columns shifted: every address moved, so re-take the whole baseline.
                Books[book] = Capture(com, (object)wb);
                EmitAll(changes.Take(1));
            }
            else if (changes.Count > MaxDetailedPerEvent)
            {
                EmitAll(new[]
                {
                    NewRecord(ChangeKind.Bulk, book, sheetName, targetAddress,
                        string.Join(",", changes.Select(c => c.RangeName).Distinct()),
                        string.Empty, $"{changes.Count} watched cells changed at once"),
                });
            }
            else
            {
                EmitAll(changes);
            }
        }
        catch (Exception ex)
        {
            Log.Error("SheetChange handling failed", ex);
        }
    }

    // ───────────────────────────── reconciliation ─────────────────────────────

    private static void SafeReconcile()
    {
        try
        {
            ReconcileOpenWorkbooks();

            // Same 2-minute heartbeat also finishes activity sessions for workbooks that closed
            // without a deactivate event we could act on.
            Activity.ActivityTracker.CheckForClosedWorkbooks();
        }
        catch (COMException ex) when (ExcelBusy.IsBusy(ex))
        {
            Log.Debug("Excel busy; reconciliation postponed to next interval");
        }
        catch (Exception ex)
        {
            Log.Error("Reconciliation failed", ex);
        }
    }

    private static void ReconcileOpenWorkbooks()
    {
        using var com = new ComScope();
        dynamic app = ExcelDnaUtil.Application;
        var workbooks = com.Track(app.Workbooks);
        int count = workbooks.Count;
        for (var i = 1; i <= count; i++)
        {
            Reconcile(com, (object)com.Track(workbooks.Item(i)));
        }

        UpdateActiveCount(com);
    }

    /// <summary>
    /// Re-reads a workbook and records every difference from the snapshot that wasn't reported
    /// live. The first time we see a workbook this just takes the baseline.
    /// </summary>
    private static void Reconcile(ComScope com, object workbook)
    {
        dynamic wb = workbook;
        string book = wb.FullName;
        var fresh = Capture(com, workbook);

        if (!Books.TryGetValue(book, out var old))
        {
            Books[book] = fresh;
            if (fresh.Definitions.Count > 0)
            {
                Log.Info($"Baseline taken: {fresh.Definitions.Count} watched ranges, {fresh.Cells.Count} cells");
            }

            return;
        }

        var records = new List<ChangeRecord>();

        foreach (var name in old.Definitions.Keys.Union(fresh.Definitions.Keys, StringComparer.OrdinalIgnoreCase))
        {
            old.Definitions.TryGetValue(name, out var was);
            fresh.Definitions.TryGetValue(name, out var now);
            if (!string.Equals(was, now, StringComparison.Ordinal))
            {
                records.Add(NewRecord(ChangeKind.WatchDefinition, book, string.Empty, name, name,
                    was ?? "(did not exist)", now ?? "(deleted)"));
            }
        }

        foreach (var pair in fresh.Cells)
        {
            if (old.Cells.TryGetValue(pair.Key, out var before) && Differs(before, pair.Value))
            {
                var bang = pair.Key.IndexOf('!');
                records.Add(NewRecord(ChangeKind.Unreported, book, pair.Key.Substring(0, bang),
                    pair.Key.Substring(bang + 1), string.Empty,
                    before.Value, pair.Value.Value, before.Formula, pair.Value.Formula));
            }
        }

        foreach (var pair in fresh.Checks)
        {
            if (old.Checks.TryGetValue(pair.Key, out var was) && !string.Equals(was, pair.Value, StringComparison.Ordinal))
            {
                records.Add(NewRecord(ChangeKind.Setting, book, string.Empty, pair.Key, string.Empty, was, pair.Value));
            }
        }

        if (fresh.Truncated && !old.Truncated)
        {
            records.Add(NewRecord(ChangeKind.Setting, book, string.Empty, "Zayn|WatchedCells", string.Empty,
                "within limit", $"over {MaxCellsPerWorkbook} cells: only the first are watched"));
        }

        Books[book] = fresh;

        if (records.Count > MaxDetailedPerEvent)
        {
            var unreported = records.Count(r => r.Kind == ChangeKind.Unreported);
            records = records.Where(r => r.Kind != ChangeKind.Unreported).ToList();
            records.Add(NewRecord(ChangeKind.Bulk, book, string.Empty, "(several)", string.Empty,
                string.Empty, $"{unreported} watched cells changed without Excel reporting it"));
        }

        EmitAll(records);
    }

    // ───────────────────────────── reading Excel ─────────────────────────────

    private sealed record CellState(string Value, string Formula);

    private sealed class BookState
    {
        public Dictionary<string, CellState> Cells { get; } = new(StringComparer.OrdinalIgnoreCase);

        public Dictionary<string, string> Definitions { get; } = new(StringComparer.OrdinalIgnoreCase);

        public Dictionary<string, string> Checks { get; } = new(StringComparer.OrdinalIgnoreCase);

        public bool Truncated { get; set; }
    }

    private readonly record struct Watched(string Name, string RefersTo, object? Range);

    /// <summary>A formula cell's value changes whenever its inputs change, so we compare only its formula.</summary>
    private static bool Differs(CellState before, CellState after)
    {
        if (!string.Equals(before.Formula, after.Formula, StringComparison.Ordinal))
        {
            return true;
        }

        var isFormula = after.Formula.StartsWith("=", StringComparison.Ordinal);
        return !isFormula && !string.Equals(before.Value, after.Value, StringComparison.Ordinal);
    }

    private static BookState Capture(ComScope com, object workbook)
    {
        dynamic wb = workbook;
        dynamic app = ExcelDnaUtil.Application;
        var state = new BookState();
        var budget = MaxCellsPerWorkbook;
        var watchedSheets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (var watched in ReadWatched(com, workbook))
        {
            state.Definitions[watched.Name] = watched.RefersTo;
            if (watched.Range == null)
            {
                continue;
            }

            dynamic range = watched.Range;
            var sheet = com.Track(range.Worksheet);
            watchedSheets.Add((string)sheet.Name);

            if (!ReadCells(com, watched.Range, state.Cells, ref budget))
            {
                state.Truncated = true;
            }

            ReadAppearance(com, watched.Range, watched.Name, state.Checks);
        }

        if (state.Definitions.Count == 0)
        {
            return state;   // nothing watched in this workbook: skip the setting checks
        }

        state.Checks["Excel|Events enabled"] = Text((object)app.EnableEvents);
        state.Checks["Excel|Calculation"] = CalculationText((object)app.Calculation);
        state.Checks["Workbook|Structure protected"] = Text((object)wb.ProtectStructure);

        var sheets = com.Track(wb.Worksheets);
        foreach (var sheetName in watchedSheets)
        {
            var sheet = com.Track(sheets.Item(sheetName));
            state.Checks[$"Sheet {sheetName}|Protected"] = Text((object)sheet.ProtectContents);
            state.Checks[$"Sheet {sheetName}|Visibility"] = VisibilityText((object)sheet.Visible);
        }

        return state;
    }

    private static List<Watched> ReadWatched(ComScope com, object workbook)
    {
        dynamic wb = workbook;
        var list = new List<Watched>();
        var names = com.Track(wb.Names);
        int count = names.Count;
        for (var i = 1; i <= count; i++)
        {
            var name = com.Track(names.Item(i));
            string fullName = name.Name;                       // "ZAYN_Cash" or "Sheet1!ZAYN_Cash"
            var shortName = fullName.Substring(fullName.LastIndexOf('!') + 1);
            if (!shortName.StartsWith(Prefix, StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            string refersTo = name.RefersTo;                   // "=Sheet1!$B$2:$B$40"
            object? range = null;
            try
            {
                range = com.Track(name.RefersToRange);
            }
            catch (Exception)
            {
                // Read-only probe, so any failure means "not a usable range":
                // #REF! (its sheet or cells were deleted) or not a range at all. The definition
                // is still recorded, so a broken watch shows up as a WatchDefinition change.
            }

            list.Add(new Watched(fullName, refersTo, range));
        }

        return list;
    }

    /// <returns>false if the cell budget ran out before the whole range was read.</returns>
    private static bool ReadCells(ComScope com, object rangeObject, Dictionary<string, CellState> into, ref int budget)
    {
        dynamic range = rangeObject;
        var sheet = com.Track(range.Worksheet);
        string sheetName = sheet.Name;
        var areas = com.Track(range.Areas);                     // "B2:B9,D2:D9" has two areas
        int areaCount = areas.Count;

        for (var a = 1; a <= areaCount; a++)
        {
            var area = com.Track(areas.Item(a));
            int firstRow = area.Row;
            int firstColumn = area.Column;
            object? values = area.Value2;                       // bulk read: one call for the whole area
            object? formulas = area.Formula;

            if (values is object[,] valueGrid && formulas is object[,] formulaGrid)
            {
                int rowBase = valueGrid.GetLowerBound(0), columnBase = valueGrid.GetLowerBound(1);
                for (var r = rowBase; r <= valueGrid.GetUpperBound(0); r++)
                {
                    for (var c = columnBase; c <= valueGrid.GetUpperBound(1); c++)
                    {
                        if (budget-- <= 0)
                        {
                            return false;
                        }

                        var key = sheetName + "!" + CellText.Address(firstRow + r - rowBase, firstColumn + c - columnBase);
                        into[key] = new CellState(CellText.FromValue2(valueGrid[r, c]), CellText.FromValue2(formulaGrid[r, c]));
                    }
                }
            }
            else
            {
                if (budget-- <= 0)
                {
                    return false;
                }

                into[sheetName + "!" + CellText.Address(firstRow, firstColumn)] =
                    new CellState(CellText.FromValue2(values), CellText.FromValue2(formulas));
            }
        }

        return true;
    }

    /// <summary>
    /// Settings that can make a number invisible or misleading without changing it:
    /// a ";;;" number format, white-on-white font, or hidden rows/columns.
    /// Excel reports these per range, and "mixed" when cells differ.
    /// </summary>
    private static void ReadAppearance(ComScope com, object rangeObject, string name, Dictionary<string, string> into)
    {
        dynamic range = rangeObject;
        into[$"{name}|Number format"] = Text((object)range.NumberFormat);

        var font = com.Track(range.Font);
        into[$"{name}|Font colour"] = Text((object)font.Color);

        var entireRows = com.Track(range.EntireRow);
        into[$"{name}|Rows hidden"] = Text((object)entireRows.Hidden);

        var entireColumns = com.Track(range.EntireColumn);
        into[$"{name}|Columns hidden"] = Text((object)entireColumns.Hidden);
    }

    // ───────────────────────────── helpers ─────────────────────────────

    /// <summary>COM returns DBNull when a property is "mixed" across the cells of a range.</summary>
    private static string Text(object? value) => value switch
    {
        null => "(empty)",
        DBNull => "(mixed)",
        bool b => b ? "yes" : "no",
        _ => Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty,
    };

    private static string CalculationText(object value) => Convert.ToInt32(value, CultureInfo.InvariantCulture) switch
    {
        -4105 => "automatic",
        -4135 => "MANUAL (totals may be stale)",
        2 => "automatic except tables",
        var other => other.ToString(CultureInfo.InvariantCulture),
    };

    private static string VisibilityText(object value) => Convert.ToInt32(value, CultureInfo.InvariantCulture) switch
    {
        -1 => "visible",
        0 => "hidden",
        2 => "VERY HIDDEN (only visible from the VBA editor)",
        var other => other.ToString(CultureInfo.InvariantCulture),
    };

    private static void UpdateActiveCount(ComScope com)
    {
        dynamic app = ExcelDnaUtil.Application;
        var wb = com.Track(app.ActiveWorkbook);
        var count = 0;
        if (wb != null)
        {
            string book = wb.FullName;
            if (Books.TryGetValue(book, out var state))
            {
                count = state.Definitions.Count;
            }
        }

        ActiveWatchedRanges = count;
        StatusChanged?.Invoke();
    }

    private static ChangeRecord NewRecord(
        ChangeKind kind, string book, string sheet, string address, string rangeName,
        string before, string after, string beforeFormula = "", string afterFormula = "") =>
        new(kind, DateTimeOffset.Now, book, sheet, address, rangeName, before, after,
            beforeFormula, afterFormula, Environment.UserName, Environment.MachineName);

    private static void EmitAll(IEnumerable<ChangeRecord> records)
    {
        var any = false;
        foreach (var record in records)
        {
            any = true;
            Recent.Add(record);
            if (Recent.Count > RecentLimit)
            {
                Recent.RemoveAt(0);
            }

            // A newly protected range is recorded (it's part of the audit trail: who started
            // watching what, when) but isn't an alert, so it doesn't turn the button amber.
            var isNewWatch = record.Kind == ChangeKind.WatchDefinition && record.Before == "(did not exist)";
            if (!isNewWatch)
            {
                ChangesThisSession++;
            }

            // Privacy rule: the log says WHAT KIND of change happened, never the values.
            Log.Info($"Recorded {record.Kind}" + (record.FormulaReplacedByValue ? " (formula replaced by value)" : string.Empty));

            try
            {
                Recorded?.Invoke(record);
            }
            catch (Exception ex)
            {
                Log.Error("A change subscriber failed", ex);
            }
        }

        if (any)
        {
            StatusChanged?.Invoke();
        }
    }
}
