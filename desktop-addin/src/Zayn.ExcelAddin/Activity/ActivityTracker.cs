using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using ExcelDna.Integration;
using Zayn.ExcelAddin.Diagnostics;
using Zayn.ExcelAddin.Excel;

namespace Zayn.ExcelAddin.Activity;

/// <summary>
/// Follows every workbook from open to close, with no setup by the owner, and produces one
/// plain-language report per workbook session. See docs/decisions/0003.
/// </summary>
/// <remarks>
/// The key idea: compare against what was ALREADY THERE.
/// - When a sheet is first shown, we remember its existing contents (the baseline). This is
///   lazy and cheap: users can only edit the sheet in front of them, and we capture it the
///   moment it becomes active, before they can type.
/// - Every edit is classified against that baseline: filling an empty cell is normal data
///   entry; changing, clearing or overwriting something that existed is reportable.
/// - When the workbook closes, we summarise the whole session: net changes per cell
///   (including "changed then changed back"), structure changes, and whether it was saved.
///
/// Sessions are keyed by the workbook window's handle, which survives "Save As" (a file
/// name doesn't). Everything runs on Excel's main thread.
/// </remarks>
internal static class ActivityTracker
{
    private const int MaxCellsPerSheet = 100_000;   // larger sheets: counts only, to keep Excel fast
    private const int MaxCellsPerEdit = 5_000;      // larger edits: summarised as one bulk finding
    private const int MaxFindingsInReport = 50;
    private const int ExcelRows = 1_048_576;
    private const int ExcelColumns = 16_384;
    private const int WorkdayStartHour = 6;
    private const int WorkdayEndHour = 20;

    // Column headers containing these words get extra weight: changes there move money.
    private static readonly string[] MoneyWords =
    {
        "salary", "salaries", "pay", "wage", "net", "gross", "cash", "amount", "total", "balance",
        "price", "cost", "rate", "bank", "account", "deduction", "allowance", "bonus", "commission",
        "payment", "paid", "owed", "debt", "loan", "stock", "qty", "quantity", "value", "sales",
        "revenue", "expense", "float", "till", "banked", "variance",
    };

    private static readonly Dictionary<long, Session> Sessions = new();

    /// <summary>Raised once per finished workbook session. Step 7's journal subscribes to this.</summary>
    public static event Action<SessionReport>? Reported;

    // ───────────────────────────── lifecycle ─────────────────────────────

    /// <summary>Start following every workbook that's already open. Main thread.</summary>
    public static void Start()
    {
        using var com = new ComScope();
        dynamic app = ExcelDnaUtil.Application;
        var workbooks = com.Track(app.Workbooks);
        int count = workbooks.Count;
        for (var i = 1; i <= count; i++)
        {
            SeeWorkbook(com, (object)com.Track(workbooks.Item(i)));
        }

        Log.Info($"Activity tracking started ({Sessions.Count} workbooks open)");
    }

    /// <summary>Excel is unloading Zayn: report every session still open.</summary>
    public static void FinishAll()
    {
        foreach (var session in Sessions.Values.ToList())
        {
            Finish(session);
        }

        Sessions.Clear();
    }

    // ───────────────────────────── Excel events ─────────────────────────────
    // The event sink owns the COM arguments and releases them; we never release them here.

    public static void OnWorkbookSeen(object workbook)
    {
        try
        {
            using var com = new ComScope();
            SeeWorkbook(com, workbook);
        }
        catch (Exception ex)
        {
            Log.Error("Activity: workbook handling failed", ex);
        }
    }

    public static void OnSheetActivate(object sheetObject)
    {
        try
        {
            using var com = new ComScope();
            dynamic sheet = sheetObject;
            var session = Ensure(com, (object)com.Track(sheet.Parent));
            if (session == null)
            {
                return;
            }

            string name = sheet.Name;
            session.CurrentSheets.Add(name);
            if (!session.Baselines.ContainsKey(name))
            {
                var baseline = CaptureSheet(com, sheetObject);
                if (baseline != null)
                {
                    session.Baselines[name] = baseline;
                }
            }
        }
        catch (Exception ex)
        {
            Log.Error("Activity: sheet activate handling failed", ex);
        }
    }

    public static void OnSheetChange(object sheetObject, object targetObject)
    {
        try
        {
            using var com = new ComScope();
            dynamic sheet = sheetObject;
            dynamic target = targetObject;
            var session = Ensure(com, (object)com.Track(sheet.Parent));
            if (session == null)
            {
                return;
            }

            string sheetName = sheet.Name;
            if (!session.Baselines.TryGetValue(sheetName, out var baseline))
            {
                // Rare (e.g. a macro editing a sheet that was never shown). The edit already
                // happened, so its "before" is lost; from now on this sheet is tracked normally.
                baseline = CaptureSheet(com, sheetObject) ?? new Baseline();
                session.Baselines[sheetName] = baseline;
            }

            var areas = com.Track(target.Areas);
            int areaCount = areas.Count;
            for (var a = 1; a <= areaCount; a++)
            {
                var area = com.Track(areas.Item(a));
                var rows = com.Track(area.Rows);
                var columns = com.Track(area.Columns);
                int rowCount = rows.Count;
                int columnCount = columns.Count;
                int firstRow = area.Row;
                int firstColumn = area.Column;
                string address = ((string)area.Address).Replace("$", string.Empty);

                if (rowCount >= ExcelRows || columnCount >= ExcelColumns)
                {
                    // Whole rows/columns inserted or deleted: every address below/right moved.
                    session.Structural.Add(new Finding(FindingKind.RowsOrColumns, sheetName, address,
                        string.Empty, string.Empty, string.Empty, string.Empty, 3));
                    baseline = CaptureSheet(com, sheetObject) ?? baseline;
                    session.Baselines[sheetName] = baseline;
                    continue;
                }

                var cells = (long)rowCount * columnCount;
                if (cells > MaxCellsPerEdit)
                {
                    var existing = baseline.Cells.Keys.Count(k => Inside(k, firstRow, firstColumn, rowCount, columnCount));
                    if (existing > 0)
                    {
                        session.Structural.Add(new Finding(FindingKind.BulkChange, sheetName, address,
                            string.Empty, string.Empty, string.Empty,
                            $"{existing} existing cells overwritten or cleared at once", 4));
                    }

                    session.Untracked += (int)Math.Min(cells, int.MaxValue);
                    continue;
                }

                // Lambdas capture variables, so give them non-nullable copies the compiler can trust.
                Session current = session;
                var currentBaseline = baseline;
                ReadGrid((object)area, (r, c, now) => Record(current, currentBaseline, sheetName, r, c, now));
            }
        }
        catch (Exception ex)
        {
            Log.Error("Activity: change handling failed", ex);
        }
    }

    /// <summary>
    /// Reports every session whose workbook is no longer open. Called when a workbook is
    /// deactivated (via QueueAsMacro, so a closing workbook is gone by then) and on the
    /// 2-minute timer.
    /// </summary>
    public static void CheckForClosedWorkbooks()
    {
        try
        {
            using var com = new ComScope();
            dynamic app = ExcelDnaUtil.Application;
            var open = new HashSet<long>();
            var workbooks = com.Track(app.Workbooks);
            int count = workbooks.Count;
            for (var i = 1; i <= count; i++)
            {
                var workbook = (object)com.Track(workbooks.Item(i));
                var session = Ensure(com, workbook);
                if (session != null)
                {
                    open.Add(session.Key);
                    RefreshSheetNames(com, workbook, session);
                }
            }

            foreach (var key in Sessions.Keys.Where(k => !open.Contains(k)).ToList())
            {
                Finish(Sessions[key]);
                Sessions.Remove(key);
            }
        }
        catch (COMException ex) when (ExcelBusy.IsBusy(ex))
        {
            Log.Debug("Excel busy; closed-workbook check postponed");
        }
        catch (Exception ex)
        {
            Log.Error("Activity: closed-workbook check failed", ex);
        }
    }

    // ───────────────────────────── sessions ─────────────────────────────

    private sealed record Cell(string Value, string Formula)
    {
        public static readonly Cell Blank = new(string.Empty, string.Empty);

        public bool IsBlank => Value.Length == 0 && Formula.Length == 0;

        public bool IsFormula => Formula.StartsWith("=", StringComparison.Ordinal);

        /// <summary>What a person would recognise: the formula for formula cells, else the value.</summary>
        public string Shown => IsFormula ? Formula : Value;
    }

    private sealed class Baseline
    {
        public Dictionary<long, Cell> Cells { get; } = new();   // non-blank cells only

        public int FirstRow { get; set; } = 1;

        public int FirstColumn { get; set; } = 1;

        public bool TooLarge { get; set; }
    }

    private sealed class CellHistory
    {
        public CellHistory(string sheet, int row, int column, Cell initial)
        {
            Sheet = sheet;
            Row = row;
            Column = column;
            Initial = initial;
        }

        public string Sheet { get; }

        public int Row { get; }

        public int Column { get; }

        public Cell Initial { get; }

        public List<Cell> Values { get; } = new();

        /// <summary>At least one change to this cell was written by Zayn (the user asked in the chat).</summary>
        public bool ViaZayn { get; set; }

        public Cell Last => Values.Count > 0 ? Values[Values.Count - 1] : Initial;
    }

    private sealed class Session
    {
        public Session(long key) => Key = key;

        public long Key { get; }

        public string Name { get; set; } = string.Empty;

        public string? FullPath { get; set; }

        public DateTimeOffset OpenedAt { get; } = DateTimeOffset.Now;

        public DateTime? FileTimeAtOpen { get; set; }

        public Dictionary<string, Baseline> Baselines { get; } = new(StringComparer.OrdinalIgnoreCase);

        public Dictionary<string, CellHistory> History { get; } = new(StringComparer.OrdinalIgnoreCase);

        public List<Finding> Structural { get; } = new();

        public HashSet<string> SheetsAtOpen { get; } = new(StringComparer.OrdinalIgnoreCase);

        public HashSet<string> CurrentSheets { get; set; } = new(StringComparer.OrdinalIgnoreCase);

        public int Untracked { get; set; }
    }

    private static void SeeWorkbook(ComScope com, object workbook)
    {
        var session = Ensure(com, workbook);
        if (session == null)
        {
            return;
        }

        // Capture the sheet that's showing right now, before the user can type in it.
        dynamic wb = workbook;
        object? active = null;
        try
        {
            active = com.Track(wb.ActiveSheet);
        }
        catch (Exception)
        {
            // No active sheet (e.g. workbook still loading); SheetActivate will catch up.
        }

        if (active == null)
        {
            return;
        }

        string name = ((dynamic)active).Name;
        if (!session.Baselines.ContainsKey(name))
        {
            var baseline = CaptureSheet(com, active);
            if (baseline != null)
            {
                session.Baselines[name] = baseline;
            }
        }
    }

    /// <returns>The session for this workbook (created on first sight), or null for add-in workbooks.</returns>
    private static Session? Ensure(ComScope com, object workbook)
    {
        dynamic wb = workbook;
        if ((bool)wb.IsAddin)
        {
            return null;
        }

        var windows = com.Track(wb.Windows);
        int windowCount = windows.Count;
        if (windowCount == 0)
        {
            return null;
        }

        var window = com.Track(windows.Item(1));
        long key = (long)window.Hwnd;
        string name = wb.Name;
        string path = wb.Path;
        string fullName = wb.FullName;

        if (Sessions.TryGetValue(key, out var existing))
        {
            existing.Name = name;                                  // follows "Save As"
            existing.FullPath = path.Length == 0 ? null : fullName;
            return existing;
        }

        var session = new Session(key)
        {
            Name = name,
            FullPath = path.Length == 0 ? null : fullName,
        };
        session.FileTimeAtOpen = FileTime(session.FullPath);
        RefreshSheetNames(com, workbook, session);
        session.SheetsAtOpen.UnionWith(session.CurrentSheets);

        Sessions[key] = session;
        Log.Debug("Activity: session started");
        return session;
    }

    private static void RefreshSheetNames(ComScope com, object workbook, Session session)
    {
        dynamic wb = workbook;
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var sheets = com.Track(wb.Worksheets);
        int count = sheets.Count;
        for (var i = 1; i <= count; i++)
        {
            var sheet = com.Track(sheets.Item(i));
            names.Add((string)sheet.Name);
        }

        session.CurrentSheets = names;
    }

    private static void Record(Session session, Baseline baseline, string sheet, int row, int column, Cell now)
    {
        var key = sheet + "|" + Position(row, column).ToString(CultureInfo.InvariantCulture);
        if (!session.History.TryGetValue(key, out var history))
        {
            if (baseline.TooLarge)
            {
                session.Untracked++;
                return;
            }

            var initial = baseline.Cells.TryGetValue(Position(row, column), out var known) ? known : Cell.Blank;
            history = new CellHistory(sheet, row, column, initial);
            session.History[key] = history;
        }

        if (history.Last != now)   // records compare by value
        {
            history.Values.Add(now);
            if (Smart.SheetEditor.IsWriting)
            {
                history.ViaZayn = true;
            }
        }
    }

    // ───────────────────────────── the report ─────────────────────────────

    private static void Finish(Session session)
    {
        var closedAt = DateTimeOffset.Now;
        var findings = new List<Finding>(session.Structural);
        int newEntries = 0, temporaryEntries = 0;

        foreach (var h in session.History.Values)
        {
            var initial = h.Initial;
            var final = h.Last;

            if (initial.IsBlank)
            {
                // Filling an empty cell is ordinary data entry, never a finding.
                if (!final.IsBlank)
                {
                    newEntries++;
                }
                else if (h.Values.Any(v => !v.IsBlank))
                {
                    temporaryEntries++;
                }

                continue;
            }

            if (final == initial)
            {
                var middle = h.Values.FirstOrDefault(v => v != initial);
                if (middle != null)
                {
                    findings.Add(Make(session, h, FindingKind.ChangedBack, initial.Shown, middle.Shown, 5));
                }

                continue;
            }

            if (initial.IsFormula && !final.IsFormula && !final.IsBlank)
            {
                findings.Add(Make(session, h, FindingKind.FormulaOverwritten, initial.Formula, final.Value, 5));
            }
            else if (final.IsBlank)
            {
                findings.Add(Make(session, h, FindingKind.Cleared, initial.Shown, string.Empty, 2));
            }
            else if (initial.IsFormula && final.IsFormula)
            {
                findings.Add(Make(session, h, FindingKind.FormulaEdited, initial.Formula, final.Formula, 3));
            }
            else
            {
                findings.Add(Make(session, h, FindingKind.Modified, initial.Shown, final.Shown, 2));
            }
        }

        foreach (var removed in session.SheetsAtOpen.Where(s => !session.CurrentSheets.Contains(s)))
        {
            findings.Add(new Finding(FindingKind.SheetRemoved, removed, string.Empty,
                string.Empty, string.Empty, string.Empty, string.Empty, 4));
        }

        if (OutsideWorkHours(session.OpenedAt) || OutsideWorkHours(closedAt))
        {
            findings = findings.Select(f => f with { Risk = f.Risk + 1 }).ToList();
        }

        var noActivity = findings.Count == 0 && newEntries == 0 && temporaryEntries == 0 && session.Untracked == 0;
        if (noActivity)
        {
            Log.Debug("Activity: session closed with no edits (viewed only)");
            return;
        }

        var ordered = findings.OrderByDescending(f => f.Risk).ToList();
        var report = new SessionReport(
            SessionReport.LevelFor(ordered),
            session.Name,
            session.FullPath == null ? null : Path.GetDirectoryName(session.FullPath),
            session.OpenedAt,
            closedAt,
            Environment.UserName,
            Environment.MachineName,
            SaveStatus(session),
            newEntries,
            temporaryEntries,
            session.Untracked,
            ordered.Count,
            ordered.Take(MaxFindingsInReport).ToList());

        // Privacy rule: the log gets the shape of the report, never names or values.
        Log.Info($"Session report: {report.Level}, {report.FindingsTotal} findings, {newEntries} new entries");

        try
        {
            Reported?.Invoke(report);
        }
        catch (Exception ex)
        {
            Log.Error("A report subscriber failed", ex);
        }
    }

    private static Finding Make(Session session, CellHistory h, FindingKind kind, string before, string after, int baseRisk)
    {
        var (header, rowLabel) = Context(session, h);
        var risk = baseRisk;

        if (IsMoneyHeader(header))
        {
            risk += 2;
        }

        if (kind == FindingKind.Modified && Finding.PercentChange(before, after) is double pct && Math.Abs(pct) >= 20)
        {
            risk += 2;
        }

        return new Finding(kind, h.Sheet, CellText.Address(h.Row, h.Column), header, rowLabel, before, after, risk, h.ViaZayn);
    }

    /// <summary>
    /// The "smart" part: find the column header above and the row label to the left, so the
    /// report says "Net Pay for John Moyo" instead of "C14". Uses the baseline, i.e. the sheet
    /// as it was when opened, so a clerk can't relabel rows to disguise what they changed.
    /// </summary>
    private static (string Header, string RowLabel) Context(Session session, CellHistory h)
    {
        if (!session.Baselines.TryGetValue(h.Sheet, out var b) || b.TooLarge)
        {
            return (string.Empty, string.Empty);
        }

        var header = string.Empty;
        for (var row = b.FirstRow; row < h.Row && row <= b.FirstRow + 9; row++)
        {
            if (b.Cells.TryGetValue(Position(row, h.Column), out var cell) && IsLabel(cell))
            {
                header = Shorten(cell.Value);
                break;
            }
        }

        var rowLabel = string.Empty;
        for (var column = b.FirstColumn; column < h.Column && column <= b.FirstColumn + 5; column++)
        {
            if (b.Cells.TryGetValue(Position(h.Row, column), out var cell) && IsLabel(cell))
            {
                rowLabel = Shorten(cell.Value);
                break;
            }
        }

        return (header, rowLabel);
    }

    // ───────────────────────────── helpers ─────────────────────────────

    private static Baseline? CaptureSheet(ComScope com, object sheetObject)
    {
        dynamic sheet = sheetObject;
        object used;
        try
        {
            used = com.Track(sheet.UsedRange);
        }
        catch (Exception)
        {
            return null;   // chart sheets have no cells
        }

        dynamic range = used;
        var rows = com.Track(range.Rows);
        var columns = com.Track(range.Columns);
        int rowCount = rows.Count;
        int columnCount = columns.Count;
        int firstRow = range.Row;
        int firstColumn = range.Column;

        var baseline = new Baseline { FirstRow = firstRow, FirstColumn = firstColumn };
        if ((long)rowCount * columnCount > MaxCellsPerSheet)
        {
            baseline.TooLarge = true;
            Log.Info("Activity: large sheet, counting changes only");
            return baseline;
        }

        ReadGrid(used, (r, c, cell) =>
        {
            if (!cell.IsBlank)
            {
                baseline.Cells[Position(r, c)] = cell;
            }
        });
        return baseline;
    }

    /// <summary>Reads a single-area range in one bulk call and visits every cell.</summary>
    private static void ReadGrid(object rangeObject, Action<int, int, Cell> visit)
    {
        dynamic range = rangeObject;
        int firstRow = range.Row;
        int firstColumn = range.Column;
        object? values = range.Value2;
        object? formulas = range.Formula;

        if (values is object[,] v && formulas is object[,] f)
        {
            int rowBase = v.GetLowerBound(0), columnBase = v.GetLowerBound(1);
            for (var r = rowBase; r <= v.GetUpperBound(0); r++)
            {
                for (var c = columnBase; c <= v.GetUpperBound(1); c++)
                {
                    visit(firstRow + r - rowBase, firstColumn + c - columnBase,
                        new Cell(CellText.FromValue2(v[r, c]), CellText.FromValue2(f[r, c])));
                }
            }
        }
        else
        {
            visit(firstRow, firstColumn, new Cell(CellText.FromValue2(values), CellText.FromValue2(formulas)));
        }
    }

    private static long Position(int row, int column) => (long)row * ExcelColumns + column;

    private static bool Inside(long position, int firstRow, int firstColumn, int rows, int columns)
    {
        var row = (int)(position / ExcelColumns);
        var column = (int)(position % ExcelColumns);
        return row >= firstRow && row < firstRow + rows && column >= firstColumn && column < firstColumn + columns;
    }

    private static bool IsLabel(Cell cell) =>
        !cell.IsFormula && cell.Value.Trim().Length > 0 &&
        !double.TryParse(cell.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out _);

    private static string Shorten(string text)
    {
        var t = text.Trim();
        return t.Length > 40 ? t.Substring(0, 40) + "…" : t;
    }

    private static bool IsMoneyHeader(string header)
    {
        var h = header.ToLowerInvariant();
        return h.Length > 0 && MoneyWords.Any(h.Contains);
    }

    private static bool OutsideWorkHours(DateTimeOffset time) =>
        time.Hour < WorkdayStartHour || time.Hour >= WorkdayEndHour;

    private static DateTime? FileTime(string? path)
    {
        try
        {
            return path != null && File.Exists(path) ? File.GetLastWriteTimeUtc(path) : null;
        }
        catch (Exception)
        {
            return null;
        }
    }

    /// <summary>Compares the file on disk with when it was opened: saved, or closed without saving?</summary>
    private static string SaveStatus(Session session)
    {
        if (session.FullPath == null)
        {
            return "never saved";
        }

        if (session.FullPath.StartsWith("http", StringComparison.OrdinalIgnoreCase))
        {
            return "cloud file (save not checked)";
        }

        var now = FileTime(session.FullPath);
        if (now == null)
        {
            return "file no longer exists";
        }

        return session.FileTimeAtOpen == null || now > session.FileTimeAtOpen
            ? "saved"
            : "closed WITHOUT saving";
    }
}
