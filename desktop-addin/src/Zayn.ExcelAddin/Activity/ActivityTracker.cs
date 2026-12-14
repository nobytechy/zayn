using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using ExcelDna.Integration;
using Zayn.ExcelAddin.Diagnostics;
using Zayn.ExcelAddin.Evidence;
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
///
/// Evidence (docs/decisions/0004): every edit is ALSO written to the journal the moment it
/// happens, so a report can be rebuilt even if Excel is killed before the workbook closes. And
/// when a workbook closes, its contents are fingerprinted, so the next time it opens Zayn can
/// list what changed while it wasn't watching.
/// </remarks>
internal static class ActivityTracker
{
    private const int MaxCellsPerSheet = 100_000;   // larger sheets: counts only, to keep Excel fast
    private const int MaxCellsPerEdit = 5_000;      // larger edits: summarised as one bulk finding
    private const int MaxFindingsInReport = 50;
    private const int ExcelRows = 1_048_576;
    private const int ExcelColumns = 16_384;
    private const int MaxOutsideFindings = 200;
    private const int MaxJournalText = 500;

    private static readonly Dictionary<long, Session> Sessions = new();

    /// <summary>Raised once per finished workbook session (live or rebuilt after a crash).</summary>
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

            var journal = new List<IDictionary<string, object?>>();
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
                    AddStructural(session, journal, new Finding(FindingKind.RowsOrColumns, sheetName, address,
                        string.Empty, string.Empty, string.Empty, string.Empty, 3));
                    session.Restructured.Add(sheetName);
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
                        AddStructural(session, journal, new Finding(FindingKind.BulkChange, sheetName, address,
                            string.Empty, string.Empty, string.Empty,
                            $"{existing} existing cells overwritten or cleared at once", 4));
                    }

                    session.Untracked += (int)Math.Min(cells, int.MaxValue);
                    continue;
                }

                // Lambdas capture variables, so give them non-nullable copies the compiler can trust.
                Session current = session;
                var currentBaseline = baseline;
                ReadGrid((object)area, (r, c, now) => Record(current, currentBaseline, sheetName, r, c, now, journal));
            }

            Journal.Write(journal);   // one disk write per change event, however many cells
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

    private sealed class Baseline
    {
        public Dictionary<long, CellState> Cells { get; } = new();   // non-blank cells only

        public int FirstRow { get; set; } = 1;

        public int FirstColumn { get; set; } = 1;

        public bool TooLarge { get; set; }
    }

    private sealed class CellHistory
    {
        public CellHistory(string sheet, int row, int column, CellState initial, string header, string rowLabel)
        {
            Sheet = sheet;
            Row = row;
            Column = column;
            Initial = initial;
            Header = header;
            RowLabel = rowLabel;
        }

        public string Sheet { get; }

        public int Row { get; }

        public int Column { get; }

        public CellState Initial { get; }

        /// <summary>Column header and row label, read from the sheet as it was when opened.</summary>
        public string Header { get; }

        public string RowLabel { get; }

        public List<CellState> Values { get; } = new();

        /// <summary>When each value was typed (UTC), to know which of them a save put on disk.</summary>
        public List<DateTime> Times { get; } = new();

        /// <summary>At least one change to this cell was written by Zayn (the user asked in the chat).</summary>
        public bool ViaZayn { get; set; }

        public CellState Last => Values.Count > 0 ? Values[Values.Count - 1] : Initial;

        /// <summary>The value the file on disk holds, given when it was last written.</summary>
        public CellState OnDiskAt(DateTime? fileTimeUtc)
        {
            var onDisk = Initial;
            for (var i = 0; i < Values.Count && fileTimeUtc != null; i++)
            {
                if (Times[i] <= fileTimeUtc)
                {
                    onDisk = Values[i];
                }
            }

            return onDisk;
        }

        public CellStory ToStory() =>
            new(Sheet, CellText.Address(Row, Column), Header, RowLabel, Initial, Values, ViaZayn);
    }

    private sealed class Session
    {
        public Session(long key) => Key = key;

        public long Key { get; }

        /// <summary>Ties this session's journal entries together.</summary>
        public string Id { get; } = Guid.NewGuid().ToString("N");

        /// <summary>The workbook's permanent ID (travels with the file). See <see cref="WorkbookIdentity"/>.</summary>
        public string WorkbookId { get; set; } = string.Empty;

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

        /// <summary>Sheets whose rows/columns moved this session: their fingerprint can't be trusted.</summary>
        public HashSet<string> Restructured { get; } = new(StringComparer.OrdinalIgnoreCase);

        /// <summary>The fingerprint from the last time this file closed (sheets not seen now are carried over).</summary>
        public FileSnapshot? Previous { get; set; }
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
            var newPath = path.Length == 0 ? null : fullName;
            if (newPath != null && !string.Equals(newPath, existing.FullPath, StringComparison.OrdinalIgnoreCase))
            {
                SavedAs(existing, newPath, name);
            }

            existing.Name = name;                                  // follows "Save As"
            existing.FullPath = newPath;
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

        var identity = WorkbookIdentity.Establish(com, workbook, session.FullPath);
        session.WorkbookId = identity.Id;

        Sessions[key] = session;
        Log.Debug("Activity: session started");
        Journal.Write(Journal.Entry("session-start",
            ("session", session.Id),
            ("workbookId", identity.Id),
            ("idSource", identity.Source.ToString()),
            ("workbook", session.Name),
            ("path", session.FullPath),
            ("user", Environment.UserName),
            ("machine", Environment.MachineName),
            ("pid", Journal.ProcessId),
            ("pstart", Journal.ProcessStarted)));

        if (identity.CopyOf != null)
        {
            var journal = new List<IDictionary<string, object?>>();
            AddStructural(session, journal, new Finding(FindingKind.CopyOf, session.Name, string.Empty, string.Empty, string.Empty,
                identity.CopyOf, session.FullPath ?? string.Empty, 1));
            Journal.Write(journal);
        }

        try
        {
            CheckOutsideChanges(com, workbook, session);
        }
        catch (Exception ex)
        {
            Log.Error("Activity: outside-change check failed", ex);
        }

        return session;
    }

    /// <summary>
    /// Was this file changed since Zayn last saw it close? If so, list every cell that differs.
    /// Runs as the workbook opens, before anyone can type.
    /// </summary>
    private static void CheckOutsideChanges(ComScope com, object workbook, Session session)
    {
        if (!FileSnapshots.IsLocalFile(session.FullPath))
        {
            return;
        }

        var path = session.FullPath!;
        var (previous, tampered) = FileSnapshots.Load(path);
        var journal = new List<IDictionary<string, object?>>();
        if (tampered)
        {
            AddStructural(session, journal, new Finding(FindingKind.RecordTampered, session.Name, string.Empty, string.Empty,
                string.Empty, string.Empty, "it could not be read, so outside changes can't be checked", 5));
            Journal.Write(journal);
            return;
        }

        session.Previous = previous;
        if (previous == null || FileSnapshots.HashFile(path) is not string hash || hash == previous.FileHash)
        {
            return;   // first time Zayn sees this file, can't read it, or unchanged: nothing to compare
        }

        dynamic wb = workbook;
        var sheets = com.Track(wb.Worksheets);
        var outside = new List<Finding>();
        foreach (var stored in previous.Sheets)
        {
            if (!session.CurrentSheets.Contains(stored.Key))
            {
                outside.Add(new Finding(FindingKind.SheetRemovedOutside, stored.Key, string.Empty, string.Empty,
                    string.Empty, string.Empty, string.Empty, 5));
                continue;
            }

            var baseline = CaptureSheet(com, (object)com.Track(sheets.Item(stored.Key)));
            if (baseline == null || baseline.TooLarge)
            {
                continue;
            }

            session.Baselines[stored.Key] = baseline;
            var positions = new HashSet<long>(baseline.Cells.Keys);
            foreach (var cellKey in stored.Value.Keys)
            {
                var (r, c) = FileSnapshot.Parse(cellKey);
                positions.Add(Position(r, c));
            }

            foreach (var position in positions.OrderBy(p => p))
            {
                var row = (int)(position / ExcelColumns);
                var column = (int)(position % ExcelColumns);
                var before = stored.Value.TryGetValue(FileSnapshot.Key(row, column), out var was) ? was : string.Empty;
                var after = baseline.Cells.TryGetValue(position, out var now) ? now.Shown : string.Empty;
                if (before == after)
                {
                    continue;
                }

                var (header, rowLabel) = Context(baseline, row, column);
                outside.Add(new Finding(FindingKind.ChangedOutside, stored.Key, CellText.Address(row, column), header, rowLabel,
                    before, after, ChangeClassifier.Weigh(FindingKind.ChangedOutside, header, before, after, 4)));
            }
        }

        if (outside.Count == 0)
        {
            return;   // re-saved with the same contents (e.g. opened and saved elsewhere)
        }

        Log.Info($"Activity: {outside.Count} changes made outside Zayn");
        foreach (var finding in outside.OrderByDescending(f => f.Risk).Take(MaxOutsideFindings))
        {
            AddStructural(session, journal, finding);
        }

        if (outside.Count > MaxOutsideFindings)
        {
            AddStructural(session, journal, new Finding(FindingKind.BulkChange, session.Name, string.Empty, string.Empty,
                string.Empty, string.Empty, $"{outside.Count - MaxOutsideFindings} more cells changed while Zayn wasn't watching", 4));
        }

        Journal.Write(journal);
    }

    /// <summary>
    /// The workbook was saved under a new name. Same workbook (same ID), new file; the old file
    /// keeps its old contents. Worth noting: "save a copy and keep working there" is a known way
    /// to leave a clean-looking original behind.
    /// </summary>
    private static void SavedAs(Session session, string newPath, string newName)
    {
        var journal = new List<IDictionary<string, object?>>
        {
            Journal.Entry("saved-as", ("session", session.Id), ("workbookId", session.WorkbookId),
                ("from", session.FullPath), ("to", newPath)),
        };

        if (session.FullPath != null)
        {
            AddStructural(session, journal, new Finding(FindingKind.SavedAs, newName, string.Empty, string.Empty, string.Empty,
                Path.GetFileName(session.FullPath), newName, 1));
        }

        Journal.Write(journal);
        if (session.WorkbookId.Length > 0)
        {
            WorkbookIdentity.Moved(session.WorkbookId, newPath);
        }
    }

    /// <summary>A finding that isn't about one cell's history: kept for the report AND journaled now.</summary>
    private static void AddStructural(Session session, List<IDictionary<string, object?>> journal, Finding finding)
    {
        session.Structural.Add(finding);
        journal.Add(FindingEntry(session.Id, finding));
    }

    internal static Dictionary<string, object?> FindingEntry(string sessionId, Finding f) =>
        Journal.Entry("finding",
            ("session", sessionId),
            ("kind", f.Kind.ToString()),
            ("sheet", f.Sheet),
            ("cell", f.Address),
            ("header", f.Header),
            ("label", f.RowLabel),
            ("from", Clip(f.Before)),
            ("to", Clip(f.After)),
            ("risk", f.Risk));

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

    private static void Record(Session session, Baseline baseline, string sheet, int row, int column, CellState now,
        List<IDictionary<string, object?>> journal)
    {
        var key = sheet + "|" + Position(row, column).ToString(CultureInfo.InvariantCulture);
        var first = false;
        if (!session.History.TryGetValue(key, out var history))
        {
            if (baseline.TooLarge)
            {
                session.Untracked++;
                return;
            }

            var initial = baseline.Cells.TryGetValue(Position(row, column), out var known) ? known : CellState.Blank;
            var (header, rowLabel) = Context(baseline, row, column);
            history = new CellHistory(sheet, row, column, initial, header, rowLabel);
            session.History[key] = history;
            first = true;
        }

        var before = history.Last;
        if (before == now)   // records compare by value
        {
            return;
        }

        history.Values.Add(now);
        history.Times.Add(DateTime.UtcNow);
        var viaZayn = Smart.SheetEditor.IsWriting;
        if (viaZayn)
        {
            history.ViaZayn = true;
        }

        // Header and label only on a cell's first entry: recovery takes them from there.
        journal.Add(Journal.Entry("edit",
            ("session", session.Id),
            ("sheet", sheet),
            ("cell", CellText.Address(row, column)),
            ("from", Clip(before.Shown)),
            ("fromFormula", before.IsFormula ? true : null),
            ("to", Clip(now.Shown)),
            ("toFormula", now.IsFormula ? true : null),
            ("header", first && history.Header.Length > 0 ? history.Header : null),
            ("label", first && history.RowLabel.Length > 0 ? history.RowLabel : null),
            ("viaZayn", viaZayn ? true : null)));
    }

    // ───────────────────────────── the report ─────────────────────────────

    private static void Finish(Session session)
    {
        var closedAt = DateTimeOffset.Now;
        var other = new List<Finding>(session.Structural);
        foreach (var removed in session.SheetsAtOpen.Where(s => !session.CurrentSheets.Contains(s)))
        {
            other.Add(new Finding(FindingKind.SheetRemoved, removed, string.Empty,
                string.Empty, string.Empty, string.Empty, string.Empty, 4));
        }

        var result = ChangeClassifier.Classify(session.History.Values.Select(h => h.ToStory()), other, session.OpenedAt, closedAt);
        var saveStatus = SaveStatus(session);
        SaveSnapshot(session);

        var noActivity = result.Findings.Count == 0 && result.NewEntries == 0 && result.TemporaryEntries == 0 && session.Untracked == 0;
        if (noActivity)
        {
            Log.Debug("Activity: session closed with no edits (viewed only)");
            Journal.Write(Journal.Entry("session-end", ("session", session.Id), ("viewedOnly", true)));
            return;
        }

        var report = new SessionReport(
            SessionReport.LevelFor(result.Findings),
            session.Name,
            session.FullPath == null ? null : Path.GetDirectoryName(session.FullPath),
            session.OpenedAt,
            closedAt,
            Environment.UserName,
            Environment.MachineName,
            saveStatus,
            result.NewEntries,
            result.TemporaryEntries,
            session.Untracked,
            result.Findings.Count,
            result.Findings.Take(MaxFindingsInReport).ToList(),
            session.WorkbookId);

        Publish(report, session.Id, recovered: false);
    }

    /// <summary>Journals the end of a session and hands the report to subscribers.</summary>
    internal static void Publish(SessionReport report, string sessionId, bool recovered)
    {
        // Privacy rule: the log gets the shape of the report, never names or values.
        Log.Info($"Session report{(recovered ? " (rebuilt after crash)" : string.Empty)}: " +
                 $"{report.Level}, {report.FindingsTotal} findings, {report.NewEntries} new entries");

        Journal.Write(Journal.Entry("session-end",
            ("session", sessionId),
            ("workbookId", report.WorkbookId),
            ("recovered", recovered ? true : null),
            ("level", report.Level.ToString()),
            ("findings", report.FindingsTotal),
            ("newEntries", report.NewEntries),
            ("saveStatus", report.SaveStatus),
            ("report", report.ToText())));
        Sync.Soon();   // the owner sees it within seconds, not at the next 2-minute round

        try
        {
            Reported?.Invoke(report);
        }
        catch (Exception ex)
        {
            Log.Error("A report subscriber failed", ex);
        }
    }

    /// <summary>
    /// Fingerprints the file as it is on disk now, for the outside-change check next time.
    /// Only what Zayn actually knows goes in: sheets it saw, with edits up to the last save.
    /// </summary>
    private static void SaveSnapshot(Session session)
    {
        if (!FileSnapshots.IsLocalFile(session.FullPath) || FileSnapshots.HashFile(session.FullPath!) is not string hash)
        {
            return;
        }

        var fileTime = FileTime(session.FullPath);
        var savedThisSession = fileTime != null && (session.FileTimeAtOpen == null || fileTime > session.FileTimeAtOpen);
        var sheets = new Dictionary<string, Dictionary<string, string>>(StringComparer.OrdinalIgnoreCase);

        // Sheets nobody looked at this session haven't changed: keep what we knew about them.
        if (session.Previous != null)
        {
            foreach (var sheet in session.Previous.Sheets.Where(s => !session.Baselines.ContainsKey(s.Key)))
            {
                if (!savedThisSession || session.CurrentSheets.Contains(sheet.Key))
                {
                    sheets[sheet.Key] = sheet.Value;
                }
            }
        }

        foreach (var pair in session.Baselines)
        {
            var name = pair.Key;
            if (pair.Value.TooLarge || session.Restructured.Contains(name) ||
                (savedThisSession && !session.CurrentSheets.Contains(name)))
            {
                continue;   // too big, rows moved (positions unreliable), or deleted and saved
            }

            var cells = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (var cell in pair.Value.Cells)
            {
                cells[FileSnapshot.Key((int)(cell.Key / ExcelColumns), (int)(cell.Key % ExcelColumns))] = cell.Value.Shown;
            }

            foreach (var h in session.History.Values.Where(h => string.Equals(h.Sheet, name, StringComparison.OrdinalIgnoreCase)))
            {
                var onDisk = h.OnDiskAt(savedThisSession ? fileTime : null);
                var key = FileSnapshot.Key(h.Row, h.Column);
                if (onDisk.IsBlank)
                {
                    cells.Remove(key);
                }
                else
                {
                    cells[key] = onDisk.Shown;
                }
            }

            sheets[name] = cells;
        }

        if (FileSnapshots.CountCells(sheets) > FileSnapshots.MaxCells)
        {
            Log.Info("Activity: workbook too large to fingerprint cell by cell");
            return;
        }

        FileSnapshots.Save(new FileSnapshot(session.FullPath!, hash, DateTimeOffset.Now, sheets));
    }

    /// <summary>
    /// The "smart" part: find the column header above and the row label to the left, so the
    /// report says "Net Pay for John Moyo" instead of "C14". Uses the baseline, i.e. the sheet
    /// as it was when opened, so a clerk can't relabel rows to disguise what they changed.
    /// </summary>
    private static (string Header, string RowLabel) Context(Baseline b, int row, int column)
    {
        if (b.TooLarge)
        {
            return (string.Empty, string.Empty);
        }

        var header = string.Empty;
        for (var r = b.FirstRow; r < row && r <= b.FirstRow + 9; r++)
        {
            if (b.Cells.TryGetValue(Position(r, column), out var cell) && IsLabel(cell))
            {
                header = Shorten(cell.Value);
                break;
            }
        }

        var rowLabel = string.Empty;
        for (var c = b.FirstColumn; c < column && c <= b.FirstColumn + 5; c++)
        {
            if (b.Cells.TryGetValue(Position(row, c), out var cell) && IsLabel(cell))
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
    private static void ReadGrid(object rangeObject, Action<int, int, CellState> visit)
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
                        new CellState(CellText.FromValue2(v[r, c]), CellText.FromValue2(f[r, c])));
                }
            }
        }
        else
        {
            visit(firstRow, firstColumn, new CellState(CellText.FromValue2(values), CellText.FromValue2(formulas)));
        }
    }

    private static long Position(int row, int column) => (long)row * ExcelColumns + column;

    private static bool Inside(long position, int firstRow, int firstColumn, int rows, int columns)
    {
        var row = (int)(position / ExcelColumns);
        var column = (int)(position % ExcelColumns);
        return row >= firstRow && row < firstRow + rows && column >= firstColumn && column < firstColumn + columns;
    }

    private static bool IsLabel(CellState cell) =>
        !cell.IsFormula && cell.Value.Trim().Length > 0 &&
        !double.TryParse(cell.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out _);

    private static string Shorten(string text)
    {
        var t = text.Trim();
        return t.Length > 40 ? t.Substring(0, 40) + "…" : t;
    }

    /// <summary>Long values are cut in the journal: enough to recognise, not a copy of a whole note.</summary>
    private static string Clip(string text) =>
        text.Length > MaxJournalText ? text.Substring(0, MaxJournalText) + "…" : text;

    internal static DateTime? FileTime(string? path)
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
