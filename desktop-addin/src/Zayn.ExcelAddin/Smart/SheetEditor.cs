using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using ExcelDna.Integration;
using Zayn.ExcelAddin.Diagnostics;
using Zayn.ExcelAddin.Excel;

namespace Zayn.ExcelAddin.Smart;

/// <summary>One cell to write. Row and Column are Excel's own numbers (1 = row 1 / column A).</summary>
/// <param name="AsText">Store as text (phone numbers: keep 263772123456, not 2.63772E+11).</param>
/// <param name="IsR1C1">Value is a formula in R1C1 form ("=RC[-2]*RC[-1]"): the same formula as its neighbours.</param>
/// <param name="Clear">Empty the cell (Value is ignored).</param>
/// <param name="IsFormula">Value is an A1 formula in English ("=SUM(D2:D42)"), whatever Excel's language.</param>
/// <param name="Bold">Make the cell bold (headers, titles).</param>
/// <param name="NumberFormat">Excel number format, e.g. "#,##0.00" or "ddd d mmm".</param>
internal sealed record CellEdit(int Row, int Column, object Value, bool AsText = false, bool IsR1C1 = false, bool Clear = false,
    bool IsFormula = false, bool Bold = false, string? NumberFormat = null);

/// <summary>A chart to add after the cells are written: its data range, kind and title.</summary>
internal sealed record ChartSpec(string Range, ChartKind Kind, string Title, bool Legend = false);

internal enum ChartKind
{
    Column = 51,   // Excel's xlColumnClustered: comparing branches, products
    Line = 4,      // xlLine: anything over time
    Bar = 57,      // xlBarClustered: long names
}

/// <summary>A change prepared for the user to confirm ("yes") before anything is written.</summary>
/// <param name="NewSheet">Create a new sheet with this name and write the edits there (undo deletes it).</param>
internal sealed record PendingChange(string Sheet, string Summary, IReadOnlyList<CellEdit> Edits, string? NewSheet = null, ChartSpec? Chart = null);

/// <summary>
/// The only place where Zayn WRITES to a sheet. Every write is undoable and attributed.
/// </summary>
/// <remarks>
/// Safety rules:
/// 1. Bulk changes are prepared as a <see cref="PendingChange"/> and shown to the user first.
/// 2. Before writing, each cell's old formula/value and number format are saved, so "undo"
///    restores exactly what was there (Excel's own Ctrl+Z doesn't cover changes made by add-ins).
/// 3. While Zayn writes, <see cref="IsWriting"/> is true. The activity tracker uses it to mark
///    these edits "made through the Zayn chat" in the owner's report. A clerk must not be able
///    to use Zayn itself to change salaries unnoticed.
/// </remarks>
internal static class SheetEditor
{
    private static List<Restore>? _undo;
    private static string? _undoBook;
    private static string? _undoSheet;
    private static bool _undoDeletesSheet;
    private static List<string>? _undoMerges;

    /// <summary>A change waiting for the user's "yes". Only one at a time.</summary>
    public static PendingChange? Pending { get; set; }

    /// <summary>True only while Zayn itself is writing cells.</summary>
    public static bool IsWriting { get; private set; }

    /// <summary>Tests only: receives changes instead of Excel. Never set in the add-in.</summary>
    internal static Func<PendingChange, string>? TestWriter { get; set; }

    /// <summary>Main thread only.</summary>
    public static string Apply(PendingChange change)
    {
        Pending = null;
        if (TestWriter != null)
        {
            return TestWriter(change);
        }

        using var com = new ComScope();
        dynamic app = ExcelDnaUtil.Application;

        // Null-check as a plain object first: the compiler can't follow null checks on `dynamic`.
        object? workbook = com.Track(app.ActiveWorkbook);
        if (workbook == null)
        {
            return "No workbook is open any more, so nothing was changed.";
        }

        dynamic wb = workbook;
        string target = change.Sheet;
        if (change.NewSheet != null)
        {
            target = AddSheet(com, workbook, change.NewSheet);
        }

        var cells = CellsOf(com, workbook, target);
        if (cells == null)
        {
            return $"The sheet \"{target}\" isn't there any more, so nothing was changed.";
        }

        var restores = new List<Restore>();
        var unmerged = new List<string>();
        IsWriting = true;
        app.ScreenUpdating = false;   // much faster for many cells; always switched back on below
        try
        {
            foreach (var edit in change.Edits)
            {
                var cell = com.Track(cells.Item(edit.Row, edit.Column));

                // Part of a merged area (a report's "Msasa" over three rows)? Excel refuses to change
                // one piece of it, so unmerge first; undo merges it back.
                if (cell.MergeCells is bool merged && merged)
                {
                    var area = com.Track(cell.MergeArea);
                    unmerged.Add(((string)area.Address).Replace("$", string.Empty));
                    area.UnMerge();
                }

                var font = com.Track(cell.Font);
                restores.Add(new Restore(edit.Row, edit.Column,
                    Convert.ToString((object)cell.Formula, CultureInfo.InvariantCulture) ?? string.Empty,
                    Convert.ToString((object)cell.NumberFormat, CultureInfo.InvariantCulture) ?? "General",
                    font.Bold is bool bold && bold));

                if (edit.NumberFormat != null)
                {
                    cell.NumberFormat = edit.NumberFormat;
                }

                if (edit.Bold)
                {
                    font.Bold = true;
                }

                if (edit.Clear)
                {
                    cell.ClearContents();
                }
                else if (edit.IsFormula)
                {
                    cell.Formula = Convert.ToString(edit.Value, CultureInfo.InvariantCulture);
                }
                else if (edit.IsR1C1)
                {
                    cell.FormulaR1C1 = Convert.ToString(edit.Value, CultureInfo.InvariantCulture);
                }
                else if (edit.AsText)
                {
                    cell.NumberFormat = "@";   // keep 263772123456 as text, not 2.63772E+11
                    cell.Value2 = Convert.ToString(edit.Value, CultureInfo.InvariantCulture);
                }
                else
                {
                    cell.Value2 = edit.Value;
                }
            }

            if (change.NewSheet != null)
            {
                var sheet = com.Track(com.Track(wb.Worksheets).Item(target));
                com.Track(com.Track(sheet.UsedRange).Columns).AutoFit();
                if (change.Chart != null)
                {
                    AddChart(com, (object)sheet, change.Chart);
                }

                com.Track(sheet).Activate();
            }
        }
        finally
        {
            app.ScreenUpdating = true;
            IsWriting = false;
        }

        _undo = restores;
        _undoBook = wb.FullName;
        _undoSheet = target;
        _undoDeletesSheet = change.NewSheet != null;
        _undoMerges = unmerged;
        Log.Info($"Zayn edit applied: {restores.Count} cell(s){(change.NewSheet != null ? " on a new sheet" : string.Empty)}");   // counts only, never values
        return change.NewSheet != null
            ? $"Done: made the sheet \"{target}\"{(change.Chart != null ? " with a chart" : string.Empty)}. Its formulas stay live. Say \"undo\" to remove it."
            : $"Done: {restores.Count:N0} cell(s) changed. Say \"undo\" to put them back.";
    }

    /// <summary>Puts back exactly what the last Zayn change replaced. Main thread only.</summary>
    public static string Undo()
    {
        if (_undo == null)
        {
            return "There's nothing of mine to undo.";
        }

        using var com = new ComScope();
        dynamic app = ExcelDnaUtil.Application;

        // Null-check as a plain object first: the compiler can't follow null checks on `dynamic`.
        object? workbook = com.Track(app.ActiveWorkbook);
        if (workbook == null)
        {
            return "Please open the workbook I changed, then say \"undo\" again.";
        }

        dynamic wb = workbook;
        string fullName = wb.FullName;
        if (!string.Equals(fullName, _undoBook, StringComparison.OrdinalIgnoreCase))
        {
            return "Please switch back to the workbook I changed, then say \"undo\" again.";
        }

        if (_undoDeletesSheet)
        {
            // The change made a whole new sheet: undo removes it.
            try
            {
                var sheet = com.Track(com.Track(wb.Worksheets).Item(_undoSheet));
                app.DisplayAlerts = false;   // no "are you sure?" box: the user asked
                IsWriting = true;
                sheet.Delete();
            }
            catch (Exception)
            {
                return $"The sheet \"{_undoSheet}\" isn't there any more.";
            }
            finally
            {
                app.DisplayAlerts = true;
                IsWriting = false;
            }

            var removed = _undoSheet;
            _undo = null;
            Log.Info("Zayn edit undone: new sheet removed");
            return $"Undone: the sheet \"{removed}\" is removed.";
        }

        var cells = CellsOf(com, workbook, _undoSheet!);
        if (cells == null)
        {
            return $"The sheet \"{_undoSheet}\" isn't there any more, so I can't undo.";
        }

        IsWriting = true;
        app.ScreenUpdating = false;
        try
        {
            if (_undoMerges is { Count: > 0 } merges)
            {
                // Put merged areas back as they were (cells first, then merge; no "keep only the
                // top-left value?" box, the other cells are empty again).
                var sheet = com.Track(com.Track(wb.Worksheets).Item(_undoSheet));
                app.DisplayAlerts = false;
                foreach (var restore in _undo)
                {
                    var cell = com.Track(cells.Item(restore.Row, restore.Column));
                    cell.NumberFormat = restore.NumberFormat;
                    cell.Formula = restore.Formula;
                }

                foreach (var address in merges)
                {
                    com.Track(sheet.Range(address)).Merge();
                }

                app.DisplayAlerts = true;
            }

            foreach (var restore in _undo)
            {
                var cell = com.Track(cells.Item(restore.Row, restore.Column));
                cell.NumberFormat = restore.NumberFormat;   // format first, so text stays text
                cell.Formula = restore.Formula;             // formula, or the original constant
                com.Track(cell.Font).Bold = restore.Bold;
            }
        }
        finally
        {
            app.ScreenUpdating = true;
            IsWriting = false;
        }

        var count = _undo.Count;
        _undo = null;
        Log.Info($"Zayn edit undone: {count} cell(s)");
        return $"Undone: {count:N0} cell(s) are back as they were.";
    }

    private static dynamic? CellsOf(ComScope com, object workbook, string sheetName)
    {
        dynamic wb = workbook;
        var sheets = com.Track(wb.Worksheets);
        try
        {
            var sheet = com.Track(sheets.Item(sheetName));
            return com.Track(sheet.Cells);
        }
        catch (Exception)
        {
            return null;
        }
    }

    /// <summary>Adds a sheet at the end, named as asked (made unique: "Summary (2)"). Returns the name used.</summary>
    private static string AddSheet(ComScope com, object workbook, string wanted)
    {
        dynamic wb = workbook;
        var sheets = com.Track(wb.Worksheets);
        int count = sheets.Count;
        var existing = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (var i = 1; i <= count; i++)
        {
            existing.Add((string)com.Track(sheets.Item(i)).Name);
        }

        var name = SafeSheetName(wanted, existing);
        var last = com.Track(sheets.Item(count));
        var sheet = com.Track(sheets.Add(System.Reflection.Missing.Value, last));   // (Before, After): after the last sheet
        sheet.Name = name;
        return name;
    }

    /// <summary>Excel sheet names: at most 31 characters, none of \ / ? * [ ] :, unique in the workbook.</summary>
    internal static string SafeSheetName(string wanted, ISet<string> existing)
    {
        var clean = new string(wanted.Where(ch => "\\/?*[]:".IndexOf(ch) < 0).ToArray()).Trim();
        clean = clean.Length == 0 ? "Zayn" : clean.Length > 31 ? clean.Substring(0, 31).Trim() : clean;
        var name = clean;
        for (var n = 2; existing.Contains(name); n++)
        {
            var suffix = $" ({n})";
            name = (clean.Length + suffix.Length > 31 ? clean.Substring(0, 31 - suffix.Length) : clean) + suffix;
        }

        return name;
    }

    private static void AddChart(ComScope com, object sheetObject, ChartSpec spec)
    {
        dynamic sheet = sheetObject;
        var used = com.Track(sheet.UsedRange);
        int lastColumn = (int)used.Column + (int)com.Track(used.Columns).Count;
        double left = com.Track(com.Track(sheet.Cells).Item(1, lastColumn + 1)).Left;
        var objects = com.Track(sheet.ChartObjects());
        var holder = com.Track(objects.Add(left, 20.0, 480.0, 280.0));
        var chart = com.Track(holder.Chart);
        chart.SetSourceData(com.Track(sheet.Range(spec.Range)));
        chart.ChartType = (int)spec.Kind;
        chart.HasTitle = true;
        com.Track(chart.ChartTitle).Text = spec.Title;
        chart.HasLegend = spec.Legend;
    }

    private sealed record Restore(int Row, int Column, string Formula, string NumberFormat, bool Bold);
}
