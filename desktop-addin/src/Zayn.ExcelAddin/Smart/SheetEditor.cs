using System;
using System.Collections.Generic;
using System.Globalization;
using ExcelDna.Integration;
using Zayn.ExcelAddin.Diagnostics;
using Zayn.ExcelAddin.Excel;

namespace Zayn.ExcelAddin.Smart;

/// <summary>One cell to write. Row and Column are Excel's own numbers (1 = row 1 / column A).</summary>
/// <param name="AsText">Store as text (phone numbers: keep 263772123456, not 2.63772E+11).</param>
/// <param name="IsR1C1">Value is a formula in R1C1 form ("=RC[-2]*RC[-1]"): the same formula as its neighbours.</param>
/// <param name="Clear">Empty the cell (Value is ignored).</param>
/// <param name="IsFormula">Value is an A1 formula in English ("=SUM(D2:D42)"), whatever Excel's language.</param>
internal sealed record CellEdit(int Row, int Column, object Value, bool AsText = false, bool IsR1C1 = false, bool Clear = false,
    bool IsFormula = false);

/// <summary>A change prepared for the user to confirm ("yes") before anything is written.</summary>
internal sealed record PendingChange(string Sheet, string Summary, IReadOnlyList<CellEdit> Edits);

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

    /// <summary>A change waiting for the user's "yes". Only one at a time.</summary>
    public static PendingChange? Pending { get; set; }

    /// <summary>True only while Zayn itself is writing cells.</summary>
    public static bool IsWriting { get; private set; }

    /// <summary>Main thread only.</summary>
    public static string Apply(PendingChange change)
    {
        Pending = null;
        using var com = new ComScope();
        dynamic app = ExcelDnaUtil.Application;

        // Null-check as a plain object first: the compiler can't follow null checks on `dynamic`.
        object? workbook = com.Track(app.ActiveWorkbook);
        if (workbook == null)
        {
            return "No workbook is open any more, so nothing was changed.";
        }

        dynamic wb = workbook;
        var cells = CellsOf(com, workbook, change.Sheet);
        if (cells == null)
        {
            return $"The sheet \"{change.Sheet}\" isn't there any more, so nothing was changed.";
        }

        var restores = new List<Restore>();
        IsWriting = true;
        app.ScreenUpdating = false;   // much faster for many cells; always switched back on below
        try
        {
            foreach (var edit in change.Edits)
            {
                var cell = com.Track(cells.Item(edit.Row, edit.Column));
                restores.Add(new Restore(edit.Row, edit.Column,
                    Convert.ToString((object)cell.Formula, CultureInfo.InvariantCulture) ?? string.Empty,
                    Convert.ToString((object)cell.NumberFormat, CultureInfo.InvariantCulture) ?? "General"));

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
        }
        finally
        {
            app.ScreenUpdating = true;
            IsWriting = false;
        }

        _undo = restores;
        _undoBook = wb.FullName;
        _undoSheet = change.Sheet;
        Log.Info($"Zayn edit applied: {restores.Count} cell(s)");   // counts only, never values
        return $"Done: {restores.Count:N0} cell(s) changed. Say \"undo\" to put them back.";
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

        var cells = CellsOf(com, workbook, _undoSheet!);
        if (cells == null)
        {
            return $"The sheet \"{_undoSheet}\" isn't there any more, so I can't undo.";
        }

        IsWriting = true;
        app.ScreenUpdating = false;
        try
        {
            foreach (var restore in _undo)
            {
                var cell = com.Track(cells.Item(restore.Row, restore.Column));
                cell.NumberFormat = restore.NumberFormat;   // format first, so text stays text
                cell.Formula = restore.Formula;             // formula, or the original constant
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

    private sealed record Restore(int Row, int Column, string Formula, string NumberFormat);
}
