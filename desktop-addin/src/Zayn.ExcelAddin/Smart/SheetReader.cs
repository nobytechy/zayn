using System;
using System.Collections.Generic;
using ExcelDna.Integration;
using Zayn.ExcelAddin.Excel;

namespace Zayn.ExcelAddin.Smart;

/// <summary>The active sheet as plain data, or a friendly reason why it couldn't be read.</summary>
/// <param name="Info">How the table was found on a messy sheet ("the rows above look like a title"), or null.</param>
internal sealed record SheetData(string Sheet, Grid? Grid, string? Note, string? Info = null);

/// <summary>
/// Reads the active sheet's used area into a <see cref="Grid"/> in three bulk COM calls
/// (values, formulas, R1C1 formulas). Every skill shares this, so the COM part lives once.
/// </summary>
internal static class SheetReader
{
    /// <summary>64-bit Excel has far more memory to spare than 32-bit (2 GB for everything).</summary>
    public static readonly int MaxCells = Environment.Is64BitProcess ? 500_000 : 200_000;

    /// <summary>R1C1 formulas (for "formula different from the rest") are only read up to this size.</summary>
    private const int MaxCellsForR1C1 = 150_000;

    /// <summary>Main thread only.</summary>
    public static SheetData ReadActiveSheet()
    {
        using var com = new ComScope();
        dynamic app = ExcelDnaUtil.Application;
        var sheet = com.Track(app.ActiveSheet);
        if (sheet == null)
        {
            return new SheetData(string.Empty, null, "Open a workbook first, then ask me again.");
        }

        int? row = null, column = null;
        try
        {
            var cell = com.Track(app.ActiveCell);
            row = (int)cell.Row;
            column = (int)cell.Column;
        }
        catch (Exception)
        {
            // No active cell (a chart sheet, or Excel in edit mode): use the biggest table.
        }

        return Read(com, (object)sheet, row, column);
    }

    /// <summary>Another sheet of the active workbook, by name ("Cash"). Main thread only.</summary>
    public static SheetData ReadSheet(string name)
    {
        using var com = new ComScope();
        dynamic app = ExcelDnaUtil.Application;
        object? workbook = com.Track(app.ActiveWorkbook);
        if (workbook == null)
        {
            return new SheetData(name, null, "Open a workbook first, then ask me again.");
        }

        try
        {
            dynamic wb = workbook;
            var sheets = com.Track(wb.Worksheets);
            return Read(com, (object)com.Track(sheets.Item(name)));
        }
        catch (Exception)
        {
            return new SheetData(name, null, $"I can't find a sheet called \"{name}\" in this workbook.");
        }
    }

    /// <summary>The names of the active workbook's worksheets (for "compare Cash with Sales"). Main thread only.</summary>
    public static IReadOnlyList<string> SheetNames()
    {
        using var com = new ComScope();
        dynamic app = ExcelDnaUtil.Application;
        object? workbook = com.Track(app.ActiveWorkbook);
        var names = new List<string>();
        if (workbook == null)
        {
            return names;
        }

        dynamic wb = workbook;
        var sheets = com.Track(wb.Worksheets);
        int count = sheets.Count;
        for (var i = 1; i <= count; i++)
        {
            names.Add((string)com.Track(sheets.Item(i)).Name);
        }

        return names;
    }

    /// <summary>The selected cell's address ("D6"), or null. Main thread only.</summary>
    public static string? ActiveCellAddress()
    {
        try
        {
            using var com = new ComScope();
            dynamic app = ExcelDnaUtil.Application;
            object? cell = com.Track(app.ActiveCell);
            return cell == null ? null : ((string)((dynamic)cell).Address).Replace("$", string.Empty);
        }
        catch (Exception)
        {
            return null;
        }
    }

    private static SheetData Read(ComScope com, object sheetObject, int? activeRow = null, int? activeColumn = null)
    {
        dynamic sheet = sheetObject;
        string sheetName = sheet.Name;
        object used;
        try
        {
            used = com.Track(sheet.UsedRange);
        }
        catch (Exception)
        {
            return new SheetData(sheetName, null, "This is a chart sheet, so there are no cells to read.");
        }

        dynamic range = used;
        var rowsObject = com.Track(range.Rows);
        var columnsObject = com.Track(range.Columns);
        int rows = rowsObject.Count;
        int columns = columnsObject.Count;
        int firstRow = range.Row;
        int firstColumn = range.Column;

        // UsedRange includes cells that were only FORMATTED (a whole column made bold reaches row
        // 1,048,576). The last cell with real content is found with Find("*") from the end.
        var (lastRow, lastColumn) = LastContent(com, sheetObject);
        if (lastRow > 0 && lastColumn > 0)
        {
            rows = Math.Max(1, Math.Min(rows, lastRow - firstRow + 1));
            columns = Math.Max(1, Math.Min(columns, lastColumn - firstColumn + 1));
            range = com.Track(com.Track(sheet.Cells).Item(firstRow, firstColumn).Resize(rows, columns));
        }

        if ((long)rows * columns > MaxCells)
        {
            return new SheetData(sheetName, null,
                $"This sheet is very large ({rows:N0} rows × {columns:N0} columns). Split the data or move it to a smaller sheet, and I'll work on it.");
        }

        var grid = new Grid(rows, columns, firstRow, firstColumn);
        object? formulas = range.Formula;
        grid.Fill((object?)range.Value2, formulas, (long)rows * columns <= MaxCellsForR1C1 ? (object?)range.FormulaR1C1 : formulas);
        var tidy = Layout.Tidy(grid, activeRow, activeColumn);
        return new SheetData(sheetName, tidy.Grid, null, tidy.Note);
    }

    private static (int Row, int Column) LastContent(ComScope com, object sheetObject)
    {
        const int xlFormulas = -4123, xlPart = 2, xlByRows = 1, xlByColumns = 2, xlPrevious = 2;
        try
        {
            dynamic sheet = sheetObject;
            var cells = com.Track(sheet.Cells);
            object? byRow = com.Track(cells.Find("*", System.Reflection.Missing.Value, xlFormulas, xlPart, xlByRows, xlPrevious));
            object? byColumn = com.Track(cells.Find("*", System.Reflection.Missing.Value, xlFormulas, xlPart, xlByColumns, xlPrevious));
            return byRow == null || byColumn == null ? (0, 0) : ((int)((dynamic)byRow).Row, (int)((dynamic)byColumn).Column);
        }
        catch (Exception)
        {
            return (0, 0);
        }
    }
}
