using System;
using System.Collections.Generic;
using ExcelDna.Integration;
using Zayn.ExcelAddin.Excel;

namespace Zayn.ExcelAddin.Smart;

/// <summary>The active sheet as plain data, or a friendly reason why it couldn't be read.</summary>
internal sealed record SheetData(string Sheet, Grid? Grid, string? Note);

/// <summary>
/// Reads the active sheet's used area into a <see cref="Grid"/> in three bulk COM calls
/// (values, formulas, R1C1 formulas). Every skill shares this, so the COM part lives once.
/// </summary>
internal static class SheetReader
{
    public const int MaxCells = 100_000;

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

        return Read(com, (object)sheet);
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

    private static SheetData Read(ComScope com, object sheetObject)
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

        if ((long)rows * columns > MaxCells)
        {
            return new SheetData(sheetName, null,
                $"This sheet is very large ({rows:N0} rows × {columns:N0} columns). Split the data or move it to a smaller sheet, and I'll work on it.");
        }

        var grid = new Grid(rows, columns, firstRow, firstColumn);
        grid.Fill((object?)range.Value2, (object?)range.Formula, (object?)range.FormulaR1C1);
        return new SheetData(sheetName, grid, null);
    }
}
