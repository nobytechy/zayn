using System;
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
