using System;
using Zayn.ExcelAddin.Excel;
using Zayn.ExcelAddin.Smart;

namespace Zayn.ExcelAddin.Tests;

/// <summary>
/// Small sheets built in memory, exactly as <see cref="SheetReader"/> would read them from Excel
/// (dates as Excel date numbers, formulas alongside values). Numbers are chosen so every expected
/// answer can be checked by hand.
/// </summary>
internal static class TestSheets
{
    /// <summary>"Today" for every date test: Sunday 13 December 2026.</summary>
    public static readonly DateTime Today = new(2026, 12, 13);

    /// <summary>
    /// Sales, 10 rows. Totals worth knowing:
    /// all 183 · Msasa 109 · this week (7–13 Dec) 89 · last week (30 Nov–6 Dec) 66 ·
    /// Msasa this week 39 · Msasa last week 50 · November 28.
    /// </summary>
    public static Grid Sales() => Build(
        new object?[] { "Date", "Branch", "Product", "Qty", "Price", "Sales" },
        Row(2026, 12, 1, "Msasa", "Beer", 10, 2.5),       // 25
        Row(2026, 12, 2, "Avondale", "Wine", 2, 8),       // 16
        Row(2026, 12, 5, "Msasa", "Whisky", 1, 25),       // 25
        Row(2026, 12, 7, "CBD", "Beer", 4, 2.5),          // 10
        Row(2026, 12, 8, "Msasa", "Beer", 6, 2.5),        // 15
        Row(2026, 12, 10, "Avondale", "Soda", 10, 1),     // 10
        Row(2026, 12, 11, "Msasa", "Wine", 3, 8),         // 24
        Row(2026, 12, 12, "Borrowdale", "Beer", 12, 2.5), // 30
        Row(2026, 11, 20, "Msasa", "Beer", 8, 2.5),       // 20
        Row(2026, 11, 28, "CBD", "Wine", 1, 8));          // 8

    public static Grid Salaries() => Build(
        new object?[] { "Name", "Gross", "Deductions", "Net Pay" },
        new object?[] { "John Moyo", 500.0, 50.0, "=B2-C2" },
        new object?[] { "Rudo Banda", 600.0, 60.0, "=B3-C3" },
        new object?[] { "Tendai Ncube", 550.0, 55.0, "=B4-C4" },
        new object?[] { "Nyasha Phiri", 480.0, 45.0, "=B5-C5" });

    /// <summary>One text column with the given values under a header.</summary>
    public static Grid Column(string header, params string[] values)
    {
        var rows = new object?[values.Length + 1][];
        rows[0] = new object?[] { header };
        for (var i = 0; i < values.Length; i++)
        {
            rows[i + 1] = new object?[] { values[i] };
        }

        return Build(rows);
    }

    private static object?[] Row(int y, int m, int d, string branch, string product, double qty, double price) =>
        new object?[] { new DateTime(y, m, d).ToOADate(), branch, product, qty, price, $"={qty * price}" };

    /// <summary>
    /// Builds a grid. A string starting with "=" is a formula: its value is worked out here for the
    /// simple cases we use ("=B2-C2", "=25").
    /// </summary>
    public static Grid Build(params object?[][] rows)
    {
        var columns = rows[0].Length;
        var values = new object?[rows.Length, columns];
        var formulas = new object?[rows.Length, columns];
        for (var r = 0; r < rows.Length; r++)
        {
            for (var c = 0; c < columns; c++)
            {
                var cell = c < rows[r].Length ? rows[r][c] : null;
                if (cell is string s && s.StartsWith("=", StringComparison.Ordinal))
                {
                    formulas[r, c] = s;
                    values[r, c] = Evaluate(s, rows[r]);
                }
                else
                {
                    values[r, c] = cell;
                    formulas[r, c] = CellText.FromValue2(cell);
                }
            }
        }

        var grid = new Grid(rows.Length, columns, 1, 1);
        grid.Fill(values, formulas, formulas);
        return grid;
    }

    private static object? Evaluate(string formula, object?[] row)
    {
        var body = formula.Substring(1);
        if (double.TryParse(body, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var n))
        {
            return n;
        }

        // "=B2-C2": column letters minus column letters, same row.
        var parts = body.Split('-');
        double Cell(string a) => (double)row[a[0] - 'A']!;
        return Cell(parts[0]) - Cell(parts[1]);
    }
}
