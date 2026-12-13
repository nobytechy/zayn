using System.Collections.Generic;
using System.Linq;
using Xunit;
using Zayn.ExcelAddin.Smart;

namespace Zayn.ExcelAddin.Tests;

/// <summary>"Fix my sheet" on the test workbook's Mistakes sheet, cell for cell.</summary>
public sealed class SheetFixerTests
{
    private const int DivZero = -2146826281;   // how Excel's Value2 gives #DIV/0!

    /// <summary>The Mistakes sheet as Excel reports it: values, A1 formulas and R1C1 formulas.</summary>
    private static Grid Mistakes()
    {
        const string Row = "=RC[-2]*RC[-1]";
        object?[][] values =
        {
            new object?[] { "Item", "Qty", "Price", "Total", "Notes" },
            new object?[] { "Beer", 10.0, 2.0, 20.0, "" },
            new object?[] { "Wine", 5.0, 8.0, 40.0, "" },
            new object?[] { "Water", "12", 1.0, 12.0, "Qty stored as TEXT" },
            new object?[] { "Juice", 4.0, 3.0, 99.0, "Total TYPED over the formula" },
            new object?[] { "Soda", 6.0, 1.0, 18.0, "Formula points at the wrong row" },
            new object?[] { "Beer", 10.0, 2.0, 20.0, "" },
            new object?[] { "Snacks", 8.0, null, 0.0, "Price missing" },
            new object?[] { "Ice", 3.0, 0.5, 1.5, "" },
            new object?[] { "Cups", 0.0, 2.0, DivZero, "#DIV/0! error" },
        };
        string?[] a1 = { null, "=B2*C2", "=B3*C3", "=B4*C4", null, "=B6*C5", "=B7*C7", "=B8*C8", "=B9*C9", "=C10/B10" };
        string?[] r1c1 = { null, Row, Row, Row, null, "=RC[-2]*R[-1]C[-1]", Row, Row, Row, "=RC[-1]/RC[-2]" };

        var rows = values.Length;
        var v = new object?[rows, 5];
        var f = new object?[rows, 5];
        var r = new object?[rows, 5];
        for (var i = 0; i < rows; i++)
        {
            for (var c = 0; c < 5; c++)
            {
                v[i, c] = values[i][c];
                var text = Excel.CellText.FromValue2(values[i][c] is int ? null : values[i][c]);
                f[i, c] = c == 3 && a1[i] != null ? a1[i] : text;
                r[i, c] = c == 3 && r1c1[i] != null ? r1c1[i] : text;
            }
        }

        var grid = new Grid(rows, 5, 1, 1);
        grid.Fill(v, f, r);
        return grid;
    }

    [Fact]
    public void FixesWhatIsSafeToFix()
    {
        var (change, message) = SheetFixer.Prepare("Mistakes", Mistakes());

        Assert.NotNull(change);
        var edits = change!.Edits.ToDictionary(e => Excel.CellText.Address(e.Row, e.Column));
        Assert.Equal(new[] { "B4", "D10", "D5", "D6" }, edits.Keys.OrderBy(k => k));

        Assert.Equal(12.0, edits["B4"].Value);                // text → number
        Assert.Equal("=RC[-2]*RC[-1]", edits["D5"].Value);    // typed 99 → the column's formula
        Assert.True(edits["D5"].IsR1C1);
        Assert.Equal("=RC[-2]*RC[-1]", edits["D6"].Value);    // wrong row → right row
        Assert.Equal("=RC[-2]*RC[-1]", edits["D10"].Value);

        Assert.Contains("Total D6: =B6*C5 → =B6*C6", message);
        Assert.Contains("Total D5: typed 99 → =B5*C5", message);
        Assert.Contains("Qty B4: \"12\" stored as text → 12", message);
        Assert.Contains("This also clears the error in D10", message);
    }

    [Fact]
    public void LeavesWhatOnlyAPersonKnows()
    {
        var (change, message) = SheetFixer.Prepare("Mistakes", Mistakes());

        Assert.Contains("# These need you", message);
        Assert.Contains("Missing values in \"Price\"", message);        // C8: only a person knows the price
        Assert.Contains("say \"clear duplicate rows\"", message);       // row 7: maybe a real second sale
        Assert.DoesNotContain(change!.Edits, e => e.Clear);              // duplicates are NOT cleared by "fix"
        Assert.DoesNotContain("IFERROR(", string.Join(" ", change.Edits.Select(e => e.Value)));
    }

    [Fact]
    public void ClearsDuplicatesOnlyWhenAsked()
    {
        var (change, message) = SheetFixer.PrepareAction("Mistakes", Mistakes(), "clear duplicate rows");

        Assert.NotNull(change);
        Assert.True(change!.Edits.All(e => e.Clear && e.Row == 7));
        Assert.Contains("row 7 (same as row 2)", message);
    }

    [Fact]
    public void NeverTouchesATotalRow()
    {
        // Salaries: Net Pay is =B-C in every row, and a Total row with =SUM underneath.
        var g = TestSheets.Build(
            new object?[] { "Name", "Gross", "Deductions", "Net Pay" },
            new object?[] { "John Moyo", 500.0, 50.0, "=B2-C2" },
            new object?[] { "Rudo Banda", 600.0, 60.0, "=B3-C3" },
            new object?[] { "Tendai Ncube", 550.0, 55.0, "=B4-C4" },
            new object?[] { "Total", 1650.0, 165.0, "=1485" });
        g.Formulas[4, 3] = "=SUM(D2:D4)";
        g.R1C1[4, 3] = "=SUM(R[-3]C:R[-1]C)";
        for (var r = 1; r <= 3; r++)
        {
            g.R1C1[r, 3] = "=RC[-2]-RC[-1]";
        }

        Assert.DoesNotContain(SheetChecker.Analyze(g), i => i.Title.Contains("Formula different"));
        var change = SheetFixer.Prepare("Salaries", g).Change;
        Assert.DoesNotContain(change?.Edits ?? new List<CellEdit>(), e => e.Row == 5 && e.Column == 4);   // =SUM stays
    }

    [Fact]
    public void FixesSpellingToWhatMostRowsUse()
    {
        var g = TestSheets.Column("Branch", "Msasa", "Msasa", "Msasa", "Msasa", "Msasa", "Masasa", "CBD", "CBD", "cbd");

        var (change, message) = SheetFixer.Prepare("Sales", g);

        var edits = change!.Edits.ToDictionary(e => Excel.CellText.Address(e.Row, e.Column), e => e.Value);
        Assert.Equal("Msasa", edits["A7"]);
        Assert.Equal("CBD", edits["A10"]);
        Assert.Contains("Branch A7: Masasa → Msasa", message);
    }

    [Fact]
    public void ACleanSheetHasNothingToFix() =>
        Assert.Contains("nothing to fix", SheetFixer.Prepare("Sales", TestSheets.Column("Branch", "Msasa", "CBD", "Avondale")).Message);

    [Theory]
    [InlineData("=RC[-2]*RC[-1]", 5, 4, "=B5*C5")]
    [InlineData("=RC[-2]*R[-1]C[-1]", 6, 4, "=B6*C5")]
    [InlineData("=SUM(R[-3]C:R[-1]C)", 5, 4, "=SUM(D2:D4)")]
    [InlineData("=R1C1+RC2", 3, 3, "=$A$1+$B3")]
    [InlineData("=ROUND(RC[-1],2)", 2, 2, "=ROUND(A2,2)")]   // ROUND is a function, not a reference
    public void ShowsFormulasTheWayUsersSeeThem(string r1c1, int row, int column, string a1) =>
        Assert.Equal(a1, SheetChecker.ToA1(r1c1, row, column));
}
