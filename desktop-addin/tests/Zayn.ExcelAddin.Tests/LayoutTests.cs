using System;
using System.Linq;
using Xunit;
using Zayn.ExcelAddin.Smart;

namespace Zayn.ExcelAddin.Tests;

/// <summary>Messy real-world sheets: titles, blank rows, several tables, report-style columns.</summary>
public sealed class LayoutTests
{
    private static object?[] R(params object?[] cells) => cells;

    private static object?[] Blank(int width) => new object?[width];

    [Fact]
    public void ACleanSheetIsLeftAlone()
    {
        var g = TestSheets.Sales();

        var result = Layout.Tidy(g);

        Assert.Null(result.Note);
        Assert.Equal(g.Rows, result.Grid.Rows);
        Assert.Equal(1, result.Grid.FirstRow);
    }

    [Fact]
    public void TitleRowsAboveTheHeaderAreSkipped()
    {
        var g = TestSheets.Build(
            R("Hollies Msasa - December sales", null, null),
            R("Printed 13 Dec", null, null),
            Blank(3),
            R("Product", "Qty", "Sales"),
            R("Beer", 10.0, 25.0),
            R("Wine", 2.0, 16.0),
            R("Soda", 5.0, 5.0));

        var result = Layout.Tidy(g);
        var table = new Table(result.Grid);

        Assert.Equal(4, result.Grid.FirstRow);                  // the header row
        Assert.Equal(new[] { "Product", "Qty", "Sales" }, table.Names);
        Assert.Contains("Sales: 46", QueryEngine.Answer(QueryEngine.Parse("total sales", table)!, table));
        Assert.Contains("=SUM(C5:C7)", QueryEngine.Answer(QueryEngine.Parse("total sales", table)!, table));   // real addresses
    }

    [Fact]
    public void ABlankRowInsideTheDataIsBridged()
    {
        var g = TestSheets.Build(
            R("Product", "Sales"), R("Beer", 25.0), R("Wine", 16.0), Blank(2), R("Soda", 5.0), R("Whisky", 25.0));

        var result = Layout.Tidy(g);

        Assert.Equal(6, result.Grid.Rows);
        Assert.Contains("1 blank row", result.Note);
        var table = new Table(result.Grid);
        Assert.Contains("Sales: 71", QueryEngine.Answer(QueryEngine.Parse("total sales", table)!, table));
    }

    [Fact]
    public void TwoTablesSideBySideUseTheOneClicked()
    {
        var g = TestSheets.Build(
            R("Branch", "Sales", null, "Item", "Stock"),
            R("Msasa", 100.0, null, "Beer", 40.0),
            R("CBD", 50.0, null, "Wine", 12.0),
            R("Avondale", 70.0, null, "Soda", 30.0),
            R(null, null, null, "Water", 8.0));

        var right = Layout.Tidy(g, activeRow: 2, activeColumn: 5);
        var left = Layout.Tidy(g, activeRow: 3, activeColumn: 1);
        var biggest = Layout.Tidy(g);

        Assert.Equal(new[] { "Item", "Stock" }, new Table(right.Grid).Names);
        Assert.Equal(4, right.Grid.FirstColumn);                  // column D
        Assert.Contains("where you clicked", right.Note);
        Assert.Equal(new[] { "Branch", "Sales" }, new Table(left.Grid).Names);
        Assert.Equal(new[] { "Item", "Stock" }, new Table(biggest.Grid).Names);   // 10 cells vs 8
    }

    [Fact]
    public void TwoTablesOneUnderTheOtherAreSeparate()
    {
        var g = TestSheets.Build(
            R("Branch", "Sales"), R("Msasa", 100.0), R("CBD", 50.0),
            Blank(2),
            R("Item", "Stock"), R("Beer", 40.0), R("Wine", 12.0), R("Soda", 30.0));

        var result = Layout.Tidy(g, activeRow: 2, activeColumn: 1);

        Assert.Equal(3, result.Grid.Rows);
        Assert.Contains("2 tables", result.Note);
    }

    [Fact]
    public void AReportWithEachBranchWrittenOnce()
    {
        // Branch written once per group, like a printed report or merged cells.
        var g = TestSheets.Build(
            R("Branch", "Product", "Sales"),
            R("Msasa", "Beer", 25.0),
            R(null, "Wine", 16.0),
            R(null, "Soda", 5.0),
            R("CBD", "Beer", 10.0),
            R(null, "Wine", 8.0),
            R("Avondale", "Beer", 30.0),
            R(null, "Soda", 4.0));

        var result = Layout.Tidy(g);
        var table = new Table(result.Grid);

        Assert.Contains("\"Branch\" is written once per group", result.Note);
        Assert.Contains("Sales: 46", QueryEngine.Answer(QueryEngine.Parse("total sales for msasa", table)!, table));   // 25+16+5
        Assert.Equal(4, result.Grid.FilledDown.Count);

        var (change, message) = SheetFixer.PrepareAction("Report", result.Grid, "fill down");
        Assert.Equal(4, change!.Edits.Count);
        Assert.Contains(change.Edits, e => e.Row == 3 && e.Column == 1 && (string)e.Value == "Msasa");
        Assert.Contains("F5 → Special → Blanks", message);
    }

    [Fact]
    public void RealGapsAreNotTreatedAsAReport()
    {
        // Values repeat, so this is a normal column with two missing branches, not a report.
        var g = TestSheets.Build(
            R("Branch", "Sales"), R("Msasa", 25.0), R("CBD", 16.0), R("Msasa", 5.0), R(null, 10.0), R("CBD", 8.0), R(null, 30.0), R("Msasa", 4.0));

        var result = Layout.Tidy(g);

        Assert.Empty(result.Grid.FilledDown);
        Assert.Null(result.Note);
    }

    [Fact]
    public void ATotalRowAfterABlankRowStaysWithItsTable()
    {
        var g = TestSheets.Build(R("Product", "Sales"), R("Beer", 25.0), R("Wine", 16.0), Blank(2), R("Total", 41.0));

        var result = Layout.Tidy(g);

        Assert.Equal(5, result.Grid.Rows);
        Assert.Contains(SheetChecker.Analyze(result.Grid), i => i.Title.Contains("Typed total"));
    }

    [Fact]
    public void AReportGivesNoExcelFormulaThatWouldDisagree()
    {
        var g = TestSheets.Build(
            R("Branch", "Product", "Sales"), R("Msasa", "Beer", 25.0), R(null, "Wine", 16.0), R(null, "Soda", 5.0),
            R("CBD", "Beer", 10.0), R(null, "Wine", 8.0));
        var table = new Table(Layout.Tidy(g).Grid);

        var answer = QueryEngine.Answer(QueryEngine.Parse("total sales for msasa", table)!, table);

        Assert.Contains("Sales: 46", answer);
        Assert.DoesNotContain("=SUMIFS", answer);   // in Excel it would give 25: the blank rows aren't "Msasa"
        Assert.Contains("fill down", answer);
    }

    [Fact]
    public void ABlankSeparatorRowIsNotMissingData()
    {
        var g = TestSheets.Build(R("Product", "Qty", "Sales"), R("Beer", 10.0, 25.0), R("Wine", 2.0, 16.0), new object?[3],
            R("Soda", 5.0, 5.0), R("Whisky", 1.0, 25.0), R("Cider", 4.0, 12.0));
        var tidy = Layout.Tidy(g).Grid;
        var table = new Table(tidy);

        Assert.Equal(5, table.DataRows.Count);
        Assert.DoesNotContain(SheetChecker.Analyze(tidy), i => i.Title.StartsWith("Missing values"));
        Assert.Contains("Qty: 4.4", QueryEngine.Answer(QueryEngine.Parse("average qty", table)!, table));   // 22 / 5, not / 6
    }

    [Fact]
    public void LongTextIsNotCheckedForSpelling()
    {
        var g = TestSheets.Column("Notes",
            "Ask the manager about the order", "Ask the manager about the orders", "Call the supplier on Monday",
            "Ask the manager about the order", "Count the crates before closing");

        Assert.DoesNotContain(SheetChecker.Analyze(g), i => i.Title.Contains("misspelling"));
    }
}
