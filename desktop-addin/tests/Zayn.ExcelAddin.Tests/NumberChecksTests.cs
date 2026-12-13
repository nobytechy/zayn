using System;
using System.Linq;
using Xunit;
using Zayn.ExcelAddin.Smart;

namespace Zayn.ExcelAddin.Tests;

/// <summary>Totals that don't add up, rows whose maths is off, values out of line, impossible values.</summary>
public sealed class NumberChecksTests : IDisposable
{
    public NumberChecksTests() => DateWords.Today = () => TestSheets.Today;

    public void Dispose() => DateWords.Today = () => DateTime.Today;

    private static SheetIssue Find(Grid g, string title) => SheetChecker.Analyze(g).Single(i => i.Title.Contains(title));

    private static object?[] R(params object?[] cells) => cells;

    [Fact]
    public void ASumThatLeavesOutTheLastRows()
    {
        var g = TestSheets.Build(
            R("Day", "Cash"), R("Mon", 100.0), R("Tue", 200.0), R("Wed", 300.0), R("Thu", 50.0), R("Fri", 25.0), R("Total", 600.0));
        g.Formulas[6, 1] = "=SUM(B2:B4)";   // someone shortened the range: Thu and Fri left out

        var issue = Find(g, "leaves out");

        Assert.Equal("Total in B7 leaves out 2 row(s)", issue.Title);
        Assert.Contains("75 is missing", issue.Detail);
        Assert.Equal("=SUM(B2:B6)", issue.Fixes!.Single().Edit.Value);
        Assert.True(issue.Fixes!.Single().Edit.IsFormula);
    }

    [Fact]
    public void ACompleteSumIsFine()
    {
        var g = TestSheets.Build(R("Day", "Cash"), R("Mon", 100.0), R("Tue", 200.0), R("Wed", 300.0), R("Total", 600.0));
        g.Formulas[4, 1] = "=SUM(B2:B4)";

        Assert.DoesNotContain(SheetChecker.Analyze(g), i => i.Title.Contains("leaves out"));
    }

    [Fact]
    public void ATypedTotalThatDoesNotAddUp()
    {
        var g = TestSheets.Build(
            R("Name", "Gross"), R("John", 500.0), R("Rudo", 600.0), R("Tendai", 550.0), R("Total", 1700.0));

        var issue = Find(g, "doesn't add up");

        Assert.Contains("says 1,700", issue.Detail);
        Assert.Contains("add up to 1,650", issue.Detail);
        Assert.Equal("=SUM(B2:B4)", issue.Fixes!.Single().Edit.Value);
    }

    [Fact]
    public void ATypedTotalThatAddsUpIsStillWorthAFormula()
    {
        var g = TestSheets.Build(R("Name", "Gross"), R("John", 500.0), R("Rudo", 600.0), R("Total", 1100.0));

        var issue = Find(g, "Typed total");

        Assert.Equal(1, issue.Severity);
        Assert.Contains("won't change", issue.Detail);
    }

    [Fact]
    public void ARowWhoseMathsIsOff()
    {
        var g = TestSheets.Build(
            R("Product", "Qty", "Price", "Sales"),
            R("Beer", 10.0, 2.5, 25.0),
            R("Wine", 2.0, 8.0, 16.0),
            R("Soda", 5.0, 1.0, 5.0),
            R("Beer", 4.0, 2.5, 10.0),
            R("Whisky", 1.0, 25.0, 20.0));   // should be 25

        var issue = Find(g, "Sales = Qty × Price");

        Assert.Equal(new[] { "D6" }, issue.Cells);
        var fix = issue.Fixes!.Single();
        Assert.Equal("=B6*C6", fix.Edit.Value);
        Assert.Contains("25", fix.After);
    }

    [Fact]
    public void NetEqualsGrossMinusDeductions()
    {
        var g = TestSheets.Build(
            R("Name", "Gross", "Deductions", "Net"),
            R("John", 500.0, 50.0, 450.0),
            R("Rudo", 600.0, 60.0, 540.0),
            R("Tendai", 550.0, 55.0, 495.0),
            R("Chipo", 400.0, 40.0, 460.0));   // +100

        Assert.Equal(new[] { "D5" }, Find(g, "Net = Gross − Deductions").Cells);
    }

    private static Grid Prices(params (string Product, object? Price)[] rows) =>
        TestSheets.Build(new[] { R("Product", "Price") }.Concat(rows.Select(r => R(r.Product, r.Price))).ToArray());

    [Fact]
    public void ADecimalSlipIsFoundAndFixed()
    {
        var g = Prices(("Beer", 2.5), ("Beer", 2.5), ("Beer", 25.0), ("Beer", 2.5), ("Wine", 8.0), ("Wine", 8.0), ("Wine", 8.0), ("Wine", 8.0));

        var fix = Find(g, "Decimal slips").Fixes!.Single();

        Assert.Equal("B4", fix.Address);
        Assert.Equal(2.5, fix.Edit.Value);
        Assert.Contains("usual for Beer: 2.5", fix.Before);
    }

    [Fact]
    public void ADifferentPriceIsTheOwnersDecision()
    {
        var g = Prices(("Beer", 2.5), ("Beer", 2.5), ("Beer", 2.0), ("Beer", 2.5), ("Beer", 2.5), ("Wine", 8.0), ("Wine", 8.0));

        var issue = Find(g, "Different prices");
        Assert.True(issue.NeedsDecision);
        Assert.Equal("use the usual prices", issue.Action);
        Assert.Null(SheetFixer.Prepare("S", g).Change?.Edits.FirstOrDefault(e => e.Row == 4));   // not in "fix my sheet"

        var (change, message) = SheetFixer.PrepareAction("S", g, "use the usual prices");
        Assert.Equal(2.5, change!.Edits.Single().Value);
        Assert.Contains("weren't real discounts", message);
    }

    [Fact]
    public void AMissingPriceIsFilledFromTheSameItem()
    {
        var g = Prices(("Beer", 2.5), ("Beer", 2.5), ("Beer", null), ("Beer", 2.5), ("Wine", 8.0), ("Wine", 8.0), ("Wine", 8.0));

        var fix = Find(g, "Missing price I can fill").Fixes!.Single();

        Assert.Equal("B4", fix.Address);
        Assert.Equal(2.5, fix.Edit.Value);
    }

    [Fact]
    public void NegativeFutureAndFarDates()
    {
        var day = new DateTime(2026, 12, 1).ToOADate();
        var g = TestSheets.Build(
            R("Date", "Branch", "Sales"),
            R(day, "Msasa", 25.0), R(day + 1, "CBD", 30.0), R(day + 2, "Msasa", 28.0), R(day + 3, "CBD", 31.0),
            R(day + 4, "Msasa", -40.0),
            R(new DateTime(2027, 1, 20).ToOADate(), "CBD", 22.0),   // future
            R(new DateTime(2016, 12, 3).ToOADate(), "Msasa", 27.0), // 2016 for 2026
            R(day + 5, "CBD", 26.0), R(day + 6, "Msasa", 24.0), R(day + 7, "CBD", 29.0),
            R(day + 8, "Msasa", 23.0), R(day + 9, "CBD", 30.0), R(day + 10, "Msasa", 25.0),
            R(day + 11, "CBD", 32.0), R(day + 12, "Msasa", 26.0), R(day + 11, "CBD", 27.0),
            R(day + 10, "Msasa", 28.0), R(day + 9, "CBD", 31.0), R(day + 8, "Msasa", 30.0), R(day + 7, "CBD", 29.0));

        Assert.Equal(new[] { "C6" }, Find(g, "Negative values").Cells);
        Assert.Equal(new[] { "A7" }, Find(g, "Dates in the future").Cells);
        Assert.Equal(new[] { "A8" }, Find(g, "Dates far from the rest").Cells);
    }

    [Fact]
    public void ExtraSpacesAreTrimmed()
    {
        var g = TestSheets.Column("Branch", "Msasa", "Msasa ", "CBD", "CBD", " Avondale", "Msasa");

        var issue = Find(g, "Extra spaces");

        Assert.Equal(new[] { "A3", "A6" }, issue.Cells);
        Assert.Equal("Msasa", issue.Fixes!.First().Edit.Value);
    }

    [Fact]
    public void FixingAPriceAlsoFixesTheSalesWorkedOutFromIt()
    {
        var g = TestSheets.Build(
            R("Product", "Qty", "Price", "Sales"),
            R("Beer", 10.0, 2.5, 25.0), R("Beer", 4.0, 2.5, 10.0), R("Beer", 6.0, 25.0, 150.0), R("Beer", 2.0, 2.5, 5.0),
            R("Wine", 2.0, 8.0, 16.0), R("Wine", 3.0, 8.0, 24.0), R("Wine", 1.0, 8.0, 8.0), R("Wine", 5.0, 8.0, 40.0));

        var issue = Find(g, "Decimal slips");
        var (change, message) = SheetFixer.Prepare("S", g);

        Assert.Equal("Decimal slips in \"Price\" (1)", issue.Title);
        Assert.Contains(change!.Edits, e => e.Row == 4 && e.Column == 3 && (double)e.Value == 2.5);
        Assert.Contains(change.Edits, e => e.Row == 4 && e.Column == 4 && (string)e.Value == "=B4*C4");
        Assert.Contains("Sales D4: 150 → 15 (=B4*C4)", message);
        Assert.DoesNotContain(SheetChecker.Analyze(g), i => i.Title.Contains("Unusual"));   // 150 was only the slip's echo
    }

    [Fact]
    public void QuantitiesThatSimplyVaryAreNotUnusual()
    {
        // Real sales: some small, some big. Nothing here is a mistake.
        var g = TestSheets.Build(new[] { R("Product", "Qty") }
            .Concat(new[] { 5.0, 60.0, 12.0, 48.0, 33.0, 7.0, 55.0, 21.0 }.Select(q => R("Soda", q))).ToArray());

        Assert.DoesNotContain(SheetChecker.Analyze(g), i => i.Title.Contains("Unusual"));
    }

    [Fact]
    public void AnExtremeQuantityIsWorthALook()
    {
        var g = TestSheets.Build(new[] { R("Product", "Qty") }
            .Concat(new[] { 10.0, 12.0, 9.0, 11.0, 10.0, 13.0, 250.0 }.Select(q => R("Beer", q))).ToArray());

        Assert.Equal(new[] { "B8" }, Find(g, "Unusual values").Cells);
    }

    [Fact]
    public void PhoneFormattingIsNotASpellingMistake()
    {
        var g = TestSheets.Column("Phone", "0772 123 456", "0772 123 456", "0772 123 456", "0772-123-456", "0773 222 111");

        Assert.DoesNotContain(SheetChecker.Analyze(g), i => i.Title.Contains("misspelling") || i.Title.Contains("typed differently"));
    }

    [Fact]
    public void FixMySheetIncludesTheseFixes()
    {
        var g = TestSheets.Build(
            R("Day", "Cash"), R("Mon", 100.0), R("Tue", 200.0), R("Wed", 300.0), R("Thu", 50.0), R("Total", 600.0));
        g.Formulas[5, 1] = "=SUM(B2:B4)";

        var (change, message) = SheetFixer.Prepare("Cash", g);

        Assert.Contains(change!.Edits, e => (string)e.Value == "=SUM(B2:B5)");
        Assert.Contains("Cash B6: =SUM(B2:B4) → =SUM(B2:B5)", message);
    }
}
