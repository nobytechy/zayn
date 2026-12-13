using System;
using System.Linq;
using Xunit;
using Zayn.ExcelAddin.Smart;

namespace Zayn.ExcelAddin.Tests;

/// <summary>Reconciling two sheets, comparing periods and groups, explaining why, summarising, stock.</summary>
public sealed class AnalysisTests : IDisposable
{
    private readonly Table _sales = new(TestSheets.Sales());

    public AnalysisTests() => DateWords.Today = () => TestSheets.Today;

    public void Dispose() => DateWords.Today = () => DateTime.Today;

    private static object?[] R(params object?[] cells) => cells;

    private static double D(int day) => new DateTime(2026, 12, day).ToOADate();

    /// <summary>Cash banked 7-12 Dec: what was sold each day, except Tue 8 Dec (5 short). No sales on 9 Dec.</summary>
    private static Table Cash() => new(TestSheets.Build(
        R("Date", "Cash banked"),
        R(D(7), 10.0), R(D(8), 10.0), R(D(10), 10.0), R(D(11), 24.0), R(D(12), 30.0), R("Week total", 84.0)));

    [Fact]
    public void FindsTheDayWhenMoneyWasShort()
    {
        var answer = Reconciler.Reconcile("Sales", _sales, "Cash", Cash());

        Assert.Contains("Tue 8 Dec: Sales 15 · Cash banked 10 · short 5", answer);
        Assert.Contains("4 day(s) match exactly", answer);
        Assert.Contains("Total: Sales 89 · Cash banked 84 · short 5", answer);   // only the days both cover; Total row ignored
        Assert.Contains("7–12 Dec 2026", answer);
    }

    [Fact]
    public void ReconcilingWorksWhicheverSheetIsAskedFirst() =>
        Assert.Contains("short 5", Reconciler.Reconcile("Cash", Cash(), "Sales", _sales));

    [Fact]
    public void TeachesTheFormulaThatDoesTheCheckInExcel() =>
        Assert.Contains("=B2-SUMIFS(Sales!$F:$F,Sales!$A:$A,A2)", Reconciler.Reconcile("Sales", _sales, "Cash", Cash()));

    [Fact]
    public void ThisWeekVersusLastWeekSaysWhereTheChangeCameFrom()
    {
        var answer = Comparer.Handle("compare this week vs last week", _sales)!;

        Assert.Contains("This week (7–13 Dec 2026): 89", answer);
        Assert.Contains("Last week (30 Nov – 6 Dec 2026): 66", answer);
        Assert.Contains("Change: +23", answer);
        Assert.Contains("Borrowdale: 0 → 30 (+30)", answer);
        Assert.Contains("Sales went up by 23. Mostly Borrowdale (+30), and within Borrowdale mostly Beer (+30).", answer);
    }

    [Fact]
    public void WhyDidItDropSaysSoWhenItDidNot()
    {
        var answer = Comparer.Handle("why did sales drop?", _sales)!;

        Assert.Contains("Latest week (7–13 Dec 2026): 89", answer);   // the latest week in the data
        Assert.Contains("Sales didn't drop: it went up by 23.", answer);
    }

    [Fact]
    public void OnePeriodIsComparedWithThePeriodBefore()
    {
        var answer = Comparer.Handle("compare this week", _sales)!;

        Assert.Contains("The period before (30 Nov – 6 Dec 2026): 66", answer);
    }

    [Fact]
    public void ComparesTwoBranchesInTheOrderAsked()
    {
        var answer = Comparer.Handle("compare msasa and avondale", _sales)!;

        Assert.StartsWith("# Msasa vs Avondale: Sales", answer);
        Assert.Contains("Msasa is ahead by 83", answer);
        Assert.Contains("Beer: Msasa 60 · Avondale 0", answer);
        Assert.StartsWith("# Avondale vs Msasa", Comparer.Handle("compare avondale and msasa", _sales)!);
    }

    [Fact]
    public void AComparisonWithAnEmptyPeriodSaysItIsNotFair() =>
        Assert.Contains("isn't a fair comparison", Comparer.Handle("compare october and november", _sales)!);

    [Fact]
    public void NotEveryMessageIsAComparison() => Assert.Null(Comparer.Handle("total sales for msasa", _sales));

    [Fact]
    public void SummaryTellsWhatMatters()
    {
        var summary = Insights.Summarise("Sales", _sales, ColumnProfiler.Profile(_sales), 0);

        Assert.Contains("Total Sales: 183", summary);
        Assert.Contains("Best day: Sat 12 Dec (30)", summary);
        Assert.Contains("Top: Msasa 109", summary);
        Assert.Contains("Top: Beer 100", summary);
        Assert.Contains("can be trusted", summary);
        Assert.Contains("Try next:", summary);
    }

    [Fact]
    public void PayrollSummaryNamesHighestAndLowest()
    {
        var pay = new Table(TestSheets.Salaries());

        var summary = Insights.Summarise("Salaries", pay, ColumnProfiler.Profile(pay), 0);

        Assert.Contains("average per person", summary);
        Assert.Contains("Highest Net Pay: Rudo Banda 540", summary);
        Assert.Contains("lowest: Nyasha Phiri 435", summary);
    }

    [Fact]
    public void StockMissingIsFoundAndValued()
    {
        var stock = new Table(TestSheets.Build(
            R("Item", "Opening", "Received", "Sold", "Closing", "Cost"),
            R("Beer", 40.0, 20.0, 35.0, 25.0, 18.0),
            R("Whisky", 15.0, 6.0, 9.0, 9.0, 22.0),
            R("Soda", 30.0, 10.0, 22.0, 18.0, 7.5)));

        var issue = NumberChecks.StockVariance(stock)!;

        Assert.Equal("Stock missing: 1 item(s), 3 units worth 66", issue.Title);
        Assert.Contains("Whisky: expected 12, counted 9", issue.Detail);
        Assert.Contains(SheetChecker.Analyze(stock.Grid), i => i.Title.StartsWith("Stock missing"));
    }

    [Fact]
    public void TotalRowsAreNotData()
    {
        var pay = new Table(TestSheets.Build(
            R("Name", "Gross"), R("John", 500.0), R("Rudo", 600.0), R("Tendai", 550.0), R("Total", 1650.0)));

        var total = QueryEngine.Answer(QueryEngine.Parse("total gross", pay)!, pay);
        var average = QueryEngine.Answer(QueryEngine.Parse("average gross", pay)!, pay);

        Assert.Contains("Gross: 1,650", total);
        Assert.Contains("=SUM(B2:B4)", total);          // the range stops above the Total row
        Assert.DoesNotContain("for Total", total);       // "total" is not the name "Total"
        Assert.Contains("Gross: 550", average);          // 3 people, not 4
    }
}
