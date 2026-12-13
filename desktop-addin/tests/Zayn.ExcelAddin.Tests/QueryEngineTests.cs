using System;
using System.Linq;
using Xunit;
using Zayn.ExcelAddin.Smart;

namespace Zayn.ExcelAddin.Tests;

/// <summary>Questions in, exact numbers out. Every expected total is worked out in <see cref="TestSheets.Sales"/>.</summary>
public sealed class QueryEngineTests : IDisposable
{
    private readonly Table _sales = new(TestSheets.Sales());

    public QueryEngineTests() => DateWords.Today = () => TestSheets.Today;

    public void Dispose() => DateWords.Today = () => DateTime.Today;

    private string Ask(string question)
    {
        var plan = QueryEngine.Parse(question, _sales);
        Assert.NotNull(plan);
        return QueryEngine.Answer(plan!, _sales);
    }

    [Fact]
    public void FindsTheColumnsAndTheDateColumn()
    {
        Assert.Equal(new[] { "Date", "Branch", "Product", "Qty", "Price", "Sales" }, _sales.Names);
        Assert.Equal(0, _sales.DateColumn);
    }

    [Fact]
    public void TotalSales() => Assert.Contains("Sales: 183", Ask("what's the total sales?"));

    [Fact]
    public void FiltersByAValue() => Assert.Contains("Sales: 109", Ask("total sales for Msasa"));

    [Theory]
    [InlineData("total sales for MSASA")]
    [InlineData("total sales for msasa")]
    public void IgnoresCase(string question) => Assert.Contains("Sales: 109", Ask(question));

    [Theory]
    [InlineData("total sales for msasah", "msasah")]
    [InlineData("total sales for masasa", "masasa")]
    public void UnderstandsTyposAndSaysSo(string question, string typo)
    {
        var plan = QueryEngine.Parse(question, _sales)!;

        Assert.Equal("Msasa", plan.Filters.Single().Values.Single());
        var answer = QueryEngine.Answer(plan, _sales);
        Assert.Contains("Sales: 109", answer);
        Assert.Contains($"I read “{typo}” as Msasa", answer);
    }

    [Fact]
    public void DoesNotGuessWhenTheWordIsRight() => Assert.Null(QueryEngine.Parse("total sales for msasa", _sales)!.Guesses);

    [Fact]
    public void BreakdownSplitsByTheNextUsefulColumn()
    {
        var answer = Ask("give me breakdown for Msasa sales");

        Assert.Contains("by Product", answer);
        Assert.Contains("Beer: 60", answer);       // 25 + 15 + 20
    }

    [Fact]
    public void ThisWeek()
    {
        var answer = Ask("sales this week");

        Assert.Contains("Sales: 89", answer);
        Assert.Contains("this week (7–13 Dec 2026)", answer);
        Assert.Contains("5 matching rows", answer);
    }

    [Fact]
    public void ValueAndDateTogether() => Assert.Contains("Sales: 39", Ask("msasa sales this week"));

    [Fact]
    public void ValueAndDateWithoutNamingAColumn() => Assert.Contains("Sales: 50", Ask("msasa last week"));

    [Fact]
    public void AMonth() => Assert.Contains("Sales: 28", Ask("total sales in november"));

    [Fact]
    public void ADateRange() => Assert.Contains("Sales: 66", Ask("sales from 30/11 to 6/12"));

    [Fact]
    public void ExcelFormulaIncludesTheDates()
    {
        var answer = Ask("sales this week");

        Assert.Contains("=SUMIFS(F2:F11,A2:A11,\">=\"&DATE(2026,12,7),A2:A11,\"<\"&DATE(2026,12,14))", answer);
    }

    [Fact]
    public void PerDayIsInDateOrderWithRealDates()
    {
        var answer = Ask("sales per day");

        Assert.Contains("by day", answer);
        Assert.DoesNotContain("46", answer.Split('\n').First(l => l.Contains("Fri 20 Nov")));   // no raw date numbers
        Assert.True(answer.IndexOf("Fri 20 Nov", StringComparison.Ordinal) < answer.IndexOf("Sat 12 Dec", StringComparison.Ordinal));
    }

    [Fact]
    public void SplittingByTheDateColumnMeansPerDay() =>
        Assert.Equal(Period.Day, QueryEngine.Parse("sales by date", _sales)!.Period);

    [Fact]
    public void PerMonth()
    {
        var answer = Ask("sales by month");

        Assert.Contains("Nov 2026: 28", answer);
        Assert.Contains("Dec 2026: 155", answer);
    }

    [Fact]
    public void FollowUpChangesOnlyTheDates()
    {
        var first = QueryEngine.Parse("msasa sales this week", _sales)!;
        var next = QueryEngine.ParseFollowUp("what about last week", _sales, first);

        Assert.NotNull(next);
        Assert.Equal("Msasa", next!.Filters.Single().Values.Single());
        Assert.Contains("Sales: 50", QueryEngine.Answer(next, _sales));
    }

    [Fact]
    public void FollowUpChangesOnlyTheValue()
    {
        var first = QueryEngine.Parse("msasa sales this week", _sales)!;
        var next = QueryEngine.ParseFollowUp("what about Avondale?", _sales, first)!;

        Assert.Contains("Sales: 10", QueryEngine.Answer(next, _sales));   // Avondale this week
    }

    [Fact]
    public void FollowUpCanDropTheDates()
    {
        var first = QueryEngine.Parse("msasa sales this week", _sales)!;
        var next = QueryEngine.ParseFollowUp("what about all time", _sales, first)!;

        Assert.Null(next.Dates);
        Assert.Contains("Sales: 109", QueryEngine.Answer(next, _sales));
    }

    [Fact]
    public void ANewQuestionIsNotTreatedAsAFollowUp()
    {
        var first = QueryEngine.Parse("msasa sales this week", _sales)!;
        Assert.Null(QueryEngine.ParseFollowUp("which branch is performing well", _sales, first));
    }

    [Fact]
    public void SalesPerBranchWithoutSayingTotal()
    {
        var answer = Ask("sales per branch");

        Assert.Contains("by Branch", answer);
        Assert.Contains("Msasa: 109", answer);
    }

    [Fact]
    public void TopBranch()
    {
        var answer = Ask("top 1 branch by sales");

        Assert.Contains("# Top: Msasa", answer);
    }

    [Fact]
    public void NoRowsIsSaidPlainly() => Assert.Contains("no rows", Ask("sales for msasa on 3/12/2026"));

    [Fact]
    public void TextDatesWithATotalRowUnderneath()
    {
        // Like the test workbook's Cash sheet: dates typed as text ("Fri 11 Dec"), then a total row.
        var cash = new Table(TestSheets.Build(
            new object?[] { "Day", "Cash banked" },
            new object?[] { "Thu 10 Dec", 1100.0 },
            new object?[] { "Fri 11 Dec", 1675.0 },
            new object?[] { "Sat 12 Dec", 2010.0 },
            new object?[] { "Week total", "=4785" }));

        Assert.Equal(0, cash.DateColumn);
        var plan = QueryEngine.Parse("cash on fri 11 dec", cash);
        Assert.NotNull(plan);
        var answer = QueryEngine.Answer(plan!, cash);
        Assert.Contains("1675", new string(answer.Where(ch => char.IsLetterOrDigit(ch) || ch == ' ' || ch == ':').ToArray()));   // any thousands separator
        Assert.DoesNotContain("=SUMIFS", answer);   // text dates: Excel couldn't compare them, so no formula
    }

    [Fact]
    public void DatesOnASheetWithoutDatesAreIgnored()
    {
        var salaries = new Table(TestSheets.Salaries());

        Assert.Null(salaries.DateColumn);
        var plan = QueryEngine.Parse("total gross this week", salaries);
        Assert.Null(plan?.Dates);
    }
}
