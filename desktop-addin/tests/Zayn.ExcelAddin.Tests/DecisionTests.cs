using System;
using System.Collections.Generic;
using System.Linq;
using Xunit;
using Zayn.ExcelAddin.Smart;

namespace Zayn.ExcelAddin.Tests;

/// <summary>Short answers, decisions (what if, needs attention, reorder), and help for beginners.</summary>
public sealed class DecisionTests : IDisposable
{
    private readonly Table _sales = new(TestSheets.Sales());

    public DecisionTests() => DateWords.Today = () => TestSheets.Today;

    public void Dispose()
    {
        DateWords.Today = () => DateTime.Today;
        SheetEditor.Pending = null;
    }

    private static object?[] R(params object?[] cells) => cells;

    private static HashSet<string> Words(string s) => new(s.ToLowerInvariant().Trim('?').Split(' '));

    // ───────────── short answers ─────────────

    [Fact]
    public void AnswersAreShortWithTheDetailsKeptForHow()
    {
        var full = QueryEngine.Answer(QueryEngine.Parse("total sales for msasa", _sales)!, _sales);

        var (shown, details) = Answers.Split(full);

        Assert.Contains("Sales: 109", shown);
        Assert.DoesNotContain("SUMIFS", shown);                 // the formula waits for "how?"
        Assert.Contains("=SUMIFS(", details);
        Assert.Contains("matching rows", details);
    }

    [Fact]
    public void AComparisonLeadsWithTheExplanation()
    {
        var (shown, details) = Answers.Split(Comparer.Handle("compare this week vs last week", _sales)!);

        Assert.Contains("Change: +23", shown);
        Assert.Contains("Mostly Borrowdale (+30)", shown);
        Assert.DoesNotContain("Biggest changes", shown);
        Assert.Contains("Biggest changes by Branch", details);
    }

    [Fact]
    public void WhichBranchIsBestNeedsNoNumberOrAi()
    {
        var plan = QueryEngine.Parse("which branch is best?", _sales);

        Assert.NotNull(plan);
        Assert.Contains("# Top: Msasa", QueryEngine.Answer(plan!, _sales));
        Assert.Contains("# Lowest: CBD", QueryEngine.Answer(QueryEngine.Parse("weakest branch", _sales)!, _sales));   // 10 + 8
    }

    // ───────────── what if ─────────────

    [Fact]
    public void WhatIfAPriceChanges()
    {
        var result = Decisions.WhatIf("what if beer price goes to 3?", "Sales", _sales)!.Value;

        Assert.Contains("If Price for Beer goes from 2.50 to 3.00", result.Message);
        Assert.Contains("Sales for Beer: 100 → 120 (+20, +20%)", result.Message.Replace(" %", "%"));   // 40 beers × 0.50 more
        Assert.Contains("All Sales: 183 → 203", result.Message);
        Assert.Contains("If people buy the same amount", result.Message);
        Assert.Contains("Nothing on your sheet was changed", result.Message);
        Assert.Equal(5, result.Change!.Edits.Count);                              // offered, not applied
        Assert.All(result.Change.Edits, e => Assert.Equal(3.0, e.Value));
    }

    [Fact]
    public void WhatIfSalariesGoUp()
    {
        var pay = new Table(TestSheets.Salaries());

        var message = Decisions.WhatIf("what if salaries go up 10%?", "Salaries", pay)!.Value.Message;

        Assert.Contains("If Gross goes up 10%", message);
        Assert.Contains("Gross: 2,130 → 2,343", message);      // 500+600+550+480
        Assert.Contains("Net Pay: 1,920 → 2,133", message);    // Net = Gross − Deductions follows
    }

    [Theory]
    [InlineData("what if price for beer is 3")]
    [InlineData("if beer price goes up by 0.5")]
    [InlineData("what happens if beer price increases 20%")]
    public void WhatIfWordings(string message) => Assert.NotNull(Decisions.WhatIf(message, "Sales", _sales));

    [Theory]
    [InlineData("total sales for beer")]
    [InlineData("change beer price to 3")]       // an edit, not a question
    [InlineData("what is the total")]
    public void NotWhatIf(string message) => Assert.Null(Decisions.WhatIf(message, "Sales", _sales));

    [Fact]
    public void AWhatIfIsNeverAppliedAsAnEdit()
    {
        var g = TestSheets.Sales();
        Assert.Null(EditCommands.TryHandle("what if price for beer is 3", new SheetData("Sales", g, null), new Table(g)));
    }

    // ───────────── needs attention, reorder ─────────────

    [Fact]
    public void WhichBranchNeedsAttention()
    {
        Assert.True(Decisions.AsksAttention(Words("which branch needs attention?")));
        var (shown, details) = Answers.Split(Decisions.Attention("which branch needs attention?", _sales)!);

        Assert.StartsWith("# Avondale needs attention first", shown);   // down on the week before, small share
        Assert.DoesNotContain("Borrowdale needs", shown);
        Assert.Contains("Avondale:", details);
    }

    [Fact]
    public void AMisspeltOneRowNameIsNotABranchToWorryAbout()
    {
        var g = TestSheets.Build(
            R("Branch", "Sales"), R("Msasa", 100.0), R("Msasa", 90.0), R("Msasa", 95.0), R("CBD", 50.0), R("CBD", 40.0), R("CBD", 45.0),
            R("Masasa", 5.0));

        Assert.StartsWith("# CBD needs attention first", Decisions.Attention("which branch needs attention", new Table(g)));
    }

    [Fact]
    public void WhatToReorder()
    {
        var stock = new Table(TestSheets.Build(
            R("Item", "Opening", "Received", "Sold", "Closing"),
            R("Beer", 40.0, 20.0, 35.0, 25.0),
            R("Wine", 24.0, 12.0, 18.0, 18.0),
            R("Whisky", 15.0, 6.0, 9.0, 12.0),
            R("Water", 20.0, 0.0, 8.0, 12.0)));

        Assert.True(Decisions.AsksReorder(Words("what should I reorder?")));
        var (shown, _) = Answers.Split(Decisions.Reorder(stock)!);

        Assert.StartsWith("# Reorder now", shown);
        Assert.Contains("Beer: 25 left, sells 35 a period", shown);
        Assert.Contains("Soon: Wine", shown);                            // 18 left, sells 18
        Assert.DoesNotContain("Water", shown);                            // 12 left, sells 8: fine
    }

    // ───────────── help for beginners ─────────────

    [Fact]
    public void SuggestionsFitTheSheet()
    {
        Assert.Equal("Which branch is best?", Suggestions.For(_sales, ColumnProfiler.Profile(_sales))[0]);

        var pay = new Table(TestSheets.Salaries());
        Assert.Contains("What if gross goes up 10%?", Suggestions.For(pay, ColumnProfiler.Profile(pay)));

        Assert.Equal("What can you do?", Suggestions.For(null, null)[0]);
    }

    [Theory]
    [InlineData("what can you do?", true)]
    [InlineData("help", true)]
    [InlineData("how can you help me", true)]
    [InlineData("what can I do to increase sales", false)]
    [InlineData("total sales", false)]
    public void RecognisesAskingForHelp(string message, bool help) => Assert.Equal(help, Suggestions.AsksHelp(Words(message), message));

    [Fact]
    public void HelpGivesExamplesForThisSheetAndTheSafetyPromise()
    {
        var help = Suggestions.Help(_sales, ColumnProfiler.Profile(_sales));

        Assert.Contains("• Which branch is best?", help);
        Assert.Contains("• Sales this week", help);
        Assert.Contains("Nothing in your sheet changes unless you say yes", help);
    }
}
