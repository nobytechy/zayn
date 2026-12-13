using System.Linq;
using Xunit;
using Zayn.ExcelAddin.Smart;

namespace Zayn.ExcelAddin.Tests;

/// <summary>The Excel teacher: the function guide and plain-words formula explanations.</summary>
public sealed class TeachingTests
{
    [Theory]
    [InlineData("how do I use vlookup?", "VLOOKUP")]
    [InlineData("explain SUMIFS", "SUMIFS")]
    [InlineData("what does xlookup do", "XLOOKUP")]
    [InlineData("teach me the IF function", "IF")]
    [InlineData("how to use if", "IF")]
    [InlineData("what is IFERROR for", "IFERROR")]
    public void FindsTheFunctionAsked(string question, string function)
    {
        Assert.True(FunctionGuide.IsAbout(question));
        Assert.Equal(function, FunctionGuide.Mentioned(question).First().Name);
    }

    [Theory]
    [InlineData("what's the total sales today")]       // "total" and "today" are words here, not functions
    [InlineData("if msasa sales are low what should I do")]
    [InlineData("sort out the mistakes")]
    public void EverydayWordsAreNotFunctions(string question) => Assert.False(FunctionGuide.IsAbout(question));

    [Fact]
    public void ExplainsWithAnExampleAndTheVersionsThatHaveIt()
    {
        var answer = FunctionGuide.Explain("how do I use xlookup", ExcelLevel.Excel2021);

        Assert.Contains("# XLOOKUP", answer);
        Assert.Contains("Example:", answer);
        Assert.Contains("Works in: Excel 2021, 2024 and 365", answer);
        Assert.DoesNotContain("Not in your Excel", answer);
    }

    [Fact]
    public void OlderExcelGetsTheOlderWay()
    {
        var answer = FunctionGuide.Explain("how do I use xlookup", ExcelLevel.Any);

        Assert.Contains("⚠ Not in your Excel", answer);
        Assert.Contains("INDEX(", answer);   // the way that works in Excel 2013
    }

    [Fact]
    public void ComparesTwoFunctions()
    {
        var answer = FunctionGuide.Explain("vlookup vs xlookup, which is better?", ExcelLevel.Excel2021);

        Assert.StartsWith("# VLOOKUP vs XLOOKUP", answer);
        Assert.Contains("XLOOKUP is the modern VLOOKUP", answer);
    }

    [Fact]
    public void TheEssentialsList()
    {
        Assert.True(FunctionGuide.AsksForEssentials("which excel functions should I know?"));
        var answer = FunctionGuide.EssentialsList(ExcelLevel.Any);
        Assert.Contains("SUMIFS:", answer);
        Assert.Contains("XLOOKUP: Finds a value in one column and returns the matching value from another. Exact match by default. (not in your Excel)", answer);
    }

    [Fact]
    public void EveryFunctionIsComplete() =>
        Assert.True(FunctionGuide.All.All(f => f.What.Length > 0 && f.Example.Length > 0 && f.Syntax.StartsWith(f.Name + "(")));

    // ───────────── formulas in plain words ─────────────

    private static Table Mistakes() => new(TestSheets.Build(
        new object?[] { "Item", "Qty", "Price", "Total" },
        new object?[] { "Beer", 10.0, 2.0, "=20" },
        new object?[] { "Wine", 5.0, 8.0, "=40" },
        new object?[] { "Juice", 4.0, 3.0, "=12" },
        new object?[] { "Soda", 6.0, 1.0, "=18" },
        new object?[] { "Ice", 3.0, 0.5, "=1.5" }));

    private static Table WithFormulas()
    {
        var t = Mistakes();
        for (var r = 1; r <= 5; r++)
        {
            t.Grid.Formulas[r, 3] = $"=B{r + 1}*C{r + 1}";
            t.Grid.R1C1[r, 3] = "=RC[-2]*RC[-1]";
        }

        t.Grid.Formulas[4, 3] = "=B5*C4";          // the slip, in row 5
        t.Grid.R1C1[4, 3] = "=RC[-2]*R[-1]C[-1]";
        return t;
    }

    [Fact]
    public void ArithmeticInWords()
    {
        var answer = FormulaExplainer.Explain("D2", "=B2*C2", WithFormulas());

        Assert.Contains("In words: Qty of Beer (B2) × Price of Beer (C2).", answer);
    }

    [Fact]
    public void AWrongRowIsPointedOut()
    {
        var answer = FormulaExplainer.Explain("D5", "=B5*C4", WithFormulas());

        Assert.Contains("Price of Juice (C4)  ← row 4, not this row (5)", answer);
        Assert.Contains("different from the rest of its column, which use =B5*C5", answer);
    }

    [Fact]
    public void SumifsInWords()
    {
        var sales = new Table(TestSheets.Sales());
        var answer = FormulaExplainer.Explain("H2", "=SUMIFS(F2:F11,B2:B11,\"Msasa\",A2:A11,\">=\"&DATE(2026,12,7))", sales);

        Assert.Contains("Adds up F2:F11 (Sales) for rows where B2:B11 (Branch) is \"Msasa\" and A2:A11 (Date) is at least 7 Dec 2026.", answer);
        Assert.Contains("> Learn more: say \"explain SUMIFS\".", answer);
    }

    [Fact]
    public void VlookupWithoutFalseIsATrap()
    {
        var answer = FormulaExplainer.Explain("E2", "=VLOOKUP(C2,Prices!A:C,2)", null);

        Assert.Contains("Looks for C2 in the first column of columns A–C of Prices and returns column 2 of that row (nearest match).", answer);
        Assert.Contains("VLOOKUP without FALSE", answer);
    }

    [Fact]
    public void XlookupAcrossSheets()
    {
        var answer = FormulaExplainer.Explain("G2", "=XLOOKUP(C2,Prices!A:A,Prices!B:B,\"Not found\")", null);

        Assert.Contains("returns the matching value from column B of Prices, or \"Not found\" if it isn't found.", answer);
    }

    [Fact]
    public void ATypedRateIsBetterInItsOwnCell() =>
        Assert.Contains("The number 0.15 is typed into the formula", FormulaExplainer.Explain("G2", "=F2*0.15", null));

    [Fact]
    public void AValueIsNotAFormula() => Assert.Contains("has no formula", FormulaExplainer.Explain("B2", "10", null));

    [Theory]
    [InlineData("F2:F40,B2:B40,\"Msasa, CBD\",C2:C40,IF(A1>0,1,2)", 5)]
    [InlineData("A1", 1)]
    public void SplitsArgumentsOnlyAtTheTopLevel(string inside, int count) => Assert.Equal(count, FormulaExplainer.Arguments(inside).Count);
}
