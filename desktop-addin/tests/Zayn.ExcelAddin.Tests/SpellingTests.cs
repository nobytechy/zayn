using System.Linq;
using Xunit;
using Zayn.ExcelAddin.Smart;

namespace Zayn.ExcelAddin.Tests;

public sealed class SpellingTests
{
    [Theory]
    [InlineData("masasa", "msasa")]
    [InlineData("msasah", "msasa")]
    [InlineData("msas", "msasa")]
    [InlineData("msaas", "msasa")]      // two letters swapped: one mistake
    [InlineData("nyash", "nyasha")]
    [InlineData("avondal", "avondale")]
    [InlineData("borowdale", "borrowdale")]
    public void Typos(string typed, string known) => Assert.True(Fuzzy.IsTypo(typed, known));

    [Theory]
    [InlineData("sales", "msasa")]
    [InlineData("total", "tendai")]
    [InlineData("cbd", "cbe")]          // under 4 letters: never guessed
    [InlineData("msasa", "msasa")]      // the same word is not a typo
    public void NotTypos(string typed, string known) => Assert.False(Fuzzy.IsTypo(typed, known));

    [Fact]
    public void LongerWordsAllowTwoMistakes()
    {
        Assert.Equal(1, Fuzzy.Allowed(5));
        Assert.Equal(2, Fuzzy.Allowed(9));
        Assert.True(Fuzzy.IsTypo("borowdal", "borrowdale"));
    }

    [Fact]
    public void CheckFindsAMisspeltValueInTheData()
    {
        var grid = TestSheets.Column("Branch",
            "Msasa", "Msasa", "Msasa", "Msasa", "Msasa", "Msasa", "Masasa", "CBD", "CBD", "CBD");

        var issue = SheetChecker.Analyze(grid).Single(i => i.Title.Contains("misspelling"));

        Assert.Contains("Masasa", issue.Title);
        Assert.Contains("Msasa", issue.Detail);
        Assert.Contains("change Masasa to Msasa", issue.Detail);
        Assert.Equal(new[] { "A8" }, issue.Cells);
    }

    [Fact]
    public void CheckFindsTheSameValueTypedDifferently()
    {
        var grid = TestSheets.Column("Branch", "Avondale", "Avondale", "Avondale", "avondale", "CBD", "CBD");

        var issue = SheetChecker.Analyze(grid).Single(i => i.Title.Contains("typed differently"));

        Assert.Contains("Avondale / avondale", issue.Title);
        Assert.Equal(new[] { "A5" }, issue.Cells);
    }

    [Fact]
    public void TwoRealWordsThatLookAlikeAreNotFlagged()
    {
        // Wine and Wire are one letter apart, but both are common: neither is a typo of the other.
        var grid = TestSheets.Column("Item", "Wine", "Wine", "Wine", "Wire", "Wire", "Wire");

        Assert.DoesNotContain(SheetChecker.Analyze(grid), i => i.Title.Contains("misspelling"));
    }

    [Fact]
    public void AnEditBasedOnAGuessAlwaysAsksFirst()
    {
        var grid = TestSheets.Salaries();
        SheetEditor.Pending = null;

        var reply = EditCommands.TryHandle("change gross for nyash to 500", new SheetData("Salaries", grid, null), new Table(grid));

        Assert.NotNull(reply);
        Assert.Contains("Did you mean this?", reply);
        Assert.Contains("Nyasha Phiri", reply);
        Assert.NotNull(SheetEditor.Pending);   // waiting for "yes", nothing written
        SheetEditor.Pending = null;
    }

    [Fact]
    public void PartOfANameIsEnough()
    {
        var grid = TestSheets.Salaries();
        var table = new Table(grid);

        var filters = SheetLanguage.Values(SheetLanguage.Normalize("gross for nyasha"), table);

        Assert.Equal("Nyasha Phiri", filters.Single().Values.Single());
    }
}
