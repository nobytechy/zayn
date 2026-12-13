using System;
using System.Linq;
using Xunit;
using Zayn.ExcelAddin.Smart;

namespace Zayn.ExcelAddin.Tests;

/// <summary>Telling Zayn a value in everyday words ("add price on snacks of 1").</summary>
public sealed class EditTests : IDisposable
{
    private PendingChange? _written;

    public EditTests()
    {
        SheetEditor.TestWriter = change =>
        {
            _written = change;
            return "Done: 1 cell(s) changed.";
        };
        SheetEditor.Pending = null;
    }

    public void Dispose()
    {
        SheetEditor.TestWriter = null;
        SheetEditor.Pending = null;
    }

    private static Grid Mistakes() => TestSheets.Build(
        new object?[] { "Item", "Qty", "Price" },
        new object?[] { "Beer", 10.0, 2.0 },
        new object?[] { "Wine", 5.0, 8.0 },
        new object?[] { "Juice", 4.0, 3.0 },
        new object?[] { "Soda", 6.0, 1.0 },
        new object?[] { "Snacks", 8.0, null },
        new object?[] { "Ice", 3.0, 0.5 },
        new object?[] { "Cups", 2.0, 2.0 },
        new object?[] { "Water", 12.0, 1.0 });

    private string? Say(string message)
    {
        var g = Mistakes();
        return EditCommands.TryHandle(message, new SheetData("Mistakes", g, null), new Table(g));
    }

    [Theory]
    [InlineData("add price on snacks of 1")]          // the user's own words
    [InlineData("add the price for snacks as 1")]
    [InlineData("fill in price for snacks 1")]
    [InlineData("put 1 as the price for snacks")]
    [InlineData("add 1 as price for snacks")]
    [InlineData("snacks price is 1")]
    [InlineData("the price of snacks should be 1")]
    [InlineData("change snacks price to 1")]
    public void FillsInTheMissingPrice(string message)
    {
        var reply = Say(message);

        Assert.NotNull(reply);
        Assert.Contains("Changed Price", reply);
        var edit = _written!.Edits.Single();
        Assert.Equal((6, 3), (edit.Row, edit.Column));   // C6: Snacks' price
        Assert.Equal(1.0, edit.Value);
    }

    [Fact]
    public void DecimalsAndCurrencySigns() => Assert.Equal(1.5, (Say("snacks price is $1.50") is { } ? _written!.Edits.Single().Value : null));

    [Fact]
    public void ATypoInTheNameAsksFirst()
    {
        var reply = Say("add price on snaks of 1");

        Assert.Contains("Did you mean this?", reply);
        Assert.Null(_written);
        Assert.NotNull(SheetEditor.Pending);
    }

    [Theory]
    [InlineData("total price for snacks")]             // a question
    [InlineData("what is the price for snacks")]
    [InlineData("add more beer to the order")]
    [InlineData("total qty is 36")]                     // no row named: not an edit
    [InlineData("is the price for snacks 1?")]
    public void QuestionsAreNotEdits(string message)
    {
        Assert.Null(Say(message));
        Assert.Null(_written);
    }

    [Fact]
    public void CheckMySheetSaysHowToFillAGap()
    {
        var issue = SheetChecker.Analyze(Mistakes()).Single(i => i.Title.StartsWith("Missing values"));

        Assert.Contains("e.g. \"price for Snacks is …\"", issue.Detail);
        Assert.Contains("Tell me, e.g. \"price for Snacks is …\"", SheetFixer.Prepare("Mistakes", Mistakes()).Message);
    }
}
