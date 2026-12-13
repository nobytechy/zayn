using System;
using System.Collections.Generic;
using System.Linq;
using Xunit;
using Zayn.ExcelAddin.Smart;

namespace Zayn.ExcelAddin.Tests;

/// <summary>Building in Excel: summary sheets, charts, lookup columns, calculated columns, total rows.</summary>
public sealed class BuilderTests
{
    private readonly Table _sales = new(TestSheets.Sales());

    private static object?[] R(params object?[] cells) => cells;

    private static HashSet<string> Words(string s) => new(s.ToLowerInvariant().Split(' '));

    private static CellEdit At(PendingChange change, string address) =>
        change.Edits.Single(e => Excel.CellText.Address(e.Row, e.Column) == address);

    [Fact]
    public void ASummarySheetWithLiveFormulas()
    {
        var (change, message) = Builder.Summary("make a summary sheet of sales by branch and product", "Sales", _sales, chart: false);

        Assert.Equal("Sales by Branch and Product", change!.NewSheet);
        Assert.Equal("Msasa", At(change, "A5").Value);                       // biggest branch first
        Assert.Equal("=SUMIFS(Sales!$F:$F,Sales!$B:$B,$A5,Sales!$C:$C,B$4)", At(change, "B5").Value);
        Assert.Equal("Beer", At(change, "B4").Value);                        // biggest product first
        Assert.Equal("Total", At(change, "F4").Value);                       // 4 products + Total
        Assert.Equal("=SUM(B5:E5)", At(change, "F5").Value);
        Assert.Equal("=SUM(B5:B8)", At(change, "B9").Value);                 // 4 branches, then the total row
        Assert.Null(change.Chart);
        Assert.Contains("The $ in $A5 and B$4 locks", message);
    }

    [Fact]
    public void AChartOfSalesPerDay()
    {
        var (change, message) = Builder.Summary("chart sales per day", "Sales", _sales, chart: true);

        Assert.Equal(new DateTime(2026, 11, 20).ToOADate(), At(change!, "A5").Value);   // a real date, in date order
        Assert.Equal("ddd d mmm", At(change!, "A5").NumberFormat);
        Assert.Equal("=SUMIFS(Sales!$F:$F,Sales!$A:$A,$A5)", At(change!, "B5").Value);
        Assert.Equal(new ChartSpec("A4:B14", ChartKind.Line, "Sales by Day"), change!.Chart);   // 10 days
        Assert.Contains("line chart", message);
    }

    [Fact]
    public void ADateFilterGoesIntoTheFormula()
    {
        DateWords.Today = () => TestSheets.Today;
        try
        {
            var (change, _) = Builder.Summary("make a summary sheet of sales by branch this week", "Sales", _sales, chart: false);

            Assert.Contains("\">=\"&DATE(2026,12,7)", (string)At(change!, "B5").Value);
            Assert.Contains("this week", (string)At(change!, "A1").Value);
        }
        finally
        {
            DateWords.Today = () => DateTime.Today;
        }
    }

    [Fact]
    public void TextDatesGiveValuesNotFormulas()
    {
        var cash = new Table(TestSheets.Build(R("Day", "Cash banked"), R("Mon 07 Dec", 100.0), R("Tue 08 Dec", 200.0), R("Wed 09 Dec", 150.0)));

        var (change, message) = Builder.Summary("chart cash per day", "Cash", cash, chart: true);

        Assert.False(At(change!, "B5").IsFormula);
        Assert.Contains("type real dates", message);
    }

    private static Table PriceList() => new(TestSheets.Build(
        R("Product", "Price", "Cost"), R("Beer", 2.5, 1.5), R("Wine", 8.0, 5.0), R("Whisky", 25.0, 15.0)));

    [Fact]
    public void ALookupColumnWithXlookup()
    {
        var (change, message) = Builder.Lookup("add the cost from Price List", "Sales", _sales, "Price List", PriceList(), ExcelLevel.Excel2021);

        Assert.Equal("Cost", At(change!, "G1").Value);
        Assert.Equal("=XLOOKUP($C2,'Price List'!$A:$A,'Price List'!$C:$C,\"Not found\")", At(change!, "G2").Value);
        Assert.Equal(11, change!.Edits.Count);                    // header + 10 rows
        Assert.Contains("9 of 10 rows found", message);            // Soda isn't on the price list
        Assert.Contains("Not found: Soda", message);
    }

    [Fact]
    public void OlderExcelGetsIndexMatch()
    {
        var (change, message) = Builder.Lookup("add cost from Price List", "Sales", _sales, "Price List", PriceList(), ExcelLevel.Any);

        Assert.Equal("=IFNA(INDEX('Price List'!$C:$C,MATCH($C2,'Price List'!$A:$A,0)),\"Not found\")", At(change!, "G2").Value);
        Assert.Contains("works in every Excel", message);
    }

    [Fact]
    public void ALookupOfAColumnThisSheetAlreadyHasIsNamedClearly()
    {
        var (change, _) = Builder.Lookup("add price from Price List", "Sales", _sales, "Price List", PriceList(), ExcelLevel.Excel2021);

        Assert.Equal("Price (Price List)", At(change!, "G1").Value);
    }

    [Theory]
    [InlineData("add a column total = qty times price", "Total", "=D2*E2")]
    [InlineData("add a profit column = sales minus qty", "Profit", "=F2-D2")]
    [InlineData("add VAT 15% of sales", "Vat", "=ROUND(F2*15%,2)")]
    [InlineData("add commission 5% of sales over 20", "Commission", "=IF(F2>20,ROUND(F2*5%,2),0)")]
    [InlineData("add average price = sales divided by qty", "Average Price", "=IF(D2=0,\"\",F2/D2)")]
    [InlineData("add a column double = sales times 2", "Double", "=F2*2")]
    public void CalculatedColumns(string request, string header, string formula)
    {
        var result = Builder.Column(request, "Sales", _sales);

        Assert.NotNull(result);
        Assert.Equal(header, At(result!.Value.Change!, "G1").Value);
        Assert.Equal(formula, At(result.Value.Change!, "G2").Value);
    }

    [Fact]
    public void NotEveryAddIsACalculatedColumn() => Assert.Null(Builder.Column("add more beer to the order", "Sales", _sales));

    [Fact]
    public void ATotalRow()
    {
        var (change, message) = Builder.TotalRow("Sales", _sales);

        Assert.Equal("Total", At(change!, "B12").Value);           // first text column (Branch)
        Assert.Equal("=SUM(D2:D11)", At(change!, "D12").Value);    // Qty
        Assert.Equal("=SUM(F2:F11)", At(change!, "F12").Value);    // Sales
        Assert.DoesNotContain(change!.Edits, e => e.Column == 5);  // Price: adding prices up means nothing
        Assert.Contains("Sales: 183", message);
    }

    [Fact]
    public void NoSecondTotalRow()
    {
        var pay = new Table(TestSheets.Build(R("Name", "Gross"), R("John", 500.0), R("Total", 500.0)));

        Assert.Contains("already a total row", Builder.TotalRow("Salaries", pay).Message);
    }

    [Fact]
    public void SafeSheetNames()
    {
        var taken = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "Sales by Branch" };

        Assert.Equal("Sales by Branch (2)", SheetEditor.SafeSheetName("Sales by Branch", taken));
        Assert.Equal("Sales by BranchProduct Dec", SheetEditor.SafeSheetName("Sales by Branch/Product: Dec", taken));
        Assert.Equal(31, SheetEditor.SafeSheetName(new string('x', 40), taken).Length);
    }

    [Theory]
    [InlineData("make a summary sheet by branch", true)]
    [InlineData("create a pivot of sales", true)]
    [InlineData("give me a summary of this sheet", false)]   // a question: Zayn answers in the chat
    [InlineData("summarise this sheet", false)]
    public void SummarySheetOrSummaryAnswer(string message, bool sheet) =>
        Assert.Equal(sheet, Builder.WantsSummarySheet(Words(message)));

    [Fact]
    public void SheetNamesWithSpacesAreQuoted()
    {
        Assert.Equal("Sales", Builder.Quote("Sales"));
        Assert.Equal("'Price List'", Builder.Quote("Price List"));
        Assert.Equal("'Joe''s'", Builder.Quote("Joe's"));
    }
}
