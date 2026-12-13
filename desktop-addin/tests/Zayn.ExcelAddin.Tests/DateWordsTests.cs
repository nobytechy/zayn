using System;
using System.Collections.Generic;
using Xunit;
using Zayn.ExcelAddin.Smart;

namespace Zayn.ExcelAddin.Tests;

public sealed class DateWordsTests : IDisposable
{
    public DateWordsTests() => DateWords.Today = () => TestSheets.Today;   // Sunday 13 Dec 2026

    public void Dispose() => DateWords.Today = () => DateTime.Today;

    [Theory]
    [InlineData("sales today", "2026-12-13", "2026-12-14")]
    [InlineData("what did we sell yesterday", "2026-12-12", "2026-12-13")]
    [InlineData("sales this week", "2026-12-07", "2026-12-14")]          // weeks start Monday
    [InlineData("last week", "2026-11-30", "2026-12-07")]
    [InlineData("this month", "2026-12-01", "2026-12-14")]
    [InlineData("msasa last month", "2026-11-01", "2026-12-01")]
    [InlineData("this year", "2026-01-01", "2026-12-14")]
    [InlineData("last 7 days", "2026-12-07", "2026-12-14")]
    [InlineData("past 2 weeks", "2026-11-30", "2026-12-14")]
    [InlineData("sales in november", "2026-11-01", "2026-12-01")]
    [InlineData("november 2025", "2025-11-01", "2025-12-01")]
    [InlineData("december", "2026-12-01", "2027-01-01")]
    [InlineData("in may", "2026-05-01", "2026-06-01")]
    [InlineData("jan 2026", "2026-01-01", "2026-02-01")]
    [InlineData("sales for jan", "2026-01-01", "2026-02-01")]
    [InlineData("sales on 13/12/2026", "2026-12-13", "2026-12-14")]      // day first
    [InlineData("12/13/2026", "2026-12-13", "2026-12-14")]               // can only be month first
    [InlineData("1/12", "2026-12-01", "2026-12-02")]                     // no year: this year
    [InlineData("25/12", "2025-12-25", "2025-12-26")]                    // no year, in the future: last year
    [InlineData("2026-12-05", "2026-12-05", "2026-12-06")]
    [InlineData("13.12.2026", "2026-12-13", "2026-12-14")]
    [InlineData("13th december", "2026-12-13", "2026-12-14")]
    [InlineData("dec 5", "2026-12-05", "2026-12-06")]
    [InlineData("from 1 dec to 10 dec", "2026-12-01", "2026-12-11")]
    [InlineData("between 1/12 and 5/12", "2026-12-01", "2026-12-06")]
    [InlineData("1 to 10 december", "2026-12-01", "2026-12-11")]
    [InlineData("10 dec - 1 dec", "2026-12-01", "2026-12-11")]          // backwards still works
    [InlineData("since 1 dec", "2026-12-01", "2026-12-14")]
    [InlineData("friday", "2026-12-11", "2026-12-12")]                   // most recent Friday
    [InlineData("sunday", "2026-12-13", "2026-12-14")]                   // today is Sunday
    [InlineData("last sunday", "2026-12-06", "2026-12-07")]
    [InlineData("october to november", "2026-10-01", "2026-12-01")]
    public void Understands(string question, string from, string until)
    {
        var range = DateWords.Find(question);

        Assert.NotNull(range);
        Assert.Equal(DateTime.Parse(from), range!.From);
        Assert.Equal(DateTime.Parse(until), range.Until);
    }

    [Theory]
    [InlineData("change beer price to 2.5")]          // a price, not 2 May
    [InlineData("top 3 products")]
    [InlineData("may i see the sales")]               // "may" the verb
    [InlineData("did jan pay")]                       // Jan the person: no number or "in/for/of" before it
    [InlineData("breakdown for msasa")]
    [InlineData("call 0774603865")]
    public void IgnoresThingsThatAreNotDates(string question) => Assert.Null(DateWords.Find(question));

    [Fact]
    public void UnderstandsMisspeltMonthsAndSaysSo()
    {
        var guesses = new List<string>();
        var range = DateWords.Find("sales in novembr", guesses);

        Assert.NotNull(range);
        Assert.Equal(11, range!.From.Month);
        Assert.Contains(guesses, g => g.Contains("November"));
    }

    [Theory]
    [InlineData("sales this week", "this week (7–13 Dec 2026)")]
    [InlineData("last month", "last month (1–30 Nov 2026)")]
    [InlineData("november", "November 2026")]
    [InlineData("from 28 nov to 3 dec", "28 Nov – 3 Dec 2026")]
    [InlineData("13/12/2026", "Sun 13 Dec 2026")]
    public void LabelsReadNaturally(string question, string label) => Assert.Equal(label, DateWords.Find(question)!.Label);

    [Theory]
    [InlineData("sales per day", "Day")]
    [InlineData("daily sales", "Day")]
    [InlineData("sales by date", "Day")]
    [InlineData("weekly totals", "Week")]
    [InlineData("msasa by month", "Month")]
    public void FindsPeriods(string question, string period) =>   // a string: xUnit tests are public, Period is internal
        Assert.Equal((Period)Enum.Parse(typeof(Period), period), DateWords.FindPeriod(question));

    [Fact]
    public void ReadsDateCells()
    {
        Assert.Equal(new DateTime(2026, 12, 13), DateWords.FromCell(new DateTime(2026, 12, 13).ToOADate()));
        Assert.Equal(new DateTime(2026, 12, 13), DateWords.FromCell("13/12/2026"));
        Assert.Equal(new DateTime(2026, 12, 7), DateWords.FromCell("Mon 07 Dec"));   // no year: this year
        Assert.Equal(new DateTime(2026, 12, 5), DateWords.FromCell("2026-12-05"));
        Assert.Null(DateWords.FromCell("Msasa"));
        Assert.Null(DateWords.FromCell(null));
    }

    [Fact]
    public void BucketsByWeekAndMonth()
    {
        var thursday = new DateTime(2026, 12, 10);
        Assert.Equal(("Week of 7 Dec", new DateTime(2026, 12, 7)), DateWords.Bucket(thursday, Period.Week, false));
        Assert.Equal(("Dec 2026", new DateTime(2026, 12, 1)), DateWords.Bucket(thursday, Period.Month, false));
        Assert.Equal("Thu 10 Dec", DateWords.Bucket(thursday, Period.Day, false).Key);
    }
}
