using System;
using System.Collections.Generic;
using System.Linq;
using Xunit;
using Zayn.ExcelAddin.Activity;

namespace Zayn.ExcelAddin.Tests;

/// <summary>How changes are judged, and how a report is rebuilt after Excel is killed.</summary>
public sealed class ActivityTests
{
    private static readonly DateTimeOffset Morning = new(2026, 12, 13, 9, 0, 0, TimeSpan.FromHours(2));

    private static CellStory Story(string header, string label, CellState initial, params CellState[] values) =>
        new("Salaries", "B5", header, label, initial, values, false);

    private static CellState Value(string text) => CellState.FromShown(text, false);

    private static CellState Formula(string text) => CellState.FromShown(text, true);

    private static Classified Classify(params CellStory[] stories) =>
        ChangeClassifier.Classify(stories, Array.Empty<Finding>(), Morning, Morning.AddHours(1));

    [Fact]
    public void TypingIntoEmptyCellsIsNormalWork()
    {
        var result = Classify(Story("Gross", "New Person", CellState.Blank, Value("300")));

        Assert.Empty(result.Findings);
        Assert.Equal(1, result.NewEntries);
    }

    [Fact]
    public void ChangingASalaryIsReportedWithItsMeaning()
    {
        var finding = Classify(Story("Gross", "Nyasha Phiri", Value("480"), Value("900"))).Findings.Single();

        Assert.Equal(FindingKind.Modified, finding.Kind);
        Assert.Contains("Gross for \"Nyasha Phiri\": 480 → 900", finding.Describe());
        Assert.True(finding.Risk >= 5);   // money column + big jump
    }

    [Fact]
    public void TypingOverAFormulaIsAnAlert()
    {
        var finding = Classify(Story("Net Pay", "John Moyo", Formula("=B2-C2"), Value("700"))).Findings.Single();

        Assert.Equal(FindingKind.FormulaOverwritten, finding.Kind);
        Assert.Equal(ReportLevel.Alert, SessionReport.LevelFor(new[] { finding }));
    }

    [Fact]
    public void ChangedThenPutBackIsStillReported()
    {
        var finding = Classify(Story("Gross", "John Moyo", Value("500"), Value("800"), Value("500"))).Findings.Single();

        Assert.Equal(FindingKind.ChangedBack, finding.Kind);
    }

    [Fact]
    public void LateNightChangesWeighMore()
    {
        var story = Story("Notes", "x", Value("a"), Value("b"));
        var day = ChangeClassifier.Classify(new[] { story }, Array.Empty<Finding>(), Morning, Morning.AddHours(1)).Findings.Single();
        var night = ChangeClassifier.Classify(new[] { story }, Array.Empty<Finding>(), Morning.AddHours(14), Morning.AddHours(15)).Findings.Single();

        Assert.Equal(day.Risk + 1, night.Risk);
    }

    // ───────────── crash recovery ─────────────

    private static Dictionary<string, object> E(string type, params (string, object)[] fields)
    {
        var entry = new Dictionary<string, object> { ["type"] = type, ["session"] = "s1", ["at"] = Morning.ToString("o") };
        foreach (var (name, value) in fields)
        {
            entry[name] = value;
        }

        return entry;
    }

    [Fact]
    public void RebuildsTheReportOfASessionExcelNeverClosed()
    {
        var entries = new[]
        {
            E("session-start", ("workbook", "Salaries.xlsx"), ("path", @"C:\pay\Salaries.xlsx"), ("user", "clerk"), ("machine", "PC1"), ("pid", 4242), ("pstart", "x")),
            E("edit", ("sheet", "Salaries"), ("cell", "B5"), ("from", "480"), ("to", "900"), ("header", "Gross"), ("label", "Nyasha Phiri")),
            E("edit", ("sheet", "Salaries"), ("cell", "B5"), ("from", "900"), ("to", "950")),
            E("edit", ("sheet", "Salaries"), ("cell", "A9"), ("from", ""), ("to", "New Person")),
        };

        var session = Recovery.Rebuild(entries)["s1"];
        Assert.True(session.Started);
        Assert.False(session.Ended);

        var report = Recovery.BuildReport(session, fileTimeUtc: null);
        Assert.NotNull(report);
        Assert.Contains(report!.Findings, f => f.Kind == FindingKind.ClosedAbnormally);
        var change = report.Findings.Single(f => f.Kind == FindingKind.Modified);
        Assert.Equal("480", change.Before);   // net change: first "from" to last "to"
        Assert.Equal("950", change.After);
        Assert.Equal("Gross", change.Header);
        Assert.Equal(1, report.NewEntries);
        Assert.Equal("clerk", report.User);
    }

    [Fact]
    public void AFinishedSessionIsLeftAlone()
    {
        var entries = new[]
        {
            E("session-start", ("workbook", "a.xlsx"), ("pid", 1), ("pstart", "x")),
            E("edit", ("sheet", "S"), ("cell", "A1"), ("from", "1"), ("to", "2")),
            E("session-end"),
        };

        Assert.True(Recovery.Rebuild(entries)["s1"].Ended);
    }

    [Fact]
    public void ASessionThatOnlyLookedHasNoReport()
    {
        var session = Recovery.Rebuild(new[] { E("session-start", ("workbook", "a.xlsx"), ("pid", 1), ("pstart", "x")) })["s1"];

        Assert.Null(Recovery.BuildReport(session, null));
    }

    [Fact]
    public void OutsideChangesReadClearly()
    {
        var finding = new Finding(FindingKind.ChangedOutside, "Salaries", "B5", "Gross", "Nyasha Phiri", "480", "900", 6);

        Assert.Equal("Gross for \"Nyasha Phiri\": 480 → 900  (+88%) while Zayn wasn't watching", finding.Describe());
    }
}
