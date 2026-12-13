using System;
using System.IO;
using Xunit;
using Zayn.ExcelAddin.Activity;

namespace Zayn.ExcelAddin.Tests;

public sealed class WorkbookIdentityTests
{
    private const string Msasa = @"C:\Branches\Msasa stock.xlsx";
    private const string Copy = @"D:\USB\Msasa stock (2).xlsx";
    private static readonly Func<string, bool> AllExist = _ => true;

    [Fact]
    public void NewIdsLookRightAndAreUnique()
    {
        var a = WorkbookIdentity.NewId();

        Assert.True(WorkbookIdentity.IsValid(a));
        Assert.NotEqual(a, WorkbookIdentity.NewId());
        Assert.False(WorkbookIdentity.IsValid("wb_123"));
        Assert.False(WorkbookIdentity.IsValid(null));
    }

    [Fact]
    public void AnIdInTheFileWins()
    {
        var id = WorkbookIdentity.NewId();
        var result = new WorkbookIndex().Resolve(id, Msasa, AllExist);

        Assert.Equal(id, result.Id);
        Assert.Equal(IdSource.File, result.Source);
        Assert.Null(result.CopyOf);
    }

    [Fact]
    public void AFirstTimeWorkbookGetsANewId()
    {
        var result = new WorkbookIndex().Resolve(null, Msasa, AllExist);

        Assert.Equal(IdSource.New, result.Source);
        Assert.True(WorkbookIdentity.IsValid(result.Id));
    }

    [Fact]
    public void AViewedOnlyFileKeepsItsIdThroughThePcIndex()
    {
        // Opened and closed without saving: the ID never reached the file. Next time, same ID.
        var index = new WorkbookIndex();
        var first = index.Resolve(null, Msasa, AllExist);
        var again = index.Resolve(null, Msasa, AllExist);

        Assert.Equal(first.Id, again.Id);
        Assert.Equal(IdSource.Index, again.Source);
    }

    [Fact]
    public void ACopyIsNoticedTheFirstTimeItOpens()
    {
        var index = new WorkbookIndex();
        var id = index.Resolve(null, Msasa, AllExist).Id;   // the original, stamped and saved

        var copy = index.Resolve(id, Copy, AllExist);        // the copied file carries the same ID

        Assert.Equal(id, copy.Id);
        Assert.Equal(Msasa, copy.CopyOf);
    }

    [Fact]
    public void ACopyIsReportedOnceNotEveryTime()
    {
        // e.g. a monthly sheet saved as next month's: say so once, then it's just a workbook.
        var index = new WorkbookIndex();
        var id = index.Resolve(null, Msasa, AllExist).Id;
        index.Resolve(id, Copy, AllExist);

        Assert.Null(index.Resolve(id, Copy, AllExist).CopyOf);
    }

    [Fact]
    public void AMovedFileIsNotACopy()
    {
        // The original no longer exists at its old place: it was moved, not copied.
        var index = new WorkbookIndex();
        var id = index.Resolve(null, Msasa, AllExist).Id;

        var moved = index.Resolve(id, Copy, path => path != Msasa);

        Assert.Null(moved.CopyOf);
    }

    [Fact]
    public void PathsAreMatchedWithoutCaringAboutCapitals()
    {
        var index = new WorkbookIndex();
        var id = index.Resolve(null, Msasa, AllExist).Id;

        Assert.Equal(id, index.Resolve(null, Msasa.ToUpperInvariant(), AllExist).Id);
    }

    [Fact]
    public void TheIndexSurvivesBeingSavedAndLoaded()
    {
        var file = Path.Combine(Path.GetTempPath(), "zayn-index-" + Guid.NewGuid().ToString("N") + ".json");
        try
        {
            var index = WorkbookIndex.Load(file);
            var id = index.Resolve(null, Msasa, AllExist).Id;
            index.Save();

            var reloaded = WorkbookIndex.Load(file);
            Assert.Equal(1, reloaded.Count);
            Assert.Equal(id, reloaded.Resolve(null, Msasa, AllExist).Id);
        }
        finally
        {
            File.Delete(file);
        }
    }

    [Fact]
    public void SaveAsReadsClearly()
    {
        var finding = new Finding(FindingKind.SavedAs, "Salaries Dec.xlsx", "", "", "", "Salaries.xlsx", "Salaries Dec.xlsx", 1);

        Assert.Equal("Saved as a new file: Salaries.xlsx → Salaries Dec.xlsx (the original keeps the old contents)", finding.Describe());
        Assert.Equal(ReportLevel.Info, SessionReport.LevelFor(new[] { finding }));
    }
}
