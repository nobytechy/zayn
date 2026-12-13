using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using Xunit;
using Zayn.ExcelAddin.Evidence;

namespace Zayn.ExcelAddin.Tests;

/// <summary>
/// The journal is evidence, so these tests attack it the way a clerk would: edit a line, delete
/// a line, kill Excel mid-write, and check each one is caught (or, for a crash, tolerated).
/// </summary>
public sealed class JournalTests : IDisposable
{
    private static readonly byte[] Key = Encoding.UTF8.GetBytes("test-key-32-bytes-long-123456789");
    private readonly string _folder = Path.Combine(Path.GetTempPath(), "zayn-journal-" + Guid.NewGuid().ToString("N"));
    private readonly DateTimeOffset _now = new(2026, 12, 13, 21, 0, 0, TimeSpan.FromHours(2));

    public void Dispose()
    {
        if (Directory.Exists(_folder))
        {
            Directory.Delete(_folder, true);
        }
    }

    private JournalStore Store(byte[]? key = null) => new(_folder, key ?? Key, @"Local\Zayn.Journal.Test." + Path.GetFileName(_folder));

    private static List<IDictionary<string, object?>> Entries(params string[] cells) =>
        cells.Select(c => (IDictionary<string, object?>)new Dictionary<string, object?> { ["type"] = "edit", ["cell"] = c, ["to"] = "500" }).ToList();

    private string File1 => Directory.GetFiles(_folder, "*.zlog").Single();

    [Fact]
    public void AFreshJournalIsIntact()
    {
        var store = Store();
        store.Append(Entries("A1", "A2", "A3"), _now);

        var check = store.Verify();

        Assert.True(check.Intact);
        Assert.Equal(3, check.Entries);
        Assert.Equal(3, check.Head.Seq);
    }

    [Fact]
    public void EveryAppendContinuesTheChain()
    {
        var store = Store();
        store.Append(Entries("A1"), _now);
        var head = store.Append(Entries("A2", "A3"), _now);

        Assert.Equal(3, head.Seq);
        Assert.True(store.Verify().Intact);
    }

    [Fact]
    public void AnotherExcelWritingToTheSameJournalKeepsTheChain()
    {
        // Two Excel processes = two stores on one folder.
        var first = Store();
        var second = Store();
        first.Append(Entries("A1"), _now);
        second.Append(Entries("B1"), _now);
        first.Append(Entries("A2"), _now);

        var check = first.Verify();
        Assert.True(check.Intact);
        Assert.Equal(3, check.Entries);
    }

    [Fact]
    public void EditingAValueIsCaught()
    {
        var store = Store();
        store.Append(Entries("A1", "A2", "A3"), _now);

        var lines = File.ReadAllLines(File1);
        lines[1] = lines[1].Replace("\"to\":\"500\"", "\"to\":\"50\"");   // hide a salary change
        File.WriteAllLines(File1, lines);

        var check = store.Verify();
        Assert.False(check.Intact);
    }

    [Fact]
    public void DeletingALineIsCaught()
    {
        var store = Store();
        store.Append(Entries("A1", "A2", "A3"), _now);

        var lines = File.ReadAllLines(File1).ToList();
        lines.RemoveAt(1);
        File.WriteAllLines(File1, lines);

        Assert.False(store.Verify().Intact);
    }

    [Fact]
    public void ADifferentKeyCannotSignForUs()
    {
        Store().Append(Entries("A1", "A2"), _now);

        var forged = Store(Encoding.UTF8.GetBytes("someone-elses-key-32-bytes-12345"));
        Assert.False(forged.Verify().Intact);
    }

    [Fact]
    public void ACrashMidWriteIsToleratedAndWritingCarriesOn()
    {
        var store = Store();
        store.Append(Entries("A1", "A2"), _now);
        File.AppendAllText(File1, "{\"seq\":3,\"type\":\"edit\",\"ce");   // Excel killed mid-line

        var afterCrash = store.Verify();
        Assert.True(afterCrash.Intact);
        Assert.Equal(1, afterCrash.Incomplete);

        var head = Store().Append(Entries("A3"), _now);   // the next Excel
        Assert.Equal(3, head.Seq);
        var check = store.Verify();
        Assert.True(check.Intact);
        Assert.Equal(3, check.Entries);
    }

    [Fact]
    public void ANewMonthStartsANewFileButTheSameChain()
    {
        var store = Store();
        store.Append(Entries("A1"), _now);
        store.Append(Entries("A2"), _now.AddMonths(1));

        Assert.Equal(2, Directory.GetFiles(_folder, "*.zlog").Length);
        Assert.True(store.Verify().Intact);
    }

    [Fact]
    public void TheSyncGetsOnlyNewSignedLines()
    {
        var store = Store();
        store.Append(Entries("A1", "A2", "A3"), _now);
        File.AppendAllText(File1, "{\"seq\":4,\"torn");                // a crash mid-write
        store.Append(Entries("A4"), _now);

        var (epoch, lines) = store.ReadSigned(afterSeq: 2, max: 100);

        Assert.Equal(new long[] { 3, 4 }, lines.Select(l => l.Seq).ToArray());   // the torn line is never sent
        Assert.Equal(store.ReadSigned(0, 1).Lines.Single().Hash, epoch);        // epoch = signature of entry 1
        Assert.Contains("\"cell\":\"A4\"", lines[1].Json);
    }

    [Fact]
    public void ReadsEntriesBack()
    {
        var store = Store();
        store.Append(Entries("A1", "B2"), _now);

        var cells = store.ReadSince(_now.AddDays(-1)).Select(e => (string)e["cell"]).ToList();

        Assert.Equal(new[] { "A1", "B2" }, cells);
    }
}
