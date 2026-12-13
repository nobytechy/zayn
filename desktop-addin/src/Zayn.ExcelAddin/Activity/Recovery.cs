using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using Zayn.ExcelAddin.Diagnostics;
using Zayn.ExcelAddin.Evidence;

namespace Zayn.ExcelAddin.Activity;

/// <summary>
/// When Zayn starts, finishes the sessions an earlier Excel never closed (it crashed, the power
/// went, or a clerk killed Excel in Task Manager) by rebuilding their reports from the journal.
/// </summary>
/// <remarks>
/// A session counts as unfinished when the journal has its "session-start" but no "session-end",
/// AND the Excel process that wrote it is gone. Several Excels can run at once, so the process id
/// plus its start time tells a live session (leave it alone) from a dead one (recover it).
/// </remarks>
internal static class Recovery
{
    private const int LookBackDays = 40;

    public static void Run()
    {
        var store = Journal.Store;
        if (store == null)
        {
            return;
        }

        // Two Excels starting together must not both recover the same session.
        using var mutex = new Mutex(false, @"Local\Zayn.Recovery");
        var owned = false;
        try
        {
            try
            {
                owned = mutex.WaitOne(0);
            }
            catch (AbandonedMutexException)
            {
                owned = true;
            }

            if (!owned)
            {
                return;   // another Excel is recovering right now
            }

            var sessions = Rebuild(store.ReadSince(DateTimeOffset.Now.AddDays(-LookBackDays)));
            var recovered = 0;
            foreach (var session in sessions.Values.Where(s => !s.Ended && s.Started && !IsAlive(s.Pid, s.ProcessStart)))
            {
                Finish(session);
                recovered++;
            }

            if (recovered > 0)
            {
                Log.Info($"Recovery: finished {recovered} session(s) left open by an earlier Excel");
            }
        }
        catch (Exception ex)
        {
            Log.Error("Recovery failed", ex);
        }
        finally
        {
            if (owned)
            {
                mutex.ReleaseMutex();
            }
        }
    }

    /// <summary>A session as the journal tells it.</summary>
    internal sealed class Unfinished
    {
        public Unfinished(string id) => Id = id;

        public string Id { get; }

        public bool Started { get; set; }

        public bool Ended { get; set; }

        public string Workbook { get; set; } = string.Empty;

        public string? WorkbookId { get; set; }

        public string? Path { get; set; }

        public string User { get; set; } = string.Empty;

        public string Machine { get; set; } = string.Empty;

        public int Pid { get; set; }

        public string ProcessStart { get; set; } = string.Empty;

        public DateTimeOffset OpenedAt { get; set; }

        public DateTimeOffset LastSeen { get; set; }

        public Dictionary<string, CellBuilder> Cells { get; } = new(StringComparer.OrdinalIgnoreCase);

        public List<Finding> Findings { get; } = new();
    }

    internal sealed class CellBuilder
    {
        public CellBuilder(string sheet, string address, string header, string label, CellState initial)
        {
            Sheet = sheet;
            Address = address;
            Header = header;
            Label = label;
            Initial = initial;
        }

        public string Sheet { get; }

        public string Address { get; }

        public string Header { get; }

        public string Label { get; }

        public CellState Initial { get; }

        public List<CellState> Values { get; } = new();

        public bool ViaZayn { get; set; }

        public CellStory ToStory() => new(Sheet, Address, Header, Label, Initial, Values, ViaZayn);
    }

    /// <summary>Replays journal entries into sessions. Pure: no Excel, no disk (so it's testable).</summary>
    internal static Dictionary<string, Unfinished> Rebuild(IEnumerable<Dictionary<string, object>> entries)
    {
        var sessions = new Dictionary<string, Unfinished>(StringComparer.Ordinal);
        foreach (var e in entries)
        {
            var id = Text(e, "session");
            if (id.Length == 0)
            {
                continue;
            }

            if (!sessions.TryGetValue(id, out var s))
            {
                s = new Unfinished(id);
                sessions[id] = s;
            }

            var at = Time(e);
            if (at != null && at > s.LastSeen)
            {
                s.LastSeen = at.Value;
            }

            switch (Text(e, "type"))
            {
                case "session-start":
                    s.Started = true;
                    s.Workbook = Text(e, "workbook");
                    s.WorkbookId = e.ContainsKey("workbookId") ? Text(e, "workbookId") : null;
                    s.Path = e.ContainsKey("path") ? Text(e, "path") : null;
                    s.User = Text(e, "user");
                    s.Machine = Text(e, "machine");
                    s.Pid = e.TryGetValue("pid", out var pid) ? Convert.ToInt32(pid, CultureInfo.InvariantCulture) : 0;
                    s.ProcessStart = Text(e, "pstart");
                    s.OpenedAt = at ?? DateTimeOffset.MinValue;
                    break;

                case "edit":
                    var sheet = Text(e, "sheet");
                    var cell = Text(e, "cell");
                    var key = sheet + "|" + cell;
                    if (!s.Cells.TryGetValue(key, out var builder))
                    {
                        builder = new CellBuilder(sheet, cell, Text(e, "header"), Text(e, "label"),
                            CellState.FromShown(Text(e, "from"), Flag(e, "fromFormula")));
                        s.Cells[key] = builder;
                    }

                    builder.Values.Add(CellState.FromShown(Text(e, "to"), Flag(e, "toFormula")));
                    builder.ViaZayn |= Flag(e, "viaZayn");
                    break;

                case "finding":
                    if (Enum.TryParse<FindingKind>(Text(e, "kind"), out var kind))
                    {
                        var risk = e.TryGetValue("risk", out var r) ? Convert.ToInt32(r, CultureInfo.InvariantCulture) : 3;
                        s.Findings.Add(new Finding(kind, Text(e, "sheet"), Text(e, "cell"), Text(e, "header"), Text(e, "label"),
                            Text(e, "from"), Text(e, "to"), risk));
                    }

                    break;

                case "saved-as":
                    s.Path = Text(e, "to");
                    s.Workbook = System.IO.Path.GetFileName(s.Path);
                    break;

                case "session-end":
                    s.Ended = true;
                    break;
            }
        }

        return sessions;
    }

    /// <summary>Builds the report for a dead session. Returns null when nothing happened in it.</summary>
    internal static SessionReport? BuildReport(Unfinished s, DateTime? fileTimeUtc)
    {
        var result = ChangeClassifier.Classify(s.Cells.Values.Select(c => c.ToStory()), s.Findings, s.OpenedAt, s.LastSeen);
        if (result.Findings.Count == 0 && result.NewEntries == 0 && result.TemporaryEntries == 0)
        {
            return null;
        }

        var findings = new List<Finding>
        {
            new(FindingKind.ClosedAbnormally, s.Workbook, string.Empty, string.Empty, string.Empty, string.Empty, string.Empty, 3),
        };
        findings.AddRange(result.Findings);
        findings = findings.OrderByDescending(f => f.Risk).ToList();

        var saveStatus = s.Path == null ? "never saved"
            : fileTimeUtc == null ? "file no longer exists"
            : fileTimeUtc > s.OpenedAt.UtcDateTime ? "saved before Excel closed"
            : "NOT saved (Excel closed abnormally)";

        return new SessionReport(
            SessionReport.LevelFor(findings),
            s.Workbook,
            s.Path == null ? null : System.IO.Path.GetDirectoryName(s.Path),
            s.OpenedAt,
            s.LastSeen,
            s.User,
            s.Machine,
            saveStatus,
            result.NewEntries,
            result.TemporaryEntries,
            0,
            findings.Count,
            findings.Take(50).ToList(),
            s.WorkbookId);
    }

    private static void Finish(Unfinished s)
    {
        var report = BuildReport(s, FileSnapshots.IsLocalFile(s.Path) ? ActivityTracker.FileTime(s.Path) : null);
        if (report == null)
        {
            Journal.Write(Journal.Entry("session-end", ("session", s.Id), ("recovered", true), ("viewedOnly", true)));
            return;
        }

        ActivityTracker.Publish(report, s.Id, recovered: true);
    }

    private static bool IsAlive(int pid, string processStart)
    {
        if (pid == Journal.ProcessId && processStart == Journal.ProcessStarted)
        {
            return true;
        }

        try
        {
            using var process = Process.GetProcessById(pid);
            var started = Journal.StartTimeOf(process);
            return started == null || started == processStart;   // same id, different start = a new program reused the id
        }
        catch (ArgumentException)
        {
            return false;   // no such process
        }
        catch (InvalidOperationException)
        {
            return false;   // exited while we looked
        }
    }

    private static string Text(Dictionary<string, object> e, string name) =>
        e.TryGetValue(name, out var value) && value != null ? Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty : string.Empty;

    private static bool Flag(Dictionary<string, object> e, string name) =>
        e.TryGetValue(name, out var value) && value is bool b && b;

    private static DateTimeOffset? Time(Dictionary<string, object> e) =>
        DateTimeOffset.TryParse(Text(e, "at"), CultureInfo.InvariantCulture, DateTimeStyles.None, out var at) ? at : null;
}
