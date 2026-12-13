using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Security.Cryptography;
using Microsoft.Win32;
using Zayn.ExcelAddin.Diagnostics;

namespace Zayn.ExcelAddin.Evidence;

/// <summary>
/// Zayn's evidence journal: everything that happens to workbooks is written here the moment it
/// happens, so it survives Excel crashing or being killed. See docs/decisions/0004.
/// </summary>
/// <remarks>
/// Golden rule: the journal must NEVER break Excel. Every method catches its own errors, logs
/// them, and carries on. A missing journal entry is bad; a clerk's Excel crashing is worse.
///
/// Unlike the log (which never contains values), the journal holds values. That's its purpose:
/// it is the owner's evidence. It stays on this PC until step 8 syncs it to the owner's dashboard.
/// </remarks>
internal static class Journal
{
    private const string AnchorKey = @"Software\Zayn\Journal";
    private static JournalStore? _store;

    /// <summary>This PC's signing key: sent once to the owner's server at pairing, so it can re-check every line.</summary>
    internal static byte[]? Key { get; private set; }

    /// <summary>The check done at startup; shown by Help → "Check Zayn's records".</summary>
    public static JournalCheck? LastCheck { get; private set; }

    public static bool IsReady => _store != null;

    /// <summary>This Excel process, written into every session so recovery never touches a live one.</summary>
    public static int ProcessId { get; } = Process.GetCurrentProcess().Id;

    public static string ProcessStarted { get; } = StartTimeOf(Process.GetCurrentProcess()) ?? string.Empty;

    internal static JournalStore? Store => _store;

    /// <summary>Opens the journal, checks the chain, and records that Zayn started.</summary>
    public static void Start()
    {
        try
        {
            var root = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Zayn");
            var folder = Path.Combine(root, "journal");
            Directory.CreateDirectory(folder);
            var (key, created) = JournalKey.LoadOrCreate(Path.Combine(root, "journal.key"));
            Key = key;
            _store = new JournalStore(folder, key);

            var check = _store.Verify();
            var problems = new List<string>();
            if (!check.Intact)
            {
                problems.Add(check.Problem ?? "chain broken");
            }

            // The registry keeps a second copy of the newest entry number. If the journal has
            // fewer entries than that, entries were cut off the end, or the files deleted.
            var anchor = ReadAnchor();
            if (anchor > check.Head.Seq)
            {
                problems.Add($"journal has {check.Head.Seq} entries but Zayn had written {anchor}: entries deleted");
            }

            if (created && check.Entries > 0)
            {
                problems.Add("the journal key was replaced");
            }

            LastCheck = problems.Count == 0 ? check : check with { Intact = false, Problem = string.Join("; ", problems) };
            Log.Info($"Journal: {check.Entries} entries, {(LastCheck.Intact ? "intact" : "NOT intact")}, {check.Incomplete} incomplete");

            if (!LastCheck.Intact)
            {
                // Keep the damaged files as evidence (moved aside, never deleted) and start a fresh
                // chain whose FIRST entry records the problem. Without this, one tampering incident
                // would make every later check fail and hide anything that happened after it.
                var archive = Archive(folder);
                WriteAnchor(new JournalHead(0, string.Empty));
                Write(Entry("journal-problem", ("problem", LastCheck.Problem), ("archived", archive)));
            }

            Write(Entry("zayn-start",
                ("version", AppInfo.Version),
                ("user", Environment.UserName),
                ("machine", Environment.MachineName),
                ("pid", ProcessId),
                ("pstart", ProcessStarted)));
        }
        catch (Exception ex)
        {
            _store = null;
            Log.Error("Journal could not start; activity is NOT being kept on disk", ex);
        }
    }

    public static void Stop() => Write(Entry("zayn-stop", ("pid", ProcessId)));

    /// <summary>Builds an entry: <c>Entry("edit", ("sheet", "Sales"), ("cell", "B4"))</c>. Null values are left out.</summary>
    public static Dictionary<string, object?> Entry(string type, params (string Name, object? Value)[] fields)
    {
        var entry = new Dictionary<string, object?> { ["type"] = type };
        foreach (var (name, value) in fields)
        {
            if (value != null)
            {
                entry[name] = value;
            }
        }

        return entry;
    }

    public static void Write(Dictionary<string, object?> entry) => Write(new List<IDictionary<string, object?>> { entry });

    /// <summary>Writes entries in one go (one disk flush). Never throws.</summary>
    public static void Write(IReadOnlyList<IDictionary<string, object?>> entries)
    {
        if (_store == null || entries.Count == 0)
        {
            return;
        }

        try
        {
            var head = _store.Append(entries, DateTimeOffset.Now);
            WriteAnchor(head);
        }
        catch (Exception ex)
        {
            Log.Error($"Journal write failed ({entries.Count} entries lost)", ex);
        }
    }

    /// <summary>Text for Help → "Check Zayn's records".</summary>
    public static string Describe()
    {
        if (_store == null || LastCheck == null)
        {
            return "⚠ Zayn's records are not being kept on this PC (the journal could not start). Check the logs.";
        }

        var check = _store.Verify();
        var since = check.Since?.ToString("dd MMM yyyy", CultureInfo.InvariantCulture) ?? "today";
        if (!check.Intact || !LastCheck.Intact)
        {
            return $"⚠ Zayn's records were tampered with: {check.Problem ?? LastCheck.Problem}.\n\n" +
                   "This has been recorded and will be reported to the owner.";
        }

        var problems = 0;
        foreach (var entry in _store.ReadSince(DateTimeOffset.MinValue))
        {
            if (entry.TryGetValue("type", out var type) && Equals(type, "journal-problem"))
            {
                problems++;
            }
        }

        var history = problems == 0 ? string.Empty
            : $"\n\n⚠ Earlier tampering was found and recorded {problems} time(s); the damaged records were kept.";
        return $"✅ Zayn's records are intact.\n\n{check.Entries:N0} entries since {since}, every one checked.{history}";
    }

    /// <summary>Moves the current journal files into a "broken-…" folder. Returns that folder's name.</summary>
    private static string Archive(string folder)
    {
        var name = "broken-" + DateTime.Now.ToString("yyyyMMdd-HHmmss", CultureInfo.InvariantCulture);
        var target = Path.Combine(folder, name);
        Directory.CreateDirectory(target);
        foreach (var file in Directory.GetFiles(folder, "journal-*.zlog"))
        {
            File.Move(file, Path.Combine(target, Path.GetFileName(file)));
        }

        return name;
    }

    internal static string? StartTimeOf(Process process)
    {
        try
        {
            return process.StartTime.ToUniversalTime().ToString("o", CultureInfo.InvariantCulture);
        }
        catch (Exception)
        {
            return null;   // access denied (another user's process)
        }
    }

    private static long ReadAnchor()
    {
        try
        {
            using var key = Registry.CurrentUser.OpenSubKey(AnchorKey);
            return key?.GetValue("Seq") is long seq ? seq : 0;
        }
        catch (Exception)
        {
            return 0;
        }
    }

    private static void WriteAnchor(JournalHead head)
    {
        try
        {
            using var key = Registry.CurrentUser.CreateSubKey(AnchorKey);
            key?.SetValue("Seq", head.Seq, RegistryValueKind.QWord);
            key?.SetValue("Head", head.Hash, RegistryValueKind.String);
        }
        catch (Exception ex)
        {
            Log.Debug("Journal anchor not saved: " + ex.GetType().Name);
        }
    }
}

/// <summary>
/// The journal's signing key: 32 random bytes, stored encrypted with Windows DPAPI so that only
/// this Windows user on this PC can use it. Copying the file to another PC gives nothing.
/// </summary>
internal static class JournalKey
{
    private static readonly byte[] Entropy = { 0x5A, 0x61, 0x79, 0x6E, 0x2E, 0x4A, 0x31 };   // "Zayn.J1"

    public static (byte[] Key, bool Created) LoadOrCreate(string path)
    {
        if (File.Exists(path))
        {
            try
            {
                return (ProtectedData.Unprotect(File.ReadAllBytes(path), Entropy, DataProtectionScope.CurrentUser), false);
            }
            catch (CryptographicException ex)
            {
                // Edited, or copied from another user/PC. Make a new one; the old entries will no
                // longer verify, which Journal.Start reports as a problem.
                Log.Error("Journal key unreadable; a new key is being made", ex);
            }
        }

        var key = new byte[32];
        using (var random = RandomNumberGenerator.Create())
        {
            random.GetBytes(key);
        }

        File.WriteAllBytes(path, ProtectedData.Protect(key, Entropy, DataProtectionScope.CurrentUser));
        return (key, true);
    }
}
