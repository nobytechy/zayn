using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Web.Script.Serialization;

namespace Zayn.ExcelAddin.Evidence;

/// <summary>The newest entry of the journal: its number and its signature.</summary>
internal readonly record struct JournalHead(long Seq, string Hash);

/// <summary>Result of checking the whole chain.</summary>
internal sealed record JournalCheck(bool Intact, long Entries, int Incomplete, string? Problem, JournalHead Head, DateTimeOffset? Since);

/// <summary>
/// An append-only, tamper-evident journal on disk. One line per entry:
/// <code>{"seq":12,"at":"2026-12-13T21:40:00+02:00","type":"edit",...}&lt;TAB&gt;signature</code>
/// </summary>
/// <remarks>
/// Why it's tamper-evident: each signature is HMAC-SHA256(key, previous signature + this line).
/// - Edit a line → its signature no longer matches.
/// - Delete or reorder lines → the next line was signed with a different "previous", so it fails,
///   and the sequence numbers jump.
/// - Rewrite everything → needs the secret key, which is encrypted for this Windows user (DPAPI).
/// - Cut lines off the END → the chain still looks fine, so the caller keeps a second copy of the
///   head elsewhere (registry today, the cloud in step 8). That cloud copy is the real anchor:
///   anything on a PC the clerk controls can, with enough effort, be wiped.
///
/// Crash safety: lines are written and flushed to disk in one go. If Excel dies mid-write the
/// last line is incomplete; it is never "signed into" the chain, so it shows as incomplete, not
/// tampered. Several Excel processes can write at once: a named mutex lets one write at a time.
///
/// This class knows nothing about Excel, so it can be tested on its own.
/// </remarks>
internal sealed class JournalStore
{
    private const string Genesis = "ZAYN-JOURNAL-GENESIS-v1";
    private const string Extension = ".zlog";
    private static readonly JavaScriptSerializer Json = new() { MaxJsonLength = int.MaxValue };

    private readonly string _folder;
    private readonly byte[] _key;
    private readonly string _mutexName;

    // Cache of the head we last wrote; re-read from disk if another process wrote since.
    private string? _cachedPath;
    private long _cachedLength = -1;
    private JournalHead _cachedHead;

    public JournalStore(string folder, byte[] key, string mutexName = @"Local\Zayn.Journal")
    {
        _folder = folder;
        _key = key;
        _mutexName = mutexName;
    }

    public string Folder => _folder;

    /// <summary>Appends entries (in order) and returns the new head.</summary>
    public JournalHead Append(IReadOnlyList<IDictionary<string, object?>> entries, DateTimeOffset now)
    {
        if (entries.Count == 0)
        {
            return CurrentHead();
        }

        return Locked(() =>
        {
            Directory.CreateDirectory(_folder);
            var head = ReadHead();
            var path = FileFor(now);
            var text = new StringBuilder();

            if (File.Exists(path) && !EndsWithNewLine(path))
            {
                text.Append('\n');   // close a line torn by a crash, so ours starts clean
            }

            foreach (var entry in entries)
            {
                var fields = new Dictionary<string, object?>
                {
                    ["seq"] = head.Seq + 1,
                    ["at"] = now.ToString("o", CultureInfo.InvariantCulture),
                };
                foreach (var pair in entry)
                {
                    fields[pair.Key] = pair.Value;
                }

                var json = Json.Serialize(fields);
                var hash = Sign(head.Hash, json);
                text.Append(json).Append('\t').Append(hash).Append('\n');
                head = new JournalHead(head.Seq + 1, hash);
            }

            var bytes = Encoding.UTF8.GetBytes(text.ToString());
            using (var stream = new FileStream(path, FileMode.Append, FileAccess.Write, FileShare.Read))
            {
                stream.Write(bytes, 0, bytes.Length);
                stream.Flush(true);   // true = all the way to the disk, not just Windows' cache
            }

            _cachedPath = path;
            _cachedLength = new FileInfo(path).Length;
            _cachedHead = head;
            return head;
        });
    }

    /// <summary>The newest complete entry (no signature checking; that's <see cref="Verify"/>).</summary>
    public JournalHead CurrentHead() => Locked(ReadHead);

    /// <summary>Checks every signature and sequence number, oldest file first.</summary>
    /// <remarks>
    /// A line that doesn't verify is allowed only if it's a single write torn by a crash (an
    /// incomplete line), and the very next good line must still link to the line BEFORE it. Editing or deleting a real entry
    /// makes the line after it fail too (it was signed against the original), so two bad lines in
    /// a row always mean tampering. A torn last line is allowed; cutting real entries off the end
    /// is caught by the caller comparing with the head it keeps elsewhere.
    /// </remarks>
    public JournalCheck Verify()
    {
        var prev = Genesis;
        long seq = 0, entries = 0;
        var incomplete = 0;
        string? pendingBad = null;
        DateTimeOffset? since = null;

        foreach (var path in Files())
        {
            var lineNumber = 0;
            foreach (var line in ReadLines(path))
            {
                lineNumber++;
                if (line.Length == 0)
                {
                    continue;
                }

                var where = $"{Path.GetFileName(path)}, line {lineNumber}";
                var (json, hash) = Split(line);
                if (json == null || hash == null || !Hmac(prev, json, hash))
                {
                    // A crash can only cut a line short. A COMPLETE line (readable entry + full
                    // signature) that doesn't verify was changed, or the line before it removed.
                    if (hash != null && json != null && Regex.IsMatch(hash, "^[0-9a-f]{64}$") && Parse(json) != null)
                    {
                        return Broken($"entry after #{seq} was changed, or one before it removed ({where})");
                    }

                    if (pendingBad != null)
                    {
                        return Broken($"entry after #{seq} was changed or removed ({pendingBad})");
                    }

                    pendingBad = where;
                    incomplete++;
                    continue;
                }

                var fields = Parse(json);
                var lineSeq = fields != null && fields.TryGetValue("seq", out var s)
                    ? Convert.ToInt64(s, CultureInfo.InvariantCulture)
                    : -1;
                if (lineSeq != seq + 1)
                {
                    return Broken($"entries missing between #{seq} and #{lineSeq} ({where})");
                }

                if (since == null && fields!.TryGetValue("at", out var at) &&
                    DateTimeOffset.TryParse(Convert.ToString(at, CultureInfo.InvariantCulture), CultureInfo.InvariantCulture,
                        DateTimeStyles.None, out var first))
                {
                    since = first;
                }

                prev = hash;
                seq = lineSeq;
                entries++;
                pendingBad = null;
            }
        }

        return new JournalCheck(true, entries, incomplete, null, new JournalHead(seq, prev), since);

        JournalCheck Broken(string problem) =>
            new(false, entries, incomplete, problem, new JournalHead(seq, prev), since);
    }

    /// <summary>One signed line, exactly as written: what the sync sends to the owner's dashboard.</summary>
    internal readonly record struct SignedLine(long Seq, string Json, string Hash);

    /// <summary>
    /// The chain's signed lines after <paramref name="afterSeq"/> (at most <paramref name="max"/>),
    /// only lines that verify (torn lines from a crash are skipped), plus the chain's "epoch": the
    /// first line's signature, which changes if the journal is ever restarted.
    /// </summary>
    public (string Epoch, List<SignedLine> Lines) ReadSigned(long afterSeq, int max)
    {
        var prev = Genesis;
        var epoch = string.Empty;
        var lines = new List<SignedLine>();
        foreach (var path in Files())
        {
            foreach (var line in ReadLines(path))
            {
                var (json, hash) = Split(line);
                if (json == null || hash == null || !Hmac(prev, json, hash))
                {
                    continue;
                }

                prev = hash;
                var fields = Parse(json);
                var seq = fields != null && fields.TryGetValue("seq", out var s) ? Convert.ToInt64(s, CultureInfo.InvariantCulture) : 0;
                if (seq == 1)
                {
                    epoch = hash;
                }

                if (seq > afterSeq && lines.Count < max)
                {
                    lines.Add(new SignedLine(seq, json, hash));
                }
            }
        }

        return (epoch, lines);
    }

    /// <summary>All readable entries written on or after <paramref name="from"/> (for recovery). No signature check.</summary>
    public IEnumerable<Dictionary<string, object>> ReadSince(DateTimeOffset from)
    {
        var firstMonth = Name(from);
        foreach (var path in Files().Where(p => string.CompareOrdinal(Path.GetFileName(p), firstMonth) >= 0))
        {
            foreach (var line in ReadLines(path))
            {
                var (json, _) = Split(line);
                var fields = json == null ? null : Parse(json);
                if (fields != null)
                {
                    yield return fields;
                }
            }
        }
    }

    // ───────────────────────────── internals ─────────────────────────────

    private T Locked<T>(Func<T> action)
    {
        using var mutex = new Mutex(false, _mutexName);
        var owned = false;
        try
        {
            try
            {
                owned = mutex.WaitOne(TimeSpan.FromSeconds(5));
            }
            catch (AbandonedMutexException)
            {
                owned = true;   // the previous holder died (Excel killed); we own it now
            }

            if (!owned)
            {
                throw new TimeoutException("Journal is busy (another Excel is writing).");
            }

            return action();
        }
        finally
        {
            if (owned)
            {
                mutex.ReleaseMutex();
            }
        }
    }

    private JournalHead ReadHead()
    {
        // Fast path: nobody else wrote since our last append.
        if (_cachedPath != null && File.Exists(_cachedPath) && new FileInfo(_cachedPath).Length == _cachedLength &&
            Files().LastOrDefault() == _cachedPath)
        {
            return _cachedHead;
        }

        foreach (var path in Files().Reverse())
        {
            var last = LastCompleteLine(path);
            if (last == null)
            {
                continue;
            }

            var (json, hash) = Split(last);
            var fields = json == null ? null : Parse(json);
            if (hash != null && fields != null && fields.TryGetValue("seq", out var s))
            {
                return new JournalHead(Convert.ToInt64(s, CultureInfo.InvariantCulture), hash);
            }
        }

        return new JournalHead(0, Genesis);
    }

    private string Sign(string previous, string json)
    {
        using var hmac = new HMACSHA256(_key);
        var bytes = hmac.ComputeHash(Encoding.UTF8.GetBytes(previous + "\n" + json));
        return BitConverter.ToString(bytes).Replace("-", string.Empty).ToLowerInvariant();
    }

    private bool Hmac(string previous, string json, string hash) =>
        string.Equals(Sign(previous, json), hash, StringComparison.Ordinal);

    private static (string? Json, string? Hash) Split(string line)
    {
        var tab = line.LastIndexOf('\t');   // JSON escapes tabs, so the last one is ours
        return tab <= 0 ? (null, null) : (line.Substring(0, tab), line.Substring(tab + 1).Trim());
    }

    private static Dictionary<string, object>? Parse(string json)
    {
        try
        {
            return Json.Deserialize<Dictionary<string, object>>(json);
        }
        catch (Exception)
        {
            return null;
        }
    }

    private IEnumerable<string> Files() =>
        Directory.Exists(_folder)
            ? Directory.GetFiles(_folder, "journal-*" + Extension).OrderBy(p => Path.GetFileName(p), StringComparer.Ordinal)
            : Enumerable.Empty<string>();

    private string FileFor(DateTimeOffset time) => Path.Combine(_folder, Name(time));

    private static string Name(DateTimeOffset time) =>
        "journal-" + time.ToString("yyyy-MM", CultureInfo.InvariantCulture) + Extension;

    private static IEnumerable<string> ReadLines(string path)
    {
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var reader = new StreamReader(stream, Encoding.UTF8);
        string? line;
        while ((line = reader.ReadLine()) != null)
        {
            yield return line;
        }
    }

    private static bool EndsWithNewLine(string path)
    {
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        if (stream.Length == 0)
        {
            return true;
        }

        stream.Seek(-1, SeekOrigin.End);
        return stream.ReadByte() == '\n';
    }

    /// <summary>The last line that ends with a newline, reading only the end of the file.</summary>
    private static string? LastCompleteLine(string path)
    {
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        if (stream.Length == 0)
        {
            return null;
        }

        for (long window = 8192; ; window *= 4)
        {
            var size = (int)Math.Min(window, stream.Length);
            stream.Seek(-size, SeekOrigin.End);
            var buffer = new byte[size];
            var read = 0;
            while (read < size)
            {
                var n = stream.Read(buffer, read, size - read);
                if (n == 0)
                {
                    break;
                }

                read += n;
            }

            var end = Array.LastIndexOf(buffer, (byte)'\n', read - 1);
            if (end >= 0)
            {
                var start = end == 0 ? -1 : Array.LastIndexOf(buffer, (byte)'\n', end - 1);
                if (start >= 0 || size == stream.Length)
                {
                    return Encoding.UTF8.GetString(buffer, start + 1, end - start - 1);
                }
            }
            else if (size == stream.Length)
            {
                return null;   // no complete line at all
            }

            if (size == stream.Length)
            {
                return null;
            }
        }
    }
}
