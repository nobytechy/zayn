using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Web.Script.Serialization;
using Zayn.ExcelAddin.Diagnostics;

namespace Zayn.ExcelAddin.Activity;

/// <summary>What a workbook contained when Zayn last saw it close: per sheet, "row,column" → shown text.</summary>
internal sealed class FileSnapshot
{
    public FileSnapshot(string path, string fileHash, DateTimeOffset savedAt, Dictionary<string, Dictionary<string, string>> sheets)
    {
        Path = path;
        FileHash = fileHash;
        SavedAt = savedAt;
        Sheets = sheets;
    }

    public string Path { get; }

    /// <summary>SHA-256 of the file as it was on disk when Zayn last saw it.</summary>
    public string FileHash { get; }

    public DateTimeOffset SavedAt { get; }

    public Dictionary<string, Dictionary<string, string>> Sheets { get; }

    public static string Key(int row, int column) =>
        row.ToString(CultureInfo.InvariantCulture) + "," + column.ToString(CultureInfo.InvariantCulture);

    public static (int Row, int Column) Parse(string key)
    {
        var comma = key.IndexOf(',');
        return (int.Parse(key.Substring(0, comma), CultureInfo.InvariantCulture),
                int.Parse(key.Substring(comma + 1), CultureInfo.InvariantCulture));
    }
}

/// <summary>
/// Remembers each workbook as it was when it closed, so the next time it opens Zayn can say
/// exactly what changed while it wasn't watching: edited on another PC, on a phone, in Google
/// Sheets, or with Zayn switched off.
/// </summary>
/// <remarks>
/// Fast path: compare the file's SHA-256 with the one we stored. Same hash → nothing changed,
/// no cell comparison needed. Different → compare cell by cell.
///
/// Stored encrypted with DPAPI (this Windows user only). That protects the values, and it makes
/// the file tamper-evident: change one byte and it can't be decrypted, which we report.
/// </remarks>
internal static class FileSnapshots
{
    public const int MaxCells = 300_000;
    private const long MaxFileBytes = 100L * 1024 * 1024;
    private static readonly byte[] Entropy = { 0x5A, 0x61, 0x79, 0x6E, 0x2E, 0x53, 0x31 };   // "Zayn.S1"
    private static readonly JavaScriptSerializer Json = new() { MaxJsonLength = int.MaxValue };

    private static string Folder =>
        System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Zayn", "snapshots");

    /// <returns>The snapshot (null if Zayn never saw this file close), and whether the stored one was tampered with.</returns>
    public static (FileSnapshot? Snapshot, bool Tampered) Load(string path)
    {
        var file = FileFor(path);
        if (!File.Exists(file))
        {
            return (null, false);
        }

        try
        {
            var json = Encoding.UTF8.GetString(ProtectedData.Unprotect(File.ReadAllBytes(file), Entropy, DataProtectionScope.CurrentUser));
            var root = Json.Deserialize<Dictionary<string, object>>(json);
            var sheets = new Dictionary<string, Dictionary<string, string>>(StringComparer.OrdinalIgnoreCase);
            if (root["sheets"] is Dictionary<string, object> stored)
            {
                foreach (var sheet in stored)
                {
                    var cells = new Dictionary<string, string>(StringComparer.Ordinal);
                    if (sheet.Value is Dictionary<string, object> values)
                    {
                        foreach (var cell in values)
                        {
                            cells[cell.Key] = Convert.ToString(cell.Value, CultureInfo.InvariantCulture) ?? string.Empty;
                        }
                    }

                    sheets[sheet.Key] = cells;
                }
            }

            var savedAt = DateTimeOffset.Parse((string)root["savedAt"], CultureInfo.InvariantCulture);
            return (new FileSnapshot(path, (string)root["fileHash"], savedAt, sheets), false);
        }
        catch (CryptographicException)
        {
            return (null, true);   // edited, or copied from another user/PC
        }
        catch (Exception ex)
        {
            Log.Error("Snapshot unreadable", ex);
            return (null, true);
        }
    }

    public static void Save(FileSnapshot snapshot)
    {
        try
        {
            Directory.CreateDirectory(Folder);
            var root = new Dictionary<string, object>
            {
                ["path"] = snapshot.Path,
                ["fileHash"] = snapshot.FileHash,
                ["savedAt"] = snapshot.SavedAt.ToString("o", CultureInfo.InvariantCulture),
                ["sheets"] = snapshot.Sheets,
            };
            var bytes = ProtectedData.Protect(Encoding.UTF8.GetBytes(Json.Serialize(root)), Entropy, DataProtectionScope.CurrentUser);

            // Write to a temp file then swap, so a crash mid-write never leaves half a snapshot.
            var file = FileFor(snapshot.Path);
            var temp = file + ".tmp";
            File.WriteAllBytes(temp, bytes);
            if (File.Exists(file))
            {
                File.Replace(temp, file, null);
            }
            else
            {
                File.Move(temp, file);
            }
        }
        catch (Exception ex)
        {
            Log.Error("Snapshot not saved", ex);
        }
    }

    /// <summary>SHA-256 of the file's bytes, or null if it can't be read (missing, locked, too large).</summary>
    public static string? HashFile(string path)
    {
        try
        {
            var info = new FileInfo(path);
            if (!info.Exists || info.Length > MaxFileBytes)
            {
                return null;
            }

            using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            using var sha = SHA256.Create();
            return BitConverter.ToString(sha.ComputeHash(stream)).Replace("-", string.Empty).ToLowerInvariant();
        }
        catch (Exception)
        {
            return null;
        }
    }

    public static bool IsLocalFile(string? path) =>
        path != null && !path.StartsWith("http", StringComparison.OrdinalIgnoreCase);

    /// <summary>One snapshot file per workbook path, named by a hash of the path (no names on disk).</summary>
    private static string FileFor(string path)
    {
        using var sha = SHA256.Create();
        var name = BitConverter.ToString(sha.ComputeHash(Encoding.UTF8.GetBytes(path.ToLowerInvariant())))
            .Replace("-", string.Empty).Substring(0, 32).ToLowerInvariant();
        return System.IO.Path.Combine(Folder, name + ".snap");
    }

    internal static int CountCells(Dictionary<string, Dictionary<string, string>> sheets) => sheets.Values.Sum(s => s.Count);
}
