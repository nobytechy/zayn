using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;
using Zayn.ExcelAddin.Diagnostics;
using Zayn.ExcelAddin.Excel;

namespace Zayn.ExcelAddin.Activity;

/// <summary>Where a workbook's ID came from.</summary>
internal enum IdSource
{
    /// <summary>Read from the file itself: the strongest proof it's the same workbook.</summary>
    File,

    /// <summary>The file has no ID yet, but Zayn on this PC knew this path.</summary>
    Index,

    /// <summary>First time Zayn sees this workbook.</summary>
    New,
}

/// <param name="CopyOf">Set the FIRST time a copy is seen: the path of the file it was copied from.</param>
internal sealed record WorkbookId(string Id, IdSource Source, string? CopyOf);

/// <summary>
/// Gives every workbook a permanent ID that travels with the file: through "Save As", renames,
/// copies, USB sticks and e-mail. The dashboard uses it to know "this is the Msasa stock sheet"
/// wherever it is, and to see when a workbook is copied and the work carries on in the copy.
/// </summary>
/// <remarks>
/// Stored as a hidden workbook name, <c>_ZaynId</c> = "wb_…". Hidden names work in every Excel
/// format (.xlsx, .xlsm, .xlsb, .xls), survive Save As and copying, don't show in Name Manager,
/// and can only be removed with macro code.
///
/// Writing the name marks the workbook as changed. For a file someone only viewed, that would
/// cause a "Do you want to save?" prompt, so Zayn sets it back to "unchanged": the ID goes into
/// the file with the user's next save. Until then this PC's index (path → ID) keeps it stable.
/// </remarks>
internal static class WorkbookIdentity
{
    public const string NameInWorkbook = "_ZaynId";
    private static readonly Regex Valid = new("^wb_[0-9a-f]{32}$", RegexOptions.CultureInvariant);
    private static WorkbookIndex? _index;

    private static WorkbookIndex Index => _index ??= WorkbookIndex.Load(
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Zayn", "workbooks.json"));

    public static string NewId() => "wb_" + Guid.NewGuid().ToString("N");

    public static bool IsValid(string? id) => id != null && Valid.IsMatch(id);

    /// <summary>Reads or gives the workbook its ID. Main thread; never throws.</summary>
    public static WorkbookId Establish(ComScope com, object workbook, string? path)
    {
        string? fromFile = null;
        try
        {
            fromFile = Read(com, workbook);
        }
        catch (Exception ex)
        {
            Log.Debug("Workbook ID not readable: " + ex.GetType().Name);
        }

        var identity = Index.Resolve(fromFile, path, File.Exists);
        if (identity.Source != IdSource.File)
        {
            Write(com, workbook, identity.Id);
        }

        Index.Save();
        return identity;
    }

    /// <summary>After "Save As": the same workbook now also lives at a new path.</summary>
    public static void Moved(string id, string newPath)
    {
        Index.Remember(newPath, id);
        Index.Save();
    }

    /// <summary>The ID stored in the file, or null.</summary>
    public static string? Read(ComScope com, object workbook)
    {
        dynamic wb = workbook;
        var names = com.Track(wb.Names);
        try
        {
            var name = com.Track(names.Item(NameInWorkbook));
            string refersTo = name.RefersTo;                       // ="wb_…"
            var id = refersTo.Trim().TrimStart('=').Trim('"');
            return IsValid(id) ? id : null;
        }
        catch (COMException)
        {
            return null;   // no such name
        }
    }

    private static void Write(ComScope com, object workbook, string id)
    {
        try
        {
            dynamic wb = workbook;
            bool wasSaved = wb.Saved;
            var names = com.Track(wb.Names);
            com.Track(names.Add(NameInWorkbook, "=\"" + id + "\"", false));   // false = hidden
            if (wasSaved)
            {
                wb.Saved = true;   // no "Do you want to save?" just because Zayn added its ID
            }
        }
        catch (Exception ex)
        {
            // E.g. the workbook structure is protected. The PC's index still keeps the ID.
            Log.Debug("Workbook ID not written into the file: " + ex.GetType().Name);
        }
    }
}

/// <summary>
/// This PC's memory of which file path has which workbook ID. Pure .NET (testable): Excel isn't
/// involved, and "does this file exist" is passed in.
/// </summary>
internal sealed class WorkbookIndex
{
    private const int MaxEntries = 5_000;
    private static readonly JavaScriptSerializer Json = new();
    private readonly string? _file;
    private readonly Dictionary<string, (string Id, DateTime Seen)> _byPath = new(StringComparer.OrdinalIgnoreCase);

    public WorkbookIndex(string? file = null) => _file = file;

    public int Count => _byPath.Count;

    public static WorkbookIndex Load(string file)
    {
        var index = new WorkbookIndex(file);
        try
        {
            if (File.Exists(file))
            {
                var stored = Json.Deserialize<Dictionary<string, Dictionary<string, object>>>(File.ReadAllText(file));
                foreach (var entry in stored)
                {
                    var id = Convert.ToString(entry.Value["id"], CultureInfo.InvariantCulture);
                    var seen = DateTime.Parse(Convert.ToString(entry.Value["seen"], CultureInfo.InvariantCulture)!, CultureInfo.InvariantCulture,
                        DateTimeStyles.RoundtripKind);
                    if (WorkbookIdentity.IsValid(id))
                    {
                        index._byPath[entry.Key] = (id!, seen);
                    }
                }
            }
        }
        catch (Exception ex)
        {
            Log.Error("Workbook index unreadable; starting a new one", ex);
        }

        return index;
    }

    /// <summary>
    /// Decides the workbook's ID:
    /// 1. An ID in the file wins (and if this path is new while another existing file has the
    ///    same ID, it's a copy: reported once, the first time the copy is seen).
    /// 2. No ID in the file, but this path is known: reuse that ID.
    /// 3. Otherwise a new ID.
    /// </summary>
    public WorkbookId Resolve(string? fromFile, string? path, Func<string, bool> exists)
    {
        WorkbookId result;
        if (WorkbookIdentity.IsValid(fromFile))
        {
            string? copyOf = null;
            var newHere = path == null || !_byPath.TryGetValue(path, out var known) || known.Id != fromFile;
            if (newHere)
            {
                copyOf = _byPath
                    .Where(e => e.Value.Id == fromFile && !string.Equals(e.Key, path, StringComparison.OrdinalIgnoreCase) && exists(e.Key))
                    .OrderByDescending(e => e.Value.Seen)
                    .Select(e => e.Key)
                    .FirstOrDefault();
            }

            result = new WorkbookId(fromFile!, IdSource.File, copyOf);
        }
        else if (path != null && _byPath.TryGetValue(path, out var remembered))
        {
            result = new WorkbookId(remembered.Id, IdSource.Index, null);
        }
        else
        {
            result = new WorkbookId(WorkbookIdentity.NewId(), IdSource.New, null);
        }

        if (path != null)
        {
            Remember(path, result.Id);
        }

        return result;
    }

    public void Remember(string path, string id) => _byPath[path] = (id, DateTime.UtcNow);

    public void Save()
    {
        if (_file == null)
        {
            return;
        }

        try
        {
            var kept = _byPath.OrderByDescending(e => e.Value.Seen).Take(MaxEntries)
                .ToDictionary(e => e.Key, e => new Dictionary<string, object>
                {
                    ["id"] = e.Value.Id,
                    ["seen"] = e.Value.Seen.ToString("o", CultureInfo.InvariantCulture),
                });
            Directory.CreateDirectory(Path.GetDirectoryName(_file)!);
            File.WriteAllText(_file, Json.Serialize(kept));
        }
        catch (Exception ex)
        {
            Log.Error("Workbook index not saved", ex);
        }
    }
}
