using System;
using System.Text;
using ExcelDna.Integration;
using Zayn.ExcelAddin.Watching;

namespace Zayn.ExcelAddin.Excel;

/// <summary>
/// Turns the user's selection into a watched range, so nobody needs to know about the Name Box.
/// </summary>
/// <remarks>
/// Under the hood this creates a workbook-level name "ZAYN_&lt;friendly name&gt;" that refers to
/// the selected cells. Names live inside the workbook file, so the protection travels with the
/// file once it's saved, and a named range follows its cells when rows are inserted above it.
/// </remarks>
internal static class WatchSetup
{
    public sealed record Result(bool Ok, string Message);

    public static Result ProtectSelection(string friendlyName)
    {
        var cleaned = Clean(friendlyName);
        if (cleaned.Length == 0)
        {
            return new Result(false, "Please use letters or numbers for the name, e.g. Cash or Stock.");
        }

        var name = ChangeWatcher.Prefix + cleaned;

        using var com = new ComScope();
        dynamic app = ExcelDnaUtil.Application;
        var wb = com.Track(app.ActiveWorkbook);
        if (wb == null)
        {
            return new Result(false, "Open a workbook first.");
        }

        var selection = com.Track(app.Selection);
        int areaCount;
        try
        {
            var areas = com.Track(selection.Areas);   // only cell ranges have Areas
            areaCount = areas.Count;
        }
        catch (Exception)
        {
            return new Result(false, "Select the cells to protect first (not a chart or picture).");
        }

        if (areaCount != 1)
        {
            return new Result(false, "Please select one block of cells at a time.");
        }

        var names = com.Track(wb.Names);
        if (NameExists(com, (object)names, name))
        {
            return new Result(false, $"\"{cleaned}\" is already protected in this workbook. Please choose another name.");
        }

        var sheet = com.Track(selection.Worksheet);
        string sheetName = sheet.Name;
        string address = selection.Address;           // absolute, e.g. $B$2:$B$11

        // Sheet names with spaces or quotes must be quoted, and inner quotes doubled: 'Cash Book'!$B$2
        var refersTo = "='" + sheetName.Replace("'", "''") + "'!" + address;
        com.Track(names.Add(name, refersTo));

        return new Result(true,
            $"Zayn is now watching \"{cleaned}\" ({sheetName}!{address.Replace("$", string.Empty)}).\n\n" +
            "Save the workbook so the protection is kept next time it's opened.");
    }

    private static bool NameExists(ComScope com, object namesObject, string name)
    {
        dynamic names = namesObject;
        try
        {
            com.Track(names.Item(name));
            return true;
        }
        catch (Exception)
        {
            return false;   // Item() throws when the name doesn't exist
        }
    }

    /// <summary>"Cash book 2" → "Cash_book_2". Excel names allow letters, digits, underscore and dot.</summary>
    private static string Clean(string input)
    {
        var text = new StringBuilder();
        foreach (var ch in input.Trim())
        {
            if (char.IsLetterOrDigit(ch) || ch == '_')
            {
                text.Append(ch);
            }
            else if (char.IsWhiteSpace(ch) || ch == '-')
            {
                text.Append('_');
            }
        }

        var result = text.ToString().Trim('_');
        return result.Length > 200 ? result.Substring(0, 200) : result;
    }
}
