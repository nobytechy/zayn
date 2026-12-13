using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using ExcelDna.Integration;
using Microsoft.CSharp.RuntimeBinder;

namespace Zayn.ExcelAddin.Excel;

/// <summary>A plain .NET snapshot of a workbook. No COM objects inside, so it's safe to keep.</summary>
internal sealed record WorkbookSummary(
    string Name,
    string? Folder,
    IReadOnlyList<string> Sheets,
    string ActiveSheet,
    string? UsedRange,
    long UsedCells,
    IReadOnlyList<string> NamedRanges,
    string? ZaynId);

/// <summary>
/// Reads facts about the active workbook through Excel's COM object model.
/// </summary>
/// <remarks>
/// Design rule for all our Excel code: COM objects never leave this layer. We read what we
/// need into plain .NET values (strings, numbers, records) and release the COM objects before
/// returning. The rest of Zayn never touches COM, so it can't leak it.
///
/// Must be called on Excel's main thread (ribbon clicks are; background threads are not).
/// </remarks>
internal static class WorkbookInspector
{
    /// <returns>The summary, or null when no workbook is open.</returns>
    public static WorkbookSummary? ReadActive()
    {
        using var com = new ComScope();
        dynamic app = ExcelDnaUtil.Application;   // owned by Excel-DNA: never Track() it

        var wb = com.Track(app.ActiveWorkbook);
        if (wb == null)
        {
            return null;
        }

        string name = wb.Name;
        string path = wb.Path;                     // "" when the workbook was never saved

        var sheetNames = new List<string>();
        var sheets = com.Track(wb.Worksheets);
        int sheetCount = sheets.Count;
        for (var i = 1; i <= sheetCount; i++)      // COM collections start at 1, not 0
        {
            var sheet = com.Track(sheets[i]);
            sheetNames.Add((string)sheet.Name);
        }

        var active = com.Track(app.ActiveSheet);
        string activeName = active.Name;
        // Cast to object: passing a `dynamic` argument would make this call itself dynamic
        // (resolved at runtime), and a dynamic result can't be deconstructed into a tuple.
        var (usedAddress, usedCells) = ReadUsedRange(com, (object)active);

        var rangeNames = new List<string>();
        var names = com.Track(wb.Names);
        int nameCount = names.Count;
        for (var i = 1; i <= nameCount; i++)
        {
            var n = com.Track(names.Item(i));
            string rangeName = n.Name;
            if (!rangeName.StartsWith("_Zayn", StringComparison.OrdinalIgnoreCase))   // Zayn's own hidden names
            {
                rangeNames.Add(rangeName);
            }
        }

        return new WorkbookSummary(
            name,
            string.IsNullOrEmpty(path) ? null : path,
            sheetNames,
            activeName,
            usedAddress,
            usedCells,
            rangeNames,
            Activity.WorkbookIdentity.Read(com, (object)wb));
    }

    /// <summary>
    /// UsedRange = the block from the first to the last cell that has ever held data or
    /// formatting. A chart sheet has no cells, so we handle that instead of crashing.
    /// </summary>
    private static (string? Address, long Cells) ReadUsedRange(ComScope com, object sheetObject)
    {
        dynamic sheet = sheetObject;
        try
        {
            var used = com.Track(sheet.UsedRange);
            string address = used.Address;        // e.g. "$A$1:$F$120"
            var rows = com.Track(used.Rows);
            var columns = com.Track(used.Columns);
            long cells = (long)(int)rows.Count * (int)columns.Count;
            return (address.Replace("$", string.Empty), cells);
        }
        catch (RuntimeBinderException)
        {
            return (null, 0);                      // chart sheet: no UsedRange property
        }
        catch (COMException ex) when (!ExcelBusy.IsBusy(ex))
        {
            return (null, 0);
        }
    }
}
