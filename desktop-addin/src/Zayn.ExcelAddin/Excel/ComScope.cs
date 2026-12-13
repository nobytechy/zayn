using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;

namespace Zayn.ExcelAddin.Excel;

/// <summary>
/// Releases every Excel COM object we obtained, in one place, even if an error happens.
/// </summary>
/// <remarks>
/// WHY THIS EXISTS: the classic Excel add-in bug.
///
/// Each time .NET receives a COM object from Excel (a Workbook, a Sheet, a Range), it wraps it
/// in a "Runtime Callable Wrapper" (RCW) that holds a reference count on the real object inside
/// EXCEL.EXE. Until every RCW is released, Excel believes someone still needs it, and when the
/// user closes Excel, EXCEL.EXE can stay alive invisibly in Task Manager.
///
/// The .NET garbage collector releases RCWs eventually, but "eventually" is not good enough
/// for a product that runs all day. So the rule is:
///
///     Every COM object you ask Excel for, you release when you're done.
///
/// The hidden trap is the "two dots" rule: app.ActiveWorkbook.Worksheets.Count creates TWO
/// objects you never see (the Workbook and the Worksheets collection) and can never release.
/// So we take one step at a time and Track() each object:
///
///     using var com = new ComScope();
///     var wb = com.Track(app.ActiveWorkbook);
///     var sheets = com.Track(wb.Worksheets);
///     int count = sheets.Count;            // a plain int, nothing to release
///
/// At the end of the `using` block, Dispose() releases them all, newest first.
///
/// Never Track() ExcelDnaUtil.Application: Excel-DNA owns that object and keeps it alive.
/// </remarks>
internal sealed class ComScope : IDisposable
{
    private readonly Stack<object> _objects = new();

    /// <summary>Remembers a COM object for release, and hands it straight back (may be null).</summary>
    public dynamic Track(object? comObject)
    {
        if (comObject != null && Marshal.IsComObject(comObject))
        {
            _objects.Push(comObject);
        }

        return comObject!;
    }

    public void Dispose()
    {
        while (_objects.Count > 0)
        {
            var obj = _objects.Pop();
            try
            {
                Marshal.ReleaseComObject(obj);
            }
            catch
            {
                // Already released or Excel is shutting down; nothing useful to do.
            }
        }
    }
}
