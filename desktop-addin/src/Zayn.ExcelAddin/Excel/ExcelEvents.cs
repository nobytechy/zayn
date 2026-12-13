using System;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using ExcelDna.Integration;
using Zayn.ExcelAddin.Activity;
using Zayn.ExcelAddin.Diagnostics;
using Zayn.ExcelAddin.Watching;

namespace Zayn.ExcelAddin.Excel;

/// <summary>
/// The subset of Excel's application events that Zayn listens to.
/// </summary>
/// <remarks>
/// Excel describes its events in a COM "dispinterface" called AppEvents. Normally you'd get
/// this from Microsoft's interop DLL; we declare only what we need, which keeps Zayn free of
/// extra DLLs inside Excel (see docs/decisions/0002).
///
/// The GUID identifies the interface; each [DispId] identifies one event. They must match
/// Excel's own numbers exactly. Excel also fires events we don't declare; .NET answers those
/// with "member not found", which Excel ignores.
/// </remarks>
[ComVisible(true)]
[InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
[Guid("00024413-0000-0000-C000-000000000046")]
public interface IExcelAppEvents
{
    /// <summary>A worksheet became the active sheet.</summary>
    [DispId(0x00000619)]
    void SheetActivate(object sheet);

    /// <summary>A cell or range was changed on any worksheet (not fired for chart sheets).</summary>
    [DispId(0x0000061c)]
    void SheetChange(object sheet, object target);

    /// <summary>A workbook was opened.</summary>
    [DispId(0x0000061f)]
    void WorkbookOpen(object workbook);

    /// <summary>A workbook window became active (also fires right after a workbook opens).</summary>
    [DispId(0x00000620)]
    void WorkbookActivate(object workbook);

    /// <summary>A workbook stopped being active: the user switched away, or it is closing.</summary>
    [DispId(0x00000621)]
    void WorkbookDeactivate(object workbook);
}

/// <summary>Receives Excel's events and hands them to every Zayn component that needs them.</summary>
/// <remarks>
/// Events arrive on Excel's main thread, and Excel WAITS while we handle them. So handlers
/// must be fast, must never throw, and must never change the workbook: writing to cells here
/// would wipe the user's Undo history and could trigger the event again, forever.
///
/// Ownership rule: Excel gives us the event arguments (sheet, target, workbook) as COM objects.
/// Several handlers use the SAME objects, so no handler may release them. The sink releases
/// them once, after every handler has finished. If a handler released them early, the next
/// handler would crash with "COM object separated from its underlying RCW".
/// </remarks>
[ComVisible(true)]
[ClassInterface(ClassInterfaceType.None)]
public sealed class ExcelAppEventSink : IExcelAppEvents
{
    public void SheetActivate(object sheet)
    {
        try
        {
            ActivityTracker.OnSheetActivate(sheet);
        }
        finally
        {
            Release(sheet);
        }
    }

    public void SheetChange(object sheet, object target)
    {
        try
        {
            ChangeWatcher.OnSheetChange(sheet, target);
            ActivityTracker.OnSheetChange(sheet, target);
        }
        finally
        {
            Release(target);
            Release(sheet);
        }
    }

    public void WorkbookOpen(object workbook)
    {
        try
        {
            ActivityTracker.OnWorkbookSeen(workbook);
        }
        finally
        {
            Release(workbook);
        }
    }

    public void WorkbookActivate(object workbook)
    {
        try
        {
            ChangeWatcher.OnWorkbookActivate(workbook);
            ActivityTracker.OnWorkbookSeen(workbook);
        }
        finally
        {
            Release(workbook);
        }
    }

    public void WorkbookDeactivate(object workbook)
    {
        try
        {
            // We can't tell yet whether the user switched away or is closing. Ask Excel to call
            // us back once it's idle; by then a closing workbook is gone and can be reported.
            ExcelAsyncUtil.QueueAsMacro(ActivityTracker.CheckForClosedWorkbooks);
        }
        finally
        {
            Release(workbook);
        }
    }

    private static void Release(object? comObject)
    {
        try
        {
            if (comObject != null && Marshal.IsComObject(comObject))
            {
                Marshal.ReleaseComObject(comObject);
            }
        }
        catch
        {
            // Never throw back into Excel.
        }
    }
}

/// <summary>Connects our event sink to Excel, and disconnects it on shutdown.</summary>
/// <remarks>
/// COM's event mechanism: the Application object is a "connection point container". We ask it
/// for the connection point for AppEvents, then Advise() it with our sink. Excel returns a
/// cookie, which we hand back to Unadvise() to disconnect.
/// </remarks>
internal static class ExcelEvents
{
    private static IConnectionPoint? _connectionPoint;
    private static ExcelAppEventSink? _sink;
    private static int _cookie;

    public static void Connect()
    {
        if (_connectionPoint != null)
        {
            return;
        }

        // Excel-DNA owns the Application object, so we don't release it.
        var container = (IConnectionPointContainer)ExcelDnaUtil.Application;
        var iid = typeof(IExcelAppEvents).GUID;
        container.FindConnectionPoint(ref iid, out var point);

        _sink = new ExcelAppEventSink();
        point.Advise(_sink, out _cookie);
        _connectionPoint = point;
        Log.Info("Listening to Excel events");
    }

    public static void Disconnect()
    {
        if (_connectionPoint == null)
        {
            return;
        }

        try
        {
            _connectionPoint.Unadvise(_cookie);
        }
        catch (Exception ex)
        {
            Log.Warn("Unadvise failed (Excel may already be closing)", ex);
        }
        finally
        {
            Marshal.ReleaseComObject(_connectionPoint);
            _connectionPoint = null;
            _sink = null;
        }
    }
}
