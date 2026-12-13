using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using Zayn.ExcelAddin.Diagnostics;

namespace Zayn.ExcelAddin.Ui;

/// <summary>
/// Opens and closes the Zayn side panel.
/// </summary>
/// <remarks>
/// The trap: since Excel 2013, every workbook has its own window, and a task pane belongs to
/// ONE window. With three workbooks open there can be three Zayn panes. So we keep one pane
/// per window, keyed by the window's handle (Hwnd, a number Windows gives every window).
///
/// This is our first use of Excel's COM object model (Application → ActiveWindow → Hwnd).
/// Step 5 covers COM properly; note the ReleaseComObject in <see cref="ActiveWindowHandle"/>.
/// </remarks>
internal static class TaskPaneManager
{
    private const string Title = "Zayn";
    private const int DefaultWidth = 340;

    // Only touched from Excel's main thread (ribbon callbacks), so no lock is needed.
    private static readonly Dictionary<long, CustomTaskPane> Panes = new();

    /// <summary>Shows the pane for the active workbook window, or hides it if it's open.</summary>
    /// <returns>false if no workbook window is open.</returns>
    public static bool ToggleForActiveWindow()
    {
        var hwnd = ActiveWindowHandle();
        if (hwnd == 0)
        {
            return false;
        }

        if (Panes.TryGetValue(hwnd, out var existing))
        {
            try
            {
                existing.Visible = !existing.Visible;
                return true;
            }
            catch (COMException ex)
            {
                // The window was closed and Excel destroyed its pane. Forget it and make a new one.
                Log.Warn("Stale task pane discarded", ex);
                Panes.Remove(hwnd);
            }
        }

        // With no parent window given, Excel attaches the new pane to the active window.
        var pane = CustomTaskPaneFactory.CreateCustomTaskPane(typeof(ZaynPane), Title);
        pane.DockPosition = MsoCTPDockPosition.msoCTPDockPositionRight;
        pane.Width = DefaultWidth;
        pane.Visible = true;
        Panes[hwnd] = pane;

        Log.Info($"Task pane created for window {hwnd} ({Panes.Count} open)");
        return true;
    }

    private static long ActiveWindowHandle()
    {
        // ExcelDnaUtil.Application is Excel's root COM object. Excel-DNA owns and caches it,
        // so we never release it ourselves.
        dynamic app = ExcelDnaUtil.Application;
        object? window = null;
        try
        {
            window = app.ActiveWindow;   // null when no workbook is open
            if (window == null)
            {
                return 0;
            }

            return (long)((dynamic)window).Hwnd;
        }
        finally
        {
            // WE asked for this Window object, so WE release it. Forgetting this is how
            // add-ins leave EXCEL.EXE running in the background after the user closes it.
            if (window != null && Marshal.IsComObject(window))
            {
                Marshal.ReleaseComObject(window);
            }
        }
    }
}
