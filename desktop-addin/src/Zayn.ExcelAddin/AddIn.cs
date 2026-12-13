using System;
using ExcelDna.Integration;
using Zayn.ExcelAddin.Diagnostics;
using Zayn.ExcelAddin.Watching;

namespace Zayn.ExcelAddin;

/// <summary>
/// Entry point of the add-in. Excel-DNA finds this class because it implements
/// <see cref="IExcelAddIn"/>, and calls it when Excel loads and unloads Zayn.
/// </summary>
/// <remarks>
/// Lifecycle:
/// 1. Excel starts (or the user opens the .xll).
/// 2. Excel-DNA loads our DLL into Excel's process and calls <see cref="AutoOpen"/>.
/// 3. Our functions, ribbon and event handlers are live for the whole Excel session.
/// 4. Excel closes (or the add-in is removed) and Excel-DNA calls <see cref="AutoClose"/>.
///
/// Rule: keep AutoOpen fast and never let it throw. Excel waits for it, and an
/// exception here can stop the whole add-in from loading.
/// </remarks>
public sealed class AddIn : IExcelAddIn
{
    public void AutoOpen()
    {
        try
        {
            Log.DeleteOldFiles();

            // The first line of every session: what's running, where. When a client sends a
            // log, this line answers "which version, which Excel, which Windows" instantly.
            Log.Info(
                $"Zayn {AppInfo.Version} starting | Excel {ExcelDnaUtil.ExcelVersion} {AppInfo.Bitness} | " +
                $"{Environment.OSVersion} | .NET CLR {Environment.Version}");

            // Safety nets: errors nobody caught still end up in the log instead of vanishing.
            ExcelIntegration.RegisterUnhandledExceptionHandler(OnWorksheetFunctionError);
            AppDomain.CurrentDomain.UnhandledException += OnUnhandledException;

            // Start watching once Excel is fully ready (QueueAsMacro), not inside AutoOpen,
            // where Excel may still be starting and COM calls can fail.
            ExcelAsyncUtil.QueueAsMacro(StartWatcher);
        }
        catch (Exception ex)
        {
            Log.Error("Startup failed", ex);
        }
    }

    public void AutoClose()
    {
        Log.Info("Zayn stopping");
        try
        {
            ChangeWatcher.Stop();
        }
        catch (Exception ex)
        {
            Log.Error("Stopping the watcher failed", ex);
        }

        AppDomain.CurrentDomain.UnhandledException -= OnUnhandledException;
    }

    private static void StartWatcher()
    {
        try
        {
            ChangeWatcher.Start();
        }
        catch (Exception ex)
        {
            Log.Error("Change watcher failed to start", ex);
        }
    }

    /// <summary>
    /// Called when one of our =ZAYN.* functions throws. Whatever we return is shown in the
    /// cell, so we return Excel's standard #VALUE! error instead of a .NET error message.
    /// </summary>
    private static object OnWorksheetFunctionError(object exception)
    {
        Log.Error("Worksheet function failed", exception as Exception);
        return ExcelError.ExcelErrorValue;
    }

    private static void OnUnhandledException(object sender, UnhandledExceptionEventArgs e)
    {
        Log.Error($"Unhandled exception (terminating: {e.IsTerminating})", e.ExceptionObject as Exception);
    }
}
