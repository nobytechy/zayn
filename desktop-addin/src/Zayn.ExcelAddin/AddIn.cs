using System;
using System.Threading;
using System.Windows.Forms;
using ExcelDna.Integration;
using Zayn.ExcelAddin.Activity;
using Zayn.ExcelAddin.Diagnostics;
using Zayn.ExcelAddin.Evidence;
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
/// 4. Excel closes: the ribbon's OnBeginShutdown calls <see cref="Shutdown"/>. Excel-DNA does NOT
///    call AutoClose when Excel exits, only when the add-in is removed (Excel-DNA docs,
///    "Detecting Excel Shutdown and AutoClose"), so AutoClose alone would miss every normal exit.
///
/// Rule: keep AutoOpen fast and never let it throw. Excel waits for it, and an
/// exception here can stop the whole add-in from loading.
/// </remarks>
public sealed class AddIn : IExcelAddIn
{
    /// <summary>1 once Zayn has shut down for this load, so the two shutdown paths never run twice.</summary>
    private static int _stopped;

    public void AutoOpen()
    {
        Interlocked.Exchange(ref _stopped, 0);
        try
        {
            Log.DeleteOldFiles();

            // Office host processes (Excel) don't turn on modern TLS by default, so every HTTPS call
            // to the cloud (pair, sync, update, AI) fails with "Could not create SSL/TLS secure
            // channel" until we enable TLS 1.2 ourselves. This one line fixes all of them.
            try
            {
                System.Net.ServicePointManager.SecurityProtocol |= System.Net.SecurityProtocolType.Tls12;
            }
            catch (Exception ex)
            {
                Log.Warn("Couldn't raise the TLS version; secure connections may fail", ex);
            }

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
            Update.Updater.Init();   // finish or resume a self-update from last time
        }
        catch (Exception ex)
        {
            Log.Error("Startup failed", ex);
        }
    }

    /// <summary>Only when the add-in is removed or reloaded (not when Excel exits; see the remarks).</summary>
    public void AutoClose()
    {
        Shutdown("add-in unloaded");
        AppDomain.CurrentDomain.UnhandledException -= OnUnhandledException;
    }

    /// <summary>
    /// Finishes every open session, writes its report, and gives the report a few seconds to
    /// reach the owner's dashboard. Called when Excel exits (ribbon OnBeginShutdown) and when the
    /// add-in is removed (AutoClose). Runs once, never throws.
    /// </summary>
    internal static void Shutdown(string why)
    {
        if (Interlocked.Exchange(ref _stopped, 1) == 1)
        {
            return;
        }

        Log.Info($"Zayn stopping ({why})");
        try
        {
            ActivityTracker.FinishAll();
        }
        catch (Exception ex)
        {
            Log.Error("Finishing activity sessions failed", ex);
        }

        try
        {
            ChangeWatcher.Stop();
        }
        catch (Exception ex)
        {
            Log.Error("Stopping the watcher failed", ex);
        }

        Sync.Stop();
        Journal.Stop();   // after FinishAll, so every session-end is already written

        // Last chance to deliver today's reports. Capped: Excel must still close quickly. Whatever
        // doesn't make it (no internet) stays in the journal and goes 15 s after Excel next opens.
        Sync.Flush(TimeSpan.FromSeconds(4));

        Update.Updater.ApplyOnClose();   // swap in a staged new build once Excel releases the file
    }

    private static void StartWatcher()
    {
#if DEBUG
        // Developer view only. Real clerks never see reports (owner-only, decided 2026-12-13):
        // showing them what's detected would teach them how to avoid it.
        // Subscribed first, so reports rebuilt by recovery below are shown too.
        ActivityTracker.Reported += report =>
            MessageBox.Show(report.ToText(), "Zayn report (developer view)", MessageBoxButtons.OK, MessageBoxIcon.Information);
#endif

        // Order matters: the journal first (everything after writes to it), then finish any
        // sessions an earlier Excel left open, then start following today's workbooks.
        Journal.Start();
        Recovery.Run();
        Sync.Start();   // background: sends the journal to the owner's dashboard when paired and online

        // Independent starts: one failing must not stop the other.
        try
        {
            ChangeWatcher.Start();
        }
        catch (Exception ex)
        {
            Log.Error("Change watcher failed to start", ex);
        }

        try
        {
            ActivityTracker.Start();
        }
        catch (Exception ex)
        {
            Log.Error("Activity tracking failed to start", ex);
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
