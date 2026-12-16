using System;
using System.Collections.Generic;
using Zayn.ExcelAddin.Evidence;

namespace Zayn.ExcelAddin.Update;

/// <summary>
/// A small self-report sent with each sync, so the owner's dashboard can tell a PC that's working
/// from one that's gone quiet or faulty. It's how you find out that Zayn was switched off or broke
/// on a branch PC — which is exactly when records stop and a thief has a free hand.
/// </summary>
internal static class Health
{
    private static string _lastError = "";
    private static readonly object Gate = new();

    /// <summary>Called by the logger on an error, so the newest problem rides along to the dashboard.</summary>
    public static void NoteError(string message)
    {
        lock (Gate)
        {
            _lastError = (message ?? "").Length > 200 ? message!.Substring(0, 200) : message ?? "";
        }
    }

    /// <summary>ok is false when the records aren't running, or an error was logged this session.</summary>
    public static Dictionary<string, object> Snapshot()
    {
        string lastError;
        lock (Gate)
        {
            lastError = _lastError;
        }

        var journalRunning = Journal.Store != null;
        return new Dictionary<string, object>
        {
            ["ok"] = journalRunning && lastError.Length == 0,
            ["last_error"] = journalRunning ? lastError : "Zayn's records are not running on this PC",
            ["updated_to"] = Updater.PendingVersion,
        };
    }
}
