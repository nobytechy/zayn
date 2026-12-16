using System;
using System.Globalization;
using System.IO;
using System.Text;
using System.Threading;

namespace Zayn.ExcelAddin.Diagnostics;

public enum LogLevel
{
    Debug,
    Info,
    Warn,
    Error,
}

/// <summary>
/// Minimal, dependency-free file logger. See docs/decisions/0002-own-minimal-logger.md.
/// </summary>
/// <remarks>
/// Output: one file per day, e.g. %LOCALAPPDATA%\Zayn\logs\zayn-20261213.log
/// Line format: 2026-12-13 16:30:01.234 +02:00 [INF] (T1) message
///
/// Three rules every logger in a real product must follow:
/// 1. It must NEVER throw. A failing log write must not break the feature being logged.
/// 2. It must be thread-safe. Excel and our background work call it from different threads.
/// 3. It must not leak private data. We log actions and errors, never cell contents.
/// </remarks>
public static class Log
{
    private const int RetentionDays = 14;
    private static readonly object Gate = new();

    /// <summary>%LOCALAPPDATA% is per-user and always writable, unlike Program Files.</summary>
    public static string Folder { get; } = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Zayn", "logs");

    public static LogLevel MinimumLevel { get; set; } =
#if DEBUG
        LogLevel.Debug;
#else
        LogLevel.Info;
#endif

    public static void Debug(string message) => Write(LogLevel.Debug, message, null);

    public static void Info(string message) => Write(LogLevel.Info, message, null);

    public static void Warn(string message, Exception? ex = null) => Write(LogLevel.Warn, message, ex);

    public static void Error(string message, Exception? ex = null)
    {
        Update.Health.NoteError(ex == null ? message : $"{message}: {ex.Message}");
        Write(LogLevel.Error, message, ex);
    }

    private static void Write(LogLevel level, string message, Exception? ex)
    {
        if (level < MinimumLevel)
        {
            return;
        }

        try
        {
            var now = DateTimeOffset.Now;
            var line = new StringBuilder(256)
                .Append(now.ToString("yyyy-MM-dd HH:mm:ss.fff zzz", CultureInfo.InvariantCulture))
                .Append(" [").Append(Abbreviation(level)).Append("] (T")
                .Append(Thread.CurrentThread.ManagedThreadId).Append(") ")
                .Append(message);

            if (ex != null)
            {
                // Full exception text includes the stack trace: exactly what we need to fix bugs.
                line.AppendLine().Append(ex);
            }

            line.AppendLine();

            var file = Path.Combine(
                Folder, "zayn-" + now.ToString("yyyyMMdd", CultureInfo.InvariantCulture) + ".log");

            // One writer at a time. Opening, appending and closing each time is slower than
            // keeping the file open, but logs are low-volume and this never leaves a locked
            // file behind if Excel crashes.
            lock (Gate)
            {
                Directory.CreateDirectory(Folder);
                File.AppendAllText(file, line.ToString(), Encoding.UTF8);
            }
        }
        catch
        {
            // Rule 1: swallow. There is nowhere safer to report a logging failure.
        }
    }

    /// <summary>Deletes log files older than the retention period. Safe to call at startup.</summary>
    public static void DeleteOldFiles()
    {
        try
        {
            if (!Directory.Exists(Folder))
            {
                return;
            }

            var cutoff = DateTime.Now.AddDays(-RetentionDays);
            foreach (var file in Directory.GetFiles(Folder, "zayn-*.log"))
            {
                try
                {
                    if (File.GetLastWriteTime(file) < cutoff)
                    {
                        File.Delete(file);
                    }
                }
                catch
                {
                    // A file in use or without permission: skip it, try again next start.
                }
            }
        }
        catch
        {
            // Never let housekeeping break startup.
        }
    }

    private static string Abbreviation(LogLevel level) => level switch
    {
        LogLevel.Debug => "DBG",
        LogLevel.Info => "INF",
        LogLevel.Warn => "WRN",
        _ => "ERR",
    };
}
