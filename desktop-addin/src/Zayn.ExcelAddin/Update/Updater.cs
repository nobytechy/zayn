using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Security.Cryptography;
using System.Text;
using System.Web.Script.Serialization;
using ExcelDna.Integration;
using Microsoft.Win32;
using Zayn.ExcelAddin.Diagnostics;
using Zayn.ExcelAddin.Evidence;

namespace Zayn.ExcelAddin.Update;

/// <summary>
/// Keeps the add-in up to date on its own, so a release doesn't mean visiting every branch.
///
/// The running .xll is locked while Excel is open, so the new file can't overwrite it directly.
/// Instead Zayn downloads the new build to a staging folder, checks its SHA-256, and when Excel
/// closes it launches a tiny helper script that waits for the file to unlock, backs up the old
/// one, swaps in the new one, and exits. The next time Excel opens, the new version loads.
///
/// No code-signing certificate is needed yet: Zayn downloads the file itself (so Windows doesn't
/// mark it "from the internet", which is what Excel 2024 blocks), and strips that mark if present.
/// The SHA-256 from the owner's own https server guards against a corrupt or partial download.
/// </summary>
internal static class Updater
{
    private static readonly JavaScriptSerializer Json = new() { MaxJsonLength = int.MaxValue };
    private static readonly HttpClient Http = new() { Timeout = TimeSpan.FromSeconds(120) };
    private const string Key = @"Software\Zayn\Update";

    private static readonly object Gate = new();
    private static string _checkedVersion = "";   // don't re-download the same release again this session

    /// <summary>The version staged and waiting for Excel to close, or "" if none. Reported in health.</summary>
    public static string PendingVersion { get; private set; } = "";

    public static string StagingFolder { get; } = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Zayn", "update");

    /// <summary>At startup: if a staged update already applied (we're now running it), clear the marker.</summary>
    public static void Init()
    {
        try
        {
            using var key = Registry.CurrentUser.OpenSubKey(Key);
            var staged = key?.GetValue("Version") as string;
            if (!string.IsNullOrEmpty(staged) && !IsNewer(staged!, AppInfo.Version))
            {
                // Running version is now >= the staged one: the swap happened. Tidy up.
                Clear();
            }
            else if (!string.IsNullOrEmpty(staged))
            {
                PendingVersion = staged!;   // staged last session, Excel didn't close cleanly; apply again on close
            }
        }
        catch (Exception ex)
        {
            Log.Error("Updater init failed", ex);
        }
    }

    /// <summary>Compares dotted versions numerically: IsNewer("0.26.2", "0.26.1.0") is true.</summary>
    public static bool IsNewer(string candidate, string current)
    {
        var a = Parts(candidate);
        var b = Parts(current);
        var n = Math.Max(a.Length, b.Length);
        for (var i = 0; i < n; i++)
        {
            var x = i < a.Length ? a[i] : 0;
            var y = i < b.Length ? b[i] : 0;
            if (x != y)
            {
                return x > y;
            }
        }
        return false;
    }

    private static int[] Parts(string v) =>
        (v ?? "").Split('.').Select(p => int.TryParse(p, out var n) ? n : 0).ToArray();

    /// <summary>
    /// Called from a sync answer with the server's newest version. If it's newer than us and we
    /// haven't already fetched it, download and stage it in the background (never blocks sync).
    /// </summary>
    public static void NoteLatest(string? latestVersion)
    {
        if (string.IsNullOrEmpty(latestVersion) || !IsNewer(latestVersion!, AppInfo.Version))
        {
            return;
        }

        lock (Gate)
        {
            if (_checkedVersion == latestVersion || PendingVersion == latestVersion)
            {
                return;   // already have it staged, or already tried this session
            }

            _checkedVersion = latestVersion!;
        }

        System.Threading.Tasks.Task.Run(() => Stage(latestVersion!));
    }

    private static void Stage(string version)
    {
        try
        {
            var server = AppInfo.CloudUrl;
            if (!AppInfo.CloudUrlIsSafe(server) || Sync.DeviceToken is not { } token)
            {
                return;
            }

            var info = Json.Deserialize<System.Collections.Generic.Dictionary<string, object>>(Get(server + "/v1/update/latest", token));
            if (!info.TryGetValue("sha256", out var shaObj) || shaObj is not string sha || sha.Length != 64)
            {
                return;
            }

            var bytes = GetBytes(server + "/v1/update/download", token);
            if (!Sha256(bytes).Equals(sha, StringComparison.OrdinalIgnoreCase))
            {
                Log.Warn("Update: downloaded file did not match its checksum; ignored");   // corrupt or cut off
                return;
            }

            Directory.CreateDirectory(StagingFolder);
            var staged = Path.Combine(StagingFolder, "Zayn-update.xll");
            File.WriteAllBytes(staged, bytes);
            StripMarkOfTheWeb(staged);

            using (var key = Registry.CurrentUser.CreateSubKey(Key))
            {
                key?.SetValue("Version", version, RegistryValueKind.String);
                key?.SetValue("Staged", staged, RegistryValueKind.String);
                key?.SetValue("Sha", sha, RegistryValueKind.String);
            }

            PendingVersion = version;
            Log.Info($"Update {version} downloaded and staged; it will apply when Excel closes");
        }
        catch (Exception ex) when (ex is HttpRequestException or System.Threading.Tasks.TaskCanceledException)
        {
            Log.Debug("Update: couldn't download right now (offline?); will try next time");
        }
        catch (Exception ex)
        {
            Log.Error("Update staging failed", ex);
        }
    }

    /// <summary>Excel is closing: if a verified build is staged, launch the helper to swap it in.</summary>
    public static void ApplyOnClose()
    {
        try
        {
            if (string.IsNullOrEmpty(PendingVersion))
            {
                return;
            }

            using var key = Registry.CurrentUser.OpenSubKey(Key);
            var staged = key?.GetValue("Staged") as string;
            var target = XllPath();
            if (string.IsNullOrEmpty(staged) || !File.Exists(staged) || string.IsNullOrEmpty(target))
            {
                return;
            }

            var script = Path.Combine(StagingFolder, "apply-update.cmd");
            File.WriteAllText(script, BuildSwapScript(target!, staged!), new UTF8Encoding(false));
            Process.Start(new ProcessStartInfo("cmd.exe", $"/c \"{script}\"")
            {
                CreateNoWindow = true,
                UseShellExecute = false,
                WindowStyle = ProcessWindowStyle.Hidden,
            });
            Log.Info($"Update {PendingVersion}: swap helper launched for {target}");
        }
        catch (Exception ex)
        {
            Log.Error("Update apply-on-close failed", ex);   // a failed update must never stop Excel closing
        }
    }

    /// <summary>
    /// The helper .cmd. It retries the copy because the .xll stays locked until Excel fully exits;
    /// it keeps a .bak so a bad build can be rolled back, and removes itself when done.
    /// </summary>
    public static string BuildSwapScript(string target, string staged)
    {
        var backup = target + ".bak";
        var sb = new StringBuilder();
        sb.AppendLine("@echo off");
        sb.AppendLine("setlocal");
        sb.AppendLine($"set \"DST={target}\"");
        sb.AppendLine($"set \"SRC={staged}\"");
        sb.AppendLine($"set \"BAK={backup}\"");
        // Up to ~3 minutes of 3-second tries, waiting for Excel to release the file.
        sb.AppendLine("for /l %%i in (1,1,60) do (");
        sb.AppendLine("  copy /y \"%DST%\" \"%BAK%\" >nul 2>&1");
        sb.AppendLine("  copy /y \"%SRC%\" \"%DST%\" >nul 2>&1 && goto done");
        sb.AppendLine("  ping -n 4 127.0.0.1 >nul");
        sb.AppendLine(")");
        sb.AppendLine(":done");
        sb.AppendLine("del \"%SRC%\" >nul 2>&1");
        sb.AppendLine("del \"%~f0\" >nul 2>&1");   // the script deletes itself
        return sb.ToString();
    }

    private static string? XllPath()
    {
        try
        {
            return ExcelDnaUtil.XllPath;   // the full path of this loaded .xll
        }
        catch (Exception ex)
        {
            Log.Error("Update: couldn't find the add-in's own path", ex);
            return null;
        }
    }

    private static void Clear()
    {
        PendingVersion = "";
        try
        {
            Registry.CurrentUser.DeleteSubKey(Key, throwOnMissingSubKey: false);
            var staged = Path.Combine(StagingFolder, "Zayn-update.xll");
            if (File.Exists(staged))
            {
                File.Delete(staged);
            }
        }
        catch (Exception ex)
        {
            Log.Debug($"Update: couldn't tidy the staging folder ({ex.GetType().Name})");
        }
    }

    private static void StripMarkOfTheWeb(string path)
    {
        try
        {
            File.Delete(path + ":Zone.Identifier");   // the "from the internet" tag, if any; our own download has none
        }
        catch
        {
            // No tag to remove: fine.
        }
    }

    private static string Sha256(byte[] data)
    {
        using var sha = SHA256.Create();
        return BitConverter.ToString(sha.ComputeHash(data)).Replace("-", "").ToLowerInvariant();
    }

    private static string Get(string url, string token)
    {
        using var request = new HttpRequestMessage(HttpMethod.Get, url);
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
        using var response = Http.SendAsync(request).GetAwaiter().GetResult();
        response.EnsureSuccessStatusCode();
        return response.Content.ReadAsStringAsync().GetAwaiter().GetResult();
    }

    private static byte[] GetBytes(string url, string token)
    {
        using var request = new HttpRequestMessage(HttpMethod.Get, url);
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
        using var response = Http.SendAsync(request).GetAwaiter().GetResult();
        response.EnsureSuccessStatusCode();
        return response.Content.ReadAsByteArrayAsync().GetAwaiter().GetResult();
    }
}
