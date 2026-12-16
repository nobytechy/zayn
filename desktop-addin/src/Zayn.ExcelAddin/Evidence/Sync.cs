using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net.Http;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;
using Microsoft.Win32;
using Zayn.ExcelAddin.Diagnostics;

namespace Zayn.ExcelAddin.Evidence;

/// <summary>
/// Sends the journal to the owner's dashboard: offline-first, in the background, never in the way.
/// </summary>
/// <remarks>
/// - Pairing: the owner makes a one-time code in the dashboard; Help → "Connect to the owner's
///   dashboard" on this PC sends it with this PC's journal key. The server answers with a device
///   token, kept encrypted for this Windows user (DPAPI).
/// - Every 2 minutes (and 15 s after Excel starts): the signed lines the server hasn't got yet,
///   in batches. A finished report goes a few seconds after it's written (<see cref="Soon"/>), and
///   when Excel closes Zayn gives it a last few seconds (<see cref="Flush"/>). No internet? Nothing is lost: the journal waits on disk and goes next time.
/// - Each sync is also a heartbeat, so the dashboard can show "this PC went quiet".
/// - Runs on a background thread and only reads files: Excel never waits for the network.
/// </remarks>
internal static class Sync
{
    private const int Batch = 500;
    private const int MaxBatchesPerRun = 20;
    private const string StateKey = @"Software\Zayn\Sync";
    private static readonly TimeSpan Every = TimeSpan.FromMinutes(2);
    private static readonly byte[] Entropy = { 0x5A, 0x61, 0x79, 0x6E, 0x2E, 0x44, 0x31 };   // "Zayn.D1"
    private static readonly JavaScriptSerializer Json = new() { MaxJsonLength = int.MaxValue };
    // 90 s: a free cloud server that's been idle takes about a minute to wake up.
    private static readonly HttpClient Http = new() { Timeout = TimeSpan.FromSeconds(90) };
    private static Timer? _timer;
    private static int _running;

    private static string DeviceFile =>
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Zayn", "device.dat");

    public static bool IsPaired => Load() != null;

    /// <summary>This PC's token for the owner's server, or null when not connected. Also used by the AI brain.</summary>
    internal static string? DeviceToken => Load()?.Token;

    public static void Start()
    {
        _timer = new Timer(_ => Run(), null, TimeSpan.FromSeconds(15), Every);
    }

    public static void Stop()
    {
        _timer?.Dispose();
        _timer = null;
    }

    /// <summary>What one sync round achieved, for the "Send to the dashboard now" button.</summary>
    internal enum Outcome { Sent, NotConnected, Offline, Refused, Problem, Busy }

    /// <summary>A report was just written: send it in a few seconds rather than at the next 2-minute round.</summary>
    public static void Soon()
    {
        try
        {
            _timer?.Change(TimeSpan.FromSeconds(5), Every);
        }
        catch (ObjectDisposedException)
        {
            // Stopping: Flush sends it.
        }
    }

    /// <summary>Excel is closing: one last round, but never hold Excel open longer than <paramref name="max"/>.</summary>
    public static void Flush(TimeSpan max)
    {
        try
        {
            System.Threading.Tasks.Task.Run(RunOnce).Wait(max);
        }
        catch (Exception ex)
        {
            Log.Debug($"Sync: last round at exit didn't finish ({ex.GetType().Name}); it goes next time");
        }
    }

    internal static string Message(Outcome outcome) => outcome switch
    {
        Outcome.Sent => "Done. The dashboard is up to date.",
        Outcome.NotConnected => "This PC isn't connected yet. Use Help → Connect to the owner's dashboard.",
        Outcome.Offline => "No connection to the dashboard right now. Nothing is lost: Zayn sends it as soon as it can.",
        Outcome.Refused => "The dashboard no longer accepts this PC. Ask the owner to connect it again.",
        Outcome.Busy => "Zayn is sending right now. Try again in a moment.",
        _ => "The dashboard couldn't take the records. The owner is told; nothing is lost here.",
    };

    // ───────────────────────────── pairing ─────────────────────────────

    /// <summary>Connects this PC with the owner's code. Returns a message for the person pairing.</summary>
    public static string Pair(string code)
    {
        if (Journal.Key is not { } key)
        {
            return "Zayn's records aren't running on this PC, so it can't be connected. Check the logs.";
        }

        if (!AppInfo.CloudUrlIsSafe(AppInfo.CloudUrl))
        {
            Log.Warn("Sync: refused to pair with a server that isn't https");
            return "The dashboard address must start with https://. Ask whoever set up Zayn to check ZAYN_CLOUD_URL.";
        }

        try
        {
            var body = Json.Serialize(new Dictionary<string, object>
            {
                ["code"] = code.Trim().ToUpperInvariant(),
                ["machine"] = Environment.MachineName,
                ["user"] = Environment.UserName,
                ["version"] = AppInfo.Version,
                ["journal_key"] = Convert.ToBase64String(key),
            });
            using var response = Post("/v1/pair", body, token: null);
            var text = response.Content.ReadAsStringAsync().GetAwaiter().GetResult();
            if (!response.IsSuccessStatusCode)
            {
                return response.StatusCode == System.Net.HttpStatusCode.Forbidden
                    ? "That code didn't work (wrong, used, or expired). Ask the owner for a new one."
                    : $"The dashboard said no (HTTP {(int)response.StatusCode}). Try again later.";
            }

            var answer = Json.Deserialize<Dictionary<string, object>>(text);
            Save((string)answer["device_id"], (string)answer["token"]);
            SetSynced(string.Empty, 0);
            Log.Info("Sync: this PC is now paired");
            ThreadPool.QueueUserWorkItem(_ => Run());
            return "✅ Connected. Zayn on this PC now reports to the owner's dashboard.";
        }
        catch (Exception ex)
        {
            Log.Warn("Sync: pairing failed", ex);
            return "Couldn't reach the owner's dashboard. Check the internet connection and try again "
                + "(the first try after a quiet hour can take up to a minute).";
        }
    }

    // ───────────────────────────── syncing ─────────────────────────────

    /// <summary>One sync run: everything new, in batches; or just a heartbeat. Never throws, never overlaps.</summary>
    public static void Run() => RunOnce();

    /// <summary>One round: sends what the server hasn't got. Never throws.</summary>
    public static Outcome RunOnce()
    {
        if (Interlocked.Exchange(ref _running, 1) == 1)
        {
            return Outcome.Busy;
        }

        try
        {
            if (Load() is not { } device || Journal.Store is not { } store)
            {
                return Outcome.NotConnected;
            }

            for (var i = 0; i < MaxBatchesPerRun; i++)
            {
                var (epoch, synced) = Synced();
                var (currentEpoch, lines) = store.ReadSigned(synced, Batch);
                if (epoch.Length > 0 && currentEpoch != epoch)
                {
                    // The journal was restarted (damaged records moved aside): send the new chain from its start.
                    (currentEpoch, lines) = store.ReadSigned(0, Batch);
                }
                var body = Json.Serialize(new Dictionary<string, object>
                {
                    ["epoch"] = currentEpoch,
                    ["version"] = AppInfo.Version,
                    ["machine"] = Environment.MachineName,
                    ["user"] = Environment.UserName,
                    ["health"] = Update.Health.Snapshot(),
                    ["entries"] = lines.Select(l => new Dictionary<string, object> { ["seq"] = l.Seq, ["line"] = l.Json, ["hash"] = l.Hash }).ToList(),
                });

                using var response = Post("/v1/sync", body, device.Token);
                if (response.StatusCode == System.Net.HttpStatusCode.Unauthorized)
                {
                    Log.Warn("Sync: the dashboard no longer accepts this PC (switched off by the owner?)");
                    return Outcome.Refused;
                }

                if (!response.IsSuccessStatusCode)
                {
                    Log.Warn($"Sync: dashboard returned HTTP {(int)response.StatusCode}");
                    return Outcome.Problem;
                }

                var answer = Json.Deserialize<Dictionary<string, object>>(response.Content.ReadAsStringAsync().GetAwaiter().GetResult());
                var accepted = Convert.ToInt64(answer["accepted_through"], System.Globalization.CultureInfo.InvariantCulture);
                SetSynced(currentEpoch, accepted);
                if (answer.TryGetValue("latest_version", out var latest) && latest is string lv)
                {
                    Update.Updater.NoteLatest(lv);   // download a newer build in the background
                }
                if (answer.TryGetValue("problem", out var problem) && problem is string p && p.Length > 0)
                {
                    Log.Warn("Sync: the dashboard reported a problem with the records (the owner sees it)");   // never the details
                    return Outcome.Problem;
                }

                if (lines.Count < Batch)
                {
                    return Outcome.Sent;   // caught up
                }
            }

            return Outcome.Sent;   // a big backlog: the rest goes next round
        }
        catch (Exception ex) when (ex is HttpRequestException or System.Threading.Tasks.TaskCanceledException)
        {
            Log.Debug("Sync: offline, will try again");   // normal: no internet right now
            return Outcome.Offline;
        }
        catch (Exception ex)
        {
            Log.Error("Sync failed", ex);
            return Outcome.Problem;
        }
        finally
        {
            Interlocked.Exchange(ref _running, 0);
        }
    }

    private static HttpResponseMessage Post(string path, string json, string? token)
    {
        if (!AppInfo.CloudUrlIsSafe(AppInfo.CloudUrl))
        {
            throw new InvalidOperationException("The dashboard address isn't https; records are not sent.");
        }

        using var request = new HttpRequestMessage(HttpMethod.Post, AppInfo.CloudUrl + path)
        {
            Content = new StringContent(json, Encoding.UTF8, "application/json"),
        };
        if (token != null)
        {
            request.Headers.Authorization = new System.Net.Http.Headers.AuthenticationHeaderValue("Bearer", token);
        }

        return Http.SendAsync(request).GetAwaiter().GetResult();
    }

    // ───────────────────────────── stored state ─────────────────────────────

    private sealed record DeviceIdentity(string Id, string Token);

    private static DeviceIdentity? Load()
    {
        try
        {
            if (!File.Exists(DeviceFile))
            {
                return null;
            }

            var json = Encoding.UTF8.GetString(ProtectedData.Unprotect(File.ReadAllBytes(DeviceFile), Entropy, DataProtectionScope.CurrentUser));
            var d = Json.Deserialize<Dictionary<string, object>>(json);
            return new DeviceIdentity((string)d["id"], (string)d["token"]);
        }
        catch (Exception ex)
        {
            Log.Warn("Sync: device identity unreadable", ex);
            return null;
        }
    }

    private static void Save(string id, string token)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(DeviceFile)!);
        var json = Json.Serialize(new Dictionary<string, object> { ["id"] = id, ["token"] = token });
        File.WriteAllBytes(DeviceFile, ProtectedData.Protect(Encoding.UTF8.GetBytes(json), Entropy, DataProtectionScope.CurrentUser));
    }

    private static (string Epoch, long Seq) Synced()
    {
        try
        {
            using var key = Registry.CurrentUser.OpenSubKey(StateKey);
            return (key?.GetValue("Epoch") as string ?? string.Empty, key?.GetValue("Seq") is long seq ? seq : 0);
        }
        catch (Exception)
        {
            return (string.Empty, 0);
        }
    }

    private static void SetSynced(string epoch, long seq)
    {
        try
        {
            using var key = Registry.CurrentUser.CreateSubKey(StateKey);
            key?.SetValue("Epoch", epoch, RegistryValueKind.String);
            key?.SetValue("Seq", seq, RegistryValueKind.QWord);
        }
        catch (Exception ex)
        {
            Log.Debug("Sync: state not saved: " + ex.GetType().Name);
        }
    }
}
