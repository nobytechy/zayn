using System;
using System.Reflection;

namespace Zayn.ExcelAddin;

/// <summary>Facts about this build, in one place so every part of the add-in reports them the same way.</summary>
public static class AppInfo
{
    /// <summary>The &lt;Version&gt; from the .csproj, stamped into the DLL by the compiler.</summary>
    public static string Version { get; } =
        Assembly.GetExecutingAssembly().GetName().Version?.ToString() ?? "unknown";

    public static string Bitness => Environment.Is64BitProcess ? "64-bit" : "32-bit";

    /// <summary>
    /// WhatsApp number for Help → "Chat with us on WhatsApp", international format, digits only
    /// (e.g. "2637XXXXXXXX"). Empty = not configured yet; the button says so.
    /// TODO: move to the client settings file once the installer exists.
    /// </summary>
    public const string SupportWhatsApp = "263774603865";

    /// <summary>
    /// The Zayn backend on this PC, for development (see backend/README.md). Used when ZAYN_CLOUD_URL
    /// isn't set. In the branches it is: the AI brain and the dashboard sync then both go to the
    /// cloud server, and the brain answers only connected PCs (the Gemini key stays on the server).
    /// </summary>
    public const string BrainUrl = "http://127.0.0.1:8765";

    /// <summary>
    /// The owner's dashboard server. ZAYN_CLOUD_URL when set (the cloud address); otherwise the
    /// backend on this PC, for development.
    /// </summary>
    public static string CloudUrl =>
        (Environment.GetEnvironmentVariable("ZAYN_CLOUD_URL") is { Length: > 0 } url ? url : BrainUrl).Trim().TrimEnd('/');

    /// <summary>
    /// Records (salaries included) only travel encrypted: https, or plain http to this PC itself
    /// (development). Anything else is refused, so a typo or a tampered setting can't send them
    /// in the clear.
    /// </summary>
    public static bool CloudUrlIsSafe(string url) =>
        Uri.TryCreate(url, UriKind.Absolute, out var uri)
        && (uri.Scheme == Uri.UriSchemeHttps || (uri.Scheme == Uri.UriSchemeHttp && uri.IsLoopback));
}
