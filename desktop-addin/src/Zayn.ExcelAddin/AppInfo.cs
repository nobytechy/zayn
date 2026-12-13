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
}
