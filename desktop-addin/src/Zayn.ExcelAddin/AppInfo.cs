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
}
