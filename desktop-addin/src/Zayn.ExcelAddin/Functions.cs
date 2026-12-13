using System.Reflection;
using ExcelDna.Integration;

namespace Zayn.ExcelAddin;

/// <summary>
/// Worksheet functions (UDFs) you can type into a cell, like =SUM().
/// Excel-DNA registers every public static method marked [ExcelFunction].
/// </summary>
/// <remarks>
/// These two exist only to prove the add-in loaded and that C# runs inside Excel.
/// The ZAYN. prefix keeps our names from ever clashing with Excel's own functions.
/// </remarks>
public static class Functions
{
    [ExcelFunction(Name = "ZAYN.HELLO", Description = "Says hello from Zayn. Proves the add-in is loaded.")]
    public static string Hello(
        [ExcelArgument(Name = "name", Description = "Optional: who to greet")] string name)
    {
        // When the argument is left out, Excel-DNA passes an empty string for a string parameter.
        return string.IsNullOrWhiteSpace(name)
            ? "Hello from Zayn"
            : $"Hello {name.Trim()}, from Zayn";
    }

    [ExcelFunction(Name = "ZAYN.VERSION", Description = "Version of the Zayn add-in that is loaded.")]
    public static string Version()
    {
        // Reads the <Version> from the .csproj, which the compiler stamps into the DLL.
        return Assembly.GetExecutingAssembly().GetName().Version?.ToString() ?? "unknown";
    }
}
