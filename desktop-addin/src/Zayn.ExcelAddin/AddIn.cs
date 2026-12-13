using ExcelDna.Integration;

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
        // Step 3 adds logging here; step 5 starts the change watcher here.
    }

    public void AutoClose()
    {
        // Later: flush the offline log to disk before Excel exits.
    }
}
