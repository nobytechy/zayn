# Zayn desktop add-in (Excel 2013 → Microsoft 365, Windows)

C# · .NET Framework 4.8 · [Excel-DNA](https://excel-dna.net)

## Build

From the repo root:

```powershell
dotnet build Zayn.slnx
```

Output goes to `desktop-addin/src/Zayn.ExcelAddin/bin/Debug/net48/`. Excel-DNA produces
two add-in files, one per Excel bitness:

| File | Load it in |
|---|---|
| `Zayn.ExcelAddin-AddIn64.xll` | 64-bit Excel |
| `Zayn.ExcelAddin-AddIn.xll` | 32-bit Excel |

Check your Excel: File → Account → About Excel.

## Run in Excel (development)

1. Close Excel completely.
2. Double-click the `.xll` that matches your Excel bitness (or Excel: File → Options →
   Add-ins → Manage: Excel Add-ins → Go… → Browse…).
3. If Excel asks, choose **Enable this add-in for this session only**. (Unsigned
   development builds always ask; production builds will be code-signed.)
4. Opening an `.xll` starts Excel with no workbook. Press **Ctrl+N** for a blank one.
5. In any cell: `=ZAYN.HELLO("Noby")` → `Hello Noby, from Zayn`
   and `=ZAYN.VERSION()` → the version from the `.csproj`.
6. The **Zayn** tab appears first on the ribbon (right after File). **Ask Zayn** opens the
   side panel for that workbook window; **Help → Selected cell** shows the selection.

If the Zayn tab doesn't appear: File → Options → Advanced → General → tick
**Show add-in user interface errors**, reload the add-in, and read the error Excel shows.

Rebuilding while Excel has the add-in loaded fails ("file in use"). Close Excel first.

## Structure

```
desktop-addin/
└─ src/Zayn.ExcelAddin/
   ├─ Zayn.ExcelAddin.csproj   project: framework, packages, version
   ├─ AddIn.cs                 lifecycle: AutoOpen / AutoClose, safety nets
   ├─ AppInfo.cs               version and bitness, reported consistently
   ├─ Functions.cs             worksheet functions (=ZAYN.*)
   ├─ Diagnostics/Log.cs       file logger (see docs/decisions/0002)
   ├─ Resources/zayn-logo.png  logo, embedded into the DLL (placeholder; replace freely)
   └─ Ui/
      ├─ ZaynRibbon.cs         the Zayn ribbon tab and its buttons
      ├─ TaskPaneManager.cs    one side panel per workbook window
      ├─ ZaynPane.cs           what the side panel shows
      └─ Brand.cs              colours, fonts, logo in one place
```

## Logs

`%LOCALAPPDATA%\Zayn\logs\zayn-YYYYMMDD.log` (ribbon: Zayn → Help → **Open logs**).
One file per day, kept 14 days. Debug builds log more detail than Release builds.
Logs never contain cell contents, only actions, addresses and errors.
