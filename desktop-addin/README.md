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
4. In any cell: `=ZAYN.HELLO("Noby")` → `Hello Noby, from Zayn`
   and `=ZAYN.VERSION()` → `0.1.0.0`.

Rebuilding while Excel has the add-in loaded fails ("file in use"). Close Excel first.

## Structure

```
desktop-addin/
└─ src/Zayn.ExcelAddin/
   ├─ Zayn.ExcelAddin.csproj   project: framework, packages, version
   ├─ AddIn.cs                 lifecycle: AutoOpen / AutoClose
   └─ Functions.cs             worksheet functions (=ZAYN.*)
```
