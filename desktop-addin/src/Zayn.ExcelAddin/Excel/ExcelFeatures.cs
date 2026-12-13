using System;
using ExcelDna.Integration;
using Zayn.ExcelAddin.Diagnostics;
using Zayn.ExcelAddin.Smart;

namespace Zayn.ExcelAddin.Excel;

/// <summary>
/// What this Excel can run. Excel 2016, 2019, 2021, 2024 and 365 all call themselves "16.0", so
/// the version number can't tell them apart. Instead we ask Excel to evaluate a tiny formula
/// with a newer function: if it knows the function, it's at least that version.
/// </summary>
internal static class ExcelFeatures
{
    private static ExcelLevel? _level;

    /// <summary>Main thread only. Worked out once per Excel session.</summary>
    public static ExcelLevel Level()
    {
        if (_level is { } known)
        {
            return known;
        }

        _level = ExcelDnaUtil.ExcelVersion < 16 ? ExcelLevel.Any
            : Knows("GROUPBY({1;2},{1;2},SUM)") ? ExcelLevel.Office365
            : Knows("TEXTSPLIT(\"a,b\",\",\")") ? ExcelLevel.Excel2024
            : Knows("XLOOKUP(1,{1},{1})") ? ExcelLevel.Excel2021
            : Knows("MAXIFS({1},{1},1)") ? ExcelLevel.Excel2019
            : ExcelLevel.Any;
        Log.Info($"Excel functions level: {_level}");
        return _level.Value;
    }

    public static bool HasXlookup() => Level() >= ExcelLevel.Excel2021;

    private static bool Knows(string expression)
    {
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            object result = app.Evaluate("=" + expression);
            return result is not int;   // unknown function → #NAME? (an error code)
        }
        catch (Exception)
        {
            return false;
        }
    }
}
