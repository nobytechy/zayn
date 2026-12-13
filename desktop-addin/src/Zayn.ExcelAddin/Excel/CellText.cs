using System;
using System.Globalization;
using System.Text;

namespace Zayn.ExcelAddin.Excel;

/// <summary>Turns Excel cell values and positions into stable text.</summary>
/// <remarks>
/// Change records must compare and hash identically on every PC, whatever the Windows
/// language or regional settings. So numbers always use the invariant culture ("1234.5",
/// never "1 234,5"), and we read Value2, which gives dates as plain serial numbers instead of
/// locale-formatted date objects.
/// </remarks>
internal static class CellText
{
    public static string FromValue2(object? value) => value switch
    {
        null => string.Empty,
        string s => s,
        double d => d.ToString("R", CultureInfo.InvariantCulture),   // "R": round-trips exactly
        bool b => b ? "TRUE" : "FALSE",
        int errorCode => "#ERR" + errorCode.ToString(CultureInfo.InvariantCulture), // Value2 gives errors as ints
        _ => Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty,
    };

    /// <summary>1 → A, 26 → Z, 27 → AA, 16384 → XFD.</summary>
    public static string ColumnLetters(int column)
    {
        var letters = new StringBuilder();
        while (column > 0)
        {
            var remainder = (column - 1) % 26;
            letters.Insert(0, (char)('A' + remainder));
            column = (column - 1) / 26;
        }

        return letters.ToString();
    }

    /// <summary>A → 1, Z → 26, AA → 27, XFD → 16384. Returns 0 for anything else.</summary>
    public static int ColumnNumber(string letters)
    {
        var number = 0;
        foreach (var ch in letters.ToUpperInvariant())
        {
            if (ch < 'A' || ch > 'Z')
            {
                return 0;
            }

            number = (number * 26) + (ch - 'A' + 1);
        }

        return number is >= 1 and <= 16_384 ? number : 0;
    }

    public static string Address(int row, int column) =>
        ColumnLetters(column) + row.ToString(CultureInfo.InvariantCulture);
}
