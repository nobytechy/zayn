using System;

namespace Zayn.ExcelAddin.Smart;

/// <summary>
/// "Is this probably a typo of that?": Masasa → Msasa, Nyash → Nyasha, Msaas → Msasa.
/// </summary>
/// <remarks>
/// Uses edit distance (optimal string alignment): the number of single-letter insertions,
/// deletions, substitutions or swaps of two neighbouring letters that turn one word into the
/// other. "Masasa" → "Msasa" = 1 (delete an a). "Msaas" → "Msasa" = 1 (swap a/s).
///
/// Tolerance grows with length, because a 1-letter difference in a short word is more likely
/// a different word ("wine" / "wire"):
///   fewer than 4 letters → never guessed
///   4–7 letters          → 1 change allowed
///   8 or more letters    → 2 changes allowed
/// </remarks>
internal static class Fuzzy
{
    public const int MinLength = 4;

    public static int Allowed(int length) => length >= 8 ? 2 : length >= MinLength ? 1 : 0;

    /// <summary>True when <paramref name="typed"/> is a likely typo of <paramref name="known"/> (not an exact match).</summary>
    public static bool IsTypo(string typed, string known)
    {
        if (typed.Length < MinLength || known.Length < MinLength || string.Equals(typed, known, StringComparison.Ordinal))
        {
            return false;
        }

        var allowed = Allowed(Math.Min(typed.Length, known.Length));
        return Math.Abs(typed.Length - known.Length) <= allowed && Distance(typed, known) <= allowed;
    }

    /// <summary>Optimal string alignment distance (Levenshtein plus adjacent swaps).</summary>
    public static int Distance(string a, string b)
    {
        var d = new int[a.Length + 1, b.Length + 1];
        for (var i = 0; i <= a.Length; i++)
        {
            d[i, 0] = i;
        }

        for (var j = 0; j <= b.Length; j++)
        {
            d[0, j] = j;
        }

        for (var i = 1; i <= a.Length; i++)
        {
            for (var j = 1; j <= b.Length; j++)
            {
                var cost = a[i - 1] == b[j - 1] ? 0 : 1;
                d[i, j] = Math.Min(Math.Min(d[i - 1, j] + 1, d[i, j - 1] + 1), d[i - 1, j - 1] + cost);
                if (i > 1 && j > 1 && a[i - 1] == b[j - 2] && a[i - 2] == b[j - 1])
                {
                    d[i, j] = Math.Min(d[i, j], d[i - 2, j - 2] + 1);   // swapped neighbours
                }
            }
        }

        return d[a.Length, b.Length];
    }
}
