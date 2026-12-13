using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using Zayn.ExcelAddin.Excel;

namespace Zayn.ExcelAddin.Smart;

/// <summary>
/// Reads a message using the sheet's own words: its column names ("price", "sales") and the
/// values inside its text columns ("Beer", "Msasa"). Shared by calculations, edits and
/// follow-ups, so they all understand the sheet the same way.
/// </summary>
internal static class SheetLanguage
{
    /// <summary>Lower-case, punctuation to spaces, padded: " give me breakdown for msasa sales ".</summary>
    public static string Normalize(string text) =>
        " " + Regex.Replace(Regex.Replace(text.ToLowerInvariant(), @"[^\p{L}\p{N} ]", " "), @"\s+", " ").Trim() + " ";

    /// <summary>Columns the text names, with where in the text they appear.</summary>
    public static List<(int Column, int Position)> Columns(string normalized, Table table)
    {
        var mentions = new List<(int Column, int Position)>();
        for (var c = 0; c < table.Names.Count; c++)
        {
            var position = FindColumn(normalized, table.Names[c], table.Grid.FirstColumn + c);
            if (position >= 0)
            {
                mentions.Add((c, position));
            }
        }

        return mentions;
    }

    /// <summary>
    /// Values the text names, as filters: "msasa" → Branch = Msasa. Longer values first, so
    /// "Red Wine" wins over "Wine". Values that are also column names are ignored.
    /// </summary>
    public static List<Filter> Values(string normalized, Table table)
    {
        var filters = new List<Filter>();
        var columnNames = new HashSet<string>(table.Names.Select(n => Normalize(n).Trim()), StringComparer.Ordinal);
        for (var c = 0; c < table.Names.Count; c++)
        {
            var hits = table.Vocabulary(c)
                .Where(v =>
                {
                    var key = Normalize(v).Trim();
                    return key.Length >= 2 && !columnNames.Contains(key) && normalized.Contains(" " + key + " ");
                })
                .OrderByDescending(v => v.Length)
                .ToList();
            if (hits.Count > 0)
            {
                filters.Add(new Filter(c, hits));
            }
        }

        return filters;
    }

    /// <summary>Finds "sales" for header "Sales", also plurals and "column c". -1 when absent.</summary>
    public static int FindColumn(string normalized, string name, int absoluteColumn)
    {
        var letters = CellText.ColumnLetters(absoluteColumn).ToLowerInvariant();
        var byLetter = normalized.IndexOf(" column " + letters + " ", StringComparison.Ordinal);
        if (byLetter >= 0)
        {
            return byLetter;
        }

        if (name.StartsWith("column ", StringComparison.Ordinal))
        {
            return -1;   // no header: only "column X" can refer to it
        }

        var key = Normalize(name).Trim();
        if (key.Length < 2)
        {
            return -1;
        }

        foreach (var variant in new[] { key, key + "s", key + "es", key.TrimEnd('s') })
        {
            var at = normalized.IndexOf(" " + variant + " ", StringComparison.Ordinal);
            if (at >= 0)
            {
                return at;
            }
        }

        return -1;
    }
}
