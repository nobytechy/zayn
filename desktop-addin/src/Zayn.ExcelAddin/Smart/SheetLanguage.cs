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
    /// <param name="guesses">If given, typo matches are allowed ("grss" → Gross) and described here.</param>
    public static List<(int Column, int Position)> Columns(string normalized, Table table, ICollection<string>? guesses = null)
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

        if (guesses == null)
        {
            return mentions;
        }

        // Typos of one-word column names, only for words that aren't real words of this sheet.
        var known = KnownWords(table);
        foreach (var (token, at) in Tokens(normalized).Where(t => !known.Contains(t.Word)))
        {
            for (var c = 0; c < table.Names.Count; c++)
            {
                var name = Normalize(table.Names[c]).Trim();
                if (!name.Contains(" ") && mentions.All(m => m.Column != c) && Fuzzy.IsTypo(token, name))
                {
                    mentions.Add((c, at));
                    guesses.Add($"“{token}” as {table.Names[c]}");
                    break;
                }
            }
        }

        return mentions;
    }

    // Words too common to identify a row on their own ("for", "the", "total"...).
    private static readonly HashSet<string> CommonWords = new HashSet<string>(StringComparer.Ordinal)
    {
        "the", "and", "for", "all", "any", "with", "from", "this", "that", "what", "about", "change", "set",
        "make", "update", "total", "sum", "show", "give", "how", "many", "much", "per", "each", "only", "now",
        "also", "please", "sales", "price", "amount", "value", "new", "old", "mr", "mrs", "ms",
        "what", "which", "where", "when", "much", "give", "breakdown", "check", "sheet", "rows", "column",
        "best", "worst", "highest", "lowest", "average", "count", "number", "numbers", "performing",
        "doing", "well", "badly", "good", "profit", "today", "week", "month", "year", "them", "they", "there",
    }.Concat(DateWords.Words).ToHashSet(StringComparer.Ordinal);   // date words are never data or typos

    /// <summary>
    /// Values the text names, as filters: "msasa" → Branch = Msasa. Longer values first, so
    /// "Red Wine" wins over "Wine". Values that are also column names are ignored.
    /// </summary>
    /// <remarks>
    /// Partial matching for names: if no WHOLE value matches in a column, a distinctive single
    /// word may: "nyasha" → "Nyasha Phiri". Only when that word is at least 3 letters, not a
    /// common word, not part of a column name, and found in at most 3 values. When it matches
    /// several (two "Tafadzwa"s), all are returned and the caller lists them and asks.
    /// </remarks>
    /// <param name="guesses">If given, typo matches are allowed ("masasa" → Msasa) and described here.</param>
    public static List<Filter> Values(string normalized, Table table, ICollection<string>? guesses = null)
    {
        var filters = new List<Filter>();
        var columnNames = new HashSet<string>(table.Names.Select(n => Normalize(n).Trim()), StringComparer.Ordinal);
        var columnWords = new HashSet<string>(columnNames.SelectMany(n => n.Split(' ')), StringComparer.Ordinal);

        for (var c = 0; c < table.Names.Count; c++)
        {
            var vocabulary = table.Vocabulary(c);
            var hits = vocabulary
                .Where(v =>
                {
                    var key = Normalize(v).Trim();
                    return key.Length >= 2 && !columnNames.Contains(key) && normalized.Contains(" " + key + " ");
                })
                .OrderByDescending(v => v.Length)
                .ToList();

            if (hits.Count == 0)
            {
                var partial = vocabulary
                    .Where(v => Normalize(v).Trim().Split(' ').Any(w =>
                        w.Length >= 3 && !CommonWords.Contains(w) && !columnWords.Contains(w) &&
                        normalized.Contains(" " + w + " ")))
                    .ToList();
                if (partial.Count is > 0 and <= 3)
                {
                    hits = partial;
                }
            }

            if (hits.Count == 0 && guesses != null)
            {
                hits = Typos(normalized, table, vocabulary, columnWords, guesses);
            }

            if (hits.Count > 0)
            {
                filters.Add(new Filter(c, hits));
            }
        }

        return filters;
    }

    /// <summary>
    /// Values that a word in the message is probably a typo of ("masasa" → Msasa, "nyash" →
    /// Nyasha Phiri). Only words that aren't real words of this sheet are considered, so a correct
    /// word is never "corrected". The closest match wins; ties of up to 3 values are all returned
    /// (the caller asks which one).
    /// </summary>
    private static List<string> Typos(string normalized, Table table, IReadOnlyList<string> vocabulary,
        HashSet<string> columnWords, ICollection<string> guesses)
    {
        var known = KnownWords(table);
        var candidates = new List<(string Value, string Token, int Distance)>();
        foreach (var (token, _) in Tokens(normalized).Where(t => !known.Contains(t.Word) && !columnWords.Contains(t.Word)))
        {
            foreach (var value in vocabulary)
            {
                var key = Normalize(value).Trim();
                foreach (var part in key.Split(' ').Append(key).Distinct())
                {
                    if (Fuzzy.IsTypo(token, part))
                    {
                        candidates.Add((value, token, Fuzzy.Distance(token, part)));
                    }
                }
            }
        }

        if (candidates.Count == 0)
        {
            return new List<string>();
        }

        var best = candidates.Min(x => x.Distance);
        var winners = candidates.Where(x => x.Distance == best).ToList();
        var values = winners.Select(x => x.Value).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        if (values.Count > 3)
        {
            return new List<string>();   // too many look-alikes: don't guess
        }

        guesses.Add($"“{winners[0].Token}” as {string.Join(" or ", values)}");
        return values;
    }

    /// <summary>Every word that genuinely appears in this sheet's column names and text values.</summary>
    private static HashSet<string> KnownWords(Table table)
    {
        var words = new HashSet<string>(StringComparer.Ordinal);
        for (var c = 0; c < table.Names.Count; c++)
        {
            words.UnionWith(Normalize(table.Names[c]).Trim().Split(' '));
            foreach (var value in table.Vocabulary(c))
            {
                words.UnionWith(Normalize(value).Trim().Split(' '));
            }
        }

        return words;
    }

    /// <summary>Message words worth checking for typos: 4+ letters, not common, not numbers.</summary>
    private static IEnumerable<(string Word, int Position)> Tokens(string normalized)
    {
        var position = 0;
        foreach (var word in normalized.Split(' '))
        {
            if (word.Length >= Fuzzy.MinLength && !CommonWords.Contains(word) && !word.All(char.IsDigit))
            {
                yield return (word, normalized.IndexOf(" " + word + " ", Math.Max(0, position - 1), StringComparison.Ordinal));
            }

            position += word.Length + 1;
        }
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
