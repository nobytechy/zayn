using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace Zayn.ExcelAddin.Smart;

/// <summary>
/// What to ask, for the sheet in front of the user: the quick buttons above the chat and the
/// answer to "what can you do?". A new Excel user shouldn't have to guess what's possible:
/// a sales sheet offers "Which branch is best?", a stock sheet "What should I reorder?".
/// </summary>
internal static class Suggestions
{
    public static IReadOnlyList<string> For(Table? t, IReadOnlyList<ColumnProfile>? profiles)
    {
        if (t == null || profiles == null || t.DataRows.Count == 0)
        {
            return new[] { "What can you do?", "Check my sheet" };
        }

        var category = profiles.FirstOrDefault(p => p.Kind == ColumnKind.Category && p.Column != t.DateColumn);
        var cat = category == null ? null : Singular(category.Name).ToLowerInvariant();
        var main = t.MainMeasure is int m ? t.Names[m] : null;

        if (NumberChecks.StockVariance(t) != null || Decisions.Reorder(t) != null)
        {
            return new[] { "What should I reorder?", "Check stock", "Summarise this sheet" };
        }

        if (profiles.Any(p => p.Kind == ColumnKind.Phone) && main == null)
        {
            return new[] { "Check phone numbers", "Format numbers to 263", "Check my sheet" };
        }

        if (main != null && t.DateColumn != null && cat != null)
        {
            return new[] { $"Which {cat} is best?", "Compare this week vs last week", $"Which {cat} needs attention?", "Check my sheet" };
        }

        if (main != null && profiles.Any(p => p.Kind == ColumnKind.Name))
        {
            var pay = t.Names.FirstOrDefault(n => System.Text.RegularExpressions.Regex.IsMatch(n, "gross|salary|basic|wage", System.Text.RegularExpressions.RegexOptions.IgnoreCase)) ?? main;
            return new[] { $"Total {main.ToLowerInvariant()}", $"What if {pay.ToLowerInvariant()} goes up 10%?", "Summarise this sheet", "Check my sheet" };
        }

        if (main != null && cat != null)
        {
            return new[] { $"{main} per {cat}", $"Which {cat} is best?", "Summarise this sheet", "Check my sheet" };
        }

        return new[] { "What is this sheet?", "Check my sheet", "What can you do?" };
    }

    public static bool AsksHelp(HashSet<string> words, string message) =>
        message.Trim() is "?" or "help" ||
        (words.Overlaps(new[] { "help", "can", "able" }) && words.Overlaps(new[] { "what", "how", "help", "do" }) &&
         words.Overlaps(new[] { "you", "zayn", "me" }) && words.Count <= 8 && !words.Overlaps(new[] { "total", "sum", "average", "explain" }));

    /// <summary>"What can you do?": a few examples for THIS sheet, and the two promises that make it safe to try.</summary>
    public static string Help(Table? t, IReadOnlyList<ColumnProfile>? profiles)
    {
        var examples = For(t, profiles).Where(s => s != "What can you do?").ToList();
        examples.AddRange(new[] { "Fix my sheet", "Explain this formula", "Make a chart" });
        if (t?.DateColumn != null && t.MainMeasure is int m)
        {
            examples.Insert(1, $"{t.Names[m]} this week");
        }

        var text = new StringBuilder("Ask me about this sheet in your own words. For example:\n");
        foreach (var e in examples.Distinct().Take(7))
        {
            text.AppendLine("  • " + e);
        }

        return text.Append("> I do the maths. Nothing in your sheet changes unless you say yes, and \"undo\" puts it back.").ToString();
    }

    private static string Singular(string word) =>
        word.EndsWith("es", System.StringComparison.OrdinalIgnoreCase) && word.Length > 4 && word.EndsWith("ches", System.StringComparison.OrdinalIgnoreCase)
            ? word.Substring(0, word.Length - 2)
            : word.EndsWith("s", System.StringComparison.OrdinalIgnoreCase) && !word.EndsWith("ss", System.StringComparison.OrdinalIgnoreCase) && word.Length > 3
                ? word.Substring(0, word.Length - 1)
                : word;
}
