using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace Zayn.ExcelAddin.Smart;

/// <summary>
/// "This week vs last week", "compare November and December", "compare Msasa and Avondale",
/// "why did sales drop?". Says what changed, by how much, and WHERE the change came from.
/// </summary>
/// <remarks>
/// The "where" is what makes it analysis rather than arithmetic: the change is split by each
/// category (branch, product) and the biggest contributors are named, then drilled one level
/// down ("mostly Avondale, and within Avondale mostly Wine"). Exact numbers, computed here.
/// </remarks>
internal static class Comparer
{
    private const int MaxLines = 6;
    private static readonly Regex Versus = new(@"\s(?:vs\.?|versus|against|compared\s+(?:to|with))\s", RegexOptions.IgnoreCase);
    private static readonly string[] CompareWords = { "compare", "comparison", "vs", "versus", "against", "compared" };
    private static readonly string[] ChangeWords =
        { "drop", "dropped", "fall", "fell", "down", "decrease", "decreased", "lower", "less", "rise", "rose", "up", "increase", "increased", "grow", "grew", "higher", "more", "change", "changed" };

    /// <summary>A comparison answer, or null when the message isn't a comparison this sheet can answer.</summary>
    public static string? Handle(string message, Table table)
    {
        var lower = " " + message.ToLowerInvariant() + " ";
        var words = SheetLanguage.Normalize(message).Trim().Split(' ');
        var isCompare = CompareWords.Any(w => words.Contains(w));
        var isWhy = words.Contains("why") && ChangeWords.Any(w => words.Contains(w));
        if (!isCompare && !isWhy)
        {
            return null;
        }

        var normalized = SheetLanguage.Normalize(message);
        var mentioned = SheetLanguage.Columns(normalized, table).Select(m => m.Column).Where(table.IsNumeric).ToList();
        var measure = mentioned.Count > 0 ? mentioned[0] : table.MainMeasure;
        if (measure is not int x)
        {
            return null;
        }

        var filters = SheetLanguage.Values(normalized, table);

        // "compare Msasa and Avondale": two or more values of one column.
        var groupFilter = filters.FirstOrDefault(f => f.Values.Count >= 2);
        if (groupFilter != null && isCompare)
        {
            // In the order the user said them: "compare Msasa and Avondale" → Msasa first.
            groupFilter = groupFilter with
            {
                Values = groupFilter.Values.OrderBy(v => Position(normalized, v)).ToList(),
            };
            var others = filters.Where(f => f != groupFilter).ToList();
            var dates = table.DateColumn != null ? DateWords.Find(message) : null;
            return Groups(table, x, groupFilter, others, dates);
        }

        if (table.DateColumn is not int dc)
        {
            return null;
        }

        var periods = TwoPeriods(message, lower, table, dc);
        if (periods == null)
        {
            return null;
        }

        return Periods(table, x, filters, periods.Value.Old, periods.Value.New, isWhy, words);
    }

    // ───────────────────────────── periods ─────────────────────────────

    private static (DateRange Old, DateRange New)? TwoPeriods(string message, string lower, Table table, int dc)
    {
        // "X vs Y", "X against Y", "X compared to Y"
        var split = Versus.Match(lower);
        if (split.Success)
        {
            var a = DateWords.Find(lower.Substring(0, split.Index));
            var b = DateWords.Find(lower.Substring(split.Index + split.Length));
            if (a != null && b != null)
            {
                return Order(a, b);
            }
        }

        // "compare X and Y", "compare X with Y": try each " and / with / to " after "compare".
        var at = lower.IndexOf(" compare ", StringComparison.Ordinal);
        if (at >= 0)
        {
            var rest = lower.Substring(at + 9);
            foreach (Match join in Regex.Matches(rest, @"\s(?:and|with|to)\s"))
            {
                var a = DateWords.Find(rest.Substring(0, join.Index));
                var b = DateWords.Find(rest.Substring(join.Index + join.Length));
                if (a != null && b != null)
                {
                    return Order(a, b);
                }
            }
        }

        // One period named ("compare this week", "why did sales drop this month"): vs the one before it.
        var one = DateWords.Find(message);
        if (one != null)
        {
            var length = one.Until - one.From;
            return (DateWords.Make(one.From - length, one.From, "the period before"), one);
        }

        // Nothing named: the latest week in the DATA vs the week before (data may not reach today).
        var last = table.DataRows.Select(r => table.Date(r, dc)).Where(d => d != null).Select(d => d!.Value).DefaultIfEmpty().Max();
        if (last == default)
        {
            return null;
        }

        var monday = last.AddDays(-(((int)last.DayOfWeek + 6) % 7));
        return (DateWords.Make(monday.AddDays(-7), monday, "the week before"), DateWords.Make(monday, monday.AddDays(7), "latest week"));
    }

    private static (DateRange Old, DateRange New) Order(DateRange a, DateRange b) => a.From <= b.From ? (a, b) : (b, a);

    private static string Periods(Table table, int x, List<Filter> filters, DateRange old, DateRange @new, bool why, string[] words)
    {
        var dc = table.DateColumn!.Value;
        var rows = table.DataRows.Where(r => filters.All(f => table.Keeps(r, f))).ToList();
        List<int> In(DateRange range) => rows.Where(r => table.Date(r, dc) is DateTime d && range.Contains(d)).ToList();
        var oldRows = In(old);
        var newRows = In(@new);
        var name = table.Names[x];
        var oldTotal = table.Sum(oldRows, x);
        var newTotal = table.Sum(newRows, x);
        var change = newTotal - oldTotal;
        var scope = filters.Count == 0 ? string.Empty : " for " + string.Join(", ", filters.SelectMany(f => f.Values));

        var text = new StringBuilder();
        text.AppendLine($"# {name}{scope}: {Short(@new)} vs {Short(old)}");
        text.AppendLine($"  {Capital(@new.Label)}: {NumberChecks.Show(newTotal)}");
        text.AppendLine($"  {Capital(old.Label)}: {NumberChecks.Show(oldTotal)}");
        text.AppendLine($"  Change: {Signed(change)}{Percent(change, oldTotal)}");

        if (oldRows.Count == 0 || newRows.Count == 0)
        {
            text.AppendLine().Append($"> There are no rows for {(oldRows.Count == 0 ? old.Label : @new.Label)}, so this isn't a fair comparison.");
            return text.ToString();
        }

        // Where the change came from, per category. The tables are details; the one-line
        // explanation is the answer.
        var headline = text;
        text = new StringBuilder();
        var dims = Dimensions(table, filters, oldRows.Concat(newRows).ToList());
        var drivers = new List<(string Column, string Key, double Delta, int C)>();
        foreach (var c in dims.Take(2))
        {
            var keys = oldRows.Concat(newRows).Select(r => table.Text(r, c)).Where(k => k.Length > 0).Distinct(StringComparer.OrdinalIgnoreCase);
            var lines = keys.Select(k => (Key: k,
                    Old: table.Sum(oldRows.Where(r => Same(table.Text(r, c), k)), x),
                    New: table.Sum(newRows.Where(r => Same(table.Text(r, c), k)), x)))
                .Select(v => (v.Key, v.Old, v.New, Delta: v.New - v.Old))
                .Where(v => Math.Abs(v.Delta) > 0.004)
                .OrderByDescending(v => Math.Abs(v.Delta)).ToList();
            if (lines.Count == 0)
            {
                continue;
            }

            text.AppendLine().AppendLine($"# Biggest changes by {table.Names[c]}");
            foreach (var v in lines.Take(MaxLines))
            {
                text.AppendLine($"  {v.Key}: {NumberChecks.Show(v.Old)} → {NumberChecks.Show(v.New)} ({Signed(v.Delta)})");
            }

            drivers.AddRange(lines.Select(v => (table.Names[c], v.Key, v.Delta, c)));
        }

        // The one-line explanation a manager wants, first; the tables after "how?".
        headline.AppendLine(Explain(table, x, oldRows, newRows, change, drivers, dims, why, words, name)).AppendLine(Answers.More);
        headline.Append(text.ToString().TrimStart('\r', '\n'));
        headline.AppendLine().Append("> Tip: compare like with like. A week with a public holiday or month-end payday isn't a normal week.");
        return headline.ToString();
    }

    private static string Explain(Table table, int x, List<int> oldRows, List<int> newRows, double change,
        List<(string Column, string Key, double Delta, int C)> drivers, List<int> dims, bool why, string[] words, string name)
    {
        var askedDrop = words.Any(w => w is "drop" or "dropped" or "fall" or "fell" or "down" or "decrease" or "decreased" or "lower" or "less");
        var askedRise = words.Any(w => w is "rise" or "rose" or "up" or "increase" or "increased" or "grow" or "grew" or "higher" or "more");
        var direction = change < 0 ? "down" : "up";
        var prefix = why && askedDrop && change >= 0 ? $"> {name} didn't drop: it went up by {NumberChecks.Show(change)}. "
            : why && askedRise && change < 0 ? $"> {name} didn't rise: it went down by {NumberChecks.Show(-change)}. "
            : $"> {name} went {direction} by {NumberChecks.Show(Math.Abs(change))}. ";
        if (Math.Abs(change) < 0.005 || drivers.Count == 0)
        {
            return prefix.TrimEnd();
        }

        // The biggest contributor in the direction of the change, then one level down inside it.
        var top = drivers.Where(d => Math.Sign(d.Delta) == Math.Sign(change)).OrderByDescending(d => Math.Abs(d.Delta)).FirstOrDefault();
        if (top.Key == null)
        {
            return prefix.TrimEnd();
        }

        var share = Math.Abs(top.Delta / change);
        var text = prefix + $"{(share >= 0.5 ? "Mostly" : "The biggest part:")} {top.Key} ({Signed(top.Delta)})";
        var inner = dims.FirstOrDefault(c => c != top.C);
        if (dims.Count > 1)
        {
            var within = oldRows.Concat(newRows).Where(r => Same(table.Text(r, top.C), top.Key)).Select(r => table.Text(r, inner))
                .Where(k => k.Length > 0).Distinct(StringComparer.OrdinalIgnoreCase)
                .Select(k => (Key: k, Delta: table.Sum(newRows.Where(r => Same(table.Text(r, top.C), top.Key) && Same(table.Text(r, inner), k)), x)
                                            - table.Sum(oldRows.Where(r => Same(table.Text(r, top.C), top.Key) && Same(table.Text(r, inner), k)), x)))
                .Where(v => Math.Sign(v.Delta) == Math.Sign(top.Delta))
                .OrderByDescending(v => Math.Abs(v.Delta)).FirstOrDefault();
            if (within.Key != null)
            {
                text += $", and within {top.Key} mostly {within.Key} ({Signed(within.Delta)})";
            }
        }

        return text + ".";
    }

    // ───────────────────────────── groups ─────────────────────────────

    private static string Groups(Table table, int x, Filter group, List<Filter> others, DateRange? dates)
    {
        var rows = table.DataRows.Where(r => others.All(f => table.Keeps(r, f)) &&
            (dates == null || (table.DateColumn is int dc && table.Date(r, dc) is DateTime d && dates.Contains(d)))).ToList();
        var name = table.Names[x];
        var totals = group.Values.Select(v => (Value: v, Total: table.Sum(rows.Where(r => Same(table.Text(r, group.Column), v)), x)))
            .OrderByDescending(t => t.Total).ToList();
        var text = new StringBuilder();
        text.AppendLine($"# {string.Join(" vs ", group.Values)}: {name}{(dates == null ? string.Empty : ", " + dates.Label)}");
        foreach (var t in totals)
        {
            text.AppendLine($"  {t.Value}: {NumberChecks.Show(t.Total)}");
        }

        if (totals.Count == 2)
        {
            var gap = totals[0].Total - totals[1].Total;
            text.AppendLine($"> {totals[0].Value} is ahead by {NumberChecks.Show(gap)}{Percent(gap, totals[1].Total)}.");
        }

        var dims = Dimensions(table, others.Append(group).ToList(), rows);
        if (dims.Count > 0)
        {
            var c = dims[0];
            text.AppendLine().AppendLine($"# By {table.Names[c]}");
            var keys = rows.Where(r => group.Values.Any(v => Same(table.Text(r, group.Column), v))).Select(r => table.Text(r, c))
                .Where(k => k.Length > 0).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            foreach (var k in keys.OrderByDescending(k => table.Sum(rows.Where(r => Same(table.Text(r, c), k)), x)).Take(MaxLines * 2))
            {
                var parts = group.Values.Select(v => $"{v} {NumberChecks.Show(table.Sum(rows.Where(r => Same(table.Text(r, c), k) && Same(table.Text(r, group.Column), v)), x))}");
                text.AppendLine($"  {k}: {string.Join(" · ", parts)}");
            }
        }

        return text.ToString().TrimEnd();
    }

    // ───────────────────────────── helpers ─────────────────────────────

    /// <summary>Category columns worth splitting by (2–30 different values), not already fixed by a filter.</summary>
    internal static List<int> Dimensions(Table table, List<Filter> filters, List<int> rows) =>
        Enumerable.Range(0, table.Grid.Columns)
            .Where(c => !table.IsNumeric(c) && c != table.DateColumn && filters.All(f => f.Column != c))
            .Where(c =>
            {
                var distinct = rows.Select(r => table.Text(r, c)).Where(t => t.Length > 0).Distinct(StringComparer.OrdinalIgnoreCase).Count();
                var filled = rows.Count(r => table.Text(r, c).Length > 0);
                return distinct >= 2 && distinct <= 30 && distinct <= 0.6 * filled;
            }).ToList();

    private static bool Same(string a, string b) => string.Equals(a, b, StringComparison.OrdinalIgnoreCase);

    private static int Position(string normalized, string value)
    {
        var at = normalized.IndexOf(SheetLanguage.Normalize(value).Trim(), StringComparison.Ordinal);
        if (at >= 0)
        {
            return at;
        }

        // Matched by part of a name ("nyasha" for Nyasha Phiri): the first word found decides.
        return SheetLanguage.Normalize(value).Trim().Split(' ')
            .Select(w => normalized.IndexOf(" " + w + " ", StringComparison.Ordinal)).Where(i => i >= 0).DefaultIfEmpty(int.MaxValue).Min();
    }

    private static string Short(DateRange range)
    {
        var bracket = range.Label.IndexOf(" (", StringComparison.Ordinal);
        return bracket > 0 ? range.Label.Substring(0, bracket) : range.Label;
    }

    private static string Capital(string s) => s.Length == 0 ? s : char.ToUpperInvariant(s[0]) + s.Substring(1);

    internal static string Signed(double v) => (v > 0 ? "+" : v < 0 ? "−" : string.Empty) + NumberChecks.Show(Math.Abs(v));

    internal static string Percent(double change, double baseValue) =>
        Math.Abs(baseValue) < 0.005 ? string.Empty : $" ({(change >= 0 ? "+" : "−")}{Math.Abs(change / baseValue):P0})";
}
