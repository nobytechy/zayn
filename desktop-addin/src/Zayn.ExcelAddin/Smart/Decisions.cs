using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using Zayn.ExcelAddin.Excel;

namespace Zayn.ExcelAddin.Smart;

/// <summary>
/// Help with decisions, short and plain. Zayn shows the effect; the owner decides.
/// - "what if beer price goes to 3?" / "what if salaries go up 10%?": the knock-on effect on
///   everything calculated from it (Sales from Price, Net Pay from Gross), without touching the sheet;
/// - "which branch needs attention?": the one to look at first, and why, in three lines;
/// - "what should I reorder?": how long each item's stock will last at the current selling rate.
/// </summary>
internal static class Decisions
{
    // ───────────────────────────── what if ─────────────────────────────

    private static readonly Regex WhatIfForm = new(
        @"^\s*(?:and\s+)?(?:what\s+(?:if|happens\s+if|would\s+happen\s+if)|if|suppose|imagine)\s+(?:i\s+|we\s+)?(?<target>.+?)\s+" +
        @"(?<verb>goes\s+up|go\s+up|went\s+up|increases?|rises?|raised?|goes\s+down|go\s+down|decreases?|drops?|falls?|reduced?|cut|" +
        @"is|are|was|becomes?|changes?\s+to|changed\s+to|=|costs?|to)\s+(?:by\s+|to\s+)?(?<amount>[$]?\d[\d,]*(?:\.\d+)?)\s*(?<pct>%|percent)?\s*(?:[?.!].*)?$",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    // "raise beer price to 3", "increase salaries by 10%", "charge 3 for beer"
    private static readonly Regex DoForm = new(
        @"^\s*(?:what\s+if\s+|if\s+)?(?:i\s+|we\s+)?(?<verb>raise|increase|put\s+up|lower|reduce|decrease|cut|drop|charge|set|pay)\s+(?:the\s+)?(?<target>.+?)\s+(?:by\s+|to\s+|at\s+|of\s+)?(?<amount>[$]?\d[\d,]*(?:\.\d+)?)\s*(?<pct>%|percent)?\s*(?:[?.!].*)?$",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    /// <summary>A what-if answer (with a pending change to apply it on "yes"), or null when it isn't a what-if.</summary>
    public static (PendingChange? Change, string Message)? WhatIf(string message, string sheet, Table t)
    {
        var m = WhatIfForm.Match(message);
        var isDo = false;
        if (!m.Success)
        {
            m = DoForm.Match(message);
            isDo = m.Success && Regex.IsMatch(message, @"^\s*(what\s+if|if)\b", RegexOptions.IgnoreCase);
            if (!isDo)
            {
                return null;   // "raise beer price to 3" without "what if" is an edit, not a question
            }
        }

        var text = SheetLanguage.Normalize(m.Groups["target"].Value);
        var guesses = new List<string>();
        var filters = SheetLanguage.Values(text, t, guesses);
        var column = SheetLanguage.Columns(text, t, guesses).Select(x => x.Column)
            .Where(c => t.IsNumeric(c) && c != t.DateColumn && filters.All(f => f.Column != c)).Select(c => (int?)c).FirstOrDefault()
            ?? (Regex.IsMatch(text, @"\b(salary|salaries|wages|wage|pay)\b")
                ? Enumerable.Range(0, t.Grid.Columns).Where(c => t.IsNumeric(c) && Regex.IsMatch(t.Names[c], "gross|salary|basic|wage", RegexOptions.IgnoreCase))
                      .Concat(Enumerable.Range(0, t.Grid.Columns).Where(t.IsMoney)).Select(c => (int?)c).FirstOrDefault()
                : null);
        if (column is not int x)
        {
            return null;
        }

        var amount = double.Parse(m.Groups["amount"].Value.TrimStart('$').Replace(",", string.Empty), CultureInfo.InvariantCulture);
        var pct = m.Groups["pct"].Success;
        var verb = m.Groups["verb"].Value.ToLowerInvariant();
        var down = Regex.IsMatch(verb, "down|decrease|drop|fall|reduce|cut|lower");
        var up = Regex.IsMatch(verb, "up|increase|rise|raise");
        Func<double, double> change = pct
            ? v => v * (1 + ((down ? -1 : 1) * amount / 100))
            : up ? v => v + amount : down ? v => v - amount : _ => amount;

        var rows = t.DataRows.Where(r => filters.All(f => t.Keeps(r, f)) && t.Number(r, x) != null).ToList();
        if (rows.Count == 0)
        {
            return (null, "I found no rows for that.");
        }

        var name = t.Names[x];
        var who = filters.Count == 0 ? string.Empty : " for " + string.Join(", ", filters.SelectMany(f => f.Values));
        var before = rows.Select(r => t.Number(r, x)!.Value).ToList();
        var after = before.Select(change).ToList();
        var answer = new StringBuilder();
        var same = before.Distinct().Count() == 1;
        answer.AppendLine(same
            ? $"# If {name}{who} goes from {NumberChecks.Show(before[0])} to {Like(after[0], before[0])}"
            : $"# If {name}{who} {(pct ? $"goes {(down ? "down" : "up")} {amount:0.##}%" : up || down ? $"goes {(down ? "down" : "up")} by {NumberChecks.Show(amount)}" : $"is {NumberChecks.Show(amount)}")}");

        // The effect on this column (when adding it up means something) and on every column
        // worked out from it (Sales = Qty × Price; Net = Gross − Deductions).
        if (t.IsDefaultMeasure(x))
        {
            answer.AppendLine($"  {name}{who}: {Effect(before.Sum(), after.Sum())}");
        }

        var affected = false;
        foreach (var rule in Rules(t).Where(r => r.A == x || r.B == x))
        {
            var oldTotal = rows.Sum(r => t.Number(r, rule.Target) ?? 0);
            var newTotal = rows.Select((r, i) => rule.Apply(rule.A == x ? after[i] : t.Number(r, rule.A) ?? 0, rule.B == x ? after[i] : t.Number(r, rule.B) ?? 0)).Sum();
            var all = t.Sum(t.DataRows, rule.Target);
            answer.AppendLine($"  {t.Names[rule.Target]}{who}: {Effect(oldTotal, newTotal)}");
            if (filters.Count > 0)
            {
                answer.AppendLine($"  All {t.Names[rule.Target]}: {Effect(all, all - oldTotal + newTotal)}");
            }

            affected = true;
        }

        if (!affected && !t.IsDefaultMeasure(x))
        {
            answer.AppendLine($"  Nothing on this sheet is worked out from {name}, so no totals change.");
        }

        answer.AppendLine(affected && Rules(t).Any(r => r.A == x || r.B == x) && Regex.IsMatch(name, "price|rate|cost", RegexOptions.IgnoreCase)
            ? "> If people buy the same amount. Nothing on your sheet was changed."
            : "> Nothing on your sheet was changed.");
        answer.Append($"> Reply \"yes\" to make this change in the sheet ({rows.Count} cell{(rows.Count == 1 ? string.Empty : "s")}).");

        var g = t.Grid;
        var edits = rows.Select((r, i) => new CellEdit(g.FirstRow + r, g.FirstColumn + x, Math.Round(after[i], 10))).ToList();
        return (new PendingChange(sheet, $"What if: {name}{who}", edits), answer.ToString());
    }

    private static string Effect(double before, double after)
    {
        var change = after - before;
        var pct = Math.Abs(before) < 0.005 ? string.Empty : $", {(change >= 0 ? "+" : "−")}{Math.Abs(change / before):P0}";
        return $"{NumberChecks.Show(before)} → {NumberChecks.Show(after)} ({Comparer.Signed(change)}{pct})";
    }

    /// <summary>2.50 → 3.00, not 2.50 → 3: the new value shown like the old one.</summary>
    private static string Like(double value, double like) =>
        Math.Abs(like % 1) > 1e-9 ? value.ToString("#,##0.00", CultureInfo.CurrentCulture) : NumberChecks.Show(value);

    /// <summary>Column = A op B, true for (almost) every row: typed or formula, e.g. Sales = Qty × Price.</summary>
    internal sealed record Rule(int Target, int A, int B, Func<double, double, double> Apply);

    internal static List<Rule> Rules(Table t)
    {
        var numeric = Enumerable.Range(0, t.Grid.Columns).Where(c => t.IsNumeric(c) && c != t.DateColumn).Take(12).ToList();
        var ops = new (Func<double, double, double> F, bool Ordered)[] { ((a, b) => a * b, false), ((a, b) => a - b, true), ((a, b) => a + b, false) };
        var rules = new List<Rule>();
        foreach (var target in numeric)
        {
            foreach (var a in numeric.Where(c => c != target))
            {
                foreach (var b in numeric.Where(c => c != target && c != a))
                {
                    foreach (var (f, ordered) in ops)
                    {
                        if (!ordered && b < a)
                        {
                            continue;
                        }

                        var rows = t.DataRows.Where(r => t.Number(r, a) != null && t.Number(r, b) != null && t.Number(r, target) != null).ToList();
                        var good = rows.Count(r => Math.Abs(t.Number(r, target)!.Value - f(t.Number(r, a)!.Value, t.Number(r, b)!.Value)) <= 0.005 * Math.Max(1, Math.Abs(t.Number(r, target)!.Value)));
                        if (rows.Count >= 3 && good >= 0.9 * rows.Count && rules.All(x => x.Target != target))
                        {
                            rules.Add(new Rule(target, a, b, f));
                        }
                    }
                }
            }
        }

        return rules;
    }

    // ───────────────────────────── needs attention ─────────────────────────────

    public static bool AsksAttention(HashSet<string> words) =>
        words.Overlaps(new[] { "attention", "focus", "worry", "concern", "struggling", "problem", "problems", "wrong" }) &&
        words.Overlaps(new[] { "which", "what", "where", "who", "any", "needs", "need", "should", "is", "my" });

    /// <summary>"Which branch needs attention?": the weakest, the biggest drop and data problems, combined.</summary>
    public static string? Attention(string message, Table t)
    {
        if (t.MainMeasure is not int x)
        {
            return null;
        }

        var normalized = SheetLanguage.Normalize(message);
        var named = SheetLanguage.Columns(normalized, t).Select(m => m.Column).Where(c => !t.IsNumeric(c) && c != t.DateColumn).ToList();
        var rows = t.DataRows.ToList();
        var dim = named.Count > 0 ? named[0] : Comparer.Dimensions(t, new List<Filter>(), rows).Select(c => (int?)c).FirstOrDefault();
        if (dim is not int c)
        {
            return null;
        }

        var total = t.Sum(rows, x);
        // Groups with a couple of rows (often a misspelt name, "Masasa") aren't real branches to
        // worry about: Check my sheet deals with those.
        var groups = rows.GroupBy(r => t.Text(r, c), StringComparer.OrdinalIgnoreCase)
            .Where(g => g.Key.Length > 0 && !(g.Count() <= 2 && t.Sum(g, x) < 0.02 * total)).ToList();
        if (groups.Count < 2 || total == 0)
        {
            return null;
        }

        // Trend: the latest week in the data vs the week before, per group.
        var trend = new Dictionary<string, (double Old, double New)>(StringComparer.OrdinalIgnoreCase);
        if (t.DateColumn is int dc && rows.Select(r => t.Date(r, dc)).Where(d => d != null).Select(d => d!.Value).DefaultIfEmpty().Max() is var last && last != default)
        {
            var monday = last.AddDays(-(((int)last.DayOfWeek + 6) % 7));
            foreach (var g in groups)
            {
                double Sum(DateTime from, DateTime to) => t.Sum(g.Where(r => t.Date(r, dc) is DateTime d && d >= from && d < to), x);
                trend[g.Key] = (Sum(monday.AddDays(-7), monday), Sum(monday, monday.AddDays(7)));
            }
        }

        var scored = groups.Select(g =>
        {
            var share = t.Sum(g, x) / total;
            var (old, now) = trend.TryGetValue(g.Key, out var tr) ? tr : (0, 0);
            var drop = old > 0 ? (now - old) / old : 0;
            var score = (drop < 0 ? -drop * 2 : 0) + (1.0 / groups.Count - share);
            return (Key: g.Key, Share: share, Old: old, Now: now, Drop: drop, Score: score);
        }).OrderByDescending(s => s.Score).ToList();

        var top = scored[0];
        var name = t.Names[x];
        var text = new StringBuilder($"# {top.Key} needs attention first\n");
        if (top.Drop < -0.05)
        {
            text.AppendLine($"  {name} down {Math.Abs(top.Drop):P0} on the week before ({NumberChecks.Show(top.Old)} → {NumberChecks.Show(top.Now)})");
        }

        var rank = scored.OrderBy(s => s.Share).ToList().FindIndex(s => s.Key == top.Key);
        text.AppendLine(rank == 0
            ? $"  Weakest {t.Names[c].ToLowerInvariant()}: {top.Share:P0} of {name.ToLowerInvariant()}"
            : $"  {top.Share:P0} of {name.ToLowerInvariant()}");
        if (scored.Count > 1)
        {
            var next = scored[1];
            text.AppendLine($"> Next: {next.Key}{(next.Drop < -0.05 ? $" (down {Math.Abs(next.Drop):P0})" : string.Empty)}.");
        }

        text.AppendLine(Answers.More);
        foreach (var s in scored)
        {
            text.AppendLine($"  {s.Key}: {s.Share:P0} of {name.ToLowerInvariant()}{(trend.Count > 0 ? $", week on week {Comparer.Signed(s.Now - s.Old)}" : string.Empty)}");
        }

        return text.Append($"> Say \"compare this week vs last week\" or \"breakdown for {top.Key}\" to dig in.").ToString();
    }

    // ───────────────────────────── reorder ─────────────────────────────

    public static bool AsksReorder(HashSet<string> words) =>
        words.Overlaps(new[] { "reorder", "restock", "order", "buy", "running", "low", "last", "left", "run" }) &&
        words.Overlaps(new[] { "what", "which", "should", "reorder", "restock", "low", "out", "left", "last", "much" });

    /// <summary>"What should I reorder?": stock left ÷ what sells per period (from a stock sheet).</summary>
    public static string? Reorder(Table t)
    {
        int? Find(params string[] words) => Enumerable.Range(0, t.Grid.Columns)
            .Where(c => t.IsNumeric(c) && Regex.Split(t.Names[c].ToLowerInvariant(), @"[^\p{L}]+").Any(words.Contains)).Select(c => (int?)c).FirstOrDefault();

        var sold = Find("sold", "sales", "issued", "out", "used");
        var left = Find("closing", "close", "count", "counted", "remaining", "left", "balance", "stock");
        var label = Enumerable.Range(0, t.Grid.Columns).Where(c => !t.IsNumeric(c)).Select(c => (int?)c).FirstOrDefault();
        if (sold is not int s || left is not int l || label is not int n || s == l)
        {
            return null;
        }

        var items = t.DataRows.Where(r => t.Number(r, s) is > 0 && t.Number(r, l) != null)
            .Select(r => (Item: t.Text(r, n), Left: t.Number(r, l)!.Value, Sold: t.Number(r, s)!.Value))
            .Select(i => (i.Item, i.Left, i.Sold, Cover: i.Left / i.Sold)).OrderBy(i => i.Cover).ToList();
        if (items.Count == 0)
        {
            return null;
        }

        var now = items.Where(i => i.Cover < 1).ToList();
        var soon = items.Where(i => i.Cover >= 1 && i.Cover < 1.5).ToList();
        var text = new StringBuilder(now.Count > 0 ? "# Reorder now\n" : "# Nothing urgent to reorder\n");
        foreach (var i in now)
        {
            text.AppendLine($"  {i.Item}: {NumberChecks.Show(i.Left)} left, sells {NumberChecks.Show(i.Sold)} a period");
        }

        if (soon.Count > 0)
        {
            text.AppendLine($"> Soon: {string.Join(", ", soon.Select(i => i.Item))}");
        }

        text.AppendLine(Answers.More);
        foreach (var i in items)
        {
            text.AppendLine($"  {i.Item}: lasts about {i.Cover:0.#} period(s)");
        }

        return text.Append("> \"A period\" is however long this sheet covers (a week for a weekly stock take). " +
                           "Tip: add a Reorder level column, and =IF(E2<G2,\"Order\",\"\") flags items itself.").ToString();
    }
}
