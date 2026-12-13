using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using Zayn.ExcelAddin.Excel;

namespace Zayn.ExcelAddin.Smart;

internal enum Aggregate
{
    Sum,
    Average,
    Count,
    Max,
    Min,
}

/// <summary>Keep only rows whose <see cref="Column"/> equals one of <see cref="Values"/> (case-insensitive).</summary>
internal sealed record Filter(int Column, IReadOnlyList<string> Values);

/// <summary>
/// WHAT to calculate, never the answer itself. Our sheet-vocabulary reader produces plans
/// today; the AI will produce the same plans for harder questions. Either way, Zayn's own code
/// does the arithmetic, so results are exact.
/// </summary>
/// <param name="Measures">Number columns to calculate; empty = sensible defaults.</param>
/// <param name="GroupBy">Column to split by ("per branch"); null = automatic when <paramref name="Breakdown"/>.</param>
/// <param name="Filters">Rows to keep ("for Msasa").</param>
/// <param name="Top">Show only the first N groups ("top 3").</param>
/// <param name="Ascending">Smallest first ("bottom 3", "worst").</param>
/// <param name="Breakdown">The user asked to split the result up, even without saying by what.</param>
internal sealed record QueryPlan(
    Aggregate Aggregate,
    IReadOnlyList<int> Measures,
    int? GroupBy,
    IReadOnlyList<Filter> Filters,
    int? Top,
    bool Ascending,
    bool Breakdown);

/// <summary>A sheet seen as a table: optional header row, named columns, typed values, its own vocabulary.</summary>
internal sealed class Table
{
    // Headers containing these words hold numbers that make no sense to add up:
    // dates are numbers to Excel, and a "total price" or "total phone number" is meaningless.
    private static readonly string[] NotSummableWords =
    {
        "date", "day", "month", "year", "time", "id", "code", "phone", "price", "rate", "percent", "%", "no", "number", "ref",
    };

    private readonly Dictionary<int, IReadOnlyList<string>> _vocabulary = new();

    public Table(Grid grid)
    {
        Grid = grid;
        DataStart = grid.LooksLikeHeaderRow(0) ? 1 : 0;
        Names = Enumerable.Range(0, grid.Columns).Select(c => grid.ColumnName(c, DataStart)).ToList();
    }

    public Grid Grid { get; }

    public int DataStart { get; }

    public IReadOnlyList<string> Names { get; }

    public IEnumerable<int> DataRows => Enumerable.Range(DataStart, Math.Max(0, Grid.Rows - DataStart));

    public double? Number(int r, int c) => Grid.Values[r, c] is double d ? d : null;

    public string Text(int r, int c) => Grid.Text(r, c).Trim();

    /// <summary>A column is numeric when most of its filled cells hold real numbers.</summary>
    public bool IsNumeric(int c)
    {
        var filled = DataRows.Where(r => !Grid.IsEmpty(r, c)).ToList();
        return filled.Count > 0 && filled.Count(r => Number(r, c).HasValue) >= 0.6 * filled.Count;
    }

    /// <summary>
    /// Columns to use when the question doesn't name one ("what's the total?"):
    /// numeric columns, minus dates, IDs, prices and rates.
    /// </summary>
    public bool IsDefaultMeasure(int c)
    {
        if (!IsNumeric(c))
        {
            return false;
        }

        var words = Regex.Split(Names[c].ToLowerInvariant(), @"[^\p{L}\p{N}%]+");
        return !words.Any(w => NotSummableWords.Contains(w));
    }

    private static readonly string[] MoneyWords =
        { "sales", "amount", "total", "revenue", "value", "net", "pay", "cash", "income", "profit", "turnover" };

    /// <summary>Headers like Sales or Amount: the column people usually mean when ranking.</summary>
    public bool IsMoney(int c)
    {
        var words = Regex.Split(Names[c].ToLowerInvariant(), @"[^\p{L}\p{N}]+");
        return words.Any(w => MoneyWords.Contains(w));
    }

    /// <summary>
    /// The distinct words of a text column: branch names, products, people. This is how Zayn
    /// knows "Msasa" means "rows where Branch is Msasa". Columns with too many distinct
    /// values (like free-text notes) aren't useful for this and are skipped.
    /// </summary>
    public IReadOnlyList<string> Vocabulary(int c)
    {
        if (_vocabulary.TryGetValue(c, out var cached))
        {
            return cached;
        }

        IReadOnlyList<string> values = Array.Empty<string>();
        if (!IsNumeric(c))
        {
            var distinct = DataRows.Select(r => Text(r, c)).Where(t => t.Length > 0)
                .Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            if (distinct.Count <= 300)
            {
                values = distinct;
            }
        }

        _vocabulary[c] = values;
        return values;
    }

    public bool Keeps(int r, Filter filter) =>
        filter.Values.Contains(Text(r, filter.Column), StringComparer.OrdinalIgnoreCase);

    /// <summary>Data cells of a column as an A1 range, e.g. "C2:C40", for formula suggestions.</summary>
    public string RangeOf(int c)
    {
        var letters = CellText.ColumnLetters(Grid.FirstColumn + c);
        var top = Grid.FirstRow + DataStart;
        var bottom = Grid.FirstRow + Grid.Rows - 1;
        return $"{letters}{top}:{letters}{bottom}";
    }
}

/// <summary>Turns everyday questions into a <see cref="QueryPlan"/>, runs it, explains it.</summary>
internal static class QueryEngine
{
    private const int MaxGroupsShown = 15;
    private const int MaxAutoGroups = 30;

    private static readonly (Aggregate Aggregate, string[] Words)[] AggregateWords =
    {
        (Aggregate.Average, new[] { "average", "avg", "mean" }),
        (Aggregate.Count, new[] { "count", "how many", "number of" }),
        (Aggregate.Max, new[] { "highest", "maximum", "max", "biggest", "largest" }),
        (Aggregate.Min, new[] { "lowest", "minimum", "min", "smallest" }),
        (Aggregate.Sum, new[] { "total", "sum", "add up", "altogether", "revenue", "turnover" }),
    };

    private static readonly string[] BreakdownWords =
        { "breakdown", "break down", "split", "analysis", "analyse", "analyze", "summary", "summarise", "summarize", "overview" };

    private static readonly string[] GroupWords = { " per ", " by ", " for each ", " for every ", " each " };

    // ───────────────────────────── understanding ─────────────────────────────

    /// <summary>
    /// Reads a question using the sheet's own vocabulary (column names and the values inside them).
    /// Predictable on purpose: when unsure it returns null, and the AI (or the user) takes over.
    /// </summary>
    public static QueryPlan? Parse(string message, Table table)
    {
        var text = Normalize(message);

        Aggregate? aggregate = null;
        foreach (var (agg, words) in AggregateWords)
        {
            if (words.Any(w => text.Contains(" " + w + " ")))
            {
                aggregate = agg;
                break;
            }
        }

        var breakdown = BreakdownWords.Any(w => text.Contains(" " + w + " "));
        var (top, ascending) = DetectTop(text);

        // Columns the question names, and where in the question.
        var mentions = new List<(int Column, int Position)>();
        for (var c = 0; c < table.Names.Count; c++)
        {
            var position = FindColumn(text, table.Names[c], table.Grid.FirstColumn + c);
            if (position >= 0)
            {
                mentions.Add((c, position));
            }
        }

        // Values the question names: "Msasa" → Branch = Msasa. Longer values first, so
        // "Wine Red" wins over "Wine" when both exist.
        var filters = new List<Filter>();
        var columnNames = new HashSet<string>(table.Names.Select(Normalize).Select(n => n.Trim()), StringComparer.OrdinalIgnoreCase);
        for (var c = 0; c < table.Names.Count; c++)
        {
            var hits = table.Vocabulary(c)
                .Where(v => v.Length >= 2 && !columnNames.Contains(Normalize(v).Trim()) && text.Contains(" " + Normalize(v).Trim() + " "))
                .OrderByDescending(v => v.Length)
                .ToList();
            if (hits.Count > 0)
            {
                filters.Add(new Filter(c, hits));
            }
        }

        // "per branch", "by day": the column named after a grouping word is the split.
        int? groupBy = null;
        var groupWordAt = GroupWords.Select(w => text.IndexOf(w, StringComparison.Ordinal)).Where(i => i >= 0).DefaultIfEmpty(-1).Min();
        if (groupWordAt >= 0)
        {
            var after = mentions.Where(m => m.Position > groupWordAt).OrderBy(m => m.Position).ToList();
            if (after.Count > 0)
            {
                groupBy = after[0].Column;
            }
        }

        var filterColumns = new HashSet<int>(filters.Select(f => f.Column));

        // "top 3 products": a named TEXT column that isn't a filter is what to split by.
        if (groupBy == null)
        {
            var textMention = mentions.Where(m => !filterColumns.Contains(m.Column) && !table.IsNumeric(m.Column))
                .OrderBy(m => m.Position).ToList();
            if (textMention.Count > 0)
            {
                groupBy = textMention[0].Column;
            }
        }
        var measures = mentions.Select(m => m.Column)
            .Where(c => c != groupBy && !filterColumns.Contains(c))
            .Where(c => aggregate == Aggregate.Count || table.IsNumeric(c))
            .Distinct()
            .ToList();

        // No calculation word ("show Msasa sales", "breakdown for Msasa"): a sum is what people mean.
        if (aggregate == null)
        {
            var namesSomething = filters.Count > 0 || measures.Count > 0 || groupBy != null;
            if (top != null || (breakdown && namesSomething) || (filters.Count > 0 && measures.Count > 0))
            {
                aggregate = Aggregate.Sum;
            }
            else
            {
                return null;
            }
        }

        return new QueryPlan(aggregate.Value, measures, groupBy, filters, top, ascending, breakdown || top != null);
    }

    private static (int? Top, bool Ascending) DetectTop(string text)
    {
        var match = Regex.Match(text, @" (top|best|bottom|worst) (\d{1,3}) ");
        if (!match.Success)
        {
            return (null, false);
        }

        var n = int.Parse(match.Groups[2].Value, CultureInfo.InvariantCulture);
        var ascending = match.Groups[1].Value is "bottom" or "worst";
        return (n, ascending);
    }

    /// <summary>Lower-case, punctuation to spaces, padded: " give me breakdown for msasa sales ".</summary>
    private static string Normalize(string text) =>
        " " + Regex.Replace(text.ToLowerInvariant(), @"[^\p{L}\p{N} ]", " ").Replace("  ", " ") + " ";

    /// <summary>Finds "sales" for header "Sales", also plurals and "column c".</summary>
    private static int FindColumn(string text, string name, int absoluteColumn)
    {
        var letters = CellText.ColumnLetters(absoluteColumn).ToLowerInvariant();
        var byLetter = text.IndexOf(" column " + letters + " ", StringComparison.Ordinal);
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

        foreach (var variant in new[] { key, key + "s", key.TrimEnd('s') })
        {
            var at = text.IndexOf(" " + variant + " ", StringComparison.Ordinal);
            if (at >= 0)
            {
                return at;
            }
        }

        return -1;
    }

    // ───────────────────────────── calculating ─────────────────────────────

    public static string Answer(QueryPlan plan, Table table)
    {
        var rows = table.DataRows.Where(r => plan.Filters.All(f => table.Keeps(r, f))).ToList();
        var filterText = FilterText(plan, table);

        if (rows.Count == 0)
        {
            return $"I found no rows{filterText}.";
        }

        var used = new HashSet<int>(plan.Filters.Select(f => f.Column));
        if (plan.GroupBy is int g)
        {
            used.Add(g);
        }

        var measures = plan.Measures.Count > 0
            ? plan.Measures.ToList()
            : plan.Aggregate == Aggregate.Count
                ? new List<int>()
                : Enumerable.Range(0, table.Grid.Columns).Where(c => !used.Contains(c) && table.IsDefaultMeasure(c))
                    .OrderByDescending(table.IsMoney).ToList();   // rank by Sales before Qty

        if (plan.Aggregate != Aggregate.Count && measures.Count == 0)
        {
            return "I couldn't find a column of numbers to calculate on. Which one do you mean? (e.g. \"total of Sales\")";
        }

        var group = plan.GroupBy ?? (plan.Breakdown ? PickGroup(table, rows, used) : null);
        var skipped = 0;
        var text = new StringBuilder();
        var what = Label(plan.Aggregate) + " " + (measures.Count == 0 ? "rows" : JoinNames(table, measures));

        if (group is int split)
        {
            var groups = rows
                .Where(r => table.Text(r, split).Length > 0)
                .GroupBy(r => table.Text(r, split), StringComparer.OrdinalIgnoreCase)
                .Select(x => (Key: x.Key, Values: Values(plan.Aggregate, table, x.ToList(), measures, ref skipped)))
                .Where(x => x.Values[0].HasValue)
                .ToList();

            groups = plan.Ascending
                ? groups.OrderBy(x => x.Values[0]!.Value).ToList()
                : groups.OrderByDescending(x => x.Values[0]!.Value).ToList();

            var shown = groups.Take(plan.Top ?? MaxGroupsShown).ToList();
            var grandTotal = plan.Aggregate == Aggregate.Sum || plan.Aggregate == Aggregate.Count
                ? Values(plan.Aggregate, table, rows, measures, ref skipped)
                : null;

            var topText = plan.Top is int n ? (plan.Ascending ? $"bottom {n} " : $"top {n} ") : string.Empty;
            text.AppendLine($"{what}{filterText}, {topText}by {table.Names[split]}:");
            foreach (var x in shown)
            {
                var share = grandTotal?[0] is double all && all != 0 ? $"  ({x.Values[0]!.Value / all:P0})" : string.Empty;
                text.AppendLine($"  {x.Key}: {ValuesText(table, measures, x.Values)}{share}");
            }

            if (groups.Count > shown.Count)
            {
                text.AppendLine($"  … and {groups.Count - shown.Count} more");
            }

            if (grandTotal != null)
            {
                text.AppendLine($"  All: {ValuesText(table, measures, grandTotal)}");
            }

            if (shown.Count > 0)
            {
                var example = Formula(plan, table, measures.Count > 0 ? measures[0] : -1, (split, shown[0].Key));
                if (example != null)
                {
                    text.AppendLine().Append($"Same in Excel ({shown[0].Key}): ").AppendLine(example);
                }
            }
        }
        else
        {
            var values = Values(plan.Aggregate, table, rows, measures, ref skipped);
            text.AppendLine($"{what}{filterText}: {ValuesText(table, measures, values)}");
            var example = Formula(plan, table, measures.Count > 0 ? measures[0] : -1, null);
            if (example != null)
            {
                text.Append("Same in Excel: ").AppendLine(example);
            }
        }

        if (plan.Filters.Count > 0)
        {
            text.AppendLine($"({rows.Count} matching rows)");
        }

        if (skipped > 0)
        {
            text.AppendLine().Append($"Note: {skipped} value(s) stored as text were left out, as Excel would. Say \"check my sheet\" to find them.");
        }

        return text.ToString().TrimEnd();
    }

    /// <summary>
    /// "Breakdown" without "by what": split by the first text column that isn't already fixed by
    /// a filter and has a sensible number of different values (2–30). For "breakdown for Msasa
    /// sales" that's Product, because Branch is already fixed to Msasa.
    /// </summary>
    private static int? PickGroup(Table table, List<int> rows, HashSet<int> used)
    {
        for (var c = 0; c < table.Grid.Columns; c++)
        {
            if (used.Contains(c) || table.IsNumeric(c))
            {
                continue;
            }

            var distinct = rows.Select(r => table.Text(r, c)).Where(t => t.Length > 0)
                .Distinct(StringComparer.OrdinalIgnoreCase).Count();
            if (distinct >= 2 && distinct <= MaxAutoGroups)
            {
                return c;
            }
        }

        return null;
    }

    /// <summary>One result per measure (or a row count when there are no measures).</summary>
    private static double?[] Values(Aggregate aggregate, Table table, List<int> rows, List<int> measures, ref int skipped)
    {
        if (measures.Count == 0)
        {
            return new double?[] { rows.Count };
        }

        var results = new double?[measures.Count];
        for (var i = 0; i < measures.Count; i++)
        {
            results[i] = Compute(aggregate, table, rows, measures[i], ref skipped);
        }

        return results;
    }

    private static double? Compute(Aggregate aggregate, Table table, List<int> rows, int measure, ref int skipped)
    {
        if (aggregate == Aggregate.Count)
        {
            return rows.Count(r => !table.Grid.IsEmpty(r, measure));
        }

        var numbers = new List<double>();
        foreach (var r in rows)
        {
            if (table.Number(r, measure) is double d)
            {
                numbers.Add(d);
            }
            else if (table.Grid.Values[r, measure] is string s && s.Trim().Length > 0)
            {
                skipped++;
            }
        }

        if (numbers.Count == 0)
        {
            return null;
        }

        return aggregate switch
        {
            Aggregate.Sum => numbers.Sum(),
            Aggregate.Average => numbers.Average(),
            Aggregate.Max => numbers.Max(),
            Aggregate.Min => numbers.Min(),
            _ => null,
        };
    }

    // ───────────────────────────── explaining ─────────────────────────────

    private static string FilterText(QueryPlan plan, Table table) =>
        plan.Filters.Count == 0
            ? string.Empty
            : " for " + string.Join(" and ", plan.Filters.Select(f =>
                string.Join(" or ", f.Values) + (plan.Filters.Count > 1 ? $" ({table.Names[f.Column]})" : string.Empty)));

    private static string JoinNames(Table table, List<int> columns)
    {
        var names = columns.Select(c => table.Names[c]).ToList();
        return names.Count == 1 ? names[0] : string.Join(", ", names.Take(names.Count - 1)) + " and " + names[names.Count - 1];
    }

    private static string ValuesText(Table table, List<int> measures, double?[] values)
    {
        if (measures.Count <= 1)
        {
            return values[0].HasValue ? Format(values[0]!.Value) : "–";
        }

        return string.Join(" · ", measures.Select((c, i) => $"{table.Names[c]} {(values[i].HasValue ? Format(values[i]!.Value) : "–")}"));
    }

    private static string Label(Aggregate aggregate) => aggregate switch
    {
        Aggregate.Sum => "Total",
        Aggregate.Average => "Average",
        Aggregate.Count => "Count of",
        Aggregate.Max => "Highest",
        _ => "Lowest",
    };

    /// <summary>
    /// The Excel formula a user could type to get the same number, so answers can be checked
    /// and people learn Excel as they go. Uses the *IFS family when there are conditions.
    /// </summary>
    private static string? Formula(QueryPlan plan, Table table, int measure, (int Column, string Value)? group)
    {
        var conditions = new List<(int Column, string Value)>();
        foreach (var filter in plan.Filters)
        {
            if (filter.Values.Count != 1)
            {
                return null;   // "Msasa or CBD" needs two formulas added together; skip
            }

            conditions.Add((filter.Column, filter.Values[0]));
        }

        if (group is { } g)
        {
            conditions.Add(g);
        }

        var criteria = string.Join(",", conditions.Select(x => $"{table.RangeOf(x.Column)},\"{x.Value.Replace("\"", "\"\"")}\""));

        if (conditions.Count == 0)
        {
            if (measure < 0)
            {
                return null;
            }

            var range = table.RangeOf(measure);
            return plan.Aggregate switch
            {
                Aggregate.Sum => $"=SUM({range})",
                Aggregate.Average => $"=AVERAGE({range})",
                Aggregate.Count => $"=COUNTA({range})",
                Aggregate.Max => $"=MAX({range})",
                _ => $"=MIN({range})",
            };
        }

        if (plan.Aggregate == Aggregate.Count)
        {
            return $"=COUNTIFS({criteria})";
        }

        if (measure < 0)
        {
            return null;
        }

        var measureRange = table.RangeOf(measure);
        return plan.Aggregate switch
        {
            Aggregate.Sum => $"=SUMIFS({measureRange},{criteria})",
            Aggregate.Average => $"=AVERAGEIFS({measureRange},{criteria})",
            Aggregate.Max => $"=MAXIFS({measureRange},{criteria})  (Excel 2019 or newer)",
            _ => $"=MINIFS({measureRange},{criteria})  (Excel 2019 or newer)",
        };
    }

    private static string Format(double value) =>
        Math.Abs(value % 1) < 1e-9 ? value.ToString("N0", CultureInfo.CurrentCulture) : value.ToString("N2", CultureInfo.CurrentCulture);
}
