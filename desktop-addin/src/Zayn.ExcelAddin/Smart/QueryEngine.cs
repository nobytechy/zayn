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
/// <param name="Difference">A per-row computed measure, e.g. Profit = Sales − Cost (comes from the AI).</param>
/// <param name="Guesses">Typos Zayn corrected to understand the question ("“masasa” as Msasa"), shown with the answer.</param>
/// <param name="Dates">Only rows in this date range ("this week", "November").</param>
/// <param name="Period">Split over time: per day, week or month.</param>
internal sealed record QueryPlan(
    Aggregate Aggregate,
    IReadOnlyList<int> Measures,
    int? GroupBy,
    IReadOnlyList<Filter> Filters,
    int? Top,
    bool Ascending,
    bool Breakdown,
    Difference? Difference = null,
    IReadOnlyList<string>? Guesses = null,
    DateRange? Dates = null,
    Period? Period = null);

/// <summary>A measure computed per row as Plus − Minus, e.g. Profit = Sales − Cost.</summary>
internal sealed record Difference(string Name, int Plus, int Minus);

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

    private List<int>? _dataRows;

    /// <summary>
    /// The rows that hold data: after the header, WITHOUT total rows ("Total", "Grand total", or a
    /// row of SUM formulas). A total row is a summary of the data, not data: counting it would
    /// double every total, and its label "Total" would be mistaken for a name.
    /// </summary>
    public IReadOnlyList<int> DataRows => _dataRows ??=
        Enumerable.Range(DataStart, Math.Max(0, Grid.Rows - DataStart)).Where(r => !IsTotalRow(r) && !IsBlankRow(r)).ToList();

    /// <summary>A completely empty row inside the data (a separator), not a row of missing values.</summary>
    public bool IsBlankRow(int r) => Enumerable.Range(0, Grid.Columns).All(c => Grid.IsEmpty(r, c));

    public bool IsTotalRow(int r)
    {
        for (var c = 0; c < Grid.Columns; c++)
        {
            // Cheap first looks before any pattern matching: this runs for every row of big sheets.
            if (c < 4 && Grid.Values[r, c] is string s && MayBeTotalLabel(s) && TotalLabel.IsMatch(s))
            {
                return true;
            }

            var f = Grid.Formulas[r, c];
            if (f.Length > 6 && f[0] == '=' && f.IndexOf("SU", StringComparison.OrdinalIgnoreCase) > 0 && SumFormula.IsMatch(f))
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>Labels that can be "Total…", "Grand total", "Sub-total", "Week/Month/Day total".</summary>
    internal static bool MayBeTotalLabel(string s)
    {
        var t = s.TrimStart();
        return t.Length >= 5 && "tTgGsSwWmMdD".IndexOf(t[0]) >= 0;
    }

    private static readonly Regex TotalLabel = new(@"^\s*(grand\s+|sub\s*-?\s*|week\s+|month\s+|day\s+)?totals?\b", RegexOptions.IgnoreCase);
    private static readonly Regex SumFormula = new(@"^=\s*(SUM|SUBTOTAL)\s*\([^)]*:[^)]*\)\s*$", RegexOptions.IgnoreCase);

    public double? Number(int r, int c) => Grid.Values[r, c] is double d ? d : null;

    public string Text(int r, int c) => Grid.Text(r, c).Trim();

    private readonly Dictionary<int, bool> _numeric = new();

    /// <summary>A column is numeric when most of its filled cells hold real numbers. (Worked out once per column.)</summary>
    public bool IsNumeric(int c)
    {
        if (!_numeric.TryGetValue(c, out var numeric))
        {
            var filled = DataRows.Where(r => !Grid.IsEmpty(r, c)).ToList();
            numeric = filled.Count > 0 && filled.Count(r => Number(r, c).HasValue) >= 0.6 * filled.Count;
            _numeric[c] = numeric;
        }

        return numeric;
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

    /// <summary>The number column people mean when they don't say: Sales, Amount, Net Pay (money first).</summary>
    public int? MainMeasure =>
        Enumerable.Range(0, Grid.Columns).Where(IsDefaultMeasure).OrderByDescending(IsMoney).Select(c => (int?)c).FirstOrDefault();

    public double Sum(IEnumerable<int> rows, int c) => rows.Sum(r => Number(r, c) ?? 0);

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

    private bool _dateSearched;
    private int? _dateColumn;

    /// <summary>
    /// The column the dates are in: one whose header says so ("Date", "Day", "When") and whose
    /// cells mostly are dates, or else a text column that is almost all dates ("13/12/2026").
    /// </summary>
    public int? DateColumn
    {
        get
        {
            if (!_dateSearched)
            {
                _dateColumn = FindDateColumn();
                _dateSearched = true;
            }

            return _dateColumn;
        }
    }

    public DateTime? Date(int r, int c) => DateWords.FromCell(Grid.Values[r, c]);

    /// <summary>True when the dates are real Excel dates (so SUMIFS can compare them), not text.</summary>
    public bool HasRealDates(int c) =>
        DataRows.Where(r => !Grid.IsEmpty(r, c)).All(r => Grid.Values[r, c] is double);

    private int? FindDateColumn()
    {
        string[] hints = { "date", "day", "dated", "when", "dates" };
        double Share(int c)
        {
            var filled = DataRows.Where(r => !Grid.IsEmpty(r, c)).ToList();
            return filled.Count < 2 ? 0 : (double)filled.Count(r => Date(r, c) != null) / filled.Count;
        }

        for (var c = 0; c < Grid.Columns; c++)
        {
            var words = Regex.Split(Names[c].ToLowerInvariant(), @"[^\p{L}]+");
            if (words.Any(w => hints.Contains(w)) && Share(c) >= 0.6)
            {
                return c;
            }
        }

        // No header hint: only TEXT dates count. Plain numbers could be anything (quantities, IDs).
        for (var c = 0; c < Grid.Columns; c++)
        {
            if (!IsNumeric(c) && Share(c) >= 0.8)
            {
                return c;
            }
        }

        return null;
    }

    /// <summary>Does row r pass every filter of the plan (values and dates)?</summary>
    public bool Matches(int r, QueryPlan plan) =>
        plan.Filters.All(f => Keeps(r, f)) &&
        (plan.Dates == null || (DateColumn is int dc && Date(r, dc) is DateTime d && plan.Dates.Contains(d)));

    public bool Keeps(int r, Filter filter) =>
        filter.Values.Contains(Text(r, filter.Column), StringComparer.OrdinalIgnoreCase);

    /// <summary>Data cells of a column as an A1 range, e.g. "C2:C40", for formula suggestions.</summary>
    public string RangeOf(int c)
    {
        var letters = CellText.ColumnLetters(Grid.FirstColumn + c);
        var top = Grid.FirstRow + (DataRows.Count > 0 ? DataRows[0] : DataStart);
        var bottom = Grid.FirstRow + (DataRows.Count > 0 ? DataRows[DataRows.Count - 1] : Grid.Rows - 1);   // stops above a Total row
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
        var text = SheetLanguage.Normalize(message);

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
        var guesses = new List<string>();
        var mentions = SheetLanguage.Columns(text, table, guesses);
        var filters = SheetLanguage.Values(text, table, guesses);
        var hasDates = table.DateColumn != null;
        var dates = hasDates ? DateWords.Find(message, guesses) : null;
        var period = hasDates ? DateWords.FindPeriod(message) : null;

        // "per branch", "by day": the column named after a grouping word is the split.
        int? groupBy = null;
        var groupWordAt = GroupWords.Select(w => text.IndexOf(w, StringComparison.Ordinal)).Where(i => i >= 0).DefaultIfEmpty(-1).Min();
        if (groupWordAt >= 0)
        {
            // Only a text (or date) column can be split by. "top branch by sales" ranks BY the
            // Sales numbers; it doesn't split by them.
            var after = mentions
                .Where(m => m.Position > groupWordAt && (!table.IsNumeric(m.Column) || m.Column == table.DateColumn))
                .OrderBy(m => m.Position).ToList();
            if (after.Count > 0)
            {
                groupBy = after[0].Column;
            }
        }

        var filterColumns = new HashSet<int>(filters.Select(f => f.Column));

        // "Which branch is best?", "weakest product": the top (or bottom) one, no number needed.
        if (top == null && mentions.Any(m => !table.IsNumeric(m.Column) && !filterColumns.Contains(m.Column)))
        {
            var best = Regex.IsMatch(text, @" (best|top|leading|strongest|highest|biggest|most|performing well|doing well) ");
            var worst = !best && Regex.IsMatch(text, @" (worst|weakest|bottom|lowest|poorest|struggling|least|doing badly) ");
            if (best || worst)
            {
                (top, ascending) = (1, worst);

                // "Best" means the main money column (Sales), not every number column at once.
                if (!mentions.Any(m => table.IsNumeric(m.Column)) && table.MainMeasure is int main)
                {
                    mentions = mentions.Append((main, int.MaxValue)).ToList();
                }
            }
        }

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

        // "sales by date": splitting by the date column means per day, not per raw date number.
        if (groupBy != null && groupBy == table.DateColumn)
        {
            period ??= Period.Day;
            groupBy = null;
        }

        // No calculation word ("show Msasa sales", "breakdown for Msasa"): a sum is what people mean.
        if (aggregate == null)
        {
            var namesSomething = filters.Count > 0 || measures.Count > 0 || groupBy != null || dates != null || period != null;
            var narrowed = filters.Count > 0 || dates != null || period != null;
            if (top != null || (breakdown && namesSomething) || (narrowed && measures.Count > 0) ||
                (dates != null && filters.Count > 0) || (groupBy != null && measures.Count > 0))   // "sales per branch"
            {
                aggregate = Aggregate.Sum;
            }
            else
            {
                return null;
            }
        }

        return new QueryPlan(aggregate.Value, measures, groupBy, filters, top, ascending, breakdown || top != null,
            Guesses: guesses.Count > 0 ? guesses : null, Dates: dates, Period: period);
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

    /// <summary>
    /// Follow-ups: "what about Avondale?", "and for beer?", "now by product". The new message
    /// names only what changes; everything else is kept from the last plan.
    /// </summary>
    /// <returns>The adjusted plan, or null if the message doesn't look like a follow-up.</returns>
    public static QueryPlan? ParseFollowUp(string message, Table table, QueryPlan last)
    {
        var text = SheetLanguage.Normalize(message);
        var words = text.Trim().Split(' ');
        var guesses = new List<string>();
        var filters = SheetLanguage.Values(text, table, guesses);
        var mentions = SheetLanguage.Columns(text, table, guesses);
        var (top, ascending) = DetectTop(text);
        var hasDates = table.DateColumn != null;
        var dates = hasDates ? DateWords.Find(message, guesses) : null;
        var period = hasDates ? DateWords.FindPeriod(message) : null;
        var clearDates = hasDates && DateWords.ClearsDates(message);

        // A follow-up must LOOK like one: "what about…", "and…", "now by…", or a very short
        // message naming a value ("Avondale?"). Otherwise a new question like "which branch is
        // performing well?" would be wrongly glued onto the previous one.
        var starters = new[] { " what about ", " how about ", " and ", " same for ", " now ", " also ", " instead ", " only " };
        var startsLikeFollowUp = starters.Any(w => text.StartsWith(w, StringComparison.Ordinal));
        var shortWithValue = words.Length <= 4 && (filters.Count > 0 || dates != null || period != null);
        if (!startsLikeFollowUp && !shortWithValue)
        {
            return null;
        }

        if (filters.Count == 0 && mentions.Count == 0 && top == null && dates == null && period == null && !clearDates)
        {
            return null;
        }

        // New values replace the old filter on the same column; other filters stay.
        var merged = last.Filters.Where(f => filters.All(n => n.Column != f.Column)).Concat(filters).ToList();

        // "now by product": a newly named text column becomes the split.
        var groupBy = last.GroupBy;
        var textColumn = mentions.Where(m => !table.IsNumeric(m.Column) && filters.All(f => f.Column != m.Column))
            .OrderBy(m => m.Position).Select(m => (int?)m.Column).FirstOrDefault();
        if (textColumn != null)
        {
            groupBy = textColumn;
        }

        // "and Qty?": a newly named number column becomes the measure.
        var numbers = mentions.Where(m => table.IsNumeric(m.Column)).Select(m => m.Column).ToList();
        var measures = numbers.Count > 0 ? numbers : last.Measures;

        return last with
        {
            Filters = merged,
            GroupBy = groupBy == null || merged.Any(f => f.Column == groupBy) ? (last.Breakdown ? null : groupBy) : groupBy,
            Measures = measures,
            Top = top ?? last.Top,
            Ascending = top != null ? ascending : last.Ascending,
            Guesses = guesses.Count > 0 ? guesses : null,
            Dates = clearDates ? null : dates ?? last.Dates,
            Period = period ?? last.Period,
        };
    }

    // ───────────────────────────── calculating ─────────────────────────────

    /// <summary>
    /// Something to calculate on: a real column, or a computed one like Profit = Sales − Cost.
    /// Column is set only for real columns (used to suggest an Excel formula).
    /// </summary>
    private sealed record Measure(string Name, Func<int, double?> Value, Func<int, bool> IsTextNumber, int? Column);

    public static string Answer(QueryPlan plan, Table table, string intro = "")
    {
        if ((plan.Dates != null || plan.Period != null) && table.DateColumn == null)
        {
            return "I couldn't find a column of dates on this sheet. Is there one? (Its header should say \"Date\".)";
        }

        var rows = table.DataRows.Where(r => table.Matches(r, plan)).ToList();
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

        var measures = BuildMeasures(plan, table, used);
        if (plan.Aggregate != Aggregate.Count && measures.Count == 0)
        {
            return "I couldn't find a column of numbers to calculate on. Which one do you mean? (e.g. \"total of Sales\")";
        }

        var group = plan.Period != null ? table.DateColumn
            : plan.GroupBy ?? (plan.Breakdown ? PickGroup(table, rows, used) : null);
        var skipped = 0;
        var text = new StringBuilder();
        if (intro.Length > 0)
        {
            text.AppendLine(intro).AppendLine();
        }

        if (plan.Guesses is { Count: > 0 } guessed)
        {
            // Always say when Zayn corrected a typo, so a wrong guess is noticed at once.
            text.AppendLine($"> I read {string.Join(", ", guessed)}.").AppendLine();
        }

        // Short by default: the formula, row counts and tips go after Answers.More ("how?" shows them).
        // A note that changes what the number MEANS (values left out) stays visible.
        var detailsStarted = false;
        void Details()
        {
            if (detailsStarted)
            {
                return;
            }

            detailsStarted = true;
            if (skipped > 0)
            {
                text.AppendLine().AppendLine($"> {skipped} value(s) stored as text were left out, as Excel would. Say \"check my sheet\" to find them.");
            }

            text.AppendLine(Answers.More);
        }

        var what = Label(plan.Aggregate) + " " + (measures.Count == 0 ? "rows" : JoinNames(measures));
        var firstColumn = measures.Count > 0 ? measures[0].Column : null;

        if (group is int split)
        {
            // Over time ("per day"), groups are periods, shown in date order unless ranking.
            var period = plan.Period;
            var starts = new Dictionary<string, DateTime>(StringComparer.OrdinalIgnoreCase);
            var showYear = period != null && rows.Select(r => table.Date(r, split)?.Year).Where(y => y != null).Distinct().Count() > 1;
            string KeyOf(int r)
            {
                if (period is not Period p)
                {
                    return table.Text(r, split);
                }

                if (table.Date(r, split) is not DateTime day)
                {
                    return string.Empty;
                }

                var (key, start) = DateWords.Bucket(day, p, showYear);
                starts[key] = start;
                return key;
            }

            var groups = rows
                .Select(r => (Row: r, Key: KeyOf(r)))
                .Where(x => x.Key.Length > 0)
                .GroupBy(x => x.Key, StringComparer.OrdinalIgnoreCase)
                .Select(x => (Key: x.Key, Values: Values(plan.Aggregate, x.Select(y => y.Row).ToList(), measures, table, ref skipped)))
                .Where(x => x.Values[0].HasValue)
                .ToList();

            groups = period != null && plan.Top == null
                ? groups.OrderBy(x => starts[x.Key]).ToList()
                : plan.Ascending
                    ? groups.OrderBy(x => x.Values[0]!.Value).ToList()
                    : groups.OrderByDescending(x => x.Values[0]!.Value).ToList();

            var grandTotal = plan.Aggregate == Aggregate.Sum || plan.Aggregate == Aggregate.Count
                ? Values(plan.Aggregate, rows, measures, table, ref skipped)
                : null;

            // One decimals decision per measure, across every number shown: never "8,872" next to "5,041.50".
            var decimals = Decimals(measures, groups.Select(x => x.Values).Append(grandTotal ?? Array.Empty<double?>()));

            // "Which is best/worst?" (a small top/bottom N): lead with the answer, then show the
            // whole ranking with the winners starred. Context matters more than "… and 3 more".
            var winners = plan.Top is int n && n <= 3 ? groups.Take(n).Select(x => x.Key).ToList() : new List<string>();
            var shown = winners.Count > 0 ? groups.Take(MaxGroupsShown).ToList() : groups.Take(plan.Top ?? MaxGroupsShown).ToList();

            if (winners.Count > 0)
            {
                var label = plan.Ascending ? "Lowest" : "Top";
                text.AppendLine($"# {label}: {string.Join(", ", winners)}");
                var lead = groups[0];
                var leadShare = grandTotal?[0] is double total && total != 0 ? $" ({lead.Values[0]!.Value / total:P0} of all)" : string.Empty;
                text.AppendLine($"{lead.Key}: {ValuesText(measures, lead.Values, decimals)}{leadShare}");
                Details();   // the answer is the winner; the full ranking is one "how?" away
            }

            var by = plan.Period switch
            {
                Period.Day => "day",
                Period.Week => "week",
                Period.Month => "month",
                _ => table.Names[split],
            };
            text.AppendLine($"# {what}{filterText} by {by}");
            foreach (var x in shown)
            {
                var share = grandTotal?[0] is double all && all != 0 ? $"  ({x.Values[0]!.Value / all:P0})" : string.Empty;
                var star = winners.Contains(x.Key) ? "★ " : string.Empty;
                text.AppendLine($"  {star}{x.Key}: {ValuesText(measures, x.Values, decimals)}{share}");
            }

            if (groups.Count > shown.Count)
            {
                text.AppendLine($"> … and {groups.Count - shown.Count} more");
            }

            if (grandTotal != null)
            {
                text.AppendLine($"  All: {ValuesText(measures, grandTotal, decimals)}");
            }

            // The quick insight a manager wants: who leads, who trails, by how much.
            if (groups.Count >= 2 && winners.Count == 0 && plan.Top == null)
            {
                var best = groups.OrderByDescending(x => x.Values[0]!.Value).First();
                var worst = groups.OrderBy(x => x.Values[0]!.Value).First();
                var gap = best.Values[0]!.Value - worst.Values[0]!.Value;
                text.AppendLine().AppendLine($"Best: {best.Key} · Weakest: {worst.Key} · Gap: {Format(gap, decimals.Length > 0 && decimals[0])}");
            }

            if (shown.Count > 0 && firstColumn is int fc && plan.Period == null)
            {
                var example = Formula(plan, table, fc, (split, shown[0].Key));
                if (example != null)
                {
                    Details();
                    text.AppendLine($"> Same in Excel ({shown[0].Key}):").AppendLine(example).Append(LearnIt(example));
                }
            }
        }
        else
        {
            var values = Values(plan.Aggregate, rows, measures, table, ref skipped);
            var decimals = Decimals(measures, new[] { values });
            text.AppendLine($"# {what}{filterText}");
            if (measures.Count <= 1)
            {
                text.AppendLine($"  {(measures.Count == 1 ? measures[0].Name : "Rows")}: {ValuesText(measures, values, decimals)}");
            }
            else
            {
                for (var i = 0; i < measures.Count; i++)
                {
                    text.AppendLine($"  {measures[i].Name}: {(values[i].HasValue ? Format(values[i]!.Value, decimals[i]) : "–")}");
                }
            }

            var example = Formula(plan, table, firstColumn ?? -1, null);
            if (example != null && plan.Difference == null)
            {
                Details();
                text.AppendLine("> Same in Excel:").AppendLine(example).Append(LearnIt(example));
            }
        }

        if (plan.Filters.Count > 0 || plan.Dates != null)
        {
            Details();
            text.AppendLine($"> {rows.Count} matching rows");
        }

        if (skipped > 0 && !detailsStarted)
        {
            text.AppendLine().Append($"> {skipped} value(s) stored as text were left out, as Excel would. Say \"check my sheet\" to find them.");
        }

        return text.ToString().TrimEnd();
    }

    private static List<Measure> BuildMeasures(QueryPlan plan, Table table, HashSet<int> used)
    {
        Measure FromColumn(int c) => new(
            table.Names[c],
            r => table.Number(r, c),
            r => table.Grid.Values[r, c] is string s && s.Trim().Length > 0,
            c);

        if (plan.Difference is { } d)
        {
            return new List<Measure>
            {
                new(d.Name,
                    r => table.Number(r, d.Plus) is double p && table.Number(r, d.Minus) is double m ? p - m : null,
                    _ => false,
                    null),
            };
        }

        if (plan.Measures.Count > 0)
        {
            return plan.Measures.Select(FromColumn).ToList();
        }

        if (plan.Aggregate == Aggregate.Count)
        {
            return new List<Measure>();
        }

        return Enumerable.Range(0, table.Grid.Columns)
            .Where(c => !used.Contains(c) && table.IsDefaultMeasure(c))
            .OrderByDescending(table.IsMoney)                    // rank by Sales before Qty
            .Select(FromColumn)
            .ToList();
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
    private static double?[] Values(Aggregate aggregate, List<int> rows, List<Measure> measures, Table table, ref int skipped)
    {
        if (measures.Count == 0)
        {
            return new double?[] { rows.Count };
        }

        var results = new double?[measures.Count];
        for (var i = 0; i < measures.Count; i++)
        {
            results[i] = Compute(aggregate, rows, measures[i], ref skipped);
        }

        return results;
    }

    private static double? Compute(Aggregate aggregate, List<int> rows, Measure measure, ref int skipped)
    {
        var numbers = new List<double>();
        var filled = 0;
        foreach (var r in rows)
        {
            if (measure.Value(r) is double d)
            {
                numbers.Add(d);
                filled++;
            }
            else if (measure.IsTextNumber(r))
            {
                filled++;
                if (aggregate != Aggregate.Count)
                {
                    skipped++;
                }
            }
        }

        if (aggregate == Aggregate.Count)
        {
            return filled;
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

    private static string FilterText(QueryPlan plan, Table table)
    {
        var parts = plan.Filters.Select(f =>
            string.Join(" or ", f.Values) + (plan.Filters.Count > 1 ? $" ({table.Names[f.Column]})" : string.Empty)).ToList();
        var text = parts.Count == 0 ? string.Empty : " for " + string.Join(" and ", parts);
        if (plan.Dates != null)
        {
            text += (parts.Count == 0 ? " for " : ", ") + plan.Dates.Label;
        }

        return text;
    }

    private static string JoinNames(List<Measure> measures)
    {
        var names = measures.Select(m => m.Name).ToList();
        return names.Count == 1 ? names[0] : string.Join(", ", names.Take(names.Count - 1)) + " and " + names[names.Count - 1];
    }

    private static string ValuesText(List<Measure> measures, double?[] values, bool[] decimals)
    {
        string One(int i) => values[i].HasValue ? Format(values[i]!.Value, i < decimals.Length && decimals[i]) : "–";

        if (measures.Count <= 1)
        {
            return One(0);
        }

        return string.Join(" · ", measures.Select((m, i) => $"{m.Name} {One(i)}"));
    }

    /// <summary>Per measure: show 2 decimals if ANY shown value has cents, else none, for every row.</summary>
    private static bool[] Decimals(List<Measure> measures, IEnumerable<double?[]> rows)
    {
        var count = Math.Max(1, measures.Count);
        var result = new bool[count];
        foreach (var row in rows)
        {
            for (var i = 0; i < count && i < row.Length; i++)
            {
                if (row[i] is double v && Math.Abs(v % 1) > 1e-9)
                {
                    result[i] = true;
                }
            }
        }

        return result;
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
        // A column Zayn reads "filled down" (report style) is blank in Excel: SUMIFS would miss
        // those rows and give a different number. Don't teach a formula that disagrees.
        var filledColumns = new HashSet<int>(table.Grid.FilledDown.Select(f => f.Column - table.Grid.FirstColumn));
        if (plan.Filters.Any(f => filledColumns.Contains(f.Column)) || (group is { } gr && filledColumns.Contains(gr.Column)))
        {
            return $"(Excel can't do this one yet: {table.Names[filledColumns.First()]} is blank on some rows. Say \"fill down\" first, then SUMIFS works.)";
        }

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

        var criteriaParts = conditions.Select(x => $"{table.RangeOf(x.Column)},\"{x.Value.Replace("\"", "\"\"")}\"").ToList();
        if (plan.Dates != null)
        {
            if (table.DateColumn is not int dc || !table.HasRealDates(dc))
            {
                return null;   // dates typed as text: Excel can't compare them in SUMIFS
            }

            criteriaParts.Add(DateWords.Criteria(table.RangeOf(dc), plan.Dates));
        }

        var criteria = string.Join(",", criteriaParts);

        if (criteriaParts.Count == 0)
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

    /// <summary>"> Learn it: say "explain SUMIFS"", so every answer can teach the function behind it.</summary>
    private static string LearnIt(string formula)
    {
        var fn = Regex.Match(formula, @"^=([A-Z]+)\(").Groups[1].Value;
        return fn.Length > 0 && fn != "SUM" ? $"> Learn it: say \"explain {fn}\"\n" : string.Empty;
    }

    private static string Format(double value, bool decimals) =>
        value.ToString(decimals ? "N2" : "N0", CultureInfo.CurrentCulture);
}
