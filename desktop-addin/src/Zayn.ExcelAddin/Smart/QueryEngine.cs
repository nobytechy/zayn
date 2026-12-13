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

/// <summary>
/// WHAT to calculate, never the answer itself. Today our simple reader produces plans;
/// next, the AI will produce the same plans for harder questions. Either way, Zayn's own
/// code does the arithmetic, so results are exact.
/// </summary>
/// <param name="Measure">Column index to calculate on; null = every number column (or rows, for Count).</param>
/// <param name="GroupBy">Column index to group by ("per branch"); null = one overall answer.</param>
internal sealed record QueryPlan(Aggregate Aggregate, int? Measure, int? GroupBy);

/// <summary>A sheet seen as a table: optional header row, named columns, typed values.</summary>
internal sealed class Table
{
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

    /// <summary>A column is numeric when most of its filled cells hold real numbers.</summary>
    public bool IsNumeric(int c)
    {
        var filled = DataRows.Where(r => !Grid.IsEmpty(r, c)).ToList();
        return filled.Count > 0 && filled.Count(r => Number(r, c).HasValue) >= 0.6 * filled.Count;
    }

    // Headers containing these words hold numbers that make no sense to add up:
    // dates are numbers to Excel, and a "total price" or "total phone number" is meaningless.
    private static readonly string[] NotSummableWords =
    {
        "date", "day", "month", "year", "time", "id", "code", "phone", "price", "rate", "percent", "%", "no", "number", "ref",
    };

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
    private const int MaxGroupsShown = 12;

    private static readonly (Aggregate Aggregate, string[] Words)[] AggregateWords =
    {
        (Aggregate.Average, new[] { "average", "avg", "mean" }),
        (Aggregate.Count, new[] { "count", "how many", "number of" }),
        (Aggregate.Max, new[] { "highest", "maximum", "max", "biggest", "largest", "most" }),
        (Aggregate.Min, new[] { "lowest", "minimum", "min", "smallest", "least" }),
        (Aggregate.Sum, new[] { "total", "sum", "add up", "altogether" }),
    };

    private static readonly string[] GroupWords = { " per ", " by ", " for each ", " for every ", " each " };

    // ───────────────────────────── understanding ─────────────────────────────

    /// <summary>Simple, predictable reader for common phrasings. Returns null when unsure.</summary>
    public static QueryPlan? Parse(string message, Table table)
    {
        var text = " " + Regex.Replace(message.ToLowerInvariant(), @"[^\p{L}\p{N} ]", " ") + " ";

        Aggregate? aggregate = null;
        foreach (var (agg, words) in AggregateWords)
        {
            if (words.Any(w => text.Contains(" " + w + " ")))
            {
                aggregate = agg;
                break;
            }
        }

        if (aggregate == null)
        {
            return null;
        }

        // Which columns does the message mention, and where?
        var mentions = new List<(int Column, int Position)>();
        for (var c = 0; c < table.Names.Count; c++)
        {
            var position = FindColumn(text, table.Names[c], table.Grid.FirstColumn + c);
            if (position >= 0)
            {
                mentions.Add((c, position));
            }
        }

        // "per branch", "by day": the column mentioned after a grouping word is the group.
        int? groupBy = null;
        var groupWordAt = GroupWords.Select(w => text.IndexOf(w, StringComparison.Ordinal)).Where(i => i >= 0).DefaultIfEmpty(-1).Min();
        if (groupWordAt >= 0)
        {
            var candidate = mentions.Where(m => m.Position > groupWordAt).OrderBy(m => m.Position).FirstOrDefault();
            if (mentions.Any(m => m.Position > groupWordAt))
            {
                groupBy = candidate.Column;
            }
        }

        var measures = mentions.Where(m => m.Column != groupBy).Select(m => m.Column).ToList();
        int? measure = aggregate == Aggregate.Count
            ? measures.Cast<int?>().FirstOrDefault()
            : measures.Where(table.IsNumeric).Cast<int?>().FirstOrDefault();

        return new QueryPlan(aggregate.Value, measure, groupBy);
    }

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

        var key = Regex.Replace(name.ToLowerInvariant(), @"[^\p{L}\p{N} ]", " ").Trim();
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
        var text = new StringBuilder();
        var skippedText = 0;

        var measures = plan.Measure is int m
            ? new List<int> { m }
            : plan.Aggregate == Aggregate.Count ? new List<int>() : Enumerable.Range(0, table.Grid.Columns).Where(c => c != plan.GroupBy && table.IsDefaultMeasure(c)).ToList();

        if (plan.Aggregate != Aggregate.Count && measures.Count == 0)
        {
            return "I couldn't find a column of numbers to calculate on. Which column do you mean? (e.g. \"total of Sales\")";
        }

        if (plan.GroupBy is int group)
        {
            var measure = measures.Count > 0 ? measures[0] : -1;   // FirstOrDefault(-1) needs .NET 6+
            var groups = table.DataRows
                .Where(r => !table.Grid.IsEmpty(r, group))
                .GroupBy(r => table.Grid.Text(r, group).Trim(), StringComparer.OrdinalIgnoreCase)
                .Select(g => (Key: g.Key, Value: Compute(plan.Aggregate, table, g, measure, ref skippedText)))
                .Where(x => x.Value.HasValue)
                .OrderByDescending(x => x.Value!.Value)
                .ToList();

            var what = measure >= 0 ? $"{Label(plan.Aggregate)} {table.Names[measure]}" : "Number of rows";
            text.AppendLine($"{what} per {table.Names[group]}:");
            foreach (var g in groups.Take(MaxGroupsShown))
            {
                text.AppendLine($"  {g.Key}: {Format(g.Value!.Value)}");
            }

            if (groups.Count > MaxGroupsShown)
            {
                text.AppendLine($"  … and {groups.Count - MaxGroupsShown} more");
            }

            if (groups.Count > 0)
            {
                text.AppendLine().Append("Same in Excel (first one): ").AppendLine(GroupFormula(plan.Aggregate, table, group, measure, groups[0].Key));
            }
        }
        else if (measures.Count == 0)
        {
            var rows = table.DataRows.Count(r => Enumerable.Range(0, table.Grid.Columns).Any(c => !table.Grid.IsEmpty(r, c)));
            text.AppendLine($"Number of rows with data: {Format(rows)}");
        }
        else
        {
            foreach (var measure in measures)
            {
                var value = Compute(plan.Aggregate, table, table.DataRows, measure, ref skippedText);
                if (value.HasValue)
                {
                    text.AppendLine($"{Label(plan.Aggregate)} {table.Names[measure]}: {Format(value.Value)}")
                        .AppendLine($"   Same in Excel: ={Function(plan.Aggregate)}({table.RangeOf(measure)})");
                }
            }
        }

        if (skippedText > 0)
        {
            text.AppendLine().Append($"Note: {skippedText} value(s) stored as text were left out, as Excel would. Say \"check my sheet\" to find them.");
        }

        return text.ToString().TrimEnd();
    }

    private static double? Compute(Aggregate aggregate, Table table, IEnumerable<int> rows, int measure, ref int skippedText)
    {
        var rowList = rows.ToList();
        if (aggregate == Aggregate.Count && measure < 0)
        {
            return rowList.Count;
        }

        var numbers = new List<double>();
        foreach (var r in rowList)
        {
            if (table.Number(r, measure) is double d)
            {
                numbers.Add(d);
            }
            else if (table.Grid.Values[r, measure] is string s && s.Trim().Length > 0 && aggregate != Aggregate.Count)
            {
                skippedText++;
            }
        }

        if (aggregate == Aggregate.Count)
        {
            return rowList.Count(r => !table.Grid.IsEmpty(r, measure));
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

    private static string Label(Aggregate aggregate) => aggregate switch
    {
        Aggregate.Sum => "Total",
        Aggregate.Average => "Average",
        Aggregate.Count => "Count of",
        Aggregate.Max => "Highest",
        _ => "Lowest",
    };

    private static string Function(Aggregate aggregate) => aggregate switch
    {
        Aggregate.Sum => "SUM",
        Aggregate.Average => "AVERAGE",
        Aggregate.Count => "COUNTA",
        Aggregate.Max => "MAX",
        _ => "MIN",
    };

    /// <summary>The Excel formula a user could type to get the same number for one group.</summary>
    private static string GroupFormula(Aggregate aggregate, Table table, int group, int measure, string key)
    {
        var criteria = "\"" + key.Replace("\"", "\"\"") + "\"";
        var groupRange = table.RangeOf(group);
        var measureRange = measure >= 0 ? table.RangeOf(measure) : groupRange;
        return aggregate switch
        {
            Aggregate.Sum => $"=SUMIF({groupRange},{criteria},{measureRange})",
            Aggregate.Average => $"=AVERAGEIF({groupRange},{criteria},{measureRange})",
            Aggregate.Count => $"=COUNTIF({groupRange},{criteria})",
            Aggregate.Max => $"=MAXIFS({measureRange},{groupRange},{criteria})  (Excel 2019 or newer)",
            _ => $"=MINIFS({measureRange},{groupRange},{criteria})  (Excel 2019 or newer)",
        };
    }

    private static string Format(double value) =>
        Math.Abs(value % 1) < 1e-9 ? value.ToString("N0", CultureInfo.CurrentCulture) : value.ToString("N2", CultureInfo.CurrentCulture);
}
