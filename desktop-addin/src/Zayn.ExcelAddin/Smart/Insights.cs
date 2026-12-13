using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace Zayn.ExcelAddin.Smart;

/// <summary>
/// "Summarise this sheet": the handful of things an analyst would tell the owner first, without
/// being asked: the total, who leads and who trails, how concentrated it is, the best and worst
/// day, which way it's trending, and whether the data can be trusted. Then what to ask next.
/// </summary>
internal static class Insights
{
    public static string Summarise(string sheet, Table table, IReadOnlyList<ColumnProfile> profiles, int issues)
    {
        var rows = table.DataRows;
        var text = new StringBuilder($"# Summary of \"{sheet}\"\n");
        var span = table.DateColumn is int dc0 ? DateSpan(table, dc0) : null;
        text.AppendLine($"> {rows.Count:N0} rows{(span == null ? string.Empty : " · " + span.Label)}");

        var phone = profiles.FirstOrDefault(p => p.Kind == ColumnKind.Phone);
        if (phone != null && table.MainMeasure == null)
        {
            text.AppendLine($"  A contact list: {phone.Filled:N0} numbers in \"{phone.Name}\".")
                .AppendLine("> Say \"check phone numbers\" to find wrong or repeated ones, or \"format numbers to 263\".");
            return text.ToString().TrimEnd();
        }

        if (table.MainMeasure is not int x)
        {
            foreach (var c in Comparer.Dimensions(table, new List<Filter>(), rows.ToList()).Take(2))
            {
                var top = rows.GroupBy(r => table.Text(r, c), StringComparer.OrdinalIgnoreCase).Where(g => g.Key.Length > 0)
                    .OrderByDescending(g => g.Count()).First();
                text.AppendLine($"  Most common {table.Names[c]}: {top.Key} ({top.Count()} rows)");
            }

            return Close(text, issues, Array.Empty<string>());
        }

        var name = table.Names[x];
        var total = table.Sum(rows, x);
        var filled = rows.Where(r => table.Number(r, x) != null).ToList();
        var per = profiles.Any(p => p.Kind == ColumnKind.Name) && table.DateColumn == null ? "person" : "row";
        text.AppendLine($"  Total {name}: {NumberChecks.Show(total)} · average per {per} {NumberChecks.Show(filled.Count == 0 ? 0 : total / filled.Count)}");

        // Best and slowest day, and the trend (second half of the period vs the first).
        var next = new List<string>();
        if (table.DateColumn is int dc)
        {
            var days = filled.Where(r => table.Date(r, dc) != null).GroupBy(r => table.Date(r, dc)!.Value)
                .Select(g => (Day: g.Key, Total: table.Sum(g, x))).OrderBy(d => d.Day).ToList();
            if (days.Count >= 2)
            {
                var best = days.OrderByDescending(d => d.Total).First();
                var worst = days.OrderBy(d => d.Total).First();
                text.AppendLine($"  Best day: {Day(best.Day)} ({NumberChecks.Show(best.Total)}) · slowest: {Day(worst.Day)} ({NumberChecks.Show(worst.Total)})");

                var half = days.Count / 2;
                var first = days.Take(half).Sum(d => d.Total);
                var second = days.Skip(days.Count - half).Sum(d => d.Total);
                if (half >= 2 && first > 0)
                {
                    var change = second - first;
                    text.AppendLine($"  Trend: last {half} days {NumberChecks.Show(second)} vs first {half} days {NumberChecks.Show(first)}, " +
                                    $"{(change >= 0 ? "up" : "down")} {Math.Abs(change / first):P0}");
                }

                next.Add($"\"compare this week vs last week\"");
                next.Add($"\"{name.ToLowerInvariant()} per day\"");
            }
        }

        // Each category: leader, laggard, and how concentrated it is (the 80/20 check).
        foreach (var c in Comparer.Dimensions(table, new List<Filter>(), filled).Take(2))
        {
            var groups = filled.GroupBy(r => table.Text(r, c), StringComparer.OrdinalIgnoreCase).Where(g => g.Key.Length > 0)
                .Select(g => (Key: g.Key, Total: table.Sum(g, x))).OrderByDescending(g => g.Total).ToList();
            if (groups.Count < 2 || total == 0)
            {
                continue;
            }

            text.AppendLine().AppendLine($"# By {table.Names[c]}");
            text.AppendLine($"  Top: {groups[0].Key} {NumberChecks.Show(groups[0].Total)} ({groups[0].Total / total:P0}) · " +
                            $"weakest: {groups.Last().Key} {NumberChecks.Show(groups.Last().Total)} ({groups.Last().Total / total:P0})");
            var running = 0.0;
            var needed = groups.TakeWhile(g => (running += g.Total) - g.Total < 0.8 * total).Count();
            if (groups.Count >= 4 && needed <= groups.Count / 2)
            {
                text.AppendLine($"  {needed} of {groups.Count} make 80% of {name}: look after those first.");
            }

            next.Add($"\"top 3 {Plural(table.Names[c]).ToLowerInvariant()}\"");
        }

        // People sheets (payroll): highest and lowest by name.
        var names = profiles.FirstOrDefault(p => p.Kind == ColumnKind.Name);
        if (names != null && table.DateColumn == null)
        {
            var people = filled.Where(r => table.Text(r, names.Column).Length > 0).OrderByDescending(r => table.Number(r, x)).ToList();
            if (people.Count >= 2)
            {
                text.AppendLine($"  Highest {name}: {table.Text(people[0], names.Column)} {NumberChecks.Show(table.Number(people[0], x)!.Value)} · " +
                                $"lowest: {table.Text(people.Last(), names.Column)} {NumberChecks.Show(table.Number(people.Last(), x)!.Value)}");
            }
        }

        return Close(text, issues, next);
    }

    private static string Close(StringBuilder text, int issues, IReadOnlyList<string> next)
    {
        text.AppendLine();
        text.AppendLine(issues == 0
            ? "✅ No common mistakes found in the data, so these numbers can be trusted."
            : $"> {issues} thing(s) on this sheet need a look before trusting these numbers: say \"check my sheet\".");
        if (next.Count > 0)
        {
            text.Append("> Try next: " + string.Join(" · ", next.Distinct().Take(4)));
        }

        return text.ToString().TrimEnd();
    }

    private static DateRange? DateSpan(Table table, int dc)
    {
        var dates = table.DataRows.Select(r => table.Date(r, dc)).Where(d => d != null).Select(d => d!.Value).ToList();
        return dates.Count == 0 ? null : DateWords.Make(dates.Min(), dates.Max().AddDays(1));
    }

    private static string Day(DateTime d) => d.ToString("ddd d MMM", System.Globalization.CultureInfo.InvariantCulture);

    private static string Plural(string word) =>
        word.EndsWith("s", StringComparison.OrdinalIgnoreCase) ? word
        : word.EndsWith("y", StringComparison.OrdinalIgnoreCase) && word.Length > 2 ? word.Substring(0, word.Length - 1) + "ies"
        : word.EndsWith("ch", StringComparison.OrdinalIgnoreCase) ? word + "es" : word + "s";
}
