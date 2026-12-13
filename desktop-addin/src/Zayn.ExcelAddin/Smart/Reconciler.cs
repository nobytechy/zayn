using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace Zayn.ExcelAddin.Smart;

/// <summary>
/// "Compare Cash with Sales": matches two sheets row by row (by date, and branch when both have
/// one) and lists every day where they don't agree. The bar owner's daily question: was every
/// dollar sold also banked?
/// </summary>
/// <remarks>
/// - Only the dates BOTH sheets cover are compared: a cash sheet for one week isn't "missing"
///   the rest of the month's sales.
/// - Total rows are ignored on both sides (they're summaries, not days).
/// - The difference is shown from the money side's point of view: "short 45" when less was
///   banked than sold. The money side is the sheet whose column says cash / banked / deposit.
/// - It ends by teaching the SUMIFS formula that does this check in Excel every day.
/// </remarks>
internal static class Reconciler
{
    private const int MaxLines = 20;
    private static readonly string[] MoneyIn = { "cash", "banked", "bank", "deposit", "deposited", "received", "collected", "paid" };

    public static string Reconcile(string nameA, Table a, string nameB, Table b)
    {
        if (a.MainMeasure is not int xa || b.MainMeasure is not int xb)
        {
            return $"I need a column of amounts on both sheets to compare \"{nameA}\" and \"{nameB}\".";
        }

        // Which side is the money that came in? That side's shortfall is what matters.
        if (IsMoneyIn(a.Names[xa]) && !IsMoneyIn(b.Names[xb]))
        {
            (nameA, a, xa, nameB, b, xb) = (nameB, b, xb, nameA, a, xa);
        }

        var key = Key(a, b);
        if (key == null)
        {
            return $"I couldn't find something to match \"{nameA}\" and \"{nameB}\" on: a Date column, or a column both have (like Branch).";
        }

        var (dateA, dateB, catA, catB) = key.Value;
        var rowsA = a.DataRows.ToList();
        var rowsB = b.DataRows.ToList();
        var scope = string.Empty;

        if (dateA is int da && dateB is int db)
        {
            var datesA = rowsA.Select(r => a.Date(r, da)).Where(d => d != null).Select(d => d!.Value).ToList();
            var datesB = rowsB.Select(r => b.Date(r, db)).Where(d => d != null).Select(d => d!.Value).ToList();
            if (datesA.Count == 0 || datesB.Count == 0)
            {
                return "One of the sheets has no dates I can read.";
            }

            var from = new[] { datesA.Min(), datesB.Min() }.Max();
            var to = new[] { datesA.Max(), datesB.Max() }.Min();
            if (from > to)
            {
                return $"\"{nameA}\" and \"{nameB}\" cover different dates, so there's nothing to compare.";
            }

            var both = DateWords.Make(from, to.AddDays(1));
            scope = $"> Compared {both.Label}: the dates both sheets cover.";
            rowsA = rowsA.Where(r => a.Date(r, da) is DateTime d && both.Contains(d)).ToList();
            rowsB = rowsB.Where(r => b.Date(r, db) is DateTime d && both.Contains(d)).ToList();
        }

        string KeyA(int r) => KeyOf(a, r, dateA, catA);
        string KeyB(int r) => KeyOf(b, r, dateB, catB);
        var sumsA = rowsA.GroupBy(KeyA).Where(x => x.Key.Length > 0).ToDictionary(x => x.Key, x => a.Sum(x, xa));
        var sumsB = rowsB.GroupBy(KeyB).Where(x => x.Key.Length > 0).ToDictionary(x => x.Key, x => b.Sum(x, xb));
        var keys = sumsA.Keys.Union(sumsB.Keys).OrderBy(k => k, StringComparer.Ordinal).ToList();

        var nameXA = a.Names[xa];
        var nameXB = b.Names[xb];
        var by = dateA != null ? (catA != null ? $"day and {a.Names[catA.Value]}" : "day") : a.Names[catA!.Value];
        var text = new StringBuilder();
        text.AppendLine($"# {nameXB} (\"{nameB}\") vs {nameXA} (\"{nameA}\"), by {by}");
        if (scope.Length > 0)
        {
            text.AppendLine(scope);
        }

        var matched = 0;
        var lines = new List<string>();
        foreach (var k in keys)
        {
            var hasA = sumsA.TryGetValue(k, out var va);
            var hasB = sumsB.TryGetValue(k, out var vb);
            var label = Label(k);
            if ((!hasA && Math.Abs(vb) < 0.005) || (!hasB && Math.Abs(va) < 0.005))
            {
                matched++;   // nothing on one side, 0 on the other: that's a match (a quiet day)
            }
            else if (!hasB)
            {
                lines.Add($"⚠ {label}: {nameXA} {NumberChecks.Show(va)}, but nothing in \"{nameB}\"");
            }
            else if (!hasA)
            {
                lines.Add($"• {label}: {nameXB} {NumberChecks.Show(vb)}, but nothing in \"{nameA}\"");
            }
            else if (Math.Abs(vb - va) > 0.005)
            {
                var diff = vb - va;
                lines.Add($"{(diff < 0 ? "⚠" : "•")} {label}: {nameXA} {NumberChecks.Show(va)} · {nameXB} {NumberChecks.Show(vb)} · " +
                          $"{(diff < 0 ? "short" : "over")} {NumberChecks.Show(Math.Abs(diff))}");
            }
            else
            {
                matched++;
            }
        }

        foreach (var line in lines.Take(MaxLines))
        {
            text.AppendLine("  " + line);
        }

        if (lines.Count > MaxLines)
        {
            text.AppendLine($"> … and {lines.Count - MaxLines} more");
        }

        if (matched > 0)
        {
            text.AppendLine($"✅ {matched} {(dateA != null ? "day(s)" : "item(s)")} match exactly.");
        }

        var totalA = sumsA.Values.Sum();
        var totalB = sumsB.Values.Sum();
        var net = totalB - totalA;
        text.AppendLine($"  Total: {nameXA} {NumberChecks.Show(totalA)} · {nameXB} {NumberChecks.Show(totalB)} · " +
                        (Math.Abs(net) < 0.005 ? "balanced" : $"{(net < 0 ? "short" : "over")} {NumberChecks.Show(Math.Abs(net))}"));

        text.AppendLine(Answers.More).Append(Teach(nameA, a, xa, dateA, nameB, b, dateB));
        return text.ToString().TrimEnd();
    }

    private static bool IsMoneyIn(string header) => MoneyIn.Any(w => header.ToLowerInvariant().Contains(w));

    /// <summary>Match on date (plus a shared category when both have it), else on a shared category alone.</summary>
    private static (int? DateA, int? DateB, int? CatA, int? CatB)? Key(Table a, Table b)
    {
        var shared = SharedCategory(a, b);
        if (a.DateColumn is int da && b.DateColumn is int db)
        {
            return (da, db, shared?.A, shared?.B);
        }

        return shared == null ? null : (null, null, shared.Value.A, shared.Value.B);
    }

    /// <summary>A text column on both sheets with the same header (Branch, Item) and overlapping values.</summary>
    internal static (int A, int B)? SharedCategory(Table a, Table b)
    {
        for (var ca = 0; ca < a.Grid.Columns; ca++)
        {
            if (a.IsNumeric(ca) || ca == a.DateColumn)
            {
                continue;
            }

            for (var cb = 0; cb < b.Grid.Columns; cb++)
            {
                if (b.IsNumeric(cb) || cb == b.DateColumn || !string.Equals(a.Names[ca], b.Names[cb], StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                var va = a.Vocabulary(ca);
                var vb = b.Vocabulary(cb);
                var overlap = va.Count(v => vb.Contains(v, StringComparer.OrdinalIgnoreCase));
                if (va.Count > 0 && overlap >= 0.5 * Math.Min(va.Count, vb.Count))
                {
                    return (ca, cb);
                }
            }
        }

        return null;
    }

    /// <summary>"2026-12-08|Msasa": sortable by date first. Categories are case-insensitive.</summary>
    private static string KeyOf(Table t, int r, int? date, int? category)
    {
        var parts = new List<string>();
        if (date is int dc)
        {
            if (t.Date(r, dc) is not DateTime d)
            {
                return string.Empty;
            }

            parts.Add(d.ToString("yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture));
        }

        if (category is int cc)
        {
            var text = t.Text(r, cc);
            if (text.Length == 0)
            {
                return string.Empty;
            }

            parts.Add(text.ToUpperInvariant());
        }

        return string.Join("|", parts);
    }

    private static string Label(string key)
    {
        var parts = key.Split('|');
        var labels = parts.Select(p => DateTime.TryParseExact(p, "yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture,
            System.Globalization.DateTimeStyles.None, out var d)
            ? d.ToString("ddd d MMM", System.Globalization.CultureInfo.InvariantCulture)
            : System.Globalization.CultureInfo.InvariantCulture.TextInfo.ToTitleCase(p.ToLowerInvariant()));
        return string.Join(", ", labels);
    }

    /// <summary>How to do this check in Excel itself, every day, without Zayn.</summary>
    private static string Teach(string nameA, Table a, int xa, int? dateA, string nameB, Table b, int? dateB)
    {
        if (dateA is int da && dateB is int db && a.HasRealDates(da) && b.HasRealDates(db))
        {
            var sheetA = nameA.Contains(" ") ? $"'{nameA}'" : nameA;
            var amount = Excel.CellText.ColumnLetters(a.Grid.FirstColumn + xa);
            var dateLetters = Excel.CellText.ColumnLetters(a.Grid.FirstColumn + da);
            var myDate = Excel.CellText.ColumnLetters(b.Grid.FirstColumn + db) + (b.Grid.FirstRow + b.DataStart);
            var myAmount = Excel.CellText.ColumnLetters(b.Grid.FirstColumn + b.MainMeasure!.Value) + (b.Grid.FirstRow + b.DataStart);
            return $"> Do this check in Excel every day: next to the first row of \"{nameB}\", type\n" +
                   $"={myAmount}-SUMIFS({sheetA}!${amount}:${amount},{sheetA}!${dateLetters}:${dateLetters},{myDate})\n" +
                   "> and fill it down. 0 means it balances; a minus number is money short. SUMIFS adds up every row that matches.";
        }

        return dateA != null
            ? "> Tip: type real dates (13/12/2026), not text, on both sheets. Then one SUMIFS formula can do this check in Excel every day."
            : "> Tip: SUMIFS can do this check in Excel: add up the other sheet's amounts for each item, then subtract.";
    }
}
