using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace Zayn.ExcelAddin.Smart;

/// <summary>
/// The checks a careful analyst makes before trusting any number: do the totals add up, does
/// each row's maths work, is any value out of line with the usual for that product or branch.
/// Most of these are also how money quietly goes missing, so they matter twice.
/// </summary>
/// <remarks>
/// Every issue explains WHY it matters with a short tip: owners learn good habits while Zayn
/// cleans up. Fixes are offered only where the right value is certain (a SUM range, a decimal
/// slip, a price every other row agrees on); anything that might be real is left to a person.
/// </remarks>
internal static class NumberChecks
{
    private const int MaxPerColumn = 8;
    private static readonly Regex SumOfRange = new(
        @"^=\s*(?<fn>SUM|SUBTOTAL\(\s*\d+\s*,)\s*\(?\s*\$?(?<c1>[A-Z]{1,3})\$?(?<r1>\d+)\s*:\s*\$?(?<c2>[A-Z]{1,3})\$?(?<r2>\d+)\s*\)\s*$",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    private static readonly string[] PriceWords = { "price", "rate", "cost", "tariff", "unit" };

    public static IEnumerable<SheetIssue> Analyze(Grid g)
    {
        if (g.Rows < 3 || g.Columns == 0)
        {
            return Array.Empty<SheetIssue>();
        }

        var table = new Table(g);
        var profiles = ColumnProfiler.Profile(table);
        var issues = new List<SheetIssue>();
        issues.AddRange(SumsThatMissRows(g, table));
        issues.AddRange(TypedTotals(g, table));
        var rules = new List<RowRule>();
        issues.AddRange(RowMaths(g, table, profiles, rules));
        issues.AddRange(UnusualValues(g, table, profiles, rules));
        issues.AddRange(ImpossibleValues(g, table, profiles));
        issues.AddRange(ExtraSpaces(g, table, profiles));
        if (StockVariance(table) is { } stock)
        {
            issues.Add(stock);
        }

        return issues;
    }

    // ───────────────────────────── totals ─────────────────────────────

    /// <summary>
    /// "=SUM(D2:D39)" while the numbers carry on to D42: rows added after the formula was made, or a
    /// range shortened on purpose. Either way the total is wrong.
    /// </summary>
    private static IEnumerable<SheetIssue> SumsThatMissRows(Grid g, Table table)
    {
        for (var r = 0; r < g.Rows; r++)
        {
            for (var c = 0; c < g.Columns; c++)
            {
                var formula = g.Formulas[r, c];
                if (formula.Length < 7 || formula[0] != '=' || formula.IndexOf(':') < 0)
                {
                    continue;   // cheap test first: most cells aren't SUM(range) formulas
                }

                var m = SumOfRange.Match(formula);
                if (!m.Success || !m.Groups["c1"].Value.Equals(m.Groups["c2"].Value, StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                var column = Excel.CellText.ColumnNumber(m.Groups["c1"].Value) - g.FirstColumn;
                var top = int.Parse(m.Groups["r1"].Value, CultureInfo.InvariantCulture) - g.FirstRow;
                var bottom = int.Parse(m.Groups["r2"].Value, CultureInfo.InvariantCulture) - g.FirstRow;
                if (column < 0 || column >= g.Columns || top > bottom || (r >= top && r <= bottom && column == c))
                {
                    continue;
                }

                // The numbers right next to the range, in the same block, that it leaves out.
                var missed = new List<int>();
                for (var x = top - 1; x >= 0 && IsDataNumber(g, x, column); x--)
                {
                    missed.Add(x);
                }

                for (var x = bottom + 1; x < g.Rows && x != r && IsDataNumber(g, x, column); x++)
                {
                    missed.Add(x);
                }

                if (missed.Count == 0)
                {
                    continue;
                }

                var left = missed.Sum(x => (double)g.Values[x, column]!);
                var newTop = Math.Min(top, missed.Min());
                var newBottom = Math.Max(bottom, missed.Max());
                var letters = m.Groups["c1"].Value.ToUpperInvariant();
                var oldRange = m.Value.Substring(m.Groups["c1"].Index, m.Groups["r2"].Index + m.Groups["r2"].Length - m.Groups["c1"].Index);
                var newRange = $"{letters}{newTop + g.FirstRow}:{letters}{newBottom + g.FirstRow}";
                var fixedFormula = g.Formulas[r, c].Replace(oldRange, newRange);
                var name = table.Names[c];
                var fix = new CellFix(g.Address(r, c), name, g.Formulas[r, c], fixedFormula,
                    new CellEdit(g.FirstRow + r, g.FirstColumn + c, fixedFormula, IsFormula: true));

                yield return new SheetIssue(4,
                    $"Total in {g.Address(r, c)} leaves out {missed.Count} row(s)",
                    $"{g.Formulas[r, c]} skips {string.Join(", ", missed.OrderBy(x => x).Take(5).Select(x => g.Address(x, column)))}: " +
                    $"{Show(left)} is missing from the total. Tip: turn the data into an Excel Table (Ctrl+T) and totals grow with every new row.",
                    new[] { g.Address(r, c) }, 1, new[] { fix });
            }
        }
    }

    /// <summary>A total row with a TYPED number: wrong if it doesn't match the rows, and never updates even when it does.</summary>
    private static IEnumerable<SheetIssue> TypedTotals(Grid g, Table table)
    {
        for (var r = table.DataStart; r < g.Rows; r++)
        {
            for (var c = 1; c < g.Columns; c++)
            {
                if (g.IsFormula(r, c) || g.Values[r, c] is not double typed || !SheetChecker.IsTotal(g, (r, c)))
                {
                    continue;
                }

                var rows = Enumerable.Range(table.DataStart, r - table.DataStart)
                    .Where(x => g.Values[x, c] is double && !SheetChecker.IsTotal(g, (x, c))).ToList();
                if (rows.Count < 2)
                {
                    continue;
                }

                var sum = rows.Sum(x => (double)g.Values[x, c]!);
                var range = $"{g.Address(rows.Min(), c)}:{g.Address(rows.Max(), c)}";
                var formula = $"=SUM({range})";
                var fix = new CellFix(g.Address(r, c), table.Names[c], "typed " + Show(typed), formula,
                    new CellEdit(g.FirstRow + r, g.FirstColumn + c, formula, IsFormula: true));
                var matches = Math.Abs(typed - sum) < 0.005;

                yield return new SheetIssue(matches ? 1 : 4,
                    matches ? $"Typed total in {g.Address(r, c)} (\"{table.Names[c]}\")" : $"Total in {g.Address(r, c)} doesn't add up",
                    matches
                        ? "It matches the rows today, but it won't change when they do. Tip: never type a total; a formula updates itself and can't be quietly edited."
                        : $"It says {Show(typed)}, but the rows above add up to {Show(sum)} (a difference of {Show(typed - sum)}). " +
                          "Tip: never type a total; a formula updates itself and can't be quietly edited.",
                    new[] { g.Address(r, c) }, 1, new[] { fix });
            }
        }
    }

    /// <summary>
    /// In typed (not formula) columns: most rows follow Sales = Qty × Price (or Net = Gross − Deductions),
    /// a few don't. Each odd row is either a typing slip or a quiet change to one number.
    /// </summary>
    /// <summary>A row rule the sheet follows: Target = A op B (e.g. Sales = Qty × Price).</summary>
    private sealed record RowRule(int Target, int A, int B, string ExcelOp, Func<double, double, double> Apply);

    private static IEnumerable<SheetIssue> RowMaths(Grid g, Table table, IReadOnlyList<ColumnProfile> profiles, List<RowRule> rules)
    {
        var numeric = profiles.Where(p => p.Kind is ColumnKind.Money or ColumnKind.Quantity or ColumnKind.Number)
            .Select(p => p.Column).Take(12).ToList();
        var rows = table.DataRows.Where(r => !TotalRow(g, r)).ToList();
        var ops = new (string Symbol, Func<double, double, double> Apply, bool Ordered)[]
        {
            ("×", (a, b) => a * b, false),
            ("−", (a, b) => a - b, true),
            ("+", (a, b) => a + b, false),
        };

        foreach (var t in numeric)
        {
            if (rows.Count(r => g.IsFormula(r, t)) > 0.5 * rows.Count)
            {
                continue;   // a formula column: "typed numbers in a column of formulas" covers it
            }

            (int A, int B, int Op, List<int> Bad, int Good)? best = null;
            foreach (var a in numeric.Where(x => x != t))
            {
                foreach (var b in numeric.Where(x => x != t && x != a))
                {
                    for (var o = 0; o < ops.Length; o++)
                    {
                        if (!ops[o].Ordered && b < a)
                        {
                            continue;   // A×B = B×A: test once
                        }

                        var usable = rows.Where(r => g.Values[r, a] is double && g.Values[r, b] is double && g.Values[r, t] is double).ToList();
                        if (usable.Count < 4)
                        {
                            continue;
                        }

                        var bad = usable.Where(r => !Close((double)g.Values[r, t]!, ops[o].Apply((double)g.Values[r, a]!, (double)g.Values[r, b]!))).ToList();
                        var good = usable.Count - bad.Count;
                        // Most rows follow the rule: at most 1 odd row, or 20% in bigger sheets.
                        if (good >= 3 && bad.Count <= Math.Max(1, (int)(0.2 * usable.Count)) && (best == null || good > best.Value.Good))
                        {
                            best = (a, b, o, bad, good);
                        }
                    }
                }
            }

            if (best is not { } rule)
            {
                continue;
            }

            var op = ops[rule.Op];
            rules.Add(new RowRule(t, rule.A, rule.B, op.Symbol switch { "×" => "*", "−" => "-", _ => "+" }, op.Apply));
            if (rule.Bad.Count == 0)
            {
                continue;
            }

            var relation = $"{table.Names[t]} = {table.Names[rule.A]} {op.Symbol} {table.Names[rule.B]}";
            var excelOp = op.Symbol switch { "×" => "*", "−" => "-", _ => "+" };
            var fixes = rule.Bad.Take(MaxPerColumn * 4).Select(r =>
            {
                var formula = $"={g.Address(r, rule.A)}{excelOp}{g.Address(r, rule.B)}";
                var should = op.Apply((double)g.Values[r, rule.A]!, (double)g.Values[r, rule.B]!);
                return new CellFix(g.Address(r, t), table.Names[t], Show((double)g.Values[r, t]!), $"{Show(should)} ({formula})",
                    new CellEdit(g.FirstRow + r, g.FirstColumn + t, formula, IsFormula: true));
            }).ToList();

            yield return new SheetIssue(4,
                $"{relation} is wrong in {rule.Bad.Count} row(s)",
                $"It holds in {rule.Good} other rows. Fixing puts a formula in, so it stays right. " +
                "Tip: calculate columns with formulas, never by typing the answer.",
                rule.Bad.Take(MaxPerColumn).Select(r => g.Address(r, t)).ToList(), rule.Bad.Count, fixes);
        }
    }

    // ───────────────────────────── values out of line ─────────────────────────────

    /// <summary>
    /// Compares each value with the usual for its product/branch/person:
    /// - exactly 10× or 100× (or a tenth) of the usual = a decimal slip or an extra zero: fixable;
    /// - a different price for the same product = a quiet discount or a pocketed difference: the
    ///   owner decides ("use the usual prices");
    /// - far above or below the usual = worth a look.
    /// </summary>
    private static IEnumerable<SheetIssue> UnusualValues(Grid g, Table table, IReadOnlyList<ColumnProfile> profiles, List<RowRule> rules)
    {
        // Two passes: slips first (all columns), then "unusual" values, so a row total that's only
        // odd BECAUSE of a slip being fixed isn't reported a second time.
        var results = new List<SheetIssue>();
        var outlierLists = new List<(int Column, List<(int R, string Note)> Items)>();
        var slipRows = new HashSet<int>();
        var categories = profiles.Where(p => p.Kind == ColumnKind.Category).Select(p => p.Column).ToList();
        var measures = profiles.Where(p => p.Kind is ColumnKind.Money or ColumnKind.Quantity or ColumnKind.Number).Select(p => p.Column);

        foreach (var x in measures)
        {
            var rows = table.DataRows.Where(r => g.Values[r, x] is double && !g.IsFormula(r, x) && !SheetChecker.IsTotal(g, (r, x))).ToList();
            if (rows.Count < 5)
            {
                continue;
            }

            // Group by the category that explains this column best (Price is set by Product, not Branch).
            var group = BestGroup(g, table, categories, rows, x);
            var groups = rows.GroupBy(r => group == null ? string.Empty : table.Text(r, group.Value), StringComparer.OrdinalIgnoreCase)
                .Where(grp => grp.Key.Length > 0 || group == null)
                .Select(grp => grp.ToList()).Where(grp => grp.Count >= 4).ToList();
            var isPrice = PriceWords.Any(w => table.Names[x].ToLowerInvariant().Contains(w));
            var name = table.Names[x];
            var slips = new List<CellFix>();
            var priceFixes = new List<CellFix>();
            var outliers = new List<(int R, string Note)>();
            outlierLists.Add((x, outliers));

            foreach (var members in groups)
            {
                var values = members.Select(r => (double)g.Values[r, x]!).ToList();
                var usual = Median(values);
                if (usual == 0)
                {
                    continue;
                }

                var who = group == null ? string.Empty : $" for {table.Text(members[0], group.Value)}";

                // "Far out" means beyond the normal spread (Tukey's fences, 3 × the middle half's
                // width) AND at least 5× the usual. Small values are normal (a small sale), so only high ones.
                var sorted = values.OrderBy(v => v).ToList();
                var q1 = Median(sorted.Take(sorted.Count / 2).ToList());
                var q3 = Median(sorted.Skip((sorted.Count + 1) / 2).ToList());
                var highFence = q3 + (3 * (q3 - q1));
                var mode = values.GroupBy(v => v).OrderByDescending(v => v.Count()).First();
                foreach (var r in members)
                {
                    var v = (double)g.Values[r, x]!;
                    if (v == usual || v == 0)
                    {
                        continue;
                    }

                    // A decimal slip is only meaningful against a value that's normally FIXED (a price):
                    // most rows of this item agree exactly. Quantities vary; 3 vs a middle of 30 is a small sale.
                    var ratio = v / usual;
                    var fixedValue = mode.Count() >= 0.6 * values.Count;
                    var slip = !fixedValue ? 0 : new[] { 10.0, 100.0, 0.1, 0.01 }.FirstOrDefault(k => Math.Abs(ratio / k - 1) < 0.02);
                    if (slip != 0)
                    {
                        var corrected = Math.Round(v / slip, 10);
                        slips.Add(new CellFix(g.Address(r, x), name, $"{Show(v)} (usual{who}: {Show(usual)})", Show(corrected),
                            new CellEdit(g.FirstRow + r, g.FirstColumn + x, corrected)));
                        slips.AddRange(Knock(g, table, rules, r, x, corrected));
                        slipRows.Add(r);
                    }
                    else if (isPrice && mode.Count() >= 0.6 * values.Count && v != mode.Key)
                    {
                        priceFixes.Add(new CellFix(g.Address(r, x), name, $"{Show(v)}{who}", Show(mode.Key),
                            new CellEdit(g.FirstRow + r, g.FirstColumn + x, mode.Key)));
                        priceFixes.AddRange(Knock(g, table, rules, r, x, mode.Key));
                    }
                    else if (!isPrice && members.Count >= 6 && ratio >= 5 && v > highFence)
                    {
                        outliers.Add((r, $"{Show(v)} vs usual {Show(usual)}{who}"));
                    }
                }
            }

            if (slips.Count > 0)
            {
                results.Add(new SheetIssue(4, $"Decimal slips in \"{name}\" ({slips.Count(f => f.Column == name)})",
                    "Exactly 10 or 100 times the usual value (or a tenth): a misplaced decimal point or an extra zero. " +
                    "Tip: Data → Data Validation can stop values outside a sensible range being typed at all.",
                    slips.Take(MaxPerColumn).Select(f => f.Address).ToList(), slips.Count, slips));
            }

            if (priceFixes.Count > 0)
            {
                results.Add(new SheetIssue(3, $"Different prices for the same item in \"{name}\" ({priceFixes.Count(f => f.Column == name)})",
                    "Most rows agree on the price; these don't. A discount someone allowed, a wrong price, or money kept back. " +
                    "Tip: keep prices on one Price List sheet and look them up (XLOOKUP/VLOOKUP) instead of typing them.",
                    priceFixes.Take(MaxPerColumn).Select(f => f.Address).ToList(), priceFixes.Count, priceFixes,
                    NeedsDecision: true, Action: "use the usual prices"));
            }

            // Missing price where every other row of the same item agrees: fill it in (fixable).
            if (isPrice && group is int gc)
            {
                var missing = new List<CellFix>();
                foreach (var r in table.DataRows.Where(r => g.IsEmpty(r, x) && !SheetChecker.IsTotal(g, (r, x))))
                {
                    var key = table.Text(r, gc);
                    // The price most rows of this item agree on (at least 2 rows and 60%).
                    var same = rows.Where(o => string.Equals(table.Text(o, gc), key, StringComparison.OrdinalIgnoreCase))
                        .Select(o => (double)g.Values[o, x]!).ToList();
                    var top = same.GroupBy(v => v).OrderByDescending(v => v.Count()).FirstOrDefault();
                    if (key.Length > 0 && top != null && top.Count() >= 2 && top.Count() >= 0.6 * same.Count)
                    {
                        missing.Add(new CellFix(g.Address(r, x), name, $"empty ({key})", Show(top.Key),
                            new CellEdit(g.FirstRow + r, g.FirstColumn + x, top.Key)));
                        missing.AddRange(Knock(g, table, rules, r, x, top.Key));
                    }
                }

                if (missing.Count > 0)
                {
                    results.Add(new SheetIssue(2, $"Missing price I can fill in \"{name}\" ({missing.Count})",
                        "Every other row for the same item has this price.", missing.Take(MaxPerColumn).Select(f => f.Address).ToList(),
                        missing.Count, missing));
                }
            }
        }

        foreach (var (x, outliers) in outlierLists)
        {
            var real = outliers.Where(o => !slipRows.Contains(o.R)).ToList();
            if (real.Count > 0)
            {
                results.Add(new SheetIssue(2, $"Unusual values in \"{table.Names[x]}\" ({real.Count})",
                    "Far above the usual: " + string.Join("; ", real.Take(3).Select(o => $"{g.Address(o.R, x)} {o.Note}")) +
                    ". Real, or a slip? Worth checking against the paperwork.",
                    real.Take(MaxPerColumn).Select(o => g.Address(o.R, x)).ToList(), real.Count));
            }
        }

        return results;
    }

    /// <summary>
    /// The knock-on fix: when a Price or Qty is corrected and this row's typed Sales was worked out
    /// from it (Sales = Qty × Price held), Sales gets the formula too, so it's right afterwards.
    /// </summary>
    private static IEnumerable<CellFix> Knock(Grid g, Table table, List<RowRule> rules, int r, int changed, double newValue)
    {
        foreach (var rule in rules.Where(x => x.A == changed || x.B == changed))
        {
            if (g.IsFormula(r, rule.Target) || g.Values[r, rule.Target] is not double target ||
                g.Values[r, rule.A] is not double a || g.Values[r, rule.B] is not double b || !Close(target, rule.Apply(a, b)))
            {
                continue;   // a formula updates itself; a row that didn't follow the rule is RowMaths' business
            }

            var newA = rule.A == changed ? newValue : a;
            var newB = rule.B == changed ? newValue : b;
            var formula = $"={g.Address(r, rule.A)}{rule.ExcelOp}{g.Address(r, rule.B)}";
            yield return new CellFix(g.Address(r, rule.Target), table.Names[rule.Target], Show(target),
                $"{Show(rule.Apply(newA, newB))} ({formula})", new CellEdit(g.FirstRow + r, g.FirstColumn + rule.Target, formula, IsFormula: true));
        }
    }

    /// <summary>Negative amounts where everything else is positive; dates in the future or years away from the rest.</summary>
    private static IEnumerable<SheetIssue> ImpossibleValues(Grid g, Table table, IReadOnlyList<ColumnProfile> profiles)
    {
        foreach (var p in profiles.Where(p => p.Kind is ColumnKind.Money or ColumnKind.Quantity))
        {
            var values = table.DataRows.Where(r => g.Values[r, p.Column] is double && !SheetChecker.IsTotal(g, (r, p.Column))).ToList();
            var negative = values.Where(r => (double)g.Values[r, p.Column]! < 0).ToList();
            if (values.Count >= 5 && negative.Count > 0 && negative.Count <= 0.05 * values.Count)
            {
                yield return SheetChecker.Issue(2, $"Negative values in \"{p.Name}\"",
                    "Everything else here is positive. A return or refund should say so in a note; otherwise it's a slip, or a way to shrink a total.",
                    g, negative.Select(r => (r, p.Column)).ToList());
            }
        }

        if (table.DateColumn is int dc)
        {
            var today = DateWords.Today().Date;
            var dated = table.DataRows.Select(r => (R: r, D: table.Date(r, dc))).Where(x => x.D != null).ToList();
            if (dated.Count >= 3)
            {
                var future = dated.Where(x => x.D > today).ToList();
                if (future.Count > 0)
                {
                    yield return SheetChecker.Issue(3, $"Dates in the future in \"{table.Names[dc]}\"",
                        $"Today is {today:d MMM yyyy}. A typing slip, or a sale recorded before it happened.", g,
                        future.Select(x => (x.R, dc)).ToList());
                }

                var middle = new DateTime((long)Median(dated.Select(x => (double)x.D!.Value.Ticks).ToList()));
                var far = dated.Where(x => x.D <= today && Math.Abs((x.D!.Value - middle).TotalDays) > 366).ToList();
                if (far.Count > 0 && far.Count <= 0.1 * dated.Count)
                {
                    yield return SheetChecker.Issue(2, $"Dates far from the rest in \"{table.Names[dc]}\"",
                        $"Most dates are around {middle:MMM yyyy}; these are more than a year away. Often a wrong year (2016 for 2026).", g,
                        far.Select(x => (x.R, dc)).ToList());
                }
            }
        }
    }

    /// <summary>"Msasa " with a trailing space is a different branch to Excel: filters and totals split it.</summary>
    private static IEnumerable<SheetIssue> ExtraSpaces(Grid g, Table table, IReadOnlyList<ColumnProfile> profiles)
    {
        foreach (var p in profiles.Where(p => p.Kind is ColumnKind.Category or ColumnKind.Name))
        {
            var fixes = table.DataRows
                .Where(r => !g.IsFormula(r, p.Column) && g.Values[r, p.Column] is string s && s.Length > 0 && Tidy(s) != s)
                .Select(r =>
                {
                    var s = (string)g.Values[r, p.Column]!;
                    return new CellFix(g.Address(r, p.Column), p.Name, $"\"{s}\"", $"\"{Tidy(s)}\"",
                        new CellEdit(g.FirstRow + r, g.FirstColumn + p.Column, Tidy(s)));
                }).ToList();
            if (fixes.Count > 0)
            {
                yield return new SheetIssue(2, $"Extra spaces in \"{p.Name}\" ({fixes.Count})",
                    "\"Msasa \" with a space counts as a different value from \"Msasa\", so filters and totals split it. " +
                    "Tip: =TRIM(A2) removes them in a formula.",
                    fixes.Take(MaxPerColumn).Select(f => f.Address).ToList(), fixes.Count, fixes);
            }
        }
    }

    // ───────────────────────────── stock ─────────────────────────────

    private static readonly (string Role, string[] Words)[] StockRoles =
    {
        ("opening", new[] { "opening", "open", "start", "starting", "b/f", "bf", "brought" }),
        ("received", new[] { "received", "receipts", "purchases", "purchased", "delivered", "deliveries", "in", "added", "restock", "restocked" }),
        ("sold", new[] { "sold", "sales", "issued", "out", "used", "consumed", "dispensed" }),
        ("closing", new[] { "closing", "close", "count", "counted", "physical", "actual", "end", "c/f", "cf", "remaining" }),
    };

    /// <summary>
    /// A stock sheet: Opening + Received − Sold should equal the Closing count. Every unit short is
    /// money; the classic bar loss. Valued at the Cost/Price column when there is one.
    /// </summary>
    internal static SheetIssue? StockVariance(Table table)
    {
        var g = table.Grid;
        int? Find(string role)
        {
            var words = StockRoles.First(x => x.Role == role).Words;
            for (var c = 0; c < g.Columns; c++)
            {
                var header = Regex.Split(table.Names[c].ToLowerInvariant(), @"[^\p{L}/]+");
                if (table.IsNumeric(c) && header.Any(w => words.Contains(w)))
                {
                    return c;
                }
            }

            return null;
        }

        if (Find("opening") is not int open || Find("sold") is not int sold || Find("closing") is not int close)
        {
            return null;
        }

        var received = Find("received");
        var cost = Enumerable.Range(0, g.Columns).Where(c => table.IsNumeric(c) && PriceWords.Any(w => table.Names[c].ToLowerInvariant().Contains(w)))
            .Select(c => (int?)c).FirstOrDefault();
        var label = Enumerable.Range(0, g.Columns).Where(c => !table.IsNumeric(c)).Select(c => (int?)c).FirstOrDefault();

        var lines = new List<(int R, double Expected, double Counted, double Diff, double? Value)>();
        foreach (var r in table.DataRows)
        {
            if (table.Number(r, open) is not double o || table.Number(r, sold) is not double s || table.Number(r, close) is not double counted)
            {
                continue;
            }

            var expected = o + (received is int rc ? table.Number(r, rc) ?? 0 : 0) - s;
            var diff = counted - expected;
            if (Math.Abs(diff) > 0.0001)
            {
                lines.Add((r, expected, counted, diff, cost is int cc && table.Number(r, cc) is double unit ? diff * unit : null));
            }
        }

        if (lines.Count == 0)
        {
            return null;
        }

        var missing = lines.Where(l => l.Diff < 0).ToList();
        var lost = missing.Sum(l => l.Value ?? 0);
        var detail = string.Join("; ", lines.Take(5).Select(l =>
            $"{(label is int lc ? table.Text(l.R, lc) : g.Address(l.R, close))}: expected {Show(l.Expected)}, counted {Show(l.Counted)} " +
            $"({(l.Diff < 0 ? "−" : "+")}{Show(Math.Abs(l.Diff))}{(l.Value is double v ? $", {Show(Math.Abs(v))}" : string.Empty)})"));
        var title = missing.Count > 0
            ? $"Stock missing: {missing.Count} item(s), {Show(-missing.Sum(l => l.Diff))} units{(lost != 0 ? $" worth {Show(-lost)}" : string.Empty)}"
            : $"Stock count differs from the records: {lines.Count} item(s)";
        return new SheetIssue(missing.Count > 0 ? 5 : 3, title,
            $"Opening + Received − Sold should equal the count. {detail}. " +
            "Tip: count at the same time every day, and record breakages and free drinks; then any gap left is a real loss.",
            lines.Take(MaxPerColumn).Select(l => g.Address(l.R, close)).ToList(), lines.Count);
    }

    // ───────────────────────────── helpers ─────────────────────────────

    private static int? BestGroup(Grid g, Table table, List<int> categories, List<int> rows, int x)
    {
        int? best = null;
        var bestScore = -1.0;
        foreach (var c in categories)
        {
            // Share of rows equal to their group's most common value: Price within Product ≈ 1.
            var score = rows.GroupBy(r => table.Text(r, c), StringComparer.OrdinalIgnoreCase)
                .Sum(grp => grp.GroupBy(r => (double)g.Values[r, x]!).Max(v => v.Count())) / (double)rows.Count;
            if (score > bestScore)
            {
                bestScore = score;
                best = c;
            }
        }

        return best;
    }

    /// <summary>A row labelled "Total…" in one of its first columns.</summary>
    private static bool TotalRow(Grid g, int r) => SheetChecker.IsTotal(g, (r, Math.Min(g.Columns - 1, 3)));

    private static bool IsDataNumber(Grid g, int r, int c) =>
        g.Values[r, c] is double && !SheetChecker.IsTotal(g, (r, c)) && !(g.Formulas[r, c].IndexOf(':') > 0 && SumOfRange.IsMatch(g.Formulas[r, c]));

    private static bool Close(double a, double b) => Math.Abs(a - b) <= 0.005 * Math.Max(1, Math.Abs(b));

    private static string Tidy(string s) => Regex.Replace(s.Trim(), @"\s{2,}", " ");

    internal static double Median(List<double> values)
    {
        var sorted = values.OrderBy(v => v).ToList();
        var n = sorted.Count;
        return n == 0 ? 0 : n % 2 == 1 ? sorted[n / 2] : (sorted[(n / 2) - 1] + sorted[n / 2]) / 2;
    }

    internal static string Show(double value) =>
        value.ToString(Math.Abs(value % 1) > 1e-9 ? "#,##0.00" : "#,##0", CultureInfo.CurrentCulture);   // cents shown as cents: 5,348.50
}
