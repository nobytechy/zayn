using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using Zayn.ExcelAddin.Excel;

namespace Zayn.ExcelAddin.Smart;

/// <summary>One problem found on a sheet. Severity 1 (tidy-up) … 4 (likely wrong numbers).</summary>
/// <summary>How Zayn would fix one cell: shown to the user before → after, then written on "yes".</summary>
internal sealed record CellFix(string Address, string Column, string Before, string After, CellEdit Edit);

/// <param name="Fixes">What Zayn can change to fix this, or null when only a person can decide.</param>
/// <param name="NeedsDecision">Fixable, but only on the user's explicit say-so (e.g. clearing duplicates).</param>
/// <param name="Action">For NeedsDecision issues: what to say to apply the fix ("clear duplicate rows").</param>
internal sealed record SheetIssue(int Severity, string Title, string Detail, IReadOnlyList<string> Cells, int CellCount,
    IReadOnlyList<CellFix>? Fixes = null, bool NeedsDecision = false, string? Action = null);

internal sealed record CheckResult(string Sheet, int Rows, int Columns, IReadOnlyList<SheetIssue> Issues, string? Note);

/// <summary>
/// "Check my sheet": finds the everyday mistakes that silently cost businesses money.
/// No AI and no internet: deterministic rules, so the same sheet always gives the same answer.
/// </summary>
/// <remarks>
/// Two halves, on purpose:
/// 1. <see cref="SheetReader"/> reads the sheet from Excel (COM) in a few bulk calls.
/// 2. <see cref="Analyze"/> works on plain arrays only. No COM, so it's fast, can't leak Excel
///    objects, and could be unit-tested without Excel.
/// </remarks>
internal static class SheetChecker
{
    private const int MaxCellsListed = 8;

    /// <summary>Main thread only.</summary>
    public static CheckResult CheckActiveSheet()
    {
        var data = SheetReader.ReadActiveSheet();
        if (data.Grid == null)
        {
            return new CheckResult(data.Sheet, 0, 0, Array.Empty<SheetIssue>(), data.Note);
        }

        return new CheckResult(data.Sheet, data.Grid.Rows, data.Grid.Columns, Analyze(data.Grid), null);
    }

    // ───────────────────────────── the rules ─────────────────────────────

    internal static IReadOnlyList<SheetIssue> Analyze(Grid g)
    {
        var issues = new List<SheetIssue>();
        if (g.Rows == 0 || g.Columns == 0)
        {
            return issues;
        }

        var dataStart = g.LooksLikeHeaderRow(0) ? 1 : 0;

        // Rule 1: cells showing an error (#DIV/0!, #REF!, #N/A…). Totals that depend on them break.
        foreach (var group in g.AllCells(dataStart: 0).Where(p => g.Values[p.R, p.C] is int)
                     .GroupBy(p => ErrorName((int)g.Values[p.R, p.C]!)))
        {
            var cells = group.ToList();
            issues.Add(Issue(3, $"{cells.Count} cell(s) show {group.Key}",
                "Any total or formula that uses these cells is wrong or broken too.", g, cells));
        }

        for (var c = 0; c < g.Columns; c++)
        {
            var name = g.ColumnName(c, dataStart);
            var cells = Enumerable.Range(dataStart, Math.Max(0, g.Rows - dataStart)).Select(r => (R: r, C: c)).ToList();
            var filled = cells.Where(p => !g.IsEmpty(p.R, p.C)).ToList();
            if (filled.Count < 3)
            {
                continue;
            }

            var formulas = filled.Where(p => g.IsFormula(p.R, p.C)).ToList();
            var numbers = filled.Where(p => !g.IsFormula(p.R, p.C) && g.Values[p.R, p.C] is double).ToList();
            var textNumbers = filled.Where(p => !g.IsFormula(p.R, p.C) && g.Values[p.R, p.C] is string s && LooksNumeric(s)).ToList();

            // Rule 2: numbers stored as text. SUM and other totals silently skip them.
            if (textNumbers.Count > 0 && numbers.Count + formulas.Count >= textNumbers.Count)
            {
                var fixes = textNumbers.Select(p =>
                {
                    var text = (string)g.Values[p.R, p.C]!;
                    var number = ParseNumber(text);
                    return Fix(g, p, name, $"\"{text}\" stored as text", Number(number), number);
                }).ToList();
                issues.Add(Issue(3, $"Numbers stored as text in \"{name}\"",
                    "These look like numbers but Excel treats them as text, so totals ignore them.", g, textNumbers) with { Fixes = fixes });
            }

            // The column's usual formula ("=RC[-2]*RC[-1]" in every row), if it has one. Total
            // rows and SUM-style formulas are never part of the comparison: they're meant to differ.
            var rowFormulas = formulas.Where(p => !IsTotal(g, p)).ToList();
            var usual = rowFormulas.GroupBy(p => g.R1C1[p.R, p.C]).OrderByDescending(x => x.Count()).FirstOrDefault();
            var hasUsual = usual != null && usual.Count() >= 3 && usual.Count() >= 0.6 * rowFormulas.Count;

            // Rule 3: typed numbers inside a column that is otherwise formulas. Classic overwritten total.
            var typed = numbers.Where(p => !IsTotal(g, p)).ToList();
            if (formulas.Count >= 3 && formulas.Count >= 0.6 * filled.Count && typed.Count > 0)
            {
                var fixes = hasUsual
                    ? typed.Select(p => Fix(g, p, name, "typed " + g.Text(p.R, p.C), ToA1(usual!.Key, g, p), usual.Key, r1c1: true)).ToList()
                    : null;
                issues.Add(Issue(4, $"Typed numbers in a column of formulas (\"{name}\")",
                    "Most of this column is calculated, but these cells were typed in. A formula may have been overwritten.", g, typed) with { Fixes = fixes });
            }

            // Rule 4: one formula that differs from the rest of its column. In R1C1 form,
            // "same formula, different row" looks identical, so a mismatch is a real difference.
            if (hasUsual)
            {
                var odd = rowFormulas.Where(p => g.R1C1[p.R, p.C] != usual!.Key).ToList();
                if (odd.Count > 0)
                {
                    var fixes = odd.Select(p => Fix(g, p, name, g.Formulas[p.R, p.C], ToA1(usual!.Key, g, p), usual.Key, r1c1: true)).ToList();
                    issues.Add(Issue(3, $"Formula different from the rest of \"{name}\"",
                        "The other cells in this column use the same calculation; these don't. Often a copy-paste slip.", g, odd) with { Fixes = fixes });
                }
            }

            // Rule 5: gaps in a column that is otherwise complete.
            var firstFilled = filled.Min(p => p.R);
            var lastFilled = filled.Max(p => p.R);
            var span = lastFilled - firstFilled + 1;
            var gaps = cells.Where(p => p.R > firstFilled && p.R < lastFilled && g.IsEmpty(p.R, p.C) &&
                                        Enumerable.Range(0, g.Columns).Any(x => !g.IsEmpty(p.R, x))).ToList();   // a fully blank row is a separator
            if (filled.Count >= 5 && gaps.Count > 0 && filled.Count >= 0.85 * span)
            {
                var first = gaps[0];
                var label = Enumerable.Range(0, g.Columns).Where(x => x != c && g.Values[first.R, x] is string s && s.Trim().Length > 0)
                    .Select(x => ((string)g.Values[first.R, x]!).Trim()).FirstOrDefault();
                var example = label == null ? $"change {g.Address(first.R, first.C)} to …" : $"{name.ToLowerInvariant()} for {label} is …";
                issues.Add(Issue(1, $"Missing values in \"{name}\"",
                    $"Every other row has a value here. Tell me the value, e.g. \"{example}\".", g, gaps));
            }
        }

        // Rule 7: the same value spelled differently in one column ("Msasa" / "Masasa", "Beer" / "beer").
        // Filters, totals and pivot tables then quietly split one branch or product into two.
        for (var c = 0; c < g.Columns; c++)
        {
            issues.AddRange(SpellingIssues(g, c, dataStart));
        }

        // Report-style columns (a name once, blanks below): offer to write the names in.
        if (g.FilledDown.Count > 0)
        {
            var fixes = g.FilledDown.Select(f => new CellFix(Excel.CellText.Address(f.Row, f.Column),
                g.ColumnName(f.Column - g.FirstColumn, dataStart), "(blank)", f.Value, new CellEdit(f.Row, f.Column, f.Value))).ToList();
            issues.Add(new SheetIssue(1, $"Names written once per group ({fixes.Count} blank cells)",
                "Fine for reading, but filters, sorting and pivot tables need the name on every row.",
                fixes.Take(MaxCellsListed).Select(f => f.Address).ToList(), fixes.Count, fixes, NeedsDecision: true, Action: "fill down"));
        }

        // Rules 8+: numbers that don't add up, slips, impossible values (they need column meanings).
        issues.AddRange(NumberChecks.Analyze(g));

        // Rule 6: duplicate rows (every cell identical). Double-counted sales or payments.
        var seen = new Dictionary<string, int>();
        var duplicates = new List<(int R, int C)>();
        var originals = new List<int>();
        for (var r = dataStart; r < g.Rows; r++)
        {
            var key = string.Join("\u001F", Enumerable.Range(0, g.Columns).Select(c => g.Text(r, c)));
            if (key.Replace("\u001F", string.Empty).Length == 0)
            {
                continue;
            }

            if (seen.TryGetValue(key, out var original))
            {
                duplicates.Add((r, 0));
                originals.Add(original);
            }
            else
            {
                seen[key] = r;
            }
        }

        if (duplicates.Count > 0)
        {
            // Fixable only on request: two identical rows can be two real, identical sales.
            var fixes = new List<CellFix>();
            for (var i = 0; i < duplicates.Count; i++)
            {
                var r = duplicates[i].R;
                var label = $"row {g.FirstRow + r}";
                var same = $"same as row {g.FirstRow + originals[i]}";
                for (var c = 0; c < g.Columns; c++)
                {
                    if (!g.IsEmpty(r, c))
                    {
                        fixes.Add(new CellFix(g.Address(r, c), label, same, "(empty)",
                            new CellEdit(g.FirstRow + r, g.FirstColumn + c, string.Empty, Clear: true)));
                    }
                }
            }

            issues.Add(new SheetIssue(2, $"{duplicates.Count} duplicate row(s)",
                "These rows are exact copies of an earlier row. They may be counted twice.",
                duplicates.Take(MaxCellsListed).Select(p => "row " + (g.FirstRow + p.R).ToString(CultureInfo.InvariantCulture)).ToList(),
                duplicates.Count, fixes, NeedsDecision: true, Action: "clear duplicate rows"));
        }

        return issues.OrderByDescending(i => i.Severity).ToList();
    }

    private static IEnumerable<SheetIssue> SpellingIssues(Grid g, int c, int dataStart)
    {
        // Words only: "0772-123-456" vs "0772 123 456" is formatting, not spelling (phone tools handle it).
        var cells = Enumerable.Range(dataStart, Math.Max(0, g.Rows - dataStart))
            .Where(r => !g.IsFormula(r, c) && g.Values[r, c] is string s && s.Trim().Length > 0 && MostlyLetters(s))
            .Select(r => (R: r, C: c, Text: ((string)g.Values[r, c]!).Trim()))
            .ToList();
        if (cells.Count < 3)
        {
            yield break;
        }

        var name = g.ColumnName(c, dataStart);
        var spellings = cells.GroupBy(x => x.Text, StringComparer.Ordinal)
            .Select(x => (Text: x.Key, Count: x.Count(), Cells: x.Select(p => (p.R, p.C)).ToList()))
            .ToList();
        if (spellings.Count > 300)
        {
            yield break;   // free text (notes, descriptions), not a list of names
        }

        var reported = 0;

        // Same word, different capitals: "Beer" / "beer" / "BEER".
        foreach (var group in spellings.GroupBy(x => x.Text.ToLowerInvariant()).Where(x => x.Count() > 1))
        {
            var ordered = group.OrderByDescending(x => x.Count).ToList();
            var minority = ordered.Skip(1).SelectMany(x => x.Cells).ToList();
            var common = ordered[0].Text;
            yield return Issue(2, $"Same value typed differently in \"{name}\": {string.Join(" / ", ordered.Select(x => x.Text))}",
                $"Most rows use \"{common}\". Totals by {name} may count these separately.", g, minority)
                with { Fixes = minority.Select(p => Fix(g, p, name, g.Text(p.R, p.C), common, common)).ToList() };
            if (++reported >= 5)
            {
                yield break;
            }
        }

        // Probable typos: a rare spelling one or two letters away from a common one.
        var byLower = spellings.GroupBy(x => x.Text.ToLowerInvariant())
            .Select(x => (Key: x.Key, Shown: x.OrderByDescending(y => y.Count).First().Text, Count: x.Sum(y => y.Count), Cells: x.SelectMany(y => y.Cells).ToList()))
            .OrderByDescending(x => x.Count)
            .ToList();
        for (var i = 0; i < byLower.Count; i++)
        {
            for (var j = i + 1; j < byLower.Count; j++)
            {
                var common = byLower[i];
                var rare = byLower[j];
                var rareEnough = rare.Count <= 2 || rare.Count * 4 <= common.Count;
                if (rareEnough && Fuzzy.IsTypo(rare.Key, common.Key))
                {
                    yield return Issue(2, $"Possible misspelling in \"{name}\": {rare.Shown} ({rare.Count} row(s))",
                        $"Did you mean \"{common.Shown}\" ({common.Count} rows)? To fix: say \"change {rare.Shown} to {common.Shown}\".", g, rare.Cells)
                        with { Fixes = rare.Cells.Select(p => Fix(g, p, name, g.Text(p.R, p.C), common.Shown, common.Shown)).ToList() };
                    if (++reported >= 5)
                    {
                        yield break;
                    }
                }
            }
        }
    }

    internal static SheetIssue Issue(int severity, string title, string detail, Grid g, List<(int R, int C)> cells) =>
        new(severity, title, detail, cells.Take(MaxCellsListed).Select(p => g.Address(p.R, p.C)).ToList(), cells.Count);

    internal static CellFix Fix(Grid g, (int R, int C) p, string column, string before, string after, object value, bool r1c1 = false) =>
        new(g.Address(p.R, p.C), column, before, after, new CellEdit(g.FirstRow + p.R, g.FirstColumn + p.C, value, IsR1C1: r1c1));

    /// <summary>
    /// A total row ("Total", "Grand total" in the row) or a SUM-style formula over a range: meant
    /// to differ from the rows above, so never "corrected" to match them.
    /// </summary>
    internal static bool IsTotal(Grid g, (int R, int C) p)
    {
        var formula = g.Formulas[p.R, p.C];
        if (formula.Length > 0 && formula[0] == '=' && formula.IndexOf(':') > 0 &&
            Regex.IsMatch(formula.ToUpperInvariant(), @"\b(SUM|SUBTOTAL|AVERAGE|COUNT|COUNTA|MAX|MIN|AGGREGATE|SUMIF|SUMIFS|SUMPRODUCT)\("))
        {
            return true;
        }

        // The row's label, to the LEFT of the cell, starts with "Total", "Grand total", "Subtotal".
        // (Not just "contains": a note like "Total typed over the formula" isn't a total row.)
        for (var c = 0; c < p.C; c++)
        {
            if (g.Values[p.R, c] is string s && Table.MayBeTotalLabel(s) && Regex.IsMatch(s, @"^\s*(grand\s+|sub\s*-?\s*)?totals?\b", RegexOptions.IgnoreCase))
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>"=RC[-2]*RC[-1]" for row 5, column D → "=B5*C5": how the user would see the formula.</summary>
    internal static string ToA1(string r1c1, Grid g, (int R, int C) p) =>
        ToA1(r1c1, g.FirstRow + p.R, g.FirstColumn + p.C);

    internal static string ToA1(string r1c1, int row, int column) =>
        Regex.Replace(r1c1, @"(?<![A-Za-z_\d.])R(\[-?\d+\]|\d+)?C(\[-?\d+\]|\d+)?(?![A-Za-z_\d(])", m =>
        {
            static (int Value, bool Absolute) Part(Group group, int here) =>
                !group.Success ? (here, false)
                : group.Value.StartsWith("[", StringComparison.Ordinal)
                    ? (here + int.Parse(group.Value.Trim('[', ']'), CultureInfo.InvariantCulture), false)
                    : (int.Parse(group.Value, CultureInfo.InvariantCulture), true);

            var (r, rowAbsolute) = Part(m.Groups[1], row);
            var (c, columnAbsolute) = Part(m.Groups[2], column);
            return (columnAbsolute ? "$" : string.Empty) + CellText.ColumnLetters(c) +
                   (rowAbsolute ? "$" : string.Empty) + r.ToString(CultureInfo.InvariantCulture);
        });

    private static double ParseNumber(string text) =>
        double.Parse(text.Trim().Replace(",", string.Empty).TrimStart('$', '£', '€').Trim(), NumberStyles.Float, CultureInfo.InvariantCulture);

    private static string Number(double value) => value.ToString("0.##########", CultureInfo.InvariantCulture);

    /// <summary>A name-like value: mostly letters, short (a branch, product or person, not a sentence or a note).</summary>
    private static bool MostlyLetters(string text)
    {
        var letters = text.Count(char.IsLetter);
        var words = text.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries).Length;
        return letters >= 3 && letters >= 0.5 * text.Count(ch => !char.IsWhiteSpace(ch)) && text.Trim().Length <= 40 && words <= 5;
    }

    private static bool LooksNumeric(string text)
    {
        var t = text.Trim().Replace(",", string.Empty).TrimStart('$', '£', '€').Trim();
        return t.Length > 0 && double.TryParse(t, NumberStyles.Float, CultureInfo.InvariantCulture, out _);
    }

    /// <summary>Value2 returns errors as these integer codes.</summary>
    private static string ErrorName(int code) => code switch
    {
        -2146826281 => "#DIV/0!",
        -2146826246 => "#N/A",
        -2146826259 => "#NAME?",
        -2146826288 => "#NULL!",
        -2146826252 => "#NUM!",
        -2146826265 => "#REF!",
        -2146826273 => "#VALUE!",
        _ => "an error",
    };
}

/// <summary>A sheet's cells as plain 0-based arrays: no COM, safe to analyse anywhere.</summary>
internal sealed class Grid
{
    public Grid(int rows, int columns, int firstRow, int firstColumn)
    {
        Rows = rows;
        Columns = columns;
        FirstRow = firstRow;
        FirstColumn = firstColumn;
        Values = new object?[rows, columns];
        Formulas = new string[rows, columns];
        R1C1 = new string[rows, columns];
    }

    public int Rows { get; }

    public int Columns { get; }

    public int FirstRow { get; }

    public int FirstColumn { get; }

    public object?[,] Values { get; }

    public string[,] Formulas { get; }

    public string[,] R1C1 { get; }

    /// <summary>Copies Excel's 1-based arrays (or a single value) into our 0-based arrays.</summary>
    public void Fill(object? values, object? formulas, object? r1c1)
    {
        for (var r = 0; r < Rows; r++)
        {
            for (var c = 0; c < Columns; c++)
            {
                Values[r, c] = At(values, r, c);
                Formulas[r, c] = Convert.ToString(At(formulas, r, c), CultureInfo.InvariantCulture) ?? string.Empty;
                R1C1[r, c] = Convert.ToString(At(r1c1, r, c), CultureInfo.InvariantCulture) ?? string.Empty;
            }
        }
    }

    private static object? At(object? source, int r, int c) =>
        source is object[,] a ? a[a.GetLowerBound(0) + r, a.GetLowerBound(1) + c] : source;

    /// <summary>
    /// Cells left blank in a report-style column ("Msasa" once, then blanks for its rows) that Zayn
    /// reads as the name above them. Absolute Excel positions and the value read; offered as a fix.
    /// </summary>
    public List<(int Row, int Column, string Value)> FilledDown { get; } = new();

    /// <summary>A copy of part of this grid (rows/columns are 0-based here); positions stay true to the sheet.</summary>
    public Grid Crop(int top, int left, int rows, int columns)
    {
        var part = new Grid(rows, columns, FirstRow + top, FirstColumn + left);
        for (var r = 0; r < rows; r++)
        {
            for (var c = 0; c < columns; c++)
            {
                part.Values[r, c] = Values[top + r, left + c];
                part.Formulas[r, c] = Formulas[top + r, left + c];
                part.R1C1[r, c] = R1C1[top + r, left + c];
            }
        }

        return part;
    }

    public bool IsFormula(int r, int c) => Formulas[r, c].StartsWith("=", StringComparison.Ordinal);

    public bool IsEmpty(int r, int c) => Values[r, c] is null || (Values[r, c] is string s && s.Length == 0) && !IsFormula(r, c);

    public string Text(int r, int c) => CellText.FromValue2(Values[r, c]);

    public string Address(int r, int c) => CellText.Address(FirstRow + r, FirstColumn + c);

    public IEnumerable<(int R, int C)> AllCells(int dataStart)
    {
        for (var r = dataStart; r < Rows; r++)
        {
            for (var c = 0; c < Columns; c++)
            {
                yield return (r, c);
            }
        }
    }

    /// <summary>A first row of short text labels above data is a header row.</summary>
    public bool LooksLikeHeaderRow(int r)
    {
        if (Rows < 2)
        {
            return false;
        }

        var cells = Enumerable.Range(0, Columns).Where(c => !IsEmpty(r, c)).ToList();
        return cells.Count > 0 && cells.All(c => Values[r, c] is string && !IsFormula(r, c));
    }

    public string ColumnName(int c, int dataStart) =>
        dataStart == 1 && Values[0, c] is string header && header.Trim().Length > 0
            ? header.Trim()
            : "column " + CellText.ColumnLetters(FirstColumn + c);
}
