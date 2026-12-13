using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using Zayn.ExcelAddin.Excel;

namespace Zayn.ExcelAddin.Smart;

/// <summary>One problem found on a sheet. Severity 1 (tidy-up) … 4 (likely wrong numbers).</summary>
internal sealed record SheetIssue(int Severity, string Title, string Detail, IReadOnlyList<string> Cells, int CellCount);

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
                issues.Add(Issue(3, $"Numbers stored as text in \"{name}\"",
                    "These look like numbers but Excel treats them as text, so totals ignore them.", g, textNumbers));
            }

            // Rule 3: typed numbers inside a column that is otherwise formulas. Classic overwritten total.
            if (formulas.Count >= 3 && formulas.Count >= 0.6 * filled.Count && numbers.Count > 0)
            {
                issues.Add(Issue(4, $"Typed numbers in a column of formulas (\"{name}\")",
                    "Most of this column is calculated, but these cells were typed in. A formula may have been overwritten.", g, numbers));
            }

            // Rule 4: one formula that differs from the rest of its column. In R1C1 form,
            // "same formula, different row" looks identical, so a mismatch is a real difference.
            if (formulas.Count >= 3)
            {
                var majority = formulas.GroupBy(p => g.R1C1[p.R, p.C]).OrderByDescending(x => x.Count()).First();
                if (majority.Count() >= 3 && majority.Count() >= 0.6 * formulas.Count && majority.Count() < formulas.Count)
                {
                    var odd = formulas.Where(p => g.R1C1[p.R, p.C] != majority.Key).ToList();
                    issues.Add(Issue(3, $"Formula different from the rest of \"{name}\"",
                        "The other cells in this column use the same calculation; these don't. Often a copy-paste slip.", g, odd));
                }
            }

            // Rule 5: gaps in a column that is otherwise complete.
            var firstFilled = filled.Min(p => p.R);
            var lastFilled = filled.Max(p => p.R);
            var span = lastFilled - firstFilled + 1;
            var gaps = cells.Where(p => p.R > firstFilled && p.R < lastFilled && g.IsEmpty(p.R, p.C)).ToList();
            if (filled.Count >= 5 && gaps.Count > 0 && filled.Count >= 0.85 * span)
            {
                issues.Add(Issue(1, $"Missing values in \"{name}\"",
                    "Every other row has a value here.", g, gaps));
            }
        }

        // Rule 7: the same value spelled differently in one column ("Msasa" / "Masasa", "Beer" / "beer").
        // Filters, totals and pivot tables then quietly split one branch or product into two.
        for (var c = 0; c < g.Columns; c++)
        {
            issues.AddRange(SpellingIssues(g, c, dataStart));
        }

        // Rule 6: duplicate rows (every cell identical). Double-counted sales or payments.
        var seen = new Dictionary<string, int>();
        var duplicates = new List<(int R, int C)>();
        for (var r = dataStart; r < g.Rows; r++)
        {
            var key = string.Join("\u001F", Enumerable.Range(0, g.Columns).Select(c => g.Text(r, c)));
            if (key.Replace("\u001F", string.Empty).Length == 0)
            {
                continue;
            }

            if (seen.ContainsKey(key))
            {
                duplicates.Add((r, 0));
            }
            else
            {
                seen[key] = r;
            }
        }

        if (duplicates.Count > 0)
        {
            issues.Add(new SheetIssue(2, $"{duplicates.Count} duplicate row(s)",
                "These rows are exact copies of an earlier row. They may be counted twice.",
                duplicates.Take(MaxCellsListed).Select(p => "row " + (g.FirstRow + p.R).ToString(CultureInfo.InvariantCulture)).ToList(),
                duplicates.Count));
        }

        return issues.OrderByDescending(i => i.Severity).ToList();
    }

    private static IEnumerable<SheetIssue> SpellingIssues(Grid g, int c, int dataStart)
    {
        var cells = Enumerable.Range(dataStart, Math.Max(0, g.Rows - dataStart))
            .Where(r => !g.IsFormula(r, c) && g.Values[r, c] is string s && s.Trim().Length > 0)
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
            yield return Issue(2, $"Same value typed differently in \"{name}\": {string.Join(" / ", ordered.Select(x => x.Text))}",
                $"Most rows use \"{ordered[0].Text}\". Totals by {name} may count these separately.", g, minority);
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
                        $"Did you mean \"{common.Shown}\" ({common.Count} rows)? To fix: say \"change {rare.Shown} to {common.Shown}\".", g, rare.Cells);
                    if (++reported >= 5)
                    {
                        yield break;
                    }
                }
            }
        }
    }

    private static SheetIssue Issue(int severity, string title, string detail, Grid g, List<(int R, int C)> cells) =>
        new(severity, title, detail, cells.Take(MaxCellsListed).Select(p => g.Address(p.R, p.C)).ToList(), cells.Count);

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
