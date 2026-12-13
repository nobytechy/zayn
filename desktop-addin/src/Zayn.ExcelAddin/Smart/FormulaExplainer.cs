using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using Zayn.ExcelAddin.Excel;

namespace Zayn.ExcelAddin.Smart;

/// <summary>
/// "Explain the formula in D6": says what a formula does in plain words, using the sheet's own
/// headers and row labels ("Qty of Soda × Price of Juice"), and warns about the usual traps:
/// a reference to the wrong row, VLOOKUP without FALSE, a range that misses rows, numbers typed
/// into the formula, functions that slow big files down.
/// </summary>
internal static class FormulaExplainer
{
    private static readonly Regex Reference = new(
        @"(?<sheet>'[^']+'!|[A-Za-z_][\w.]*!)?(?<a>\$?[A-Z]{1,3}\$?\d+)(?::(?<b>\$?[A-Z]{1,3}\$?\d+))?|(?<sheet2>'[^']+'!|[A-Za-z_][\w.]*!)?(?<col>\$?[A-Z]{1,3}:\$?[A-Z]{1,3})",
        RegexOptions.CultureInvariant);

    private static readonly Regex Function = new(@"(?<![A-Za-z0-9_.])([A-Z][A-Z0-9.]*)\(", RegexOptions.CultureInvariant);

    /// <param name="address">Where the formula is, e.g. "D6".</param>
    /// <param name="table">The sheet it's on (for header names and the column's usual formula), or null.</param>
    public static string Explain(string address, string formula, Table? table, IReadOnlyList<SheetIssue>? issues = null)
    {
        if (!formula.StartsWith("=", StringComparison.Ordinal))
        {
            return $"{address} has no formula: it holds a typed value ({(formula.Length == 0 ? "empty" : formula)}).";
        }

        var (row, column) = Parse(address);
        var text = new StringBuilder($"# {address}: {formula}\n");
        var body = formula.Substring(1).Trim();

        // 1. In words.
        text.AppendLine(Sentence(body, table, row, column));

        // 2. What it uses, with meaning.
        var used = References(body, table, row, column).ToList();
        if (used.Count > 0)
        {
            text.AppendLine().AppendLine("# What it uses");
            foreach (var u in used.Take(8))
            {
                text.AppendLine($"  {u}");
            }
        }

        // 3. The functions, briefly.
        var functions = Function.Matches(body).Cast<Match>().Select(m => m.Groups[1].Value).Distinct().ToList();
        foreach (var name in functions)
        {
            if (FunctionGuide.Get(name) is { } f)
            {
                text.AppendLine($"  {f.Name}: {f.What}");
            }
        }

        // 4. Traps.
        var warnings = Warnings(body, address, table, row, column, functions, issues).ToList();
        if (warnings.Count > 0)
        {
            text.AppendLine();
            foreach (var w in warnings)
            {
                text.AppendLine("⚠ " + w);
            }
        }

        if (functions.Count > 0 && FunctionGuide.Get(functions[0]) != null)
        {
            text.Append($"> Learn more: say \"explain {functions[0]}\".");
        }

        return text.ToString().TrimEnd();
    }

    // ───────────────────────────── in words ─────────────────────────────

    private static string Sentence(string body, Table? table, int row, int column)
    {
        string N(string part) => Name(part.Trim(), table, row);

        var call = Regex.Match(body, @"^([A-Z][A-Z0-9.]*)\((.*)\)$", RegexOptions.Singleline);
        if (call.Success && Balanced(call.Groups[2].Value))
        {
            var fn = call.Groups[1].Value;
            var a = Arguments(call.Groups[2].Value);
            string Arg(int i) => i < a.Count ? a[i] : string.Empty;
            string Conditions(int start)
            {
                var parts = new List<string>();
                for (var i = start; i + 1 < a.Count; i += 2)
                {
                    parts.Add($"{N(a[i])} {Criterion(a[i + 1], table, row)}");
                }

                return string.Join(" and ", parts);
            }

            switch (fn)
            {
                case "SUM" when a.Count >= 1:
                    return "Adds up " + string.Join(" and ", a.Select(N)) + ".";
                case "SUMIFS" when a.Count >= 3:
                    return $"Adds up {N(Arg(0))} for rows where {Conditions(1)}.";
                case "SUMIF" when a.Count >= 2:
                    return $"Adds up {N(a.Count >= 3 ? Arg(2) : Arg(0))} for rows where {N(Arg(0))} {Criterion(Arg(1), table, row)}.";
                case "COUNTIFS" when a.Count >= 2:
                    return $"Counts the rows where {Conditions(0)}.";
                case "COUNTIF" when a.Count >= 2:
                    return $"Counts the cells in {N(Arg(0))} that {Criterion(Arg(1), table, row).Replace("is ", "are ")}.";
                case "AVERAGEIFS" when a.Count >= 3:
                    return $"Averages {N(Arg(0))} for rows where {Conditions(1)}.";
                case "AVERAGE" or "MAX" or "MIN" or "MEDIAN" or "COUNT" or "COUNTA" when a.Count >= 1:
                    var verb = fn switch { "AVERAGE" => "The average of", "MAX" => "The biggest value in", "MIN" => "The smallest value in", "MEDIAN" => "The middle value of", "COUNT" => "How many numbers are in", _ => "How many filled cells are in" };
                    return $"{verb} {string.Join(" and ", a.Select(N))}.";
                case "IF" when a.Count >= 2:
                    return $"If {Words(Arg(0), table, row)}, it shows {Words(Arg(1), table, row)}; otherwise {(a.Count >= 3 ? Words(Arg(2), table, row) : "FALSE")}.";
                case "IFERROR" or "IFNA" when a.Count == 2:
                    return $"Works out {Words(Arg(0), table, row)}; if that gives {(fn == "IFNA" ? "\"not found\"" : "an error")}, it shows {Words(Arg(1), table, row)} instead.";
                case "VLOOKUP" when a.Count >= 3:
                    return $"Looks for {N(Arg(0))} in the first column of {N(Arg(1))} and returns column {Arg(2)} of that row " +
                           $"({(a.Count >= 4 && Arg(3).Trim() is "FALSE" or "0" ? "exact match" : "nearest match")}).";
                case "XLOOKUP" when a.Count >= 3:
                    return $"Looks for {N(Arg(0))} in {N(Arg(1))} and returns the matching value from {N(Arg(2))}" +
                           (a.Count >= 4 ? $", or {Words(Arg(3), table, row)} if it isn't found." : ".");
                case "INDEX" when a.Count == 2 && Regex.IsMatch(Arg(1), @"^MATCH\("):
                    var match = Arguments(Regex.Match(Arg(1), @"^MATCH\((.*)\)$").Groups[1].Value);
                    return match.Count >= 2
                        ? $"Finds {N(match[0])} in {N(match[1])} and returns the value on the same row from {N(Arg(0))}."
                        : string.Empty;
                case "ROUND" or "ROUNDUP" or "ROUNDDOWN" when a.Count == 2:
                    return $"Rounds {Words(Arg(0), table, row)} {(fn == "ROUNDUP" ? "up " : fn == "ROUNDDOWN" ? "down " : string.Empty)}to {Arg(1)} decimal(s).";
            }
        }

        // Plain arithmetic: =B6*C6 → "Qty (B6) × Price (C6)".
        return "In words: " + Words(body, table, row) + ".";
    }

    /// <summary>References replaced by their meaning, operators by signs people use.</summary>
    private static string Words(string expression, Table? table, int row)
    {
        var replaced = Reference.Replace(expression, m => Name(m.Value, table, row));
        return replaced.Replace("*", " × ").Replace("/", " ÷ ").Replace("<>", " is not ").Replace(">=", " ≥ ").Replace("<=", " ≤ ")
            .Replace("&", " joined with ").Replace("  ", " ").Trim();
    }

    private static string Criterion(string raw, Table? table, int row)
    {
        var c = raw.Trim();
        var quoted = Regex.Match(c, "^\"(?<op><>|>=|<=|>|<|=)?(?<v>[^\"]*)\"(?<rest>.*)$");
        if (quoted.Success)
        {
            var op = quoted.Groups["op"].Value switch
            {
                ">=" => "is at least ",
                "<=" => "is at most ",
                ">" => "is more than ",
                "<" => "is less than ",
                "<>" => "is not ",
                _ => "is ",
            };
            var value = quoted.Groups["v"].Value + quoted.Groups["rest"].Value.Replace("&", string.Empty);
            var date = Regex.Match(value, @"DATE\((\d{4}),(\d{1,2}),(\d{1,2})\)");
            if (date.Success)
            {
                value = new DateTime(int.Parse(date.Groups[1].Value, CultureInfo.InvariantCulture), int.Parse(date.Groups[2].Value, CultureInfo.InvariantCulture),
                    int.Parse(date.Groups[3].Value, CultureInfo.InvariantCulture)).ToString("d MMM yyyy", CultureInfo.InvariantCulture);
            }
            else if (quoted.Groups["rest"].Value.Length > 0)
            {
                value = Words(value, table, row);
            }

            return op + (op == "is " && date.Success is false && quoted.Groups["rest"].Value.Length == 0 ? $"\"{value}\"" : value);
        }

        return "is " + Name(c, table, row);
    }

    // ───────────────────────────── references ─────────────────────────────

    /// <summary>"B6" → "B6 (Qty of Soda)", "F2:F40" → "F2:F40 (Sales)", "Prices!B:B" → "column B of Prices".</summary>
    private static string Name(string reference, Table? table, int row)
    {
        var m = Reference.Match(reference);
        if (!m.Success || m.Length != reference.Length)
        {
            return reference;
        }

        var sheet = (m.Groups["sheet"].Success ? m.Groups["sheet"].Value : m.Groups["sheet2"].Value).TrimEnd('!').Trim('\'');
        if (m.Groups["col"].Success)
        {
            var letters = m.Groups["col"].Value.Replace("$", string.Empty).Split(':');
            var where = sheet.Length > 0 ? $" of {sheet}" : string.Empty;
            return letters[0] == letters[1] ? $"column {letters[0]}{where}" : $"columns {letters[0]}–{letters[1]}{where}";
        }

        if (sheet.Length > 0 || table == null)
        {
            return reference;
        }

        var (r, c) = Parse(m.Groups["a"].Value);
        var header = Header(table, c);
        if (m.Groups["b"].Success)
        {
            return header.Length > 0 ? $"{reference} ({header})" : reference;
        }

        var label = RowLabel(table, r, c);
        var meaning = header.Length > 0 && label.Length > 0 ? $"{header} of {label}" : header.Length > 0 ? header : label;
        return meaning.Length > 0 ? $"{meaning} ({reference})" : reference;
    }

    private static IEnumerable<string> References(string body, Table? table, int row, int column)
    {
        foreach (Match m in Reference.Matches(body))
        {
            var named = Name(m.Value, table, row);
            var note = string.Empty;
            if (!m.Groups["b"].Success && !m.Groups["col"].Success && !m.Groups["sheet"].Success && m.Groups["a"].Success)
            {
                var (r, _) = Parse(m.Groups["a"].Value);
                if (r != row && table != null && r > table.Grid.FirstRow + table.DataStart - 1)
                {
                    note = $"  ← row {r}, not this row ({row})";
                }
            }

            yield return named == m.Value ? m.Value + note : named + note;
        }
    }

    // ───────────────────────────── traps ─────────────────────────────

    private static IEnumerable<string> Warnings(string body, string address, Table? table, int row, int column, List<string> functions,
        IReadOnlyList<SheetIssue>? issues)
    {
        // The column's usual formula: is this one different?
        if (table != null)
        {
            var g = table.Grid;
            var c = column - g.FirstColumn;
            var r = row - g.FirstRow;
            if (c >= 0 && c < g.Columns && r >= 0 && r < g.Rows)
            {
                var others = table.DataRows.Where(x => x != r && g.IsFormula(x, c)).Select(x => g.R1C1[x, c]).ToList();
                var usual = others.GroupBy(x => x).OrderByDescending(x => x.Count()).FirstOrDefault();
                if (usual != null && usual.Count() >= 3 && usual.Count() >= 0.6 * others.Count && g.R1C1[r, c] != usual.Key && !table.IsTotalRow(r))
                {
                    yield return $"It's different from the rest of its column, which use {SheetChecker.ToA1(usual.Key, row, column)} here. " +
                                 "Probably a copy slip: say \"fix my sheet\".";
                }
            }
        }

        if (functions.Contains("VLOOKUP") && !Regex.IsMatch(body, @",\s*(FALSE|0)\s*\)", RegexOptions.IgnoreCase))
        {
            yield return "VLOOKUP without FALSE at the end finds the NEAREST match, not the exact one: a classic cause of wrong prices. Add ,FALSE.";
        }

        if (functions.Intersect(new[] { "INDIRECT", "OFFSET", "TODAY", "NOW", "RAND" }).Any())
        {
            yield return "It recalculates on every change in the workbook. Fine in small files; slow in big ones.";
        }

        var constants = Regex.Matches(Regex.Replace(body, "\"[^\"]*\"", string.Empty), @"(?<![A-Z$\d.])(\d+\.?\d*%?)(?![\d(])")
            .Cast<Match>().Select(m => m.Value).Where(v => v != "0" && v != "1" && v != "2" && !functions.Any() || v.Contains("%") || v.Contains(".")).ToList();
        if (constants.Count > 0 && !functions.Contains("ROUND") && !functions.Contains("DATE"))
        {
            yield return $"The number {constants[0]} is typed into the formula. Put it in its own cell (a \"rate\" cell) and refer to it: change it once and every row updates.";
        }

        foreach (var issue in issues ?? Array.Empty<SheetIssue>())
        {
            if (issue.Cells.Contains(address) && issue.Title.Contains("leaves out"))
            {
                yield return issue.Title + ": " + issue.Detail;
            }
        }
    }

    // ───────────────────────────── helpers ─────────────────────────────

    /// <summary>Splits function arguments at top-level commas (not inside brackets or quotes).</summary>
    internal static List<string> Arguments(string inside)
    {
        var parts = new List<string>();
        var depth = 0;
        var quoted = false;
        var start = 0;
        for (var i = 0; i < inside.Length; i++)
        {
            var ch = inside[i];
            if (ch == '"')
            {
                quoted = !quoted;
            }
            else if (!quoted && ch == '(')
            {
                depth++;
            }
            else if (!quoted && ch == ')')
            {
                depth--;
            }
            else if (!quoted && depth == 0 && ch == ',')
            {
                parts.Add(inside.Substring(start, i - start).Trim());
                start = i + 1;
            }
        }

        parts.Add(inside.Substring(start).Trim());
        return parts;
    }

    private static bool Balanced(string s)
    {
        var depth = 0;
        foreach (var ch in s)
        {
            depth += ch == '(' ? 1 : ch == ')' ? -1 : 0;
            if (depth < 0)
            {
                return false;
            }
        }

        return depth == 0;
    }

    internal static (int Row, int Column) Parse(string address)
    {
        var m = Regex.Match(address.Replace("$", string.Empty), @"^([A-Z]{1,3})(\d+)$", RegexOptions.IgnoreCase);
        return m.Success ? (int.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture), CellText.ColumnNumber(m.Groups[1].Value)) : (0, 0);
    }

    private static string Header(Table table, int column)
    {
        var c = column - table.Grid.FirstColumn;
        return c >= 0 && c < table.Names.Count && table.DataStart == 1 ? table.Names[c] : string.Empty;
    }

    private static string RowLabel(Table table, int row, int column)
    {
        var g = table.Grid;
        var r = row - g.FirstRow;
        if (r < table.DataStart || r >= g.Rows)
        {
            return string.Empty;
        }

        for (var c = 0; c < g.Columns && c < column - g.FirstColumn; c++)
        {
            if (!table.IsNumeric(c) && c != table.DateColumn && g.Values[r, c] is string s && s.Trim().Length > 0)
            {
                return s.Trim();
            }
        }

        return string.Empty;
    }
}
