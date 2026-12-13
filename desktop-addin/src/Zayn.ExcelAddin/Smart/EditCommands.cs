using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using Zayn.ExcelAddin.Excel;

namespace Zayn.ExcelAddin.Smart;

/// <summary>
/// Understands "change A3 to 300", "put 300 in A3" and "change 50 to 3.5".
/// </summary>
/// <remarks>
/// Safety, in order of risk:
/// - One named cell holding a typed value: changed straight away (undo available).
/// - A cell holding a FORMULA: always asks first. Typing over a formula is the classic way to
///   fake a total, and Zayn reports it in the owner's activity report too.
/// - Find-and-change by value: one match is changed straight away; several matches are listed
///   and wait for "yes".
/// </remarks>
internal static class EditCommands
{
    private const RegexOptions Options = RegexOptions.IgnoreCase | RegexOptions.CultureInvariant;

    private static readonly Regex SetCell = new(
        @"^\s*(?:please\s+)?(?:change|set|make|update)\s+(?:cell\s+)?(?<col>[a-z]{1,3})(?<row>\d{1,7})\s*(?:to|=|as|into)?\s+(?<value>.+?)\s*[.!]?\s*$", Options);

    private static readonly Regex PutIn = new(
        @"^\s*(?:please\s+)?(?:put|write|enter|type)\s+(?<value>.+?)\s+(?:in|into)\s+(?:cell\s+)?(?<col>[a-z]{1,3})(?<row>\d{1,7})\s*[.!]?\s*$", Options);

    private static readonly Regex ReplaceValue = new(
        @"^\s*(?:please\s+)?(?:change|replace)\s+(?:all\s+)?(?:from\s+)?(?:the\s+)?(?<old>.+?)\s+(?:to|with|into)\s+(?<value>.+?)\s*[.!]?\s*$", Options);

    private static readonly Regex ByMeaning = new(
        @"^\s*(?:please\s+)?(?:change|set|update|make)\s+(?:the\s+)?(?<target>.+?)\s+(?:to|=|as)\s+(?<value>.+?)\s*[.!]?\s*$", Options);

    // Other everyday ways to give a value. A value (number or "quoted text") is always at the end
    // or straight after the verb; everything else is the target ("price on snacks").
    private const string Value = @"(?<value>-?[$]?\d[\d,]*(?:\.\d+)?|""[^""]*"")";

    // "add price on snacks of 1", "put the price for snacks as 1", "fill in price for snacks 1"
    private static readonly Regex FillTargetFirst = new(
        @"^\s*(?:please\s+)?(?:add|put|enter|fill(?:\s+in)?|type|insert|record|write)\s+(?:the\s+)?(?<target>.+?)\s*(?:\b(?:of|as|to|with|at)\b|=|:)?\s*" + Value + @"\s*[.!]?\s*$", Options);

    // "add 1 as price for snacks", "put 1 for the snacks price"
    private static readonly Regex FillValueFirst = new(
        @"^\s*(?:please\s+)?(?:add|put|enter|type|insert|record|write|use)\s+" + Value + @"\s+(?:as|for|to|in|on)\s+(?:the\s+)?(?<target>.+?)\s*[.!]?\s*$", Options);

    // "price for snacks is 1", "snacks price should be 1", "the price of snacks = 1"
    private static readonly Regex Statement = new(
        @"^\s*(?:the\s+)?(?<target>[^?]+?)\s+(?:is|=|should\s+be|must\s+be|will\s+be)\s+" + Value + @"\s*[.!]?\s*$", Options);

    /// <returns>A reply when the message was an edit command; null when it wasn't one.</returns>
    public static string? TryHandle(string message, SheetData data, Table table)
    {
        var match = SetCell.Match(message);
        if (!match.Success)
        {
            match = PutIn.Match(message);
        }

        if (match.Success)
        {
            var column = CellText.ColumnNumber(match.Groups["col"].Value);
            var row = int.Parse(match.Groups["row"].Value, CultureInfo.InvariantCulture);
            if (column > 0 && row is >= 1 and <= 1_048_576)
            {
                return ChangeCell(data, table, row, column, ParseValue(match.Groups["value"].Value));
            }
        }

        // "change beer price to 1": a column (Price) + row values (Beer) = the cells to change.
        match = ByMeaning.Match(message);
        if (match.Success)
        {
            var target = SheetLanguage.Normalize(match.Groups["target"].Value);
            var guesses = new List<string>();
            var filters = SheetLanguage.Values(target, table, guesses);
            var columns = SheetLanguage.Columns(target, table, guesses)
                .Where(m => filters.All(f => f.Column != m.Column))
                .Select(m => m.Column).Distinct().ToList();
            if (columns.Count == 1 && filters.Count > 0)
            {
                return ChangeWhere(data, table, columns[0], filters, ParseValue(match.Groups["value"].Value), guesses);
            }

            // The column is clear but the row isn't: say exactly that, instead of falling through
            // to "couldn't find … typed in any cell", which would be confusing here.
            if (columns.Count == 1 && filters.Count == 0)
            {
                var columnWords = SheetLanguage.Normalize(table.Names[columns[0]]).Trim().Split(' ');
                var rest = string.Join(" ", target.Trim().Split(' ')
                    .Where(w => w.Length > 0 && !columnWords.Contains(w) && w is not ("for" or "of" or "the" or "in")));
                return rest.Length == 0
                    ? $"Which row should I change in {table.Names[columns[0]]}? Name it, e.g. \"change {table.Names[columns[0]].ToLowerInvariant()} for John to 500\", or give the cell, e.g. \"change B5 to 500\"."
                    : $"I can see the {table.Names[columns[0]]} column, but couldn't find \"{rest}\" in any row on \"{data.Sheet}\". " +
                      "Check the spelling, or give the cell instead, e.g. \"change B5 to 500\".";
            }
        }

        // "add price on snacks of 1", "add 1 as price for snacks", "price for snacks is 1".
        // Only when the words clearly name ONE column and a row; otherwise it's not an edit.
        // A question or a "what if" is never an edit, however it ends.
        var asks = Regex.IsMatch(message, @"^\s*(what|if|suppose|imagine|is|are|would|could|should|can|how)\b", Options);
        foreach (var form in new[] { FillValueFirst, FillTargetFirst, Statement })
        {
            if (asks)
            {
                break;
            }

            match = form.Match(message);
            if (match.Success && Meaning(match.Groups["target"].Value, table) is { } meant)
            {
                return ChangeWhere(data, table, meant.Column, meant.Filters, ParseValue(match.Groups["value"].Value.Trim('"').TrimStart('$')), meant.Guesses);
            }
        }

        match = ReplaceValue.Match(message);
        if (match.Success)
        {
            return ChangeByValue(data, table, ParseValue(match.Groups["old"].Value), ParseValue(match.Groups["value"].Value));
        }

        return null;
    }

    /// <summary>"price on snacks" → the Price column, rows where Item is Snacks. Null unless exactly one column and a row are named.</summary>
    private static (int Column, List<Filter> Filters, List<string> Guesses)? Meaning(string target, Table table)
    {
        var text = SheetLanguage.Normalize(target);
        var guesses = new List<string>();
        var filters = SheetLanguage.Values(text, table, guesses);
        var columns = SheetLanguage.Columns(text, table, guesses)
            .Where(m => filters.All(f => f.Column != m.Column))
            .Select(m => m.Column).Distinct().ToList();
        return columns.Count == 1 && filters.Count > 0 ? (columns[0], filters, guesses) : null;
    }

    private static string ChangeCell(SheetData data, Table table, int row, int column, object value)
    {
        var address = CellText.Address(row, column);
        var g = table.Grid;
        var r = row - g.FirstRow;
        var c = column - g.FirstColumn;
        var inside = r >= 0 && r < g.Rows && c >= 0 && c < g.Columns;
        var before = inside ? Shown(g, r, c) : "(empty)";
        var change = new PendingChange(data.Sheet, $"{address} → {Display(value)}", new[] { new CellEdit(row, column, value) });

        if (inside && g.IsFormula(r, c))
        {
            SheetEditor.Pending = change;
            return $"⚠ {address} has a formula: {g.Formulas[r, c]}\n" +
                   $"Typing {Display(value)} over it will stop it calculating, and this will show in the activity report.\n\n" +
                   "Reply \"yes\" to replace it anyway, or \"no\" to keep the formula.";
        }

        var result = SheetEditor.Apply(change);
        return result.StartsWith("Done", StringComparison.Ordinal)
            ? $"Changed {address} from {before} to {Display(value)}. Say \"undo\" to put it back."
            : result;
    }

    /// <summary>Changes one column in every row matching the filters ("Price" where Product is Beer).</summary>
    private static string ChangeWhere(SheetData data, Table table, int column, List<Filter> filters, object value, List<string> guesses)
    {
        var g = table.Grid;
        var rows = table.DataRows.Where(r => filters.All(f => table.Keeps(r, f))).ToList();
        var where = string.Join(" and ", filters.Select(f => $"{table.Names[f.Column]} is {string.Join(" or ", f.Values)}"));
        if (rows.Count == 0)
        {
            return $"I found no rows where {where}.";
        }

        var edits = rows.Select(r => new CellEdit(g.FirstRow + r, g.FirstColumn + column, value)).ToList();
        var cells = string.Join(", ", rows.Take(8).Select(r => g.Address(r, column))) + (rows.Count > 8 ? " …" : string.Empty);
        var change = new PendingChange(data.Sheet, $"{table.Names[column]} → {Display(value)} where {where}", edits);
        var formulas = rows.Count(r => g.IsFormula(r, column));

        // A typo was corrected to find these cells: never write on a guess, always ask first.
        if (rows.Count == 1 && formulas == 0 && guesses.Count == 0)
        {
            var before = Shown(g, rows[0], column);
            var result = SheetEditor.Apply(change);
            return result.StartsWith("Done", StringComparison.Ordinal)
                ? $"Changed {table.Names[column]} ({cells}) from {before} to {Display(value)}. Say \"undo\" to put it back."
                : result;
        }

        SheetEditor.Pending = change;
        var labels = rows.Take(8).Select(r => RowLabel(table, r, column)).Where(l => l.Length > 0).ToList();
        if (labels.Count > 0)
        {
            cells += "\n  " + string.Join("\n  ", rows.Take(8).Select(r => $"{g.Address(r, column)}: {RowLabel(table, r, column)}"));
        }

        var warning = formulas > 0 ? $"\n⚠ {formulas} of these cells hold formulas, which would stop calculating." : string.Empty;
        var guessed = guesses.Count > 0 ? $"Did you mean this? I read {string.Join(", ", guesses)}.\n\n" : string.Empty;
        return guessed +
               $"I'll set {table.Names[column]} to {Display(value)} in {rows.Count} row(s) where {where}: {cells}{warning}\n\n" +
               "Reply \"yes\" to apply, or \"no\" to cancel.";
    }

    /// <summary>The first text in the row before the column ("Nyasha Phiri"), to show which row is meant.</summary>
    private static string RowLabel(Table table, int row, int column)
    {
        for (var c = 0; c < column; c++)
        {
            var text = table.Text(row, c);
            if (text.Length > 0 && !table.IsNumeric(c))
            {
                return text;
            }
        }

        return string.Empty;
    }

    private static string ChangeByValue(SheetData data, Table table, object oldValue, object newValue)
    {
        var g = table.Grid;
        var matches = new List<(int R, int C)>();
        for (var r = 0; r < g.Rows; r++)
        {
            for (var c = 0; c < g.Columns; c++)
            {
                if (!g.IsFormula(r, c) && SameValue(g.Values[r, c], oldValue))
                {
                    matches.Add((r, c));
                }
            }
        }

        if (matches.Count == 0)
        {
            return $"I couldn't find {Display(oldValue)} typed in any cell on \"{data.Sheet}\". " +
                   "(Results of formulas aren't changed this way. Name the cell instead, e.g. \"change B5 to 3.5\".)";
        }

        var edits = matches.Select(m => new CellEdit(g.FirstRow + m.R, g.FirstColumn + m.C, newValue)).ToList();
        var change = new PendingChange(data.Sheet, $"{Display(oldValue)} → {Display(newValue)} in {edits.Count} cell(s)", edits);
        var where = string.Join(", ", matches.Take(10).Select(m => g.Address(m.R, m.C))) + (matches.Count > 10 ? " …" : string.Empty);

        if (matches.Count == 1)
        {
            var result = SheetEditor.Apply(change);
            return result.StartsWith("Done", StringComparison.Ordinal)
                ? $"Changed {where} from {Display(oldValue)} to {Display(newValue)}. Say \"undo\" to put it back."
                : result;
        }

        SheetEditor.Pending = change;
        return $"I found {Display(oldValue)} in {matches.Count} cells: {where}\n\n" +
               $"Change all {matches.Count} to {Display(newValue)}? Reply \"yes\" or \"no\".";
    }

    /// <summary>"3.5" → 3.5, "1,200" → 1200, "'007'" → text "007", "Avondale" → text.</summary>
    private static object ParseValue(string raw)
    {
        var text = raw.Trim().Trim('"', '\'', '“', '”');
        if (text.Length > 1 && text[0] == '0' && char.IsDigit(text[1]))
        {
            return text;   // leading zero (codes, phone numbers): keep as text so the 0 survives
        }

        var number = Regex.IsMatch(text, @"^-?\d{1,3}(,\d{3})+(\.\d+)?$") ? text.Replace(",", string.Empty) : text;
        return double.TryParse(number, NumberStyles.Float, CultureInfo.InvariantCulture, out var d) ? d : text;
    }

    private static bool SameValue(object? cell, object wanted) => wanted switch
    {
        double d => cell is double x && Math.Abs(x - d) < 1e-9,
        string s => cell is string t && string.Equals(t.Trim(), s, StringComparison.OrdinalIgnoreCase),
        _ => false,
    };

    private static string Shown(Grid g, int r, int c) =>
        g.IsEmpty(r, c) ? "(empty)" : g.IsFormula(r, c) ? g.Formulas[r, c] : Display(g.Values[r, c]);

    private static string Display(object? value) => value switch
    {
        null => "(empty)",
        double d => d.ToString("G", CultureInfo.CurrentCulture),
        _ => Convert.ToString(value, CultureInfo.CurrentCulture) ?? string.Empty,
    };
}
