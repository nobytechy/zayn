using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using Zayn.ExcelAddin.Excel;

namespace Zayn.ExcelAddin.Smart;

/// <summary>
/// Zayn building things in Excel the way a pro would: with live formulas, never pasted numbers.
/// - "make a summary sheet of sales by branch and product": a new sheet of SUMIFS formulas
/// - "chart sales per day": the same, plus a chart
/// - "add price from Price List": a lookup column (XLOOKUP, or INDEX/MATCH on older Excel)
/// - "add a profit column = sales minus cost", "add VAT 15% of sales": a calculated column
/// - "add a total row": SUM formulas under the data
/// </summary>
/// <remarks>
/// Everything here only PREPARES a change: the user sees exactly what will be built and says
/// "yes"; "undo" removes it. Formulas, not values, so the result stays right when the data
/// changes, and the owner can click any cell to see (and learn) how it's worked out.
/// </remarks>
internal static class Builder
{
    private const int FirstDataRow = 5;   // title, note, blank, header, then data
    private const int MaxColumns = 12;
    private const string Money = "#,##0.00";

    private static readonly string[] MakeWords = { "make", "create", "build", "new", "generate", "insert", "put", "add", "draw" };   // not "give me a summary": that is a question

    // ───────────────────────────── what's being asked ─────────────────────────────

    public static bool WantsChart(HashSet<string> words) => words.Overlaps(new[] { "chart", "graph", "plot" });

    public static bool WantsSummarySheet(HashSet<string> words) =>
        words.Contains("pivot") || (words.Overlaps(MakeWords) && words.Overlaps(new[] { "summary", "report" }) &&
                                    words.Overlaps(new[] { "sheet", "table", "tab", "pivot" }));

    public static bool WantsLookup(HashSet<string> words) =>
        words.Contains("from") && words.Overlaps(new[] { "add", "bring", "get", "lookup", "look", "pull", "fetch", "copy", "fill", "put" });

    public static bool WantsTotalRow(HashSet<string> words) =>
        words.Overlaps(new[] { "add", "put", "insert", "make", "create" }) &&
        (words.Contains("totals") || (words.Contains("total") && words.Contains("row")));

    // ───────────────────────────── summary sheet + chart ─────────────────────────────

    public static (PendingChange? Change, string Message) Summary(string message, string sheet, Table t, bool chart)
    {
        var normalized = SheetLanguage.Normalize(message);
        var mentions = SheetLanguage.Columns(normalized, t).OrderBy(m => m.Position).Select(m => m.Column).Distinct().ToList();
        var measure = mentions.Where(c => t.IsNumeric(c) && c != t.DateColumn).Select(c => (int?)c).FirstOrDefault() ?? t.MainMeasure;
        if (measure is not int x)
        {
            return (null, "I can't see a column of numbers to add up on this sheet.");
        }

        var dims = mentions.Where(c => !t.IsNumeric(c) && c != t.DateColumn).ToList();
        var period = t.DateColumn != null ? DateWords.FindPeriod(message) ?? (mentions.Contains(t.DateColumn.Value) ? Period.Day : null) : null;
        var dates = t.DateColumn != null ? DateWords.Find(message) : null;
        if (period == null && dims.Count == 0)
        {
            if (chart && t.DateColumn != null)
            {
                period = Period.Day;
            }
            else
            {
                dims = Comparer.Dimensions(t, new List<Filter>(), t.DataRows.ToList()).Take(1).ToList();
            }
        }

        if (period == null && dims.Count == 0)
        {
            return (null, "What should I split it by? For example: \"summary sheet of sales by branch\".");
        }

        var rows = t.DataRows.Where(r => dates == null || (t.Date(r, t.DateColumn!.Value) is DateTime d && dates.Contains(d))).ToList();
        var columnDim = period == null ? dims.Skip(1).Select(c => (int?)c).FirstOrDefault() : dims.Select(c => (int?)c).FirstOrDefault();

        // Row keys: periods in date order, or categories biggest first.
        var rowKeys = new List<(string Label, object Value, DateTime? Start)>();
        if (period is Period p)
        {
            var dc = t.DateColumn!.Value;
            rowKeys = rows.Select(r => t.Date(r, dc)).Where(d => d != null)
                .Select(d => DateWords.Bucket(d!.Value, p, false)).GroupBy(b => b.Start).OrderBy(b => b.Key)
                .Select(b => (b.First().Key, (object)b.Key.ToOADate(), (DateTime?)b.Key)).ToList();
        }
        else
        {
            var rd = dims[0];
            rowKeys = rows.GroupBy(r => t.Text(r, rd), StringComparer.OrdinalIgnoreCase).Where(g => g.Key.Length > 0)
                .OrderByDescending(g => t.Sum(g, x)).Select(g => (g.Key, (object)g.Key, (DateTime?)null)).ToList();
        }

        var columnKeys = columnDim is int cd
            ? rows.GroupBy(r => t.Text(r, cd), StringComparer.OrdinalIgnoreCase).Where(g => g.Key.Length > 0)
                .OrderByDescending(g => t.Sum(g, x)).Select(g => g.Key).ToList()
            : new List<string>();
        if (columnKeys.Count > MaxColumns)
        {
            columnKeys.Clear();
            columnDim = null;
        }

        if (rowKeys.Count == 0)
        {
            return (null, "There are no rows to summarise" + (dates == null ? "." : $" for {dates.Label}."));
        }

        // Live formulas need real dates on the source sheet when dates are involved.
        var live = (period == null && dates == null) || t.HasRealDates(t.DateColumn!.Value);
        var src = Quote(sheet) + "!";
        string Col(int c) => "$" + CellText.ColumnLetters(t.Grid.FirstColumn + c) + ":$" + CellText.ColumnLetters(t.Grid.FirstColumn + c);
        var dateCriteria = dates != null ? "," + DateWords.Criteria(src + Col(t.DateColumn!.Value), dates) : string.Empty;

        var rowLabel = period switch { Period.Day => "Day", Period.Week => "Week", Period.Month => "Month", _ => t.Names[dims[0]] };
        var title = $"{t.Names[x]} by {rowLabel}{(columnDim is int c2 ? " and " + t.Names[c2] : string.Empty)}";
        var edits = new List<CellEdit>
        {
            new(1, 1, title + (dates != null ? $", {dates.Label}" : string.Empty), Bold: true),
            new(2, 1, live
                ? $"Live: formulas on \"{sheet}\", so this updates when it changes. Made by Zayn."
                : $"Values: the dates on \"{sheet}\" are typed as text, so this can't update itself. Made by Zayn."),
            new(4, 1, rowLabel, Bold: true),
        };

        var valueColumns = columnKeys.Count > 0 ? columnKeys : new List<string> { t.Names[x] };
        for (var i = 0; i < valueColumns.Count; i++)
        {
            edits.Add(new CellEdit(4, 2 + i, valueColumns[i], Bold: true));
        }

        var totalColumn = columnKeys.Count > 0 ? 2 + valueColumns.Count : (int?)null;
        if (totalColumn is int tc)
        {
            edits.Add(new CellEdit(4, tc, "Total", Bold: true));
        }

        var dateFormat = period switch { Period.Day => "ddd d mmm", Period.Week => "\"Week of\" d mmm", Period.Month => "mmm yyyy", _ => null };
        var preview = new List<string>();
        for (var i = 0; i < rowKeys.Count; i++)
        {
            var row = FirstDataRow + i;
            var key = rowKeys[i];
            edits.Add(new CellEdit(row, 1, key.Value, NumberFormat: dateFormat));
            var rowTotal = 0.0;
            for (var j = 0; j < valueColumns.Count; j++)
            {
                var cell = CellText.Address(row, 2 + j);
                var inRow = rows.Where(r => InRow(t, r, period, dims, key) && (columnDim is not int cdim || Same(t.Text(r, cdim), valueColumns[j]))).ToList();
                var value = t.Sum(inRow, x);
                rowTotal += value;
                if (live)
                {
                    var rowCriteria = period switch
                    {
                        Period.Day => $",{src}{Col(t.DateColumn!.Value)},$A{row}",
                        Period.Week => $",{src}{Col(t.DateColumn!.Value)},\">=\"&$A{row},{src}{Col(t.DateColumn!.Value)},\"<\"&$A{row}+7",
                        Period.Month => $",{src}{Col(t.DateColumn!.Value)},\">=\"&$A{row},{src}{Col(t.DateColumn!.Value)},\"<\"&EDATE($A{row},1)",
                        _ => $",{src}{Col(dims[0])},$A{row}",
                    };
                    var columnCriteria = columnDim is int cc ? $",{src}{Col(cc)},{CellText.ColumnLetters(2 + j)}$4" : string.Empty;
                    edits.Add(new CellEdit(row, 2 + j, $"=SUMIFS({src}{Col(x)}{rowCriteria}{columnCriteria}{dateCriteria})", IsFormula: true, NumberFormat: Money));
                }
                else
                {
                    edits.Add(new CellEdit(row, 2 + j, value, NumberFormat: Money));
                }
            }

            if (totalColumn is int tcol)
            {
                edits.Add(new CellEdit(row, tcol, $"=SUM(B{row}:{CellText.ColumnLetters(tcol - 1)}{row})", IsFormula: true, NumberFormat: Money, Bold: true));
            }

            if (i < 3)
            {
                preview.Add($"{key.Label} {NumberChecks.Show(rowTotal)}");
            }
        }

        // Total row under it all.
        var last = FirstDataRow + rowKeys.Count - 1;
        var totalRow = last + 1;
        edits.Add(new CellEdit(totalRow, 1, "Total", Bold: true));
        var lastValueColumn = totalColumn ?? 2;
        for (var c = 2; c <= lastValueColumn; c++)
        {
            var letters = CellText.ColumnLetters(c);
            edits.Add(new CellEdit(totalRow, c, $"=SUM({letters}{FirstDataRow}:{letters}{last})", IsFormula: true, Bold: true, NumberFormat: Money));
        }

        ChartSpec? chartSpec = null;
        if (chart)
        {
            var dataRight = CellText.ColumnLetters(1 + valueColumns.Count);
            chartSpec = new ChartSpec($"A4:{dataRight}{last}", period != null ? ChartKind.Line : rowKeys.Count > 8 ? ChartKind.Bar : ChartKind.Column,
                title, Legend: columnKeys.Count > 0);
        }

        var text = new StringBuilder($"# I'll make a new sheet \"{title}\"\n");
        text.AppendLine($"  {rowKeys.Count} row(s) ({rowLabel}){(columnKeys.Count > 0 ? $" × {columnKeys.Count} columns ({t.Names[columnDim!.Value]})" : string.Empty)}, with totals");
        if (dates != null)
        {
            text.AppendLine($"  Only {dates.Label}");
        }

        text.AppendLine($"  {(chart ? $"Plus a {(period != null ? "line" : "column")} chart. " : string.Empty)}First rows: {string.Join(" · ", preview)}");
        if (live)
        {
            var sample = edits.First(e => e.IsFormula && e.Row == FirstDataRow && e.Column == 2);
            text.AppendLine("> Each cell is a live SUMIFS formula, like:").AppendLine((string)sample.Value);
            text.AppendLine("> The $ in $A5 and B$4 locks the column or the row, so one formula can be copied across the whole table.");
        }
        else
        {
            text.AppendLine($"> Tip: type real dates on \"{sheet}\" (13/12/2026), and summaries like this can stay live.");
        }

        text.Append("> Reply \"yes\" to make it. You can say \"undo\" afterwards to remove it.");
        return (new PendingChange(sheet, title, edits, NewSheet: title, Chart: chartSpec), text.ToString());
    }

    private static bool InRow(Table t, int r, Period? period, List<int> dims, (string Label, object Value, DateTime? Start) key)
    {
        if (period is Period p)
        {
            return t.Date(r, t.DateColumn!.Value) is DateTime d && DateWords.Bucket(d, p, false).Start == key.Start;
        }

        return Same(t.Text(r, dims[0]), key.Label);
    }

    // ───────────────────────────── lookup column ─────────────────────────────

    /// <summary>"add price from Price List": a new column that looks each row up on another sheet.</summary>
    public static (PendingChange? Change, string Message) Lookup(string message, string sheet, Table t, string otherName, Table other, ExcelLevel level)
    {
        var normalized = SheetLanguage.Normalize(message);
        var wanted = SheetLanguage.Columns(normalized, other).OrderBy(m => m.Position).Select(m => m.Column).ToList();

        // What to match on: a column both sheets have (same header), else the best overlap of values.
        var key = Reconciler.SharedCategory(t, other) ?? BestKey(t, other);
        if (key is not { } k)
        {
            return (null, $"I couldn't find what to match on: a column like Product that \"{sheet}\" and \"{otherName}\" both have.");
        }

        var bring = wanted.Where(c => c != k.B).Select(c => (int?)c).FirstOrDefault();
        if (bring is not int v)
        {
            var choices = string.Join(", ", Enumerable.Range(0, other.Names.Count).Where(c => c != k.B).Select(c => other.Names[c]));
            return (null, $"Which column from \"{otherName}\" should I bring? It has: {choices}. Say e.g. \"add {other.Names[(k.B + 1) % other.Names.Count].ToLowerInvariant()} from {otherName}\".");
        }

        var g = t.Grid;
        var newColumn = g.FirstColumn + g.Columns;
        var keyLetters = CellText.ColumnLetters(g.FirstColumn + k.A);
        var src = Quote(otherName) + "!";
        var lookIn = src + "$" + CellText.ColumnLetters(other.Grid.FirstColumn + k.B) + ":$" + CellText.ColumnLetters(other.Grid.FirstColumn + k.B);
        var give = src + "$" + CellText.ColumnLetters(other.Grid.FirstColumn + v) + ":$" + CellText.ColumnLetters(other.Grid.FirstColumn + v);
        var modern = level >= ExcelLevel.Excel2021;
        string Formula(int row) => modern
            ? $"=XLOOKUP(${keyLetters}{row},{lookIn},{give},\"Not found\")"
            : $"=IFNA(INDEX({give},MATCH(${keyLetters}{row},{lookIn},0)),\"Not found\")";

        var header = t.Names.Any(n => Same(n, other.Names[v])) ? $"{other.Names[v]} ({otherName})" : other.Names[v];
        var edits = new List<CellEdit>();
        if (t.DataStart == 1)
        {
            edits.Add(new CellEdit(g.FirstRow, newColumn, header, Bold: true));
        }

        var known = new HashSet<string>(other.Vocabulary(k.B), StringComparer.OrdinalIgnoreCase);
        var missing = new List<string>();
        foreach (var r in t.DataRows)
        {
            edits.Add(new CellEdit(g.FirstRow + r, newColumn, Formula(g.FirstRow + r), IsFormula: true,
                NumberFormat: other.IsNumeric(v) ? Money : null));
            var text = t.Text(r, k.A);
            if (text.Length > 0 && !known.Contains(text))
            {
                missing.Add(text);
            }
        }

        var found = t.DataRows.Count - missing.Count;
        var answer = new StringBuilder($"# I'll add \"{header}\" in column {CellText.ColumnLetters(newColumn)}\n");
        answer.AppendLine($"  Matched on {t.Names[k.A]}: {found} of {t.DataRows.Count} rows found on \"{otherName}\"");
        if (missing.Count > 0)
        {
            answer.AppendLine($"⚠ Not found: {string.Join(", ", missing.Distinct(StringComparer.OrdinalIgnoreCase).Take(5))}. " +
                              "Spelling or extra spaces? \"fix my sheet\" can tidy them first.");
        }

        answer.AppendLine("> The formula in each row:").AppendLine(Formula(g.FirstRow + t.DataRows.First()));
        answer.AppendLine(modern
            ? "> XLOOKUP finds the row's " + t.Names[k.A] + " on \"" + otherName + "\" and brings back its " + other.Names[v] +
              ". If this file is opened in Excel 2019 or older, it shows #NAME?: then ask me for the INDEX/MATCH version."
            : "> INDEX/MATCH finds the row's " + t.Names[k.A] + " on \"" + otherName + "\" and brings back its " + other.Names[v] + ". It works in every Excel.");
        answer.AppendLine($"> Tip: keep one \"{otherName}\" and look it up everywhere; change a price once and every sheet follows.");
        answer.Append("> Reply \"yes\" to add it. You can say \"undo\" afterwards.");
        return (new PendingChange(sheet, $"Lookup {header}", edits), answer.ToString());
    }

    private static (int A, int B)? BestKey(Table t, Table other)
    {
        (int A, int B, int Hits)? best = null;
        for (var a = 0; a < t.Grid.Columns; a++)
        {
            var mine = t.Vocabulary(a);
            if (mine.Count == 0)
            {
                continue;
            }

            for (var b = 0; b < other.Grid.Columns; b++)
            {
                var theirs = new HashSet<string>(other.Vocabulary(b), StringComparer.OrdinalIgnoreCase);
                var hits = mine.Count(theirs.Contains);
                if (hits >= 0.5 * mine.Count && (best == null || hits > best.Value.Hits))
                {
                    best = (a, b, hits);
                }
            }
        }

        return best == null ? null : (best.Value.A, best.Value.B);
    }

    // ───────────────────────────── calculated column ─────────────────────────────

    private static readonly Regex PercentOf = new(
        @"^\s*(?:please\s+)?add\s+(?:a\s+|an\s+|new\s+|the\s+)*(?:column\s+(?:for\s+)?)?(?<name>[\p{L} ]+?)(?:\s+column)?\s+(?:of\s+|at\s+|=\s*)?(?<pct>\d+(?:\.\d+)?)\s*%\s+(?:of\s+)?(?<col>[\p{L} ]+?)(?:\s+(?:over|above|more than|for amounts over)\s+(?<min>[\d,]+(?:\.\d+)?))?\s*[.!]?\s*$",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    private static readonly Regex Expression = new(
        @"^\s*(?:please\s+)?add\s+(?:a\s+|an\s+|new\s+|the\s+)*(?:column\s+(?:for\s+|called\s+)?)?(?<name>[\p{L} ]+?)(?:\s+column)?\s*(?:=|:|\bas\b|\bis\b|\bequal to\b|\bequals\b|\bthat is\b)\s*(?<a>[\p{L}\d. ]+?)\s+(?<op>times|x|\*|×|multiplied by|minus|-|less|plus|\+|divided by|/|over)\s+(?<b>[\p{L}\d. ]+?)\s*[.!]?\s*$",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    /// <summary>"add a profit column = sales minus cost", "add VAT 15% of sales", "add commission 5% of sales over 1000".</summary>
    public static (PendingChange? Change, string Message)? Column(string message, string sheet, Table t)
    {
        var g = t.Grid;
        var newColumn = g.FirstColumn + g.Columns;
        string Ref(int c, int row) => CellText.ColumnLetters(g.FirstColumn + c) + row.ToString(CultureInfo.InvariantCulture);

        string name;
        Func<int, string> formula;
        string how;
        var pm = PercentOf.Match(message);
        var em = Expression.Match(message);
        if (pm.Success && Find(t, pm.Groups["col"].Value) is int pc)
        {
            name = Title(pm.Groups["name"].Value);
            var pct = pm.Groups["pct"].Value + "%";
            if (pm.Groups["min"].Success)
            {
                var min = pm.Groups["min"].Value.Replace(",", string.Empty);
                formula = row => $"=IF({Ref(pc, row)}>{min},ROUND({Ref(pc, row)}*{pct},2),0)";
                how = $"{pct} of {t.Names[pc]}, only when {t.Names[pc]} is over {min}";
            }
            else
            {
                formula = row => $"=ROUND({Ref(pc, row)}*{pct},2)";
                how = $"{pct} of {t.Names[pc]}, rounded to the cent";
            }
        }
        else if (em.Success && Operand(t, em.Groups["a"].Value) is { } a && Operand(t, em.Groups["b"].Value) is { } b)
        {
            name = Title(em.Groups["name"].Value);
            var op = em.Groups["op"].Value.ToLowerInvariant() switch
            {
                "times" or "x" or "*" or "×" or "multiplied by" => "*",
                "minus" or "-" or "less" => "-",
                "plus" or "+" => "+",
                _ => "/",
            };
            string Side((int? Column, string Number) s, int row) => s.Column is int c ? Ref(c, row) : s.Number;
            formula = op == "/" && b.Column is int bc
                ? row => $"=IF({Ref(bc, row)}=0,\"\",{Side(a, row)}/{Ref(bc, row)})"
                : row => $"={Side(a, row)}{op}{Side(b, row)}";
            how = $"{Describe(t, a)} {Symbol(op)} {Describe(t, b)}";
        }
        else
        {
            return null;
        }

        var edits = new List<CellEdit>();
        if (t.DataStart == 1)
        {
            edits.Add(new CellEdit(g.FirstRow, newColumn, name, Bold: true));
        }

        foreach (var r in t.DataRows)
        {
            edits.Add(new CellEdit(g.FirstRow + r, newColumn, formula(g.FirstRow + r), IsFormula: true, NumberFormat: Money));
        }

        var first = g.FirstRow + t.DataRows.FirstOrDefault();
        var text = new StringBuilder($"# I'll add \"{name}\" in column {CellText.ColumnLetters(newColumn)}\n");
        text.AppendLine($"  {name} = {how}, for {t.DataRows.Count} rows");
        text.AppendLine("> The formula in the first row:").AppendLine(formula(first));
        if (pm.Success)
        {
            text.AppendLine($"> Tip: put {pm.Groups["pct"].Value}% in its own cell and use it with $ (e.g. $J$1) in the formula: change the rate once and every row follows.");
        }

        text.Append("> Reply \"yes\" to add it. You can say \"undo\" afterwards.");
        return (new PendingChange(sheet, $"Column {name}", edits), text.ToString());
    }

    private static (int? Column, string Number)? Operand(Table t, string phrase)
    {
        var trimmed = phrase.Trim();
        if (double.TryParse(trimmed, NumberStyles.Float, CultureInfo.InvariantCulture, out _))
        {
            return (null, trimmed);
        }

        return Find(t, trimmed) is int c ? (c, string.Empty) : null;
    }

    private static int? Find(Table t, string phrase) =>
        SheetLanguage.Columns(SheetLanguage.Normalize(phrase), t).Select(m => (int?)m.Column).FirstOrDefault(c => t.IsNumeric(c!.Value));

    private static string Describe(Table t, (int? Column, string Number) s) => s.Column is int c ? t.Names[c] : s.Number;

    private static string Symbol(string op) => op switch { "*" => "×", "-" => "−", "/" => "÷", _ => "+" };

    // ───────────────────────────── total row ─────────────────────────────

    /// <summary>"add a total row": =SUM under every column worth adding up.</summary>
    public static (PendingChange? Change, string Message) TotalRow(string sheet, Table t)
    {
        var g = t.Grid;
        var existing = Enumerable.Range(t.DataStart, Math.Max(0, g.Rows - t.DataStart)).Where(t.IsTotalRow).ToList();
        if (existing.Count > 0)
        {
            return (null, $"There's already a total row (row {g.FirstRow + existing[0]}). Say \"check my sheet\" and I'll make sure it adds up.");
        }

        var columns = Enumerable.Range(0, g.Columns).Where(t.IsDefaultMeasure).ToList();
        if (columns.Count == 0 || t.DataRows.Count == 0)
        {
            return (null, "I can't see columns of numbers worth adding up here.");
        }

        var top = g.FirstRow + t.DataRows.First();
        var bottom = g.FirstRow + t.DataRows.Last();
        var row = g.FirstRow + g.Rows;
        var label = Enumerable.Range(0, g.Columns).FirstOrDefault(c => !t.IsNumeric(c));
        var edits = new List<CellEdit> { new(row, g.FirstColumn + label, "Total", Bold: true) };
        foreach (var c in columns)
        {
            var letters = CellText.ColumnLetters(g.FirstColumn + c);
            edits.Add(new CellEdit(row, g.FirstColumn + c, $"=SUM({letters}{top}:{letters}{bottom})", IsFormula: true, Bold: true));
        }

        var text = new StringBuilder($"# I'll add a Total row (row {row})\n");
        foreach (var c in columns)
        {
            text.AppendLine($"  {t.Names[c]}: {NumberChecks.Show(t.Sum(t.DataRows, c))}");
        }

        text.AppendLine($"> Formulas, e.g. =SUM({CellText.ColumnLetters(g.FirstColumn + columns[0])}{top}:{CellText.ColumnLetters(g.FirstColumn + columns[0])}{bottom}), so the totals update themselves.")
            .AppendLine("> Tip: if you filter this list, =SUBTOTAL(9,…) adds only the rows you can see.")
            .Append("> Reply \"yes\" to add it. You can say \"undo\" afterwards.");
        return (new PendingChange(sheet, "Total row", edits), text.ToString());
    }

    // ───────────────────────────── helpers ─────────────────────────────

    /// <summary>Sheet names with spaces or symbols need quotes in formulas: 'Price List'!A:A.</summary>
    internal static string Quote(string sheet) => Regex.IsMatch(sheet, @"^[A-Za-z_][A-Za-z0-9_]*$") ? sheet : "'" + sheet.Replace("'", "''") + "'";

    private static bool Same(string a, string b) => string.Equals(a, b, StringComparison.OrdinalIgnoreCase);

    private static string Title(string s) => CultureInfo.InvariantCulture.TextInfo.ToTitleCase(s.Trim().ToLowerInvariant());
}
