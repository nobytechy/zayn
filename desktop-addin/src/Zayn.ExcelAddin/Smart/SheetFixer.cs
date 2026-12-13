using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;

namespace Zayn.ExcelAddin.Smart;

/// <summary>
/// "Fix my sheet": turns what Check my sheet found into one change the user confirms.
/// </summary>
/// <remarks>
/// What Zayn fixes (after "yes", and "undo" puts it all back):
/// - numbers stored as text → real numbers
/// - a typed number or an odd formula in a column of formulas → the column's usual formula
/// - a misspelt or differently typed name → the spelling most rows use
///
/// What it leaves to a person, saying why:
/// - errors like #DIV/0!: hiding them with IFERROR would hide real mistakes (and fraud) too
/// - missing values: only a person knows the right number
/// - duplicate rows: may be two real, identical sales; cleared only when asked
///
/// Every write goes through <see cref="SheetEditor"/>, so it shows in the owner's report as
/// "done through the Zayn chat".
/// </remarks>
internal static class SheetFixer
{
    private const int MaxLinesShown = 15;

    /// <returns>The change waiting for "yes" (null when there's nothing Zayn can fix), and the message.</returns>
    public static (PendingChange? Change, string Message) Prepare(string sheet, Grid g)
    {
        var issues = SheetChecker.Analyze(g);
        var fixes = Unique(issues.Where(i => i.Fixes != null && !i.NeedsDecision).SelectMany(i => i.Fixes!));
        var fixed_ = new HashSet<string>(fixes.Select(f => f.Address));

        // Errors that disappear because their cell gets its proper formula back.
        var errorCells = new List<string>();
        for (var r = 0; r < g.Rows; r++)
        {
            for (var c = 0; c < g.Columns; c++)
            {
                if (g.Values[r, c] is int)
                {
                    errorCells.Add(g.Address(r, c));
                }
            }
        }

        var errorsFixed = errorCells.Where(fixed_.Contains).ToList();
        // Issues still needing a person: no fix, or a decision; minus any whose cells all get fixed
        // anyway (an error whose formula is restored, a missing price filled in).
        var manual = issues
            .Where(i => i.Fixes == null || i.NeedsDecision)
            .Where(i => i.NeedsDecision || !(i.Cells.Count == i.CellCount && i.Cells.All(fixed_.Contains)))
            .ToList();

        if (fixes.Count == 0 && manual.Count == 0)
        {
            return (null, $"✅ I checked {g.Rows:N0} rows on \"{sheet}\" and there's nothing to fix.");
        }

        var text = new StringBuilder();
        PendingChange? change = null;
        if (fixes.Count > 0)
        {
            text.AppendLine($"# I can fix {Things(fixes.Count, "cell")}");
            foreach (var f in fixes.Take(MaxLinesShown))
            {
                text.AppendLine($"  {f.Column} {f.Address}: {f.Before} → {f.After}");
            }

            if (fixes.Count > MaxLinesShown)
            {
                text.AppendLine($"> … and {fixes.Count - MaxLinesShown} more");
            }

            if (errorsFixed.Count > 0)
            {
                text.AppendLine($"> This also clears the error in {string.Join(", ", errorsFixed)}.");
            }

            text.AppendLine("> Reply \"yes\" to fix them all. You can say \"undo\" afterwards.");
            change = new PendingChange(sheet, $"Fix {Things(fixes.Count, "cell")}", fixes.Select(f => f.Edit).ToList());
        }

        if (manual.Count > 0)
        {
            text.AppendLine().AppendLine(fixes.Count > 0 ? "# These need you" : "# Nothing I can fix safely, but these need you");
            foreach (var issue in manual)
            {
                text.AppendLine($"⚠ {issue.Title}").AppendLine("   " + Advice(issue));
            }
        }

        return (change, text.ToString().TrimEnd());
    }

    /// <summary>
    /// Applies a fix that needed the owner's say-so: "clear duplicate rows", "use the usual prices".
    /// Still previewed first, still waits for "yes".
    /// </summary>
    public static (PendingChange? Change, string Message) PrepareAction(string sheet, Grid g, string action)
    {
        var issues = SheetChecker.Analyze(g).Where(i => i.Action == action && i.Fixes != null).ToList();
        if (issues.Count == 0)
        {
            return (null, action switch
            {
                "clear duplicate rows" => "✅ There are no duplicate rows on this sheet.",
                "fill down" => "✅ There are no blank group names to fill in on this sheet.",
                _ => "✅ Every item already has its usual price.",
            });
        }

        var fixes = Unique(issues.SelectMany(i => i.Fixes!));
        var text = new StringBuilder();
        if (action == "clear duplicate rows")
        {
            var rows = fixes.GroupBy(f => f.Column).Select(x => $"{x.Key} ({x.First().Before})").ToList();
            text.AppendLine($"# I'll empty {Things(rows.Count, "duplicate row")}");
            foreach (var row in rows.Take(MaxLinesShown))
            {
                text.AppendLine("  " + row);
            }

            text.AppendLine("> Only if each was really entered twice. Two identical sales are possible.");
        }
        else if (action == "fill down")
        {
            text.AppendLine($"# I'll fill in {Things(fixes.Count, "blank cell")} with the name above them");
            foreach (var f in fixes.Take(MaxLinesShown))
            {
                text.AppendLine($"  {f.Column} {f.Address}: {f.After}");
            }

            text.AppendLine("> Then every row carries its own name, so filters, sorting and pivot tables work. Tip: in Excel, select the column, " +
                            "F5 → Special → Blanks, type = and the arrow up, then Ctrl+Enter does the same.");
        }
        else
        {
            text.AppendLine($"# I'll set {Things(fixes.Count, "price")} to the usual price");
            foreach (var f in fixes.Take(MaxLinesShown))
            {
                text.AppendLine($"  {f.Column} {f.Address}: {f.Before} → {f.After}");
            }

            text.AppendLine("> Only if these weren't real discounts.");
        }

        text.Append("> Reply \"yes\" to go ahead. You can say \"undo\" afterwards.");
        return (new PendingChange(sheet, action, fixes.Select(f => f.Edit).ToList()), text.ToString());
    }

    /// <summary>How many of the issues found Zayn can fix: used to offer "fix my sheet" after a check.</summary>
    public static int CountFixable(IEnumerable<SheetIssue> issues) =>
        Unique(issues.Where(i => i.Fixes != null && !i.NeedsDecision).SelectMany(i => i.Fixes!)).Count;

    /// <summary>One fix per cell: a cell flagged by two rules is written once (first rule wins).</summary>
    private static List<CellFix> Unique(IEnumerable<CellFix> fixes) =>
        fixes.GroupBy(f => f.Address).Select(x => x.First()).ToList();

    private static bool IsErrorIssue(SheetIssue issue) => issue.Title.Contains(" show #");

    private static string Advice(SheetIssue issue)
    {
        var where = string.Join(", ", issue.Cells) + (issue.CellCount > issue.Cells.Count ? " …" : string.Empty);
        if (IsErrorIssue(issue))
        {
            return $"{where}: check what the formula uses (e.g. dividing by an empty cell or 0). " +
                   "I won't hide it with IFERROR: that would hide real mistakes too.";
        }

        if (issue.Title.StartsWith("Missing values", System.StringComparison.Ordinal))
        {
            var example = System.Text.RegularExpressions.Regex.Match(issue.Detail, "e\\.g\\. \"([^\"]+)\"").Groups[1].Value;
            return $"{where}: only you know the right value. Tell me, e.g. \"{(example.Length > 0 ? example : $"change {issue.Cells[0]} to …")}\".";
        }

        if (issue.Action == "fill down")
        {
            return $"{where}: say \"fill down\" to write the names in.";
        }

        if (issue.Action == "clear duplicate rows")
        {
            return $"{where}: if they were entered twice by mistake, say \"clear duplicate rows\".";
        }

        if (issue.Action != null)
        {
            return $"{where}: {issue.Detail} If they should be the usual, say \"{issue.Action}\".";
        }

        return $"{where}: {issue.Detail}";
    }

    private static string Things(int count, string noun) =>
        count.ToString("N0", CultureInfo.CurrentCulture) + " " + noun + (count == 1 ? string.Empty : "s");
}
