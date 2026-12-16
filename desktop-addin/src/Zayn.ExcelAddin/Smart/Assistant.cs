using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using Zayn.ExcelAddin.Diagnostics;

namespace Zayn.ExcelAddin.Smart;

/// <summary>
/// Decides how to answer a chat message. Built-in skills run locally in milliseconds; the AI
/// brain (next) will take over questions none of them understand.
/// </summary>
/// <remarks>
/// Order matters, from most specific to most general:
///   1. a "yes"/"no" to a change waiting for confirmation
///   2. "undo"
///   3. phone tools: "check phone numbers", "format numbers to 263"
///   4. edits: "change A3 to 300", "change 50 to 3.5"
///   5. "what is this sheet?"
///   6. "check my sheet"
///   7. greetings
///   8. calculations: "total", "breakdown for Msasa sales", "top 3 products"
///
/// Design rule: the AI may decide WHAT to do, but numbers are always calculated by Zayn's own
/// code or by Excel, never "remembered" by an AI.
/// </remarks>
/// <summary>An answer now (Text), or a question to send to the AI brain in the background (Brain).</summary>
internal sealed record AssistantResult(string? Text, BrainJob? Brain = null);

internal static class Assistant
{
    private const int HistoryTurns = 12;

    // Conversation memory: what the last calculation was, on which sheet, and the recent chat.
    // This is what makes "what about Avondale?" mean "the same, but for Avondale".
    private static readonly List<(string Role, string Text)> History = new();
    private static QueryPlan? _lastPlan;
    private static string? _lastSheet;

    // "How I read this messy sheet" is said once per sheet layout, not on every answer.
    private static readonly HashSet<string> Noted = new(StringComparer.Ordinal);
    private static string? _info;

    // Short answers: the details of the last answer, shown on "how?" / "more".
    private const int HowHints = 3;
    private static readonly HashSet<string> MoreWords = new(StringComparer.Ordinal)
        { "how", "more", "details", "detail", "show", "the", "formula", "me", "please", "why", "explain", "that", "it", "full", "breakdown", "tell" };
    private static string? _details;
    private static int _hintsGiven;

    /// <summary>Short, friendly, and tied to the time of day. The product face: an analyst assistant.</summary>
    public static string Greeting
    {
        get
        {
            var hour = DateTime.Now.Hour;
            var part = hour < 12 ? "morning" : hour < 17 ? "afternoon" : "evening";
            return $"Good {part} — I'm Zayn, your data analyst assistant. Ask me anything about this sheet.";
        }
    }

    /// <summary>Quick buttons for the sheet last read (updated with every answer).</summary>
    public static IReadOnlyList<string> CurrentSuggestions { get; private set; } = Suggestions.For(null, null);

    /// <summary>Main thread: suggestions for the sheet in front of the user (when the chat opens).</summary>
    public static IReadOnlyList<string> SuggestionsForActiveSheet()
    {
        try
        {
            var data = SheetReader.ReadActiveSheet();
            if (data.Grid == null)
            {
                return CurrentSuggestions = Suggestions.For(null, null);
            }

            var table = new Table(data.Grid);
            return CurrentSuggestions = Suggestions.For(table, ColumnProfiler.Profile(table));
        }
        catch (Exception ex)
        {
            Log.Debug("Suggestions not read: " + ex.GetType().Name);
            return CurrentSuggestions;
        }
    }

    // Only unmistakable words count as "yes": "how do I…" must never apply a pending change.
    private static readonly string[] Yes = { "yes", "yeah", "yep", "ok", "okay", "sure", "apply", "proceed", "confirm" };
    private static readonly string[] No = { "no", "nope", "cancel", "stop", "dont", "don't", "leave" };

    /// <summary>Main thread only (skills read and write Excel).</summary>
    public static AssistantResult Reply(string message)
    {
        Remember("user", message);
        _info = null;
        var result = ReplyCore(message);
        if (result.Text != null)
        {
            result = result with { Text = Present(result.Text) };
            Remember("zayn", result.Text);
        }

        return result;
    }

    /// <summary>
    /// The answer as shown: essentials only; the details kept for "how?". The "say how?" hint is
    /// shown to new users a few times, then Zayn stops repeating it.
    /// </summary>
    internal static string Present(string text)
    {
        var (shown, details) = Answers.Split(text);
        _details = details ?? _details;
        if (details != null && _hintsGiven < HowHints)
        {
            _hintsGiven++;
            shown += "\n> Say \"how?\" to see how it's worked out.";
        }

        if (_info != null)
        {
            shown += "\n\n> " + _info;
            _info = null;
        }

        return shown;
    }

    /// <summary>
    /// The AI understood the message as one of Zayn's own commands ("compare this week vs last
    /// week"): run it exactly as if the user had typed it. Main thread. Never asks the AI again.
    /// </summary>
    public static string RunCommand(string command)
    {
        Log.Debug("Chat: AI turned the message into a Zayn command");
        var result = ReplyCore(command);
        var text = result.Brain != null || result.Text == null
            ? "I'm not sure how to do that on this sheet. Try saying it another way, or tap one of the suggestions."
            : Present(result.Text);
        Remember("zayn", text);
        return text;
    }

    /// <summary>Turns the AI's answer into the final text, computed locally. Pure data: any thread.</summary>
    public static string CompleteBrain(BrainJob job, BrainResult result)
    {
        string text;
        if (result.Plan != null)
        {
            // The AI plans the calculation; dates in the question ("this week") are read here,
            // the same way as for every other question, so both paths agree on what a date means.
            var plan = result.Plan;
            if (plan.Dates == null && job.Table.DateColumn != null)
            {
                plan = plan with { Dates = DateWords.Find(job.Question) };
            }

            text = Present(QueryEngine.Answer(plan, job.Table, result.Intro));
            _lastPlan = plan;
            _lastSheet = job.Sheet;
        }
        else
        {
            text = result.Reply ?? "I'm not sure how to answer that.";
        }

        Remember("zayn", text);
        return text;
    }

    private static void Remember(string role, string text)
    {
        History.Add((role, text));
        if (History.Count > HistoryTurns)
        {
            History.RemoveAt(0);
        }
    }

    private static AssistantResult ReplyCore(string message)
    {
        var words = Words(message);

        // 1. Answer to "Reply yes or no"?
        if (SheetEditor.Pending is { } pending)
        {
            if (words.Count <= 4 && words.Overlaps(Yes))
            {
                return Say(SheetEditor.Apply(pending));
            }

            SheetEditor.Pending = null;   // anything else means the user moved on
            if (words.Count <= 4 && words.Overlaps(No))
            {
                return Say("OK, I left everything as it was.");
            }
        }

        // 2. Undo
        if (words.Contains("undo") && words.Count <= 4)
        {
            return Say(SheetEditor.Undo());
        }

        // 2b. "how?", "more", "show the formula": the details of the last answer
        if (_details != null && words.Count is > 0 and <= 4 && words.IsSubsetOf(MoreWords) &&
            words.Overlaps(new[] { "how", "more", "details", "detail", "formula", "why", "breakdown", "full", "explain" }))
        {
            var details = _details;
            _details = null;
            return Say(details);
        }

        var data = SheetReader.ReadActiveSheet();
        if (data.Grid == null)
        {
            return Say(data.Note ?? "I couldn't read this sheet.");
        }

        var table = new Table(data.Grid);
        if (data.Info != null && Noted.Add(data.Sheet + "|" + data.Info))
        {
            _info = data.Info;
        }

        // "Fill down": write the report-style group names into the blank cells (after yes).
        if (words.Contains("fill") && words.Overlaps(new[] { "down", "blanks", "blank", "gaps" }))
        {
            var (change, preview) = SheetFixer.PrepareAction(data.Sheet, data.Grid, "fill down");
            SheetEditor.Pending = change;
            return Say(preview);
        }

        var profiles = ColumnProfiler.Profile(table);
        CurrentSuggestions = Suggestions.For(table, profiles);

        // "What can you do?" / "help": examples for THIS sheet.
        if (Suggestions.AsksHelp(words, message))
        {
            return Say(Suggestions.Help(table, profiles));
        }

        // 3. Phone tools (before generic edits: "format numbers to 263" is not "change X to Y")
        var phone = profiles.FirstOrDefault(p => p.Kind == ColumnKind.Phone);
        var aboutPhones = words.Overlaps(new[] { "phone", "phones", "number", "numbers", "cell", "mobile", "contacts", "263" });
        if (aboutPhones)
        {
            var format = words.Overlaps(new[] { "263", "format", "fix", "convert", "standardise", "standardize", "normalise", "normalize", "correct" });
            var check = words.Overlaps(new[] { "check", "wrong", "invalid", "bad", "repeated", "duplicate", "duplicates", "same", "twice" });
            if (format || check)
            {
                if (phone == null)
                {
                    // Only when they clearly meant phones; "fix numbers stored as text" is the sheet fixer's.
                    if (words.Overlaps(new[] { "phone", "phones", "mobile", "contacts", "263" }))
                    {
                        return Say("I can't see a column of phone numbers on this sheet. Is there a header like \"Phone\" or \"Cell\"?");
                    }
                }
                else if (format)
                {
                    var (change, preview) = PhoneTools.PrepareFormat(data.Sheet, table, phone);
                    SheetEditor.Pending = change;
                    return Say(preview);
                }

                else
                {
                    return Say(PhoneTools.Check(table, phone));
                }
            }
        }

        // 3b. "Clear duplicate rows": only on explicit request (two identical sales can be real)
        if (words.Overlaps(new[] { "duplicate", "duplicates", "duplicated" }) &&
            words.Overlaps(new[] { "clear", "remove", "delete", "empty" }))
        {
            var (change, preview) = SheetFixer.PrepareAction(data.Sheet, data.Grid, "clear duplicate rows");
            SheetEditor.Pending = change;
            return Say(preview);
        }

        // 3b'. "Use the usual prices": only on explicit request (a different price may be a real discount)
        if (words.Overlaps(new[] { "usual", "normal", "standard" }) && words.Overlaps(new[] { "price", "prices" }))
        {
            var (change, preview) = SheetFixer.PrepareAction(data.Sheet, data.Grid, "use the usual prices");
            SheetEditor.Pending = change;
            return Say(preview);
        }

        // 3c. "Fix / correct / clean this sheet": fix what Check my sheet finds, after "yes"
        if (words.Overlaps(new[] { "fix", "correct", "repair", "clean", "tidy", "cleanup" }) &&
            (words.Count <= 3 || words.Overlaps(new[] { "sheet", "this", "mistakes", "mistake", "errors", "error", "everything",
                "it", "all", "data", "problems", "issues", "table", "text", "formulas", "spelling" })))
        {
            var (change, preview) = SheetFixer.Prepare(data.Sheet, data.Grid);
            SheetEditor.Pending = change;
            return Say(preview);
        }

        // 3d. Building in Excel: charts, summary sheets, lookups, calculated columns, total rows
        if (Builder.WantsChart(words) || Builder.WantsSummarySheet(words))
        {
            var (change, preview) = Builder.Summary(message, data.Sheet, table, chart: Builder.WantsChart(words));
            SheetEditor.Pending = change;
            return Say(preview);
        }

        if (Builder.WantsLookup(words))
        {
            var source = SheetsNamed(message, data.Sheet).FirstOrDefault(n => !string.Equals(n, data.Sheet, StringComparison.OrdinalIgnoreCase));
            if (source != null && SheetReader.ReadSheet(source) is { Grid: { } otherGrid })
            {
                var (change, preview) = Builder.Lookup(message, data.Sheet, table, source, new Table(otherGrid), Excel.ExcelFeatures.Level());
                SheetEditor.Pending = change;
                return Say(preview);
            }
        }

        if (Builder.WantsTotalRow(words))
        {
            var (change, preview) = Builder.TotalRow(data.Sheet, table);
            SheetEditor.Pending = change;
            return Say(preview);
        }

        if (words.Contains("add") && Builder.Column(message, data.Sheet, table) is { } column)
        {
            SheetEditor.Pending = column.Change;
            return Say(column.Message);
        }

        // 3e. "What if beer price goes to 3?" Shows the effect; changes nothing unless "yes".
        // Before edits, so "what if price for beer is 3" is never applied as an edit.
        if (Decisions.WhatIf(message, data.Sheet, table) is { } whatIf)
        {
            SheetEditor.Pending = whatIf.Change;
            return Say(whatIf.Message);
        }

        // 4. Edits
        var edit = EditCommands.TryHandle(message, data, table);
        if (edit != null)
        {
            return Say(edit);
        }

        // 4b. Teaching: "how do I use VLOOKUP?", "XLOOKUP vs VLOOKUP", "which functions should I know?"
        if (FunctionGuide.AsksForEssentials(message))
        {
            return Say(FunctionGuide.EssentialsList(Excel.ExcelFeatures.Level()));
        }

        if (FunctionGuide.IsAbout(message) && !System.Text.RegularExpressions.Regex.IsMatch(message, @"\b[A-Za-z]{1,3}\d{1,7}\b"))
        {
            return Say(FunctionGuide.Explain(message, Excel.ExcelFeatures.Level()));
        }

        // 4c. "Explain the formula in D6", "explain this formula", "what does D6 do?"
        var cellAsked = System.Text.RegularExpressions.Regex.Match(message, @"\b([A-Za-z]{1,3}\d{1,7})\b");
        var aboutFormula = words.Contains("explain") || words.Contains("formula") ||
                           (words.Contains("what") && words.Overlaps(new[] { "does", "means", "mean" }));
        if (aboutFormula && (cellAsked.Success || (words.Overlaps(new[] { "this", "selected" }) && words.Overlaps(new[] { "formula", "cell" }))))
        {
            var address = cellAsked.Success ? cellAsked.Groups[1].Value.ToUpperInvariant() : SheetReader.ActiveCellAddress();
            if (address == null)
            {
                return Say("Click the cell with the formula, then ask me again.");
            }

            var (row, col) = FormulaExplainer.Parse(address);
            var g = data.Grid;
            var r = row - g.FirstRow;
            var c = col - g.FirstColumn;
            var formula = r >= 0 && r < g.Rows && c >= 0 && c < g.Columns ? g.Formulas[r, c] : string.Empty;
            return Say(FormulaExplainer.Explain(address, formula, table, SheetChecker.Analyze(g)));
        }

        // 5. What is this sheet?
        if (words.Overlaps(new[] { "describe", "what", "explain" }) &&
            words.Overlaps(new[] { "sheet", "data", "this", "kind", "list", "columns" }) &&
            !words.Overlaps(new[] { "total", "sum", "average", "how", "many", "per", "by" }))
        {
            return Say(ColumnProfiler.Describe(data.Sheet, table, profiles));
        }

        // 6. Check my sheet
        if (words.Overlaps(new[] { "check", "mistake", "mistakes", "error", "errors", "wrong", "problem", "problems", "audit" }) && !words.Contains("stock"))
        {
            var result = Format(SheetChecker.CheckActiveSheet());
            return Say(phone != null
                ? result + "\n\nThere's a phone column too: say \"check phone numbers\" for a phone-specific check."
                : result);
        }

        // 6a. Decisions: "which branch needs attention?", "what should I reorder?"
        if (Decisions.AsksAttention(words) && Decisions.Attention(message, table) is { } attention)
        {
            return Say(attention);
        }

        if (Decisions.AsksReorder(words) && Decisions.Reorder(table) is { } reorder)
        {
            return Say(reorder);
        }

        // 6b. Stock variance: "check stock", "stock variance", "any stock missing?"
        if (words.Contains("stock") && words.Overlaps(new[] { "variance", "missing", "check", "count", "take", "loss", "losses", "short" }))
        {
            var stock = NumberChecks.StockVariance(table);
            return Say(stock == null
                ? "I can't see a stock sheet here: I need columns like Opening, Received, Sold and Closing (the count). If they're there, every item balances. ✅"
                : $"# {stock.Title}\n{stock.Detail.Replace("; ", "\n  ")}");
        }

        // 6c. Two sheets: "compare Cash with Sales", "reconcile cash and sales"
        var others = SheetsNamed(message, data.Sheet);
        var reconcileWords = words.Overlaps(new[] { "reconcile", "reconciliation", "match", "balance", "tally" });
        if ((reconcileWords || words.Overlaps(new[] { "compare", "vs", "versus", "against" })) && others.Count > 0)
        {
            var first = others.Count >= 2 ? others[0] : data.Sheet;
            var second = others.Count >= 2 ? others[1] : others[0];
            var a = first == data.Sheet ? data : SheetReader.ReadSheet(first);
            var b = SheetReader.ReadSheet(second);
            if (a.Grid == null || b.Grid == null)
            {
                return Say((a.Grid == null ? a.Note : b.Note) ?? "I couldn't read one of the sheets.");
            }

            return Say(Reconciler.Reconcile(a.Sheet, new Table(a.Grid), b.Sheet, new Table(b.Grid)));
        }

        if (reconcileWords && words.Overlaps(new[] { "with", "sheet", "sheets", "and" }))
        {
            return Say("Which sheet should I compare this one with? For example: \"compare with Cash\".");
        }

        // 6d. "This week vs last week", "compare Msasa and Avondale", "why did sales drop?"
        var comparison = Comparer.Handle(message, table);
        if (comparison != null)
        {
            return Say(comparison);
        }

        // 6e. "Summarise this sheet", "insights", "analyse this" (when no specific question is asked)
        if (words.Overlaps(new[] { "summarise", "summarize", "summary", "insights", "insight", "overview", "analyse", "analyze", "analysis", "highlights" }))
        {
            var specific = QueryEngine.Parse(message, table);
            if (specific == null || (specific.Filters.Count == 0 && specific.Measures.Count == 0 && specific.GroupBy == null && specific.Dates == null))
            {
                return Say(Insights.Summarise(data.Sheet, table, profiles, SheetChecker.Analyze(data.Grid).Count));
            }
        }

        // 7. Greetings
        if (words.Overlaps(new[] { "hi", "hello", "hey", "morning", "afternoon", "evening" }) && words.Count <= 4)
        {
            return Say(Greeting);
        }

        // 8. Calculations the sheet's own words can express
        var plan = QueryEngine.Parse(message, table);

        // 9. Follow-ups: "what about Avondale?" adjusts the last calculation on this sheet
        if (plan == null && _lastPlan != null && _lastSheet == data.Sheet)
        {
            plan = QueryEngine.ParseFollowUp(message, table, _lastPlan);
        }

        if (plan != null)
        {
            _lastPlan = plan;
            _lastSheet = data.Sheet;
            return Say(QueryEngine.Answer(plan, table));
        }

        // 10. Everything else: ask the AI brain (in the background; Excel stays responsive)
        var lastPlan = _lastSheet == data.Sheet ? _lastPlan : null;
        return new AssistantResult(null, new BrainJob(message, data.Sheet, table, profiles, History.ToList(), lastPlan));
    }

    private static AssistantResult Say(string text) => new(text);

    /// <summary>Other sheets of this workbook named in the message, in the order they're mentioned.</summary>
    private static List<string> SheetsNamed(string message, string active)
    {
        var text = SheetLanguage.Normalize(message);
        IReadOnlyList<string> names;
        try
        {
            names = SheetReader.SheetNames();
        }
        catch (Exception)
        {
            return new List<string>();
        }

        var found = names
            .Select(n => (Name: n, At: text.IndexOf(SheetLanguage.Normalize(n), StringComparison.Ordinal)))
            .Where(x => x.At >= 0)
            .OrderBy(x => x.At).Select(x => x.Name).ToList();
        return found.Count == 1 && string.Equals(found[0], active, StringComparison.OrdinalIgnoreCase) ? new List<string>() : found;
    }

    private static string Format(CheckResult result)
    {
        if (result.Note != null)
        {
            return result.Note;
        }

        var size = $"{result.Rows:N0} rows × {result.Columns:N0} columns on \"{result.Sheet}\"";
        if (result.Issues.Count == 0)
        {
            return $"✅ I checked {size} and found none of the common mistakes.";
        }

        var text = new StringBuilder($"# {result.Issues.Count} thing(s) worth a look\n> Checked {size}\n");
        var fixable = SheetFixer.CountFixable(result.Issues);
        foreach (var issue in result.Issues)
        {
            var mark = issue.Severity >= 3 ? "⚠" : "•";
            var more = issue.CellCount > issue.Cells.Count ? $" … +{issue.CellCount - issue.Cells.Count} more" : string.Empty;
            text.AppendLine()
                .AppendLine($"{mark} {issue.Title}")
                .AppendLine($"   {issue.Detail}")
                .AppendLine($"   Where: {string.Join(", ", issue.Cells)}{more}");
        }

        if (fixable > 0)
        {
            text.AppendLine().Append($"> I can fix {fixable} of these cells for you: say \"fix my sheet\" to see exactly what I'd change.");
        }

        return text.ToString().TrimEnd();
    }

    private static HashSet<string> Words(string message) =>
        new(message.ToLowerInvariant()
                .Split(message.Where(ch => !char.IsLetterOrDigit(ch) && ch != '\'').Distinct().ToArray(), StringSplitOptions.RemoveEmptyEntries),
            StringComparer.Ordinal);
}
