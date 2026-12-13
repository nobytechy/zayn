using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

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
internal static class Assistant
{
    public const string Greeting =
        "Hi, I'm Zayn. I work on the sheet you have open.\n\n" +
        "Try: \"what is this sheet?\", \"check my sheet\", \"breakdown for Msasa sales\", " +
        "\"change A3 to 300\" or \"format numbers to 263\".";

    // Only unmistakable words count as "yes": "how do I…" must never apply a pending change.
    private static readonly string[] Yes = { "yes", "yeah", "yep", "ok", "okay", "sure", "apply", "proceed", "confirm" };
    private static readonly string[] No = { "no", "nope", "cancel", "stop", "dont", "don't", "leave" };

    /// <summary>Main thread only (skills read and write Excel).</summary>
    public static string Reply(string message)
    {
        var words = Words(message);

        // 1. Answer to "Reply yes or no"?
        if (SheetEditor.Pending is { } pending)
        {
            if (words.Count <= 4 && words.Overlaps(Yes))
            {
                return SheetEditor.Apply(pending);
            }

            SheetEditor.Pending = null;   // anything else means the user moved on
            if (words.Count <= 4 && words.Overlaps(No))
            {
                return "OK, I left everything as it was.";
            }
        }

        // 2. Undo
        if (words.Contains("undo") && words.Count <= 4)
        {
            return SheetEditor.Undo();
        }

        var data = SheetReader.ReadActiveSheet();
        if (data.Grid == null)
        {
            return data.Note ?? "I couldn't read this sheet.";
        }

        var table = new Table(data.Grid);

        var profiles = ColumnProfiler.Profile(table);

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
                    return "I can't see a column of phone numbers on this sheet. Is there a header like \"Phone\" or \"Cell\"?";
                }

                if (format)
                {
                    var (change, preview) = PhoneTools.PrepareFormat(data.Sheet, table, phone);
                    SheetEditor.Pending = change;
                    return preview;
                }

                return PhoneTools.Check(table, phone);
            }
        }

        // 4. Edits
        var edit = EditCommands.TryHandle(message, data, table);
        if (edit != null)
        {
            return edit;
        }

        // 5. What is this sheet?
        if (words.Overlaps(new[] { "describe", "what", "explain" }) &&
            words.Overlaps(new[] { "sheet", "data", "this", "kind", "list", "columns" }) &&
            !words.Overlaps(new[] { "total", "sum", "average", "how", "many", "per", "by" }))
        {
            return ColumnProfiler.Describe(data.Sheet, table, profiles);
        }

        // 6. Check my sheet
        if (words.Overlaps(new[] { "check", "mistake", "mistakes", "error", "errors", "wrong", "problem", "problems", "audit" }))
        {
            var result = Format(SheetChecker.CheckActiveSheet());
            return phone != null
                ? result + "\n\nThere's a phone column too: say \"check phone numbers\" for a phone-specific check."
                : result;
        }

        // 7. Greetings
        if (words.Overlaps(new[] { "hi", "hello", "hey", "morning", "afternoon", "evening" }) && words.Count <= 4)
        {
            return Greeting;
        }

        // 8. Calculations
        var plan = QueryEngine.Parse(message, table);
        if (plan != null)
        {
            return QueryEngine.Answer(plan, table);
        }

        return "I didn't catch that one yet. I can:\n" +
               "  • describe this sheet: \"what is this sheet?\"\n" +
               "  • find mistakes: \"check my sheet\", \"check phone numbers\"\n" +
               "  • calculate: \"total sales per branch\", \"breakdown for Msasa sales\", \"top 3 products\"\n" +
               "  • change cells: \"change A3 to 300\", \"change 50 to 3.5\", \"format numbers to 263\", \"undo\"\n\n" +
               "Harder questions will work once my AI brain is connected.";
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

        var text = new StringBuilder($"I checked {size} and found {result.Issues.Count} thing(s) worth a look:\n");
        foreach (var issue in result.Issues)
        {
            var mark = issue.Severity >= 3 ? "⚠" : "•";
            var more = issue.CellCount > issue.Cells.Count ? $" … +{issue.CellCount - issue.Cells.Count} more" : string.Empty;
            text.AppendLine()
                .AppendLine($"{mark} {issue.Title}")
                .AppendLine($"   {issue.Detail}")
                .AppendLine($"   Where: {string.Join(", ", issue.Cells)}{more}");
        }

        return text.ToString().TrimEnd();
    }

    private static HashSet<string> Words(string message) =>
        new(message.ToLowerInvariant()
                .Split(message.Where(ch => !char.IsLetterOrDigit(ch) && ch != '\'').Distinct().ToArray(), StringSplitOptions.RemoveEmptyEntries),
            StringComparer.Ordinal);
}
