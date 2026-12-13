using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace Zayn.ExcelAddin.Smart;

/// <summary>
/// Decides how to answer a chat message. Today: built-in skills that run locally.
/// Next step: everything else goes to the AI brain on our backend.
/// </summary>
/// <remarks>
/// Design rule for the whole assistant: the AI may decide WHAT to do, but numbers are always
/// calculated by Zayn's own code or by Excel, never "remembered" by an AI. That's how answers
/// stay exact, and why built-in skills like Check my sheet need no AI at all.
/// </remarks>
internal static class Assistant
{
    public const string Greeting =
        "Hi, I'm Zayn. I work on the sheet you have open.\n\n" +
        "Try: \"check my sheet\", \"what's the total\", \"total sales per branch\", " +
        "\"breakdown for Msasa sales\" or \"top 3 products\".";

    /// <summary>Main thread only (skills read Excel).</summary>
    public static string Reply(string message)
    {
        var words = Words(message);

        if (words.Overlaps(new[] { "check", "mistake", "mistakes", "error", "errors", "wrong", "problem", "problems", "audit" }))
        {
            return Format(SheetChecker.CheckActiveSheet());
        }

        if (words.Overlaps(new[] { "hi", "hello", "hey", "morning", "afternoon", "evening" }) && words.Count <= 4)
        {
            return Greeting;
        }

        // Calculations: our simple reader turns the question into a plan; the engine runs it.
        var data = SheetReader.ReadActiveSheet();
        if (data.Grid == null)
        {
            return data.Note ?? "I couldn't read this sheet.";
        }

        var table = new Table(data.Grid);
        var plan = QueryEngine.Parse(message, table);
        if (plan != null)
        {
            return QueryEngine.Answer(plan, table);
        }

        return "I didn't catch that one yet. I can:\n" +
               "  • check this sheet for mistakes: \"check my sheet\"\n" +
               "  • calculate: \"total\", \"average price\", \"total sales per branch\", \"how many rows\"\n" +
               "  • filter and split using the sheet's own words: \"breakdown for Msasa sales\", \"beer sales by branch\", \"top 3 products\"\n\n" +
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
                .Split(message.Where(ch => !char.IsLetterOrDigit(ch)).Distinct().ToArray(), StringSplitOptions.RemoveEmptyEntries),
            StringComparer.Ordinal);
}
