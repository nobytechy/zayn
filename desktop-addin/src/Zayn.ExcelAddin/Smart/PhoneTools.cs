using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace Zayn.ExcelAddin.Smart;

/// <summary>
/// Zimbabwe phone numbers: find wrong and repeated ones, and convert all to 263 format.
/// </summary>
/// <remarks>
/// How numbers really look in client sheets, and what we do with each:
///   0772 123 456      → 263772123456   (local format)
///   +263 77 212 3456  → 263772123456   (international with + and spaces)
///   00263772123456    → 263772123456   (international dialling prefix)
///   2630772123456     → 263772123456   (common mistake: 0 kept after 263)
///   772123456         → 263772123456   (Excel stored it as a number and DROPPED THE 0)
///   0772 12345        → wrong length
///   07721234S6        → contains letters
/// Results are written as TEXT. As a number, 263772123456 shows as 2.63772E+11 in Excel.
/// </remarks>
internal static class PhoneTools
{
    private const string Country = "263";
    private const int LocalDigits = 9;   // digits after the leading 0 / after 263

    private static readonly Regex AllowedCharacters = new(@"^[\d\s+\-().]+$", RegexOptions.Compiled);

    public static bool LooksLikePhone(string raw)
    {
        if (raw.Length == 0 || !AllowedCharacters.IsMatch(raw))
        {
            return false;
        }

        var digits = raw.Count(char.IsDigit);
        return digits is >= 9 and <= 14;
    }

    /// <returns>The number in 263 format, or null plus the reason it can't be converted.</returns>
    public static (string? Number, string? Problem) Normalize(string raw)
    {
        var text = raw.Trim();
        if (text.Length == 0)
        {
            return (null, "empty");
        }

        if (!AllowedCharacters.IsMatch(text))
        {
            return (null, "contains letters or symbols");
        }

        var digits = new string(text.Where(char.IsDigit).ToArray());
        if (digits.StartsWith("00", System.StringComparison.Ordinal))
        {
            digits = digits.Substring(2);
        }

        string local;
        if (digits.StartsWith(Country, System.StringComparison.Ordinal))
        {
            local = digits.Substring(Country.Length);
            if (local.StartsWith("0", System.StringComparison.Ordinal))
            {
                local = local.Substring(1);
            }
        }
        else if (digits.StartsWith("0", System.StringComparison.Ordinal))
        {
            local = digits.Substring(1);
        }
        else if (digits.Length == LocalDigits)
        {
            local = digits;   // Excel dropped the leading 0
        }
        else
        {
            return (null, digits.Length > 12 ? "too long, or not a Zimbabwe number" : "not a Zimbabwe number");
        }

        if (local.Length != LocalDigits)
        {
            return (null, local.Length < LocalDigits ? "too short" : "too long");
        }

        return (Country + local, null);
    }

    public static string Check(Table table, ColumnProfile column)
    {
        var rows = table.DataRows.Where(r => !table.Grid.IsEmpty(r, column.Column)).ToList();
        var bad = new List<(int Row, string Raw, string Problem)>();
        var normalized = new Dictionary<string, List<int>>();
        var needsFormatting = 0;

        foreach (var r in rows)
        {
            var raw = table.Text(r, column.Column);
            var (number, problem) = Normalize(raw);
            if (number == null)
            {
                bad.Add((r, raw, problem!));
                continue;
            }

            if (number != raw)
            {
                needsFormatting++;
            }

            if (!normalized.TryGetValue(number, out var list))
            {
                normalized[number] = list = new List<int>();
            }

            list.Add(r);
        }

        var repeated = normalized.Where(x => x.Value.Count > 1).OrderByDescending(x => x.Value.Count).ToList();
        var valid = rows.Count - bad.Count;
        var excelRow = table.Grid.FirstRow;

        var text = new StringBuilder($"I checked {rows.Count:N0} numbers in \"{column.Name}\":\n");
        text.AppendLine($"  ✅ {valid:N0} valid");

        if (bad.Count > 0)
        {
            text.AppendLine($"  ⚠ {bad.Count} wrong:");
            foreach (var b in bad.Take(10))
            {
                text.AppendLine($"     row {excelRow + b.Row}: {b.Raw} ({b.Problem})");
            }

            if (bad.Count > 10)
            {
                text.AppendLine($"     … and {bad.Count - 10} more");
            }
        }

        if (repeated.Count > 0)
        {
            text.AppendLine($"  ⚠ {repeated.Count} number(s) appear more than once:");
            foreach (var x in repeated.Take(10))
            {
                text.AppendLine($"     {x.Key}: rows {string.Join(", ", x.Value.Select(r => excelRow + r))}");
            }
        }

        if (needsFormatting > 0)
        {
            text.AppendLine().Append($"{needsFormatting:N0} valid number(s) aren't in 263 format yet. Say \"format numbers to 263\" and I'll fix them.");
        }

        return text.ToString().TrimEnd();
    }

    /// <summary>Builds (but doesn't apply) the change that converts every valid number to 263 format.</summary>
    public static (PendingChange? Change, string Message) PrepareFormat(string sheet, Table table, ColumnProfile column)
    {
        var edits = new List<CellEdit>();
        var examples = new List<string>();
        var cannot = 0;

        foreach (var r in table.DataRows.Where(r => !table.Grid.IsEmpty(r, column.Column)))
        {
            if (table.Grid.IsFormula(r, column.Column))
            {
                continue;   // never overwrite formulas in a bulk tidy-up
            }

            var raw = table.Text(r, column.Column);
            var (number, _) = Normalize(raw);
            if (number == null)
            {
                cannot++;
                continue;
            }

            var storedAsNumber = table.Grid.Values[r, column.Column] is double;
            if (number == raw && !storedAsNumber)
            {
                continue;   // already correct, as text
            }

            edits.Add(new CellEdit(table.Grid.FirstRow + r, table.Grid.FirstColumn + column.Column, number, AsText: true));
            if (examples.Count < 3)
            {
                examples.Add($"{raw} → {number}");
            }
        }

        if (edits.Count == 0)
        {
            return (null, cannot == 0
                ? $"All numbers in \"{column.Name}\" are already in 263 format. ✅"
                : $"Nothing I can convert. {cannot} number(s) are wrong and need checking by a person: say \"check phone numbers\" to list them.");
        }

        var message = new StringBuilder($"I'll convert {edits.Count:N0} number(s) in \"{column.Name}\" to 263 format, for example:\n");
        foreach (var e in examples)
        {
            message.AppendLine($"  {e}");
        }

        if (cannot > 0)
        {
            message.AppendLine($"{cannot} wrong number(s) will be left as they are.");
        }

        message.Append("\nReply \"yes\" to apply, or \"no\" to cancel.");
        return (new PendingChange(sheet, $"Format {edits.Count} phone numbers to 263", edits), message.ToString());
    }
}
