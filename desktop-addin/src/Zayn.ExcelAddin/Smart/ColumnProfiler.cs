using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace Zayn.ExcelAddin.Smart;

internal enum ColumnKind
{
    Empty,
    Phone,
    Email,
    Money,
    Quantity,
    Percent,
    Date,
    Id,
    Category,
    Name,
    Text,
    Number,
}

internal sealed record ColumnProfile(int Column, string Name, ColumnKind Kind, int Filled, int Distinct);

/// <summary>
/// Works out what each column MEANS (phone number, money, date, category…) and what kind of
/// sheet this is (phone list, sales, payroll…). Every smart feature builds on this: phone tools
/// need to find the phone column, insights need to know which column is money, and so on.
/// </summary>
/// <remarks>
/// Two signals, header first then contents:
/// - Header words are strong hints ("Phone", "Amount", "Date").
/// - Contents decide when the header is vague: 10-digit values starting 07 are phones whatever
///   the header says; text with few distinct values is a category (branches, products).
/// Fast: one pass over at most 100,000 cells, no AI.
/// </remarks>
internal static class ColumnProfiler
{
    private static readonly (ColumnKind Kind, string[] Words)[] HeaderHints =
    {
        (ColumnKind.Phone, new[] { "phone", "cell", "mobile", "tel", "telephone", "whatsapp", "contact", "msisdn" }),
        (ColumnKind.Email, new[] { "email", "mail" }),
        (ColumnKind.Date, new[] { "date", "day", "dob", "when" }),
        (ColumnKind.Percent, new[] { "percent", "percentage", "%", "margin", "rate" }),
        (ColumnKind.Money, new[] { "price", "cost", "amount", "sales", "total", "salary", "pay", "gross", "net", "value", "revenue", "balance", "cash", "profit", "expense", "income", "deduction", "deductions" }),
        (ColumnKind.Quantity, new[] { "qty", "quantity", "units", "stock", "count", "pcs", "items" }),
        (ColumnKind.Id, new[] { "id", "code", "ref", "reference", "sku", "account", "acc", "invoice" }),
        (ColumnKind.Name, new[] { "name", "employee", "customer", "client", "staff", "supplier" }),
    };

    private static readonly Regex Email = new(@"^[^@\s]+@[^@\s]+\.[^@\s]+$", RegexOptions.Compiled);

    public static IReadOnlyList<ColumnProfile> Profile(Table table)
    {
        var profiles = new List<ColumnProfile>();
        for (var c = 0; c < table.Grid.Columns; c++)
        {
            var cells = table.DataRows.Where(r => !table.Grid.IsEmpty(r, c)).ToList();

            // Numbers are counted as numbers; turning 50,000 of them into text just to count them is slow.
            var distinct = table.IsNumeric(c)
                ? cells.Select(r => table.Grid.Values[r, c]).Distinct().Count()
                : cells.Select(r => table.Text(r, c)).Distinct(StringComparer.OrdinalIgnoreCase).Count();
            profiles.Add(new ColumnProfile(c, table.Names[c], Classify(table, c, cells, distinct), cells.Count, distinct));
        }

        return profiles;
    }

    private static ColumnKind Classify(Table table, int c, List<int> cells, int distinct)
    {
        if (cells.Count == 0)
        {
            return ColumnKind.Empty;
        }

        var headerWords = Regex.Split(table.Names[c].ToLowerInvariant(), @"[^\p{L}\p{N}%]+").Where(w => w.Length > 0).ToList();
        ColumnKind? hint = null;
        foreach (var (kind, words) in HeaderHints)
        {
            if (headerWords.Any(w => words.Contains(w)))
            {
                hint = kind;
                break;
            }
        }

        // Content evidence, which can overrule or confirm the header. A number can only be a phone
        // number when it has 9+ digits (263772123456 typed as a number); only those are read as text.
        var phoneLike = cells.Count(r => table.Grid.Values[r, c] switch
        {
            string s => PhoneTools.LooksLikePhone(s),
            double d => d >= 1e8 && d < 1e15 && d % 1 == 0 && PhoneTools.LooksLikePhone(table.Text(r, c)),
            _ => false,
        });
        if (phoneLike >= 0.7 * cells.Count && (hint == null || hint == ColumnKind.Phone || hint == ColumnKind.Id))
        {
            return ColumnKind.Phone;
        }

        if (hint == ColumnKind.Phone && phoneLike >= 0.4 * cells.Count)
        {
            return ColumnKind.Phone;   // a messy phone column: the header is clear, contents need fixing
        }

        if (cells.Count(r => table.Grid.Values[r, c] is string s && s.IndexOf('@') > 0 && Email.IsMatch(s)) >= 0.7 * cells.Count)
        {
            return ColumnKind.Email;
        }

        var numeric = table.IsNumeric(c);
        if (hint is ColumnKind.Money or ColumnKind.Quantity or ColumnKind.Percent or ColumnKind.Date or ColumnKind.Id && numeric)
        {
            return hint.Value;
        }

        if (hint == ColumnKind.Name && !numeric)
        {
            return ColumnKind.Name;
        }

        if (numeric)
        {
            return hint == ColumnKind.Id ? ColumnKind.Id : ColumnKind.Number;
        }

        // Text: few repeated values = category (Branch, Product); mostly unique = names or free text.
        if (distinct >= 2 && distinct <= Math.Max(2, 0.5 * cells.Count) && distinct <= 50)
        {
            return ColumnKind.Category;
        }

        return hint == ColumnKind.Id ? ColumnKind.Id : LooksLikeNames(cells.Select(r => table.Text(r, c)).ToList()) ? ColumnKind.Name : ColumnKind.Text;
    }

    private static bool LooksLikeNames(List<string> texts)
    {
        var sample = texts.Take(50).ToList();
        return sample.Count(t => t.Length > 0 && t.Length <= 40 && t.Split(' ').Length <= 4 && char.IsUpper(t[0])) >= 0.7 * sample.Count;
    }

    /// <summary>"This looks like a sales list: 40 rows. Columns: …" for "what is this sheet?".</summary>
    public static string Describe(string sheet, Table table, IReadOnlyList<ColumnProfile> profiles)
    {
        var used = profiles.Where(p => p.Kind != ColumnKind.Empty).ToList();
        if (used.Count == 0)
        {
            return $"\"{sheet}\" is empty.";
        }

        var rows = table.DataRows.Count(r => used.Any(p => !table.Grid.IsEmpty(r, p.Column)));
        var text = new StringBuilder()
            .AppendLine($"# \"{sheet}\" looks like {SheetKind(used)}")
            .AppendLine($"> {rows:N0} rows")
            .AppendLine();

        foreach (var p in used)
        {
            var detail = p.Kind == ColumnKind.Category ? $"{p.Distinct} different values" : $"{p.Filled:N0} filled";
            text.AppendLine($"  • {p.Name}: {KindName(p.Kind)} ({detail})");
        }

        var hints = Suggestions(used).ToList();
        if (hints.Count > 0)
        {
            text.AppendLine().AppendLine("# You could ask").Append(string.Join("\n", hints.Select(h => "• " + h)));
        }

        return text.ToString().TrimEnd();
    }

    private static string SheetKind(List<ColumnProfile> p)
    {
        bool Has(ColumnKind k) => p.Any(x => x.Kind == k);
        bool Named(params string[] words) => p.Any(x => words.Any(w => x.Name.IndexOf(w, StringComparison.OrdinalIgnoreCase) >= 0));

        if (Has(ColumnKind.Phone) && p.Count(x => x.Kind is ColumnKind.Money or ColumnKind.Quantity) == 0)
        {
            return "a phone / contact list";
        }

        if (Named("salary", "gross", "net pay", "deduction"))
        {
            return "a payroll / salary sheet";
        }

        if (Has(ColumnKind.Money) && Has(ColumnKind.Category) && (Has(ColumnKind.Quantity) || Has(ColumnKind.Date)))
        {
            return "a sales / transactions list";
        }

        if (Named("price") && !Has(ColumnKind.Date))
        {
            return "a price list";
        }

        if (Has(ColumnKind.Quantity) && !Has(ColumnKind.Money))
        {
            return "a stock / quantity list";
        }

        if (Has(ColumnKind.Money))
        {
            return "a money / amounts list";
        }

        return "a general list";
    }

    private static IEnumerable<string> Suggestions(List<ColumnProfile> p)
    {
        var category = p.FirstOrDefault(x => x.Kind == ColumnKind.Category);
        var money = p.FirstOrDefault(x => x.Kind == ColumnKind.Money);

        if (p.Any(x => x.Kind == ColumnKind.Phone))
        {
            yield return "\"check phone numbers\"";
            yield return "\"format numbers to 263\"";
        }

        if (money != null && category != null)
        {
            yield return $"\"total {money.Name.ToLowerInvariant()} per {category.Name.ToLowerInvariant()}\"";
        }

        yield return "\"check my sheet\"";
    }

    private static string KindName(ColumnKind kind) => kind switch
    {
        ColumnKind.Phone => "phone numbers",
        ColumnKind.Email => "email addresses",
        ColumnKind.Money => "money",
        ColumnKind.Quantity => "quantities",
        ColumnKind.Percent => "percentages / rates",
        ColumnKind.Date => "dates",
        ColumnKind.Id => "codes / IDs",
        ColumnKind.Category => "categories",
        ColumnKind.Name => "names",
        ColumnKind.Number => "numbers",
        _ => "text",
    };
}
