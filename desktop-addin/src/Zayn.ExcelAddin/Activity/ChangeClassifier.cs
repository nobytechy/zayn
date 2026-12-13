using System;
using System.Collections.Generic;
using System.Linq;

namespace Zayn.ExcelAddin.Activity;

/// <summary>One cell's content: its value and its formula (for constants Excel returns the value as the formula).</summary>
internal sealed record CellState(string Value, string Formula)
{
    public static readonly CellState Blank = new(string.Empty, string.Empty);

    public bool IsBlank => Value.Length == 0 && Formula.Length == 0;

    public bool IsFormula => Formula.StartsWith("=", StringComparison.Ordinal);

    /// <summary>What a person would recognise: the formula for formula cells, else the value.</summary>
    public string Shown => IsFormula ? Formula : Value;

    /// <summary>Rebuilds a state from what the journal stores (the shown text + whether it's a formula).</summary>
    public static CellState FromShown(string shown, bool isFormula) =>
        shown.Length == 0 ? Blank : isFormula ? new CellState(string.Empty, shown) : new CellState(shown, shown);
}

/// <summary>Everything that happened to one cell in a session: where it started, every value it had.</summary>
internal sealed record CellStory(
    string Sheet,
    string Address,
    string Header,
    string RowLabel,
    CellState Initial,
    IReadOnlyList<CellState> Values,
    bool ViaZayn)
{
    public CellState Final => Values.Count > 0 ? Values[Values.Count - 1] : Initial;
}

/// <summary>The classified result of a session.</summary>
internal sealed record Classified(List<Finding> Findings, int NewEntries, int TemporaryEntries);

/// <summary>
/// Turns what happened to cells into findings with a risk score. Used by live sessions AND by
/// crash recovery (rebuilding a report from the journal), so both judge things identically.
/// </summary>
internal static class ChangeClassifier
{
    private const int WorkdayStartHour = 6;
    private const int WorkdayEndHour = 20;

    // Column headers containing these words get extra weight: changes there move money.
    private static readonly string[] MoneyWords =
    {
        "salary", "salaries", "pay", "wage", "net", "gross", "cash", "amount", "total", "balance",
        "price", "cost", "rate", "bank", "account", "deduction", "allowance", "bonus", "commission",
        "payment", "paid", "owed", "debt", "loan", "stock", "qty", "quantity", "value", "sales",
        "revenue", "expense", "float", "till", "banked", "variance",
    };

    /// <param name="stories">Every cell touched.</param>
    /// <param name="other">Findings that aren't about single cells (rows deleted, sheets removed…).</param>
    public static Classified Classify(IEnumerable<CellStory> stories, IEnumerable<Finding> other,
        DateTimeOffset openedAt, DateTimeOffset closedAt)
    {
        var findings = new List<Finding>(other);
        int newEntries = 0, temporaryEntries = 0;

        foreach (var h in stories)
        {
            var initial = h.Initial;
            var final = h.Final;

            if (initial.IsBlank)
            {
                // Filling an empty cell is ordinary data entry, never a finding.
                if (!final.IsBlank)
                {
                    newEntries++;
                }
                else if (h.Values.Any(v => !v.IsBlank))
                {
                    temporaryEntries++;
                }

                continue;
            }

            if (final == initial)
            {
                var middle = h.Values.FirstOrDefault(v => v != initial);
                if (middle != null)
                {
                    findings.Add(Make(h, FindingKind.ChangedBack, initial.Shown, middle.Shown, 5));
                }

                continue;
            }

            if (initial.IsFormula && !final.IsFormula && !final.IsBlank)
            {
                findings.Add(Make(h, FindingKind.FormulaOverwritten, initial.Formula, final.Value, 5));
            }
            else if (final.IsBlank)
            {
                findings.Add(Make(h, FindingKind.Cleared, initial.Shown, string.Empty, 2));
            }
            else if (initial.IsFormula && final.IsFormula)
            {
                findings.Add(Make(h, FindingKind.FormulaEdited, initial.Formula, final.Formula, 3));
            }
            else
            {
                findings.Add(Make(h, FindingKind.Modified, initial.Shown, final.Shown, 2));
            }
        }

        if (OutsideWorkHours(openedAt) || OutsideWorkHours(closedAt))
        {
            findings = findings.Select(f => f with { Risk = f.Risk + 1 }).ToList();
        }

        return new Classified(findings.OrderByDescending(f => f.Risk).ToList(), newEntries, temporaryEntries);
    }

    /// <summary>Risk for a changed value under this header: money columns and big jumps weigh more.</summary>
    public static int Weigh(FindingKind kind, string header, string before, string after, int baseRisk)
    {
        var risk = baseRisk;
        if (IsMoneyHeader(header))
        {
            risk += 2;
        }

        if ((kind == FindingKind.Modified || kind == FindingKind.ChangedOutside) &&
            Finding.PercentChange(before, after) is double pct && Math.Abs(pct) >= 20)
        {
            risk += 2;
        }

        return risk;
    }

    public static bool IsMoneyHeader(string header)
    {
        var h = header.ToLowerInvariant();
        return h.Length > 0 && MoneyWords.Any(h.Contains);
    }

    private static Finding Make(CellStory h, FindingKind kind, string before, string after, int baseRisk) =>
        new(kind, h.Sheet, h.Address, h.Header, h.RowLabel, before, after,
            Weigh(kind, h.Header, before, after, baseRisk), h.ViaZayn);

    private static bool OutsideWorkHours(DateTimeOffset time) =>
        time.Hour < WorkdayStartHour || time.Hour >= WorkdayEndHour;
}
