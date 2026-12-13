using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;

namespace Zayn.ExcelAddin.Activity;

public enum FindingKind
{
    /// <summary>A cell that already had a value now has a different value.</summary>
    Modified,

    /// <summary>A cell that had a value was emptied.</summary>
    Cleared,

    /// <summary>A formula was replaced by a typed value: the classic fake total.</summary>
    FormulaOverwritten,

    /// <summary>A formula was edited (e.g. its range shortened to skip rows).</summary>
    FormulaEdited,

    /// <summary>Changed, then put back as it was: e.g. altered, printed, restored.</summary>
    ChangedBack,

    /// <summary>A block of existing data was overwritten or cleared in one go.</summary>
    BulkChange,

    /// <summary>Whole rows or columns were inserted or deleted.</summary>
    RowsOrColumns,

    /// <summary>A sheet that existed when the workbook opened is gone.</summary>
    SheetRemoved,

    /// <summary>The file was changed while Zayn wasn't watching (another PC, phone, add-in off…).</summary>
    ChangedOutside,

    /// <summary>A sheet disappeared while Zayn wasn't watching.</summary>
    SheetRemovedOutside,

    /// <summary>Excel ended without Zayn closing the session (crash, power cut, killed in Task Manager).</summary>
    ClosedAbnormally,

    /// <summary>Zayn's own record of this file was edited: someone tried to hide an outside change.</summary>
    RecordTampered,

    /// <summary>"Save As": the workbook now continues under a new name. The original stays as it was.</summary>
    SavedAs,

    /// <summary>A copy of a workbook Zayn knows, opened for the first time.</summary>
    CopyOf,
}

public enum ReportLevel
{
    /// <summary>Nothing worth an owner's attention (e.g. only new data entry).</summary>
    Info,

    /// <summary>Existing data was changed. Worth a look.</summary>
    Review,

    /// <summary>A pattern that commonly hides losses. Look now.</summary>
    Alert,
}

/// <summary>
/// One thing worth reporting, described in business terms: "Net Pay for John Moyo", not "C14".
/// </summary>
public sealed record Finding(
    FindingKind Kind,
    string Sheet,
    string Address,
    string Header,
    string RowLabel,
    string Before,
    string After,
    int Risk,
    bool ViaZayn = false)
{
    /// <summary>"Net Pay for John Moyo" when we know the context, otherwise "Salaries!C14".</summary>
    public string What =>
        Header.Length > 0 && RowLabel.Length > 0 ? $"{Header} for \"{RowLabel}\""
        : Header.Length > 0 ? $"{Header} ({Sheet}!{Address})"
        : RowLabel.Length > 0 ? $"\"{RowLabel}\" ({Sheet}!{Address})"
        : $"{Sheet}!{Address}";

    /// <summary>
    /// Changes made by asking Zayn are still reported, and marked as such. A clerk must not be
    /// able to use the chat itself to change salaries unnoticed.
    /// </summary>
    public string Describe() => DescribeChange() + (ViaZayn ? "  (done through the Zayn chat)" : string.Empty);

    private string DescribeChange() => Kind switch
    {
        FindingKind.Modified => $"{What}: {Before} → {After}{PercentText()}",
        FindingKind.Cleared => $"{What}: {Before} → (deleted)",
        FindingKind.FormulaOverwritten => $"{What}: formula {Before} replaced by typed {After}",
        FindingKind.FormulaEdited => $"{What}: formula {Before} → {After}",
        FindingKind.ChangedBack => $"{What}: changed to {After}, then back to {Before}",
        FindingKind.BulkChange => $"{Sheet}!{Address}: {After}",
        FindingKind.RowsOrColumns => $"{Sheet}!{Address}: rows/columns inserted or deleted",
        FindingKind.SheetRemoved => $"Sheet \"{Sheet}\" was deleted",
        FindingKind.ChangedOutside when After.Length == 0 => $"{What}: {Before} → (deleted) while Zayn wasn't watching",
        FindingKind.ChangedOutside when Before.Length == 0 => $"{What}: {After} added while Zayn wasn't watching",
        FindingKind.ChangedOutside => $"{What}: {Before} → {After}{PercentText()} while Zayn wasn't watching",
        FindingKind.SheetRemovedOutside => $"Sheet \"{Sheet}\" was deleted while Zayn wasn't watching",
        FindingKind.ClosedAbnormally => "Excel closed without Zayn (crash, power cut, or forced closed in Task Manager). " +
                                        "Zayn rebuilt this report from its journal.",
        FindingKind.RecordTampered => $"Zayn's record of this file was edited: {After}",
        FindingKind.SavedAs => $"Saved as a new file: {Before} → {After} (the original keeps the old contents)",
        FindingKind.CopyOf => $"This file is a copy of {Before}",
        _ => $"{What}: {Before} → {After}",
    };

    private string PercentText()
    {
        var pct = PercentChange(Before, After);
        return pct == null ? string.Empty : $"  ({pct.Value:+0;-0}%)";
    }

    internal static double? PercentChange(string before, string after)
    {
        if (double.TryParse(before, NumberStyles.Float, CultureInfo.InvariantCulture, out var b) &&
            double.TryParse(after, NumberStyles.Float, CultureInfo.InvariantCulture, out var a) &&
            b != 0)
        {
            return (a - b) / Math.Abs(b) * 100;
        }

        return null;
    }
}

/// <summary>
/// What happened in one workbook between opening and closing it, summarised for the owner.
/// </summary>
public sealed record SessionReport(
    ReportLevel Level,
    string Workbook,
    string? Folder,
    DateTimeOffset OpenedAt,
    DateTimeOffset ClosedAt,
    string User,
    string Machine,
    string SaveStatus,
    int NewEntries,
    int TemporaryEntries,
    int UntrackedCells,
    int FindingsTotal,
    IReadOnlyList<Finding> Findings,
    string? WorkbookId = null)
{
    public string ToText()
    {
        var icon = Level switch { ReportLevel.Alert => "🔴", ReportLevel.Review => "🟠", _ => "🟢" };
        var headline = Level switch
        {
            ReportLevel.Alert => "Alert: look at this now",
            ReportLevel.Review => "Review recommended",
            _ => "Nothing to report",
        };

        var text = new StringBuilder()
            .AppendLine($"{icon} {Workbook} — {headline}")
            .AppendLine($"Opened {OpenedAt:dd MMM HH:mm}, closed {ClosedAt:HH:mm} · {User} on {Machine} · {SaveStatus}")
            .AppendLine();

        if (Findings.Count > 0)
        {
            var existing = FindingsTotal == 1 ? "1 thing" : $"{FindingsTotal} things";
            text.AppendLine($"{existing} to note:");
            foreach (var f in Findings)
            {
                text.AppendLine((f.Risk >= 5 ? "  ⚠ " : "  • ") + f.Describe());
            }

            if (FindingsTotal > Findings.Count)
            {
                text.AppendLine($"  … and {FindingsTotal - Findings.Count} more");
            }

            text.AppendLine();
        }

        var notes = new List<string> { $"{NewEntries} new entries (normal data entry)" };
        if (TemporaryEntries > 0)
        {
            notes.Add($"{TemporaryEntries} entries typed then removed");
        }

        if (UntrackedCells > 0)
        {
            notes.Add($"{UntrackedCells:N0} cells in sheets too large to track individually");
        }

        return text.Append("Also: ").Append(string.Join(" · ", notes)).ToString();
    }

    public static ReportLevel LevelFor(IEnumerable<Finding> findings)
    {
        var maxRisk = findings.Select(f => f.Risk).DefaultIfEmpty(0).Max();
        return maxRisk >= 5 ? ReportLevel.Alert : maxRisk >= 2 ? ReportLevel.Review : ReportLevel.Info;
    }
}
