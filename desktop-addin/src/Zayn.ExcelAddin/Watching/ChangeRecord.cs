using System;

namespace Zayn.ExcelAddin.Watching;

public enum ChangeKind
{
    /// <summary>One cell's value or formula changed, reported live by Excel.</summary>
    Cell,

    /// <summary>Too many cells changed at once to record individually (paste, fill, clear, sort).</summary>
    Bulk,

    /// <summary>Whole rows or columns were inserted, deleted or cleared.</summary>
    Structural,

    /// <summary>
    /// A watched cell changed but Excel never reported it. Usually a macro that switched
    /// events off, or an edit while Zayn wasn't looking. Treat as suspicious.
    /// </summary>
    Unreported,

    /// <summary>A ZAYN_ watch range was added, removed, moved, shrunk or broken (#REF!).</summary>
    WatchDefinition,

    /// <summary>
    /// A setting that can hide or distort numbers changed: number format, font colour, hidden
    /// rows/columns, sheet visibility, protection, calculation mode, Excel events.
    /// </summary>
    Setting,
}

/// <summary>
/// One observed change. Plain data, no COM: safe to store, queue and sync.
/// </summary>
/// <remarks>
/// Formula vs value: if a cell held "=SUM(B2:B9)" and someone typed 5000 over it, the value may
/// even look the same, but the formula became a constant. That's the classic way to hide a
/// manipulated total, so we always record both.
/// For Setting and WatchDefinition records, Address holds the name of what changed and
/// Before/After hold its old and new state.
/// </remarks>
public sealed record ChangeRecord(
    ChangeKind Kind,
    DateTimeOffset At,
    string Workbook,
    string Sheet,
    string Address,
    string RangeName,
    string Before,
    string After,
    string BeforeFormula,
    string AfterFormula,
    string User,
    string Machine)
{
    public bool FormulaReplacedByValue =>
        BeforeFormula.StartsWith("=", StringComparison.Ordinal) &&
        !AfterFormula.StartsWith("=", StringComparison.Ordinal);
}
