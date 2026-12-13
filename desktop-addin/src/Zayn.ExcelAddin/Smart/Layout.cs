using System;
using System.Collections.Generic;
using System.Linq;

namespace Zayn.ExcelAddin.Smart;

/// <summary>The table Zayn found on a sheet, and a short note saying how (null when it was simple).</summary>
internal sealed record LayoutResult(Grid Grid, string? Note);

/// <summary>
/// Finds the real table on a messy sheet, the way a person would at a glance:
/// - title rows above the headers ("Hollies Msasa – December sales") are skipped;
/// - blank rows INSIDE the data are bridged (the rows after them are the same table);
/// - two tables side by side or one under another: the one with the selected cell is used,
///   otherwise the biggest;
/// - report-style columns, where a branch is written once and the rows below are left blank
///   (often merged cells), are read as that branch for every row.
/// </summary>
/// <remarks>Pure: works on a <see cref="Grid"/>, so every case is testable without Excel.</remarks>
internal static class Layout
{
    private const int MaxTitleRows = 10;

    /// <param name="activeRow">The selected cell (Excel row number), if on this sheet.</param>
    public static LayoutResult Tidy(Grid g, int? activeRow = null, int? activeColumn = null)
    {
        if (g.Rows == 0 || g.Columns == 0)
        {
            return new LayoutResult(g, null);
        }

        var blocks = Blocks(g);
        if (blocks.Count == 0)
        {
            return new LayoutResult(g, null);
        }

        var notes = new List<string>();
        var clicked = blocks.FirstOrDefault(b => Contains(b, g, activeRow, activeColumn));
        var chosen = clicked ?? blocks.OrderByDescending(b => b.Filled).First();

        // Title rows: rows at the top of the block with one or two cells, above a proper header row.
        var top = chosen.Top;
        var width = chosen.Right - chosen.Left + 1;
        for (var r = chosen.Top; r <= Math.Min(chosen.Bottom - 1, chosen.Top + MaxTitleRows); r++)
        {
            var filled = Count(g, r, chosen.Left, chosen.Right);
            var texts = Enumerable.Range(chosen.Left, width).Count(c => g.Values[r, c] is string s && s.Trim().Length > 0);
            if (filled >= Math.Max(2, 0.6 * width) && texts >= 0.7 * filled)
            {
                top = r;
                break;
            }

            if (filled > 2)
            {
                break;   // a row of data, not a title: there's no header row to find
            }
        }

        var part = g.Crop(top, chosen.Left, chosen.Bottom - top + 1, width);
        if (blocks.Count > 1)
        {
            notes.Add($"This sheet has {blocks.Count} tables; I'm using {Range(part)}{(clicked != null ? " (where you clicked)" : ", the biggest")}. " +
                      "Click inside another table to use that one.");
        }

        var titleAbove = Enumerable.Range(0, top).Any(r => Count(g, r, 0, g.Columns - 1) > 0);
        if (titleAbove)
        {
            notes.Add($"The table starts at row {part.FirstRow}: the rows above it look like a title.");
        }

        if (chosen.Bridged > 0)
        {
            notes.Add($"I read through {chosen.Bridged} blank row(s) inside the data.");
        }

        var filledDown = FillDown(part);
        if (filledDown.Count > 0)
        {
            notes.Add($"{string.Join(", ", filledDown)} {(filledDown.Count == 1 ? "is" : "are")} written once per group, like a printed report; " +
                      "I read the blank cells as the name above them. Say \"fill down\" to write them in (better for filters and pivot tables).");
        }

        return new LayoutResult(part, notes.Count == 0 ? null : string.Join(" ", notes));
    }

    // ───────────────────────────── blocks ─────────────────────────────

    private sealed class Block
    {
        public int Top { get; set; }

        public int Bottom { get; set; }

        public int Left { get; set; }

        public int Right { get; set; }

        public int Filled { get; set; }

        public int Bridged { get; set; }
    }

    private static List<Block> Blocks(Grid g)
    {
        // 1. Bands of non-empty rows. A blank row splits them, unless what follows is clearly the
        //    same table (no header of its own, the same columns in use): then it's bridged.
        var bands = new List<Block>();
        Block? current = null;
        var blanks = 0;
        for (var r = 0; r < g.Rows; r++)
        {
            var filled = Count(g, r, 0, g.Columns - 1);
            if (filled == 0)
            {
                blanks++;
                continue;
            }

            if (current != null && blanks > 0 && !(blanks <= 2 && SameTable(g, current, r)))
            {
                bands.Add(current);
                current = null;
            }

            if (current == null)
            {
                current = new Block { Top = r, Bottom = r };
            }
            else
            {
                current.Bridged += blanks;
                current.Bottom = r;
            }

            blanks = 0;
        }

        if (current != null)
        {
            bands.Add(current);
        }

        // 2. Inside each band, an empty column separates tables side by side.
        var blocks = new List<Block>();
        foreach (var band in bands)
        {
            var c = 0;
            while (c < g.Columns)
            {
                while (c < g.Columns && ColumnEmpty(g, c, band.Top, band.Bottom))
                {
                    c++;
                }

                if (c >= g.Columns)
                {
                    break;
                }

                var left = c;
                while (c < g.Columns && !ColumnEmpty(g, c, band.Top, band.Bottom))
                {
                    c++;
                }

                var block = new Block { Top = band.Top, Bottom = band.Bottom, Left = left, Right = c - 1, Bridged = band.Bridged };

                // Trim rows that are empty within these columns (e.g. the other table's title row).
                while (block.Top < block.Bottom && Count(g, block.Top, block.Left, block.Right) == 0)
                {
                    block.Top++;
                }

                while (block.Bottom > block.Top && Count(g, block.Bottom, block.Left, block.Right) == 0)
                {
                    block.Bottom--;
                }

                block.Filled = Enumerable.Range(block.Top, block.Bottom - block.Top + 1).Sum(r => Count(g, r, block.Left, block.Right));
                if (block.Filled > 0)
                {
                    blocks.Add(block);
                }
            }
        }

        // A lone title cell above everything isn't a table of its own: fold it into the table below.
        return blocks.Where(b => !(b.Filled <= 2 && b.Bottom - b.Top <= 1 && blocks.Count > 1)).ToList();
    }

    /// <summary>Does row r continue the band above: no header of its own, and the same columns in use?</summary>
    private static bool SameTable(Grid g, Block band, int r)
    {
        var used = Enumerable.Range(0, g.Columns).Where(c => !ColumnEmpty(g, c, band.Top, band.Bottom)).ToList();
        var here = Enumerable.Range(0, g.Columns).Where(c => !Empty(g, r, c)).ToList();
        var looksLikeHeader = here.Count >= 2 && here.All(c => g.Values[r, c] is string) &&
                              band.Bottom - band.Top >= 2 && Enumerable.Range(band.Top + 1, band.Bottom - band.Top)
                                  .Any(x => here.Any(c => g.Values[x, c] is double));
        return !looksLikeHeader && here.Count > 0 && here.Count(used.Contains) >= 0.7 * here.Count;
    }

    // ───────────────────────────── report-style columns ─────────────────────────────

    /// <summary>
    /// "Msasa" once, then blanks for its rows: a printed-report layout (often merged cells). Each
    /// name appears once, blanks never come first, and the other columns are filled on those rows.
    /// Reads the blanks as the name above them; records them so "fill down" can write them in.
    /// </summary>
    private static List<string> FillDown(Grid g)
    {
        var columns = new List<string>();
        var start = g.LooksLikeHeaderRow(0) ? 1 : 0;
        var rows = g.Rows - start;
        if (rows < 4)
        {
            return columns;
        }

        for (var c = 0; c < g.Columns; c++)
        {
            var values = Enumerable.Range(start, rows).Select(r => g.Values[r, c] as string).ToList();
            var named = values.Where(v => !string.IsNullOrWhiteSpace(v)).ToList();
            var blankRows = Enumerable.Range(start, rows).Where(r => Empty(g, r, c) && Count(g, r, 0, g.Columns - 1) > 0).ToList();
            var otherCellsFilled = blankRows.All(r => Enumerable.Range(0, g.Columns).Any(x => x != c && !Empty(g, r, x)));
            var firstIsNamed = !string.IsNullOrWhiteSpace(values[0]);
            var eachOnce = named.Count >= 2 && named.Distinct(StringComparer.OrdinalIgnoreCase).Count() == named.Count;
            var numbersInColumn = Enumerable.Range(start, rows).Any(r => g.Values[r, c] is double);
            if (!firstIsNamed || !eachOnce || numbersInColumn || !otherCellsFilled || blankRows.Count < Math.Max(2, 0.3 * rows))
            {
                continue;
            }

            string? last = null;
            for (var r = start; r < g.Rows; r++)
            {
                if (g.Values[r, c] is string s && s.Trim().Length > 0)
                {
                    last = s;
                }
                else if (last != null && Count(g, r, 0, g.Columns - 1) > 0 && !TotalLike(g, r))
                {
                    g.Values[r, c] = last;
                    g.Formulas[r, c] = last;
                    g.R1C1[r, c] = last;
                    g.FilledDown.Add((g.FirstRow + r, g.FirstColumn + c, last));
                }
            }

            columns.Add($"\"{g.ColumnName(c, start)}\"");
        }

        return columns;
    }

    // ───────────────────────────── helpers ─────────────────────────────

    private static bool TotalLike(Grid g, int r) =>
        Enumerable.Range(0, g.Columns).Any(c => g.Values[r, c] is string s && s.TrimStart().StartsWith("total", StringComparison.OrdinalIgnoreCase));

    private static bool Empty(Grid g, int r, int c) =>
        !g.IsFormula(r, c) && (g.Values[r, c] is null || (g.Values[r, c] is string s && s.Trim().Length == 0));

    private static int Count(Grid g, int r, int left, int right)
    {
        var n = 0;
        for (var c = left; c <= right; c++)
        {
            if (!Empty(g, r, c))
            {
                n++;
            }
        }

        return n;
    }

    private static bool ColumnEmpty(Grid g, int c, int top, int bottom)
    {
        for (var r = top; r <= bottom; r++)
        {
            if (!Empty(g, r, c))
            {
                return false;
            }
        }

        return true;
    }

    private static bool Contains(Block b, Grid g, int? row, int? column) =>
        row is int r && column is int c && r - g.FirstRow >= b.Top && r - g.FirstRow <= b.Bottom && c - g.FirstColumn >= b.Left && c - g.FirstColumn <= b.Right;

    private static string Range(Grid part) =>
        $"{part.Address(0, 0)}:{part.Address(part.Rows - 1, part.Columns - 1)}";
}
