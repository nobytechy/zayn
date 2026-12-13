using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace Zayn.ExcelAddin.Smart;

/// <summary>Which Excel first has a function. Zayn only suggests what the client's Excel can run.</summary>
internal enum ExcelLevel
{
    /// <summary>Excel 2013 and later: everything Zayn supports.</summary>
    Any = 0,

    /// <summary>Excel 2019 (and 365): IFS, MAXIFS, TEXTJOIN, CONCAT…</summary>
    Excel2019 = 1,

    /// <summary>Excel 2021 (and 365): XLOOKUP, FILTER, UNIQUE, SORT, LET…</summary>
    Excel2021 = 2,

    /// <summary>Excel 2024 (and 365): TEXTSPLIT, TEXTBEFORE, VSTACK, TAKE…</summary>
    Excel2024 = 3,

    /// <summary>Microsoft 365 only: GROUPBY, PIVOTBY…</summary>
    Office365 = 4,
}

/// <summary>One Excel function, explained for a business owner.</summary>
internal sealed record ExcelFunction(string Name, string Category, string Syntax, string What, string Example, ExcelLevel Since, string Tip = "");

/// <summary>
/// Zayn's built-in guide to Excel's functions: works offline, explains in plain words with a
/// business example, says which Excel versions have it, and suggests the older-Excel way when
/// the client's version doesn't. Anything not here goes to the AI, which knows every function.
/// </summary>
internal static class FunctionGuide
{
    public static readonly IReadOnlyList<ExcelFunction> All = new List<ExcelFunction>
    {
        // ── Adding up ──
        new("SUM", "Adding up", "SUM(range)", "Adds up numbers.", "=SUM(F2:F40) is total sales.", ExcelLevel.Any,
            "Text that looks like a number is skipped, so a total can be quietly short. \"Check my sheet\" finds those."),
        new("SUMIF", "Adding up", "SUMIF(range, condition, [sum_range])", "Adds up the numbers whose row meets ONE condition.",
            "=SUMIF(B2:B40,\"Msasa\",F2:F40) is Msasa's sales.", ExcelLevel.Any, "SUMIFS does the same with several conditions; learn that one instead."),
        new("SUMIFS", "Adding up", "SUMIFS(sum_range, range1, condition1, [range2, condition2], …)",
            "Adds up the numbers whose row meets ALL the conditions. The workhorse of business reports.",
            "=SUMIFS(F2:F40,B2:B40,\"Msasa\",C2:C40,\"Beer\") is Msasa's beer sales.", ExcelLevel.Any,
            "Dates work too: \">=\"&DATE(2026,12,1) means \"on or after 1 Dec 2026\"."),
        new("SUMPRODUCT", "Adding up", "SUMPRODUCT(array1, array2, …)", "Multiplies the lists row by row, then adds up the results.",
            "=SUMPRODUCT(D2:D40,E2:E40) is total sales from Qty and Price, without a Sales column.", ExcelLevel.Any),
        new("SUBTOTAL", "Adding up", "SUBTOTAL(function_number, range)", "A total that ignores rows hidden by a filter (9 = sum, 1 = average, 3 = count).",
            "=SUBTOTAL(9,F2:F40) totals only the rows you've filtered to.", ExcelLevel.Any, "Use it under filtered tables: SUM would still add the hidden rows."),
        new("AGGREGATE", "Adding up", "AGGREGATE(function_number, options, range)", "Like SUBTOTAL, but can also skip error cells.",
            "=AGGREGATE(9,6,F2:F40) adds up F2:F40 ignoring #DIV/0! and other errors.", ExcelLevel.Any),

        // ── Counting and averages ──
        new("COUNT", "Counting", "COUNT(range)", "Counts cells that hold numbers.", "=COUNT(F2:F40) is how many sales have an amount.", ExcelLevel.Any),
        new("COUNTA", "Counting", "COUNTA(range)", "Counts cells that are not empty (numbers or text).", "=COUNTA(A2:A40) is how many rows have a name.", ExcelLevel.Any),
        new("COUNTBLANK", "Counting", "COUNTBLANK(range)", "Counts empty cells.", "=COUNTBLANK(E2:E40) is how many prices are missing.", ExcelLevel.Any),
        new("COUNTIF", "Counting", "COUNTIF(range, condition)", "Counts cells that meet ONE condition.", "=COUNTIF(B2:B40,\"Msasa\") is how many Msasa sales.", ExcelLevel.Any,
            "Find duplicates: =COUNTIF(A:A,A2)>1 is TRUE for any value that appears more than once."),
        new("COUNTIFS", "Counting", "COUNTIFS(range1, condition1, [range2, condition2], …)", "Counts rows that meet ALL the conditions.",
            "=COUNTIFS(B2:B40,\"Msasa\",F2:F40,\">100\") is Msasa sales over 100.", ExcelLevel.Any),
        new("AVERAGE", "Counting", "AVERAGE(range)", "The average (mean) of the numbers.", "=AVERAGE(F2:F40) is the average sale.", ExcelLevel.Any,
            "One huge sale pulls the average up; MEDIAN shows the typical one."),
        new("AVERAGEIF", "Counting", "AVERAGEIF(range, condition, [average_range])", "The average of the numbers whose row meets ONE condition.",
            "=AVERAGEIF(C2:C40,\"Beer\",F2:F40) is the average beer sale.", ExcelLevel.Any),
        new("AVERAGEIFS", "Counting", "AVERAGEIFS(average_range, range1, condition1, …)", "The average of the numbers whose row meets ALL the conditions.",
            "=AVERAGEIFS(F2:F40,B2:B40,\"CBD\",C2:C40,\"Wine\") is CBD's average wine sale.", ExcelLevel.Any),
        new("MEDIAN", "Counting", "MEDIAN(range)", "The middle value: half are above, half below. The \"typical\" amount.", "=MEDIAN(F2:F40)", ExcelLevel.Any),
        new("MAX", "Counting", "MAX(range)", "The biggest number.", "=MAX(F2:F40) is the biggest sale.", ExcelLevel.Any),
        new("MIN", "Counting", "MIN(range)", "The smallest number.", "=MIN(F2:F40) is the smallest sale.", ExcelLevel.Any),
        new("MAXIFS", "Counting", "MAXIFS(max_range, range1, condition1, …)", "The biggest number among rows that meet the conditions.",
            "=MAXIFS(F2:F40,B2:B40,\"Msasa\") is Msasa's biggest sale.", ExcelLevel.Excel2019,
            "Older Excel: =MAX(IF(B2:B40=\"Msasa\",F2:F40)) entered with Ctrl+Shift+Enter."),
        new("MINIFS", "Counting", "MINIFS(min_range, range1, condition1, …)", "The smallest number among rows that meet the conditions.",
            "=MINIFS(F2:F40,B2:B40,\"Msasa\")", ExcelLevel.Excel2019),
        new("LARGE", "Counting", "LARGE(range, k)", "The k-th biggest number.", "=LARGE(F2:F40,2) is the second-biggest sale.", ExcelLevel.Any),
        new("SMALL", "Counting", "SMALL(range, k)", "The k-th smallest number.", "=SMALL(F2:F40,1) is the smallest sale.", ExcelLevel.Any),
        new("RANK.EQ", "Counting", "RANK.EQ(number, range, [order])", "Where a number ranks in a list (1 = biggest).",
            "=RANK.EQ(F2,F$2:F$40) ranks each sale.", ExcelLevel.Any, "The $ signs keep the list fixed when you copy the formula down."),

        // ── Rounding and maths ──
        new("ROUND", "Maths", "ROUND(number, digits)", "Rounds to a number of decimals.", "=ROUND(F2*15%,2) is VAT to the cent.", ExcelLevel.Any,
            "Formatting only HIDES decimals; ROUND changes the value. Round money you'll add up later."),
        new("ROUNDUP", "Maths", "ROUNDUP(number, digits)", "Always rounds up.", "=ROUNDUP(D2/24,0) is how many crates for D2 bottles.", ExcelLevel.Any),
        new("ROUNDDOWN", "Maths", "ROUNDDOWN(number, digits)", "Always rounds down.", "=ROUNDDOWN(B2,0)", ExcelLevel.Any),
        new("INT", "Maths", "INT(number)", "Drops the decimals (rounds down to a whole number).", "=INT(D2/24) is full crates.", ExcelLevel.Any),
        new("MOD", "Maths", "MOD(number, divisor)", "The remainder after dividing.", "=MOD(D2,24) is bottles left over after full crates.", ExcelLevel.Any),
        new("ABS", "Maths", "ABS(number)", "The number without its minus sign.", "=ABS(G2) is the size of a variance, short or over.", ExcelLevel.Any),

        // ── Decisions ──
        new("IF", "Decisions", "IF(test, value_if_true, value_if_false)", "Chooses between two answers.",
            "=IF(F2>1000,F2*5%,0) is a 5% commission on sales over 1,000.", ExcelLevel.Any,
            "Put the 5% and the 1,000 in their own cells and refer to them; change them once, everything updates."),
        new("IFS", "Decisions", "IFS(test1, value1, test2, value2, …)", "Checks tests in order and returns the first one that's true. Cleaner than many IFs inside each other.",
            "=IFS(F2>=1000,\"Gold\",F2>=500,\"Silver\",TRUE,\"Bronze\")", ExcelLevel.Excel2019),
        new("AND", "Decisions", "AND(test1, test2, …)", "TRUE only if every test is true.", "=IF(AND(B2=\"Msasa\",F2>100),\"Check\",\"\")", ExcelLevel.Any),
        new("OR", "Decisions", "OR(test1, test2, …)", "TRUE if any test is true.", "=IF(OR(E2=0,E2=\"\"),\"No price\",\"\")", ExcelLevel.Any),
        new("NOT", "Decisions", "NOT(test)", "Turns TRUE into FALSE and back.", "=NOT(ISBLANK(E2))", ExcelLevel.Any),
        new("IFERROR", "Decisions", "IFERROR(value, value_if_error)", "Shows something else when the formula gives an error.",
            "=IFERROR(XLOOKUP(C2,Prices!A:A,Prices!B:B),\"Not in price list\")", ExcelLevel.Any,
            "Use it with a clear message, never to hide errors with 0: a hidden error is a hidden mistake."),
        new("IFNA", "Decisions", "IFNA(value, value_if_na)", "Like IFERROR, but only for #N/A (\"not found\"). Other errors still show.",
            "=IFNA(VLOOKUP(C2,Prices!A:B,2,FALSE),\"Missing\")", ExcelLevel.Any, "Safer than IFERROR for lookups."),
        new("SWITCH", "Decisions", "SWITCH(value, match1, result1, …, [default])", "Picks a result by matching a value.",
            "=SWITCH(B2,\"Msasa\",\"North\",\"CBD\",\"Town\",\"Other\")", ExcelLevel.Excel2019),

        // ── Looking things up ──
        new("XLOOKUP", "Lookups", "XLOOKUP(lookup_value, lookup_range, return_range, [if_not_found])",
            "Finds a value in one column and returns the matching value from another. Exact match by default.",
            "=XLOOKUP(C2,Prices!A:A,Prices!B:B,\"Not found\") brings each product's price from the Prices sheet.", ExcelLevel.Excel2021,
            "Older Excel: =IFERROR(INDEX(Prices!B:B,MATCH(C2,Prices!A:A,0)),\"Not found\") does the same."),
        new("VLOOKUP", "Lookups", "VLOOKUP(lookup_value, table, column_number, FALSE)",
            "Finds a value in the FIRST column of a table and returns a value from another column of that row.",
            "=VLOOKUP(C2,Prices!A:C,2,FALSE) brings the price (column 2) for the product in C2.", ExcelLevel.Any,
            "ALWAYS end with FALSE. Without it VLOOKUP guesses the nearest match: a classic cause of wrong prices."),
        new("HLOOKUP", "Lookups", "HLOOKUP(lookup_value, table, row_number, FALSE)", "VLOOKUP for tables laid out sideways.",
            "=HLOOKUP(\"Dec\",A1:M5,3,FALSE)", ExcelLevel.Any),
        new("INDEX", "Lookups", "INDEX(range, row_number, [column_number])", "Returns the value at a position in a range.",
            "=INDEX(B2:B40,5) is the 5th value. With MATCH it becomes a lookup that works in every Excel.", ExcelLevel.Any),
        new("MATCH", "Lookups", "MATCH(lookup_value, range, 0)", "Says at which position a value is found (0 = exact match).",
            "=INDEX(Prices!B:B,MATCH(C2,Prices!A:A,0)) looks up a price, and works in Excel 2013.", ExcelLevel.Any,
            "INDEX/MATCH beats VLOOKUP: it can look left, and inserting a column doesn't break it."),
        new("XMATCH", "Lookups", "XMATCH(lookup_value, range)", "MATCH with exact match by default.", "=XMATCH(\"Msasa\",B2:B40)", ExcelLevel.Excel2021),
        new("CHOOSE", "Lookups", "CHOOSE(index, value1, value2, …)", "Picks the n-th value from a list.",
            "=CHOOSE(WEEKDAY(A2,2),\"Mon\",\"Tue\",\"Wed\",\"Thu\",\"Fri\",\"Sat\",\"Sun\")", ExcelLevel.Any),
        new("INDIRECT", "Lookups", "INDIRECT(text_reference)", "Turns text like \"Sales!F2\" into a real reference.",
            "=SUM(INDIRECT(A1&\"!F:F\")) totals column F of the sheet named in A1.", ExcelLevel.Any,
            "Recalculates on every change (slow on big files) and breaks silently when sheets are renamed. Avoid if you can."),
        new("OFFSET", "Lookups", "OFFSET(start, rows, columns, [height], [width])", "A range a set distance from a starting cell.",
            "=SUM(OFFSET(F1,COUNT(F:F)-6,0,7)) is the last 7 days.", ExcelLevel.Any, "Also recalculates on every change; slows big files."),

        // ── Text ──
        new("TRIM", "Text", "TRIM(text)", "Removes extra spaces (start, end, and doubles in the middle).",
            "=TRIM(B2) turns \"Msasa \" into \"Msasa\", so totals don't split it.", ExcelLevel.Any),
        new("CLEAN", "Text", "CLEAN(text)", "Removes invisible characters that come with copied or exported data.", "=TRIM(CLEAN(A2))", ExcelLevel.Any),
        new("UPPER", "Text", "UPPER(text)", "CAPITALS.", "=UPPER(A2)", ExcelLevel.Any),
        new("LOWER", "Text", "LOWER(text)", "lower case.", "=LOWER(A2)", ExcelLevel.Any),
        new("PROPER", "Text", "PROPER(text)", "Capital First Letters.", "=PROPER(\"nyasha phiri\") gives Nyasha Phiri.", ExcelLevel.Any),
        new("LEFT", "Text", "LEFT(text, count)", "The first characters.", "=LEFT(A2,3) gives \"077\" from a phone number.", ExcelLevel.Any),
        new("RIGHT", "Text", "RIGHT(text, count)", "The last characters.", "=RIGHT(A2,9) gives the last 9 digits of a phone number.", ExcelLevel.Any),
        new("MID", "Text", "MID(text, start, count)", "Characters from the middle.", "=MID(A2,4,3)", ExcelLevel.Any),
        new("LEN", "Text", "LEN(text)", "How many characters.", "=LEN(A2)<>12 finds phone numbers with the wrong length.", ExcelLevel.Any),
        new("FIND", "Text", "FIND(find_text, text)", "Position of text inside text (case matters).", "=FIND(\"@\",A2)", ExcelLevel.Any),
        new("SEARCH", "Text", "SEARCH(find_text, text)", "Position of text inside text (case doesn't matter).",
            "=ISNUMBER(SEARCH(\"beer\",C2)) is TRUE for anything with beer in it.", ExcelLevel.Any),
        new("SUBSTITUTE", "Text", "SUBSTITUTE(text, old, new)", "Replaces text.", "=SUBSTITUTE(A2,\"-\",\"\") removes dashes from phone numbers.", ExcelLevel.Any),
        new("TEXT", "Text", "TEXT(value, format)", "Shows a number or date as text in a format.",
            "=TEXT(A2,\"ddd d mmm\") gives \"Sun 13 Dec\"; =TEXT(F2,\"#,##0.00\") gives \"1,250.00\".", ExcelLevel.Any,
            "The result is TEXT: you can't add it up any more. Use it for labels, not calculations."),
        new("VALUE", "Text", "VALUE(text)", "Turns a number stored as text into a real number.", "=VALUE(B4) turns \"12\" into 12.", ExcelLevel.Any),
        new("CONCAT", "Text", "CONCAT(text1, text2, …)", "Joins text together.", "=CONCAT(B2,\" - \",C2) gives \"Msasa - Beer\".", ExcelLevel.Excel2019,
            "Older Excel: =B2&\" - \"&C2 does the same."),
        new("TEXTJOIN", "Text", "TEXTJOIN(separator, ignore_empty, range)", "Joins a whole range with a separator.",
            "=TEXTJOIN(\", \",TRUE,A2:A10) lists the names with commas.", ExcelLevel.Excel2019),
        new("TEXTSPLIT", "Text", "TEXTSPLIT(text, column_separator)", "Splits text into cells.", "=TEXTSPLIT(A2,\" \") splits a full name.", ExcelLevel.Excel2024),
        new("TEXTBEFORE", "Text", "TEXTBEFORE(text, delimiter)", "The text before a character.", "=TEXTBEFORE(A2,\" \") is the first name.", ExcelLevel.Excel2024),
        new("TEXTAFTER", "Text", "TEXTAFTER(text, delimiter)", "The text after a character.", "=TEXTAFTER(A2,\" \") is the surname.", ExcelLevel.Excel2024),

        // ── Dates ──
        new("TODAY", "Dates", "TODAY()", "Today's date, updated every day.", "=TODAY()-A2 is how many days ago A2 was.", ExcelLevel.Any),
        new("NOW", "Dates", "NOW()", "Today's date and the time.", "=NOW()", ExcelLevel.Any),
        new("DATE", "Dates", "DATE(year, month, day)", "Builds a real date.", "=DATE(2026,12,13)", ExcelLevel.Any,
            "Type dates as real dates (13/12/2026), never as text; only real dates can be compared, added and grouped."),
        new("DAY", "Dates", "DAY(date)", "The day of the month (1–31).", "=DAY(A2)", ExcelLevel.Any),
        new("MONTH", "Dates", "MONTH(date)", "The month number (1–12).", "=SUMPRODUCT((MONTH(A2:A40)=12)*F2:F40) is December's sales.", ExcelLevel.Any),
        new("YEAR", "Dates", "YEAR(date)", "The year.", "=YEAR(A2)", ExcelLevel.Any),
        new("WEEKDAY", "Dates", "WEEKDAY(date, 2)", "Day of the week as a number (with 2: Monday = 1 … Sunday = 7).",
            "=WEEKDAY(A2,2)>=6 is TRUE on weekends.", ExcelLevel.Any),
        new("WEEKNUM", "Dates", "WEEKNUM(date, 2)", "Week number of the year (with 2: weeks start on Monday).", "=WEEKNUM(A2,2)", ExcelLevel.Any),
        new("EOMONTH", "Dates", "EOMONTH(date, months)", "The last day of a month.", "=EOMONTH(A2,0) is month-end; =EOMONTH(A2,-1)+1 is the 1st.", ExcelLevel.Any),
        new("EDATE", "Dates", "EDATE(date, months)", "The same day a number of months later or earlier.", "=EDATE(A2,1) is a month after A2.", ExcelLevel.Any),
        new("NETWORKDAYS", "Dates", "NETWORKDAYS(start, end, [holidays])", "Working days (Mon–Fri) between two dates.",
            "=NETWORKDAYS(A2,B2,Holidays!A:A)", ExcelLevel.Any),
        new("DAYS", "Dates", "DAYS(end, start)", "Days between two dates.", "=DAYS(TODAY(),A2) is how old an invoice is.", ExcelLevel.Any),
        new("DATEDIF", "Dates", "DATEDIF(start, end, \"y\")", "Whole years (\"y\"), months (\"m\") or days (\"d\") between dates.",
            "=DATEDIF(B2,TODAY(),\"y\") is years of service.", ExcelLevel.Any, "Excel doesn't list it in its help, but it works."),

        // ── Dynamic arrays (one formula, many results) ──
        new("UNIQUE", "Lists", "UNIQUE(range)", "The list without repeats.", "=UNIQUE(B2:B40) lists every branch once.", ExcelLevel.Excel2021),
        new("FILTER", "Lists", "FILTER(range, condition, [if_empty])", "Only the rows that meet a condition, as a live list.",
            "=FILTER(A2:F40,B2:B40=\"Msasa\") shows Msasa's rows only.", ExcelLevel.Excel2021),
        new("SORT", "Lists", "SORT(range, [column], [order])", "A sorted copy of a range (-1 = biggest first).", "=SORT(A2:F40,6,-1) sorts by sales, biggest first.", ExcelLevel.Excel2021),
        new("SORTBY", "Lists", "SORTBY(range, by_range, [order])", "Sorts one range by another.", "=SORTBY(A2:A40,F2:F40,-1)", ExcelLevel.Excel2021),
        new("SEQUENCE", "Lists", "SEQUENCE(rows)", "Numbers 1, 2, 3…", "=SEQUENCE(31) numbers the days of a month.", ExcelLevel.Excel2021),
        new("LET", "Lists", "LET(name, value, calculation)", "Names a part of a formula so it's worked out once and easier to read.",
            "=LET(s,SUM(F2:F40),IF(s>10000,s*5%,0))", ExcelLevel.Excel2021),
        new("TAKE", "Lists", "TAKE(range, rows)", "The first (or, with a minus, last) rows.", "=TAKE(SORT(A2:F40,6,-1),5) is the top 5 sales.", ExcelLevel.Excel2024),
        new("VSTACK", "Lists", "VSTACK(range1, range2, …)", "Stacks ranges on top of each other.", "=VSTACK(Msasa!A2:F40,CBD!A2:F40) combines two branches.", ExcelLevel.Excel2024),
        new("GROUPBY", "Lists", "GROUPBY(row_fields, values, function)", "A live summary, like a pivot table in one formula.",
            "=GROUPBY(B2:B40,F2:F40,SUM) totals sales per branch.", ExcelLevel.Office365),
        new("PIVOTBY", "Lists", "PIVOTBY(row_fields, column_fields, values, function)", "A live pivot table in one formula.",
            "=PIVOTBY(B2:B40,C2:C40,F2:F40,SUM) is branch × product.", ExcelLevel.Office365),

        // ── Checks ──
        new("ISBLANK", "Checks", "ISBLANK(cell)", "TRUE if the cell is empty.", "=ISBLANK(E2)", ExcelLevel.Any),
        new("ISNUMBER", "Checks", "ISNUMBER(cell)", "TRUE if the cell holds a real number (not text).",
            "=ISNUMBER(D2) is FALSE for \"12\" typed as text.", ExcelLevel.Any),
        new("ISERROR", "Checks", "ISERROR(value)", "TRUE if the value is an error.", "=ISERROR(F2)", ExcelLevel.Any),

        // ── Money ──
        new("PMT", "Money", "PMT(rate, periods, loan)", "The repayment on a loan.",
            "=PMT(12%/12,24,-5000) is the monthly payment on 5,000 over 2 years at 12% a year.", ExcelLevel.Any),
    };

    /// <summary>The functions that do most business work: Zayn's "start here" list.</summary>
    public static readonly string[] Essentials =
        { "SUM", "SUMIFS", "COUNTIFS", "AVERAGEIFS", "IF", "IFERROR", "XLOOKUP", "INDEX", "MATCH", "ROUND", "TRIM", "TEXT", "TODAY", "EOMONTH", "UNIQUE", "SUBTOTAL" };

    // Function names that are also everyday words ("if", "sum", "today"): only meant as functions
    // when written in CAPITALS, followed by "(" or "function"/"formula", or right after "use/explain".
    private static readonly HashSet<string> Everyday = new(StringComparer.OrdinalIgnoreCase)
    {
        "IF", "AND", "OR", "NOT", "SUM", "COUNT", "MAX", "MIN", "DATE", "DAY", "MONTH", "YEAR", "VALUE", "TEXT", "TODAY", "NOW",
        "LEFT", "RIGHT", "MID", "LEN", "INT", "MOD", "ABS", "TRIM", "CLEAN", "FIND", "SEARCH", "UPPER", "LOWER", "PROPER", "CHOOSE",
        "MATCH", "INDEX", "FILTER", "SORT", "UNIQUE", "SEQUENCE", "ROUND", "AVERAGE", "MEDIAN", "LARGE", "SMALL", "SWITCH", "LET",
        "DAYS", "WEEKDAY", "TAKE", "SUBSTITUTE", "CONCAT",
    };

    public static ExcelFunction? Get(string name) =>
        All.FirstOrDefault(f => string.Equals(f.Name, name, StringComparison.OrdinalIgnoreCase));

    /// <summary>Functions the message asks about, in the order mentioned.</summary>
    public static List<ExcelFunction> Mentioned(string message)
    {
        var found = new List<(ExcelFunction F, int At)>();
        foreach (var f in All)
        {
            foreach (Match m in Regex.Matches(message, @"(?<![A-Za-z.])" + Regex.Escape(f.Name) + @"(?![A-Za-z.])", RegexOptions.IgnoreCase))
            {
                if (!Everyday.Contains(f.Name) || MeantAsFunction(message, m))
                {
                    found.Add((f, m.Index));
                    break;
                }
            }
        }

        return found.OrderBy(x => x.At).Select(x => x.F).Distinct().ToList();
    }

    private static bool MeantAsFunction(string message, Match m)
    {
        if (m.Value.Length > 1 && m.Value == m.Value.ToUpperInvariant())
        {
            return true;   // written in capitals: SUM, IF
        }

        var after = message.Substring(m.Index + m.Length).TrimStart();
        var before = message.Substring(0, m.Index).TrimEnd().ToLowerInvariant();
        return after.StartsWith("(", StringComparison.Ordinal) ||
               Regex.IsMatch(after, @"^(function|formula)\b", RegexOptions.IgnoreCase) ||
               Regex.IsMatch(before, @"\b(use|using|explain|learn|about|teach me|the)$");
    }

    /// <summary>Is the message asking to learn about Excel functions?</summary>
    public static bool IsAbout(string message)
    {
        var m = message.ToLowerInvariant();
        return Mentioned(message).Count > 0 &&
               Regex.IsMatch(m, @"\b(how|what|explain|teach|learn|use|using|does|do|difference|vs|versus|better|when|which|example|help|formula|function|show)\b");
    }

    /// <summary>The answer: one function in depth, two compared, or the "start here" list.</summary>
    /// <param name="level">What the client's Excel can run (null = unknown).</param>
    public static string Explain(string message, ExcelLevel? level)
    {
        var functions = Mentioned(message);
        if (functions.Count >= 2 && Regex.IsMatch(message, @"\b(vs|versus|difference|differ|better|or|compare)\b", RegexOptions.IgnoreCase))
        {
            return Compare(functions[0], functions[1], level);
        }

        var text = new StringBuilder();
        foreach (var f in functions.Take(3))
        {
            text.AppendLine(Describe(f, level)).AppendLine();
        }

        return text.ToString().TrimEnd();
    }

    public static string Describe(ExcelFunction f, ExcelLevel? level)
    {
        var text = new StringBuilder($"# {f.Name}\n");
        text.AppendLine(f.What);
        text.AppendLine($"=" + f.Syntax);
        text.AppendLine($"  Example: {f.Example}");
        text.AppendLine($"  Works in: {Versions(f.Since)}");
        if (level is { } have && f.Since > have)
        {
            text.AppendLine($"⚠ Not in your Excel. {(f.Tip.Length > 0 ? f.Tip : "Ask me for another way to do it.")}");
        }
        else if (f.Tip.Length > 0)
        {
            text.AppendLine($"> Tip: {f.Tip}");
        }

        return text.ToString().TrimEnd();
    }

    private static string Compare(ExcelFunction a, ExcelFunction b, ExcelLevel? level)
    {
        var pair = new[] { a.Name, b.Name }.OrderBy(n => n, StringComparer.Ordinal).ToArray();
        var verdict = (pair[0], pair[1]) switch
        {
            ("VLOOKUP", "XLOOKUP") => "XLOOKUP is the modern VLOOKUP: exact match by default, looks left or right, survives inserted columns, " +
                                      "and has a built-in \"not found\" message. Use XLOOKUP if every Excel that opens the file is 2021 or 365; " +
                                      "otherwise INDEX/MATCH, which does the same in every Excel.",
            ("INDEX", "VLOOKUP") or ("MATCH", "VLOOKUP") => "INDEX/MATCH does everything VLOOKUP does, can look to the LEFT, and doesn't break when someone inserts a column. It works in every Excel.",
            ("COUNTIF", "COUNTIFS") or ("SUMIF", "SUMIFS") or ("AVERAGEIF", "AVERAGEIFS") =>
                $"{pair[1]} handles one condition or many, so learn that one. Careful: the order of the parts is different (in SUMIFS the sum range comes FIRST).",
            ("IFERROR", "IFNA") => "IFNA only catches \"not found\" (#N/A); IFERROR hides every error, including real mistakes. For lookups, IFNA is safer.",
            ("COUNT", "COUNTA") => "COUNT counts numbers only; COUNTA counts anything that isn't empty.",
            ("SUM", "SUBTOTAL") => "SUBTOTAL(9,…) ignores rows hidden by a filter; SUM adds everything. Use SUBTOTAL under filtered lists.",
            ("ROUND", "TEXT") => "ROUND changes the number; TEXT turns it into text you can't add up. Round for money, TEXT for labels.",
            _ => string.Empty,
        };

        var text = new StringBuilder($"# {a.Name} vs {b.Name}\n");
        if (verdict.Length > 0)
        {
            text.AppendLine(verdict).AppendLine();
        }

        text.AppendLine(Describe(a, level)).AppendLine().Append(Describe(b, level));
        return text.ToString();
    }

    /// <summary>"Which functions should I know?": the essentials, one line each.</summary>
    public static string EssentialsList(ExcelLevel? level)
    {
        var text = new StringBuilder("# The Excel functions that do most business work\n");
        foreach (var name in Essentials)
        {
            var f = Get(name)!;
            var note = level is { } have && f.Since > have ? " (not in your Excel)" : string.Empty;
            text.AppendLine($"  {f.Name}: {f.What}{note}");
        }

        return text.Append("> Say \"explain SUMIFS\" (or any of them) for an example and tips.").ToString();
    }

    public static bool AsksForEssentials(string message) =>
        Regex.IsMatch(message, @"\b(which|what|best|important|useful|top|essential|main|key)\b.*\b(functions|formulas)\b", RegexOptions.IgnoreCase) &&
        Mentioned(message).Count == 0;

    private static string Versions(ExcelLevel since) => since switch
    {
        ExcelLevel.Excel2019 => "Excel 2019, 2021, 2024 and 365",
        ExcelLevel.Excel2021 => "Excel 2021, 2024 and 365",
        ExcelLevel.Excel2024 => "Excel 2024 and 365",
        ExcelLevel.Office365 => "Microsoft 365 only",
        _ => "every Excel from 2013",
    };
}
