using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace Zayn.ExcelAddin.Smart;

/// <summary>How to split results over time: "per day", "weekly", "by month".</summary>
internal enum Period
{
    Day,
    Week,
    Month,
}

/// <summary>Dates from <see cref="From"/> up to, but not including, <see cref="Until"/>.</summary>
internal sealed record DateRange(DateTime From, DateTime Until, string Label)
{
    public bool Contains(DateTime day) => day >= From && day < Until;

    public DateTime LastDay => Until.AddDays(-1);
}

/// <summary>
/// Understands the ways people talk about dates: "today", "this week", "last month",
/// "November", "13/12/2026", "from 1 Dec to 10 Dec", "since Monday", "last 7 days".
/// </summary>
/// <remarks>
/// Zimbabwe writes the day first: 13/12/2026 is 13 December. When the second number can't be a
/// month (12/13/2026) we read it the American way rather than fail.
///
/// Weeks start on Monday. A date without a year means the most recent one that isn't in the
/// future: asked in January, "December" means last December.
///
/// Short words that are also everyday words or names ("may", "jan", "sat", "mar") count as dates
/// only next to a number or after "in", "for", "of", "during", "since": "may I see Jan's sales" is
/// not about May or January.
/// </remarks>
internal static class DateWords
{
    /// <summary>"Today" for this PC. Replaceable in tests so results don't depend on the clock.</summary>
    internal static Func<DateTime> Today { get; set; } = () => DateTime.Today;

    private static readonly string[] Months =
        { "january", "february", "march", "april", "may", "june", "july", "august", "september", "october", "november", "december" };

    private static readonly Dictionary<string, int> MonthShort = new(StringComparer.Ordinal)
    {
        ["jan"] = 1, ["feb"] = 2, ["mar"] = 3, ["apr"] = 4, ["jun"] = 6, ["jul"] = 7, ["aug"] = 8,
        ["sep"] = 9, ["sept"] = 9, ["oct"] = 10, ["nov"] = 11, ["dec"] = 12,
    };

    private static readonly string[] Weekdays = { "monday", "tuesday", "wednesday", "thursday", "friday", "saturday", "sunday" };

    private static readonly HashSet<string> ContextWords = new(StringComparer.Ordinal)
        { "in", "for", "of", "during", "since", "from", "on", "to", "until", "till", "and", "between" };

    private static readonly string[] CellFormats =
    {
        "d/M/yyyy", "dd/MM/yyyy", "d/M/yy", "d-M-yyyy", "dd-MM-yyyy", "yyyy-MM-dd", "yyyy/MM/dd", "d.M.yyyy",
        "d MMM yyyy", "dd MMM yyyy", "d MMMM yyyy", "d-MMM-yyyy", "dd-MMM-yyyy", "d-MMM-yy", "dd-MMM-yy",
        "ddd d MMM yyyy", "ddd dd MMM yyyy", "ddd d MMM", "ddd dd MMM", "d MMM", "dd MMM",
    };

    /// <summary>Words that are about dates; the sheet reader must never "correct" them into data.</summary>
    public static IReadOnlyCollection<string> Words { get; } = new HashSet<string>(
        Months.Concat(MonthShort.Keys).Concat(Weekdays).Concat(new[]
        {
            "today", "yesterday", "week", "weeks", "month", "months", "year", "years", "day", "days", "last", "past",
            "this", "since", "between", "until", "till", "daily", "weekly", "monthly", "date", "dates", "time", "ever", "overall",
        }), StringComparer.Ordinal);

    // ───────────────────────────── questions ─────────────────────────────

    /// <summary>The date range a question talks about, or null if it doesn't mention one.</summary>
    /// <param name="guesses">Receives a note when a misspelt month was understood ("“novembr” as November").</param>
    public static DateRange? Find(string message, ICollection<string>? guesses = null)
    {
        var today = Today().Date;
        var tokens = Tokenize(message);
        var text = " " + string.Join(" ", tokens) + " ";

        // 1. Fixed phrases.
        if (text.Contains(" today "))
        {
            return Day(today, "today");
        }

        if (text.Contains(" yesterday "))
        {
            return Day(today.AddDays(-1), "yesterday");
        }

        var monday = today.AddDays(-(((int)today.DayOfWeek + 6) % 7));
        var firstOfMonth = new DateTime(today.Year, today.Month, 1);
        if (text.Contains(" this week "))
        {
            return Range(monday, today.AddDays(1), "this week");
        }

        if (text.Contains(" last week ") || text.Contains(" past week "))
        {
            return Range(monday.AddDays(-7), monday, "last week");
        }

        if (text.Contains(" this month "))
        {
            return Range(firstOfMonth, today.AddDays(1), "this month");
        }

        if (text.Contains(" last month ") || text.Contains(" past month "))
        {
            return Range(firstOfMonth.AddMonths(-1), firstOfMonth, "last month");
        }

        if (text.Contains(" this year "))
        {
            return Range(new DateTime(today.Year, 1, 1), today.AddDays(1), "this year");
        }

        if (text.Contains(" last year "))
        {
            return Range(new DateTime(today.Year - 1, 1, 1), new DateTime(today.Year, 1, 1), "last year");
        }

        // "last 7 days", "past 2 weeks", "last 3 months": up to and including today.
        var recent = Regex.Match(text, @" (?:last|past) (\d{1,3}) (day|days|week|weeks|month|months) ");
        if (recent.Success)
        {
            var n = int.Parse(recent.Groups[1].Value, CultureInfo.InvariantCulture);
            var unit = recent.Groups[2].Value;
            var from = unit.StartsWith("day", StringComparison.Ordinal) ? today.AddDays(1 - n)
                : unit.StartsWith("week", StringComparison.Ordinal) ? today.AddDays(1 - (7 * n))
                : today.AddMonths(-n).AddDays(1);
            return Range(from, today.AddDays(1), $"last {n} {unit}");
        }

        // 2. Ranges and single dates, left to right.
        for (var i = 0; i < tokens.Count; i++)
        {
            // "since 1 Dec", "since monday": from then until today.
            if (tokens[i] == "since" && TryDay(tokens, i + 1, today, guesses, out var sinceDay, out _))
            {
                return Range(sinceDay, today.AddDays(1), "since " + sinceDay.ToString("d MMM yyyy", CultureInfo.InvariantCulture));
            }

            var start = tokens[i] is "from" or "between" ? i + 1 : i;
            if (TryRangeAt(tokens, start, today, guesses, out var range))
            {
                return range;
            }

            if (TryDay(tokens, i, today, guesses, out var day, out _))
            {
                return Day(day, null);
            }

            if (TryMonth(tokens, i, today, guesses, out var month, out _))
            {
                return month;
            }
        }

        return null;
    }

    /// <summary>"per day", "weekly", "by month"… or null.</summary>
    public static Period? FindPeriod(string message)
    {
        var text = " " + string.Join(" ", Tokenize(message)) + " ";
        bool Any(params string[] phrases) => phrases.Any(p => text.Contains(" " + p + " "));

        if (Any("per day", "by day", "daily", "each day", "every day", "by date", "per date", "day by day"))
        {
            return Period.Day;
        }

        if (Any("per week", "by week", "weekly", "each week", "every week", "week by week"))
        {
            return Period.Week;
        }

        if (Any("per month", "by month", "monthly", "each month", "every month", "month by month"))
        {
            return Period.Month;
        }

        return null;
    }

    /// <summary>"all time", "overall", "all dates": drop the date limit of the previous question.</summary>
    public static bool ClearsDates(string message)
    {
        var text = " " + string.Join(" ", Tokenize(message)) + " ";
        return text.Contains(" all time ") || text.Contains(" all dates ") || text.Contains(" overall ") || text.Contains(" ever ");
    }

    // ───────────────────────────── cells ─────────────────────────────

    /// <summary>A cell as a date: Excel's date numbers, or text like "13/12/2026" or "Mon 07 Dec".</summary>
    public static DateTime? FromCell(object? value)
    {
        switch (value)
        {
            case double serial when serial >= 1 && serial < 2_958_466:
                return DateTime.FromOADate(Math.Floor(serial)).Date;
            case DateTime date:
                return date.Date;
            case string text when text.Trim().Length >= 5:
                var trimmed = text.Trim();
                if (DateTime.TryParseExact(trimmed, CellFormats, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out var parsed))
                {
                    // No year in the text ("Mon 07 Dec"): .NET assumed this year; never the future.
                    var hasYear = Regex.IsMatch(trimmed, @"\d{4}|\d{1,2}[/\-.]\d{1,2}[/\-.]\d{2}");
                    return hasYear || parsed.Date <= Today().Date ? parsed.Date : parsed.Date.AddYears(-1);
                }

                return null;
            default:
                return null;
        }
    }

    /// <summary>The group a date belongs to, and where that group starts (for sorting).</summary>
    public static (string Key, DateTime Start) Bucket(DateTime day, Period period, bool showYear) => period switch
    {
        Period.Week => Week(day, showYear),
        Period.Month => (day.ToString("MMM yyyy", CultureInfo.InvariantCulture), new DateTime(day.Year, day.Month, 1)),
        _ => (day.ToString(showYear ? "ddd d MMM yyyy" : "ddd d MMM", CultureInfo.InvariantCulture), day),
    };

    /// <summary>Excel criteria for a range on a real-date column, for SUMIFS/COUNTIFS.</summary>
    public static string Criteria(string range, DateRange dates) =>
        $"{range},\">=\"&DATE({dates.From.Year},{dates.From.Month},{dates.From.Day}),{range},\"<\"&DATE({dates.Until.Year},{dates.Until.Month},{dates.Until.Day})";

    // ───────────────────────────── internals ─────────────────────────────

    private static (string, DateTime) Week(DateTime day, bool showYear)
    {
        var monday = day.AddDays(-(((int)day.DayOfWeek + 6) % 7));
        return ("Week of " + monday.ToString(showYear ? "d MMM yyyy" : "d MMM", CultureInfo.InvariantCulture), monday);
    }

    /// <summary>Lower-case words; keeps / - . inside numbers so 13/12/2026 stays one token; "13th" → "13".</summary>
    private static List<string> Tokenize(string message)
    {
        var cleaned = Regex.Replace(message.ToLowerInvariant(), @"(\d)(st|nd|rd|th)\b", "$1");
        cleaned = Regex.Replace(cleaned, @"\s[-–]\s", " to ");   // "1 dec - 10 dec"
        cleaned = Regex.Replace(cleaned, @"[^\p{L}\p{N}/\-.]+", " ");
        return cleaned.Split(' ')
            .Select(t => t.Trim('.', '-', '/'))
            .Where(t => t.Length > 0)
            .ToList();
    }

    /// <summary>"1 Dec to 10 Dec", "1/12 - 10/12", "1 to 10 December", "November to December".</summary>
    private static bool TryRangeAt(List<string> t, int i, DateTime today, ICollection<string>? guesses, out DateRange range)
    {
        range = null!;
        static bool IsJoin(string w) => w is "to" or "until" or "till" or "and" or "-";

        // Day to day.
        if (TryDay(t, i, today, guesses, out var from, out var used) && i + used < t.Count && IsJoin(t[i + used]) &&
            TryDay(t, i + used + 1, today, guesses, out var to, out _))
        {
            range = Ordered(from, to);
            return true;
        }

        // "1 to 10 december": the first day borrows the month of the second.
        if (i + 2 < t.Count && int.TryParse(t[i], NumberStyles.None, CultureInfo.InvariantCulture, out var firstDay) &&
            firstDay is >= 1 and <= 31 && IsJoin(t[i + 1]) && TryDay(t, i + 2, today, guesses, out var end, out _) &&
            firstDay <= DateTime.DaysInMonth(end.Year, end.Month))
        {
            range = Ordered(new DateTime(end.Year, end.Month, firstDay), end);
            return true;
        }

        // Month to month.
        if (TryMonth(t, i, today, guesses, out var m1, out var used1) && i + used1 < t.Count && IsJoin(t[i + used1]) &&
            TryMonth(t, i + used1 + 1, today, guesses, out var m2, out _))
        {
            var first = m1.From <= m2.From ? m1 : m2;
            var last = m1.From <= m2.From ? m2 : m1;
            range = new DateRange(first.From, last.Until, $"{first.Label} – {last.Label}");
            return true;
        }

        return false;
    }

    private static DateRange Ordered(DateTime a, DateTime b)
    {
        var from = a <= b ? a : b;
        var to = a <= b ? b : a;
        return Range(from, to.AddDays(1), null);
    }

    /// <summary>One day starting at token i: 13/12/2026, 2026-12-13, 13 dec [2026], dec 13 [2026], monday.</summary>
    private static bool TryDay(List<string> t, int i, DateTime today, ICollection<string>? guesses, out DateTime day, out int used)
    {
        day = default;
        used = 0;
        if (i >= t.Count)
        {
            return false;
        }

        var w = t[i];

        // Numeric forms. Dots only with a year: "2.5" is a price, not 2 May.
        var numeric = Regex.Match(w, @"^(\d{1,2})([/\-.])(\d{1,2})(?:\2(\d{2}|\d{4}))?$");
        if (numeric.Success && (numeric.Groups[2].Value != "." || numeric.Groups[4].Success))
        {
            var a = int.Parse(numeric.Groups[1].Value, CultureInfo.InvariantCulture);
            var b = int.Parse(numeric.Groups[3].Value, CultureInfo.InvariantCulture);
            if (a <= 12 && b > 12)
            {
                (a, b) = (b, a);   // 12/13/2026 can only be American: month first
            }

            int? year = numeric.Groups[4].Success ? FullYear(numeric.Groups[4].Value) : null;
            if (Build(year, b, a, today, out day))
            {
                used = 1;
                return true;
            }

            return false;
        }

        var iso = Regex.Match(w, @"^(\d{4})-(\d{1,2})-(\d{1,2})$");
        if (iso.Success)
        {
            used = 1;
            return Build(int.Parse(iso.Groups[1].Value, CultureInfo.InvariantCulture),
                int.Parse(iso.Groups[2].Value, CultureInfo.InvariantCulture),
                int.Parse(iso.Groups[3].Value, CultureInfo.InvariantCulture), today, out day);
        }

        // "13 dec [2026]"
        if (int.TryParse(w, NumberStyles.None, CultureInfo.InvariantCulture, out var d) && d is >= 1 and <= 31 &&
            i + 1 < t.Count && MonthNumber(t[i + 1], true, guesses) is int m)
        {
            var year = i + 2 < t.Count ? YearAt(t[i + 2]) : null;
            used = year == null ? 2 : 3;
            return Build(year, m, d, today, out day);
        }

        // "dec 13 [2026]"
        if (MonthNumber(w, true, guesses) is int m2 && i + 1 < t.Count &&
            int.TryParse(t[i + 1], NumberStyles.None, CultureInfo.InvariantCulture, out var d2) && d2 is >= 1 and <= 31)
        {
            var year = i + 2 < t.Count ? YearAt(t[i + 2]) : null;
            used = year == null ? 2 : 3;
            return Build(year, m2, d2, today, out day);
        }

        // "monday", "on friday", "last friday": the most recent one (today counts unless "last").
        var weekday = Array.IndexOf(Weekdays, w);
        if (weekday >= 0)
        {
            var target = (DayOfWeek)((weekday + 1) % 7);
            var back = ((int)today.DayOfWeek - (int)target + 7) % 7;
            if (back == 0 && i > 0 && t[i - 1] == "last")
            {
                back = 7;
            }

            day = today.AddDays(-back);
            used = 1;
            return true;
        }

        return false;
    }

    /// <summary>A whole month: "november", "nov 2025", "in may", "novembr" (typo).</summary>
    private static bool TryMonth(List<string> t, int i, DateTime today, ICollection<string>? guesses, out DateRange month, out int used)
    {
        month = null!;
        used = 0;
        if (i >= t.Count)
        {
            return false;
        }

        var year = i + 1 < t.Count ? YearAt(t[i + 1]) : null;
        var context = year != null || (i > 0 && ContextWords.Contains(t[i - 1]));
        if (MonthNumber(t[i], context, guesses) is not int m)
        {
            return false;
        }

        var y = year ?? (m > today.Month ? today.Year - 1 : today.Year);
        var from = new DateTime(y, m, 1);
        month = new DateRange(from, from.AddMonths(1), from.ToString("MMMM yyyy", CultureInfo.InvariantCulture));
        used = year == null ? 1 : 2;
        return true;
    }

    /// <param name="context">True next to a number or a word like "in": short or ambiguous names are allowed then.</param>
    private static int? MonthNumber(string word, bool context, ICollection<string>? guesses)
    {
        var full = Array.IndexOf(Months, word);
        if (full >= 0)
        {
            return word == "may" && !context ? null : full + 1;
        }

        if (MonthShort.TryGetValue(word, out var shortMonth))
        {
            return context ? shortMonth : null;
        }

        if (word.Length >= 5)
        {
            var typos = Enumerable.Range(0, 12).Where(m => Fuzzy.IsTypo(word, Months[m])).ToList();
            if (typos.Count == 1)
            {
                var name = CultureInfo.InvariantCulture.DateTimeFormat.GetMonthName(typos[0] + 1);
                guesses?.Add($"“{word}” as {name}");
                return typos[0] + 1;
            }
        }

        return null;
    }

    private static int? YearAt(string word) =>
        Regex.IsMatch(word, @"^(19|20)\d{2}$") ? int.Parse(word, CultureInfo.InvariantCulture) : null;

    private static int FullYear(string text)
    {
        var y = int.Parse(text, CultureInfo.InvariantCulture);
        return y < 100 ? 2000 + y : y;
    }

    /// <summary>Makes the date; without a year, the most recent one that isn't in the future.</summary>
    private static bool Build(int? year, int month, int day, DateTime today, out DateTime date)
    {
        date = default;
        if (month is < 1 or > 12 || day < 1)
        {
            return false;
        }

        var y = year ?? today.Year;
        if (day > DateTime.DaysInMonth(y, month))
        {
            return false;
        }

        date = new DateTime(y, month, day);
        if (year == null && date > today)
        {
            if (day > DateTime.DaysInMonth(y - 1, month))
            {
                return false;
            }

            date = new DateTime(y - 1, month, day);
        }

        return true;
    }

    private static DateRange Day(DateTime day, string? word)
    {
        var text = day.ToString("ddd d MMM yyyy", CultureInfo.InvariantCulture);
        return new DateRange(day, day.AddDays(1), word == null ? text : $"{word} ({text})");
    }

    /// <summary>A range with a readable label ("7–13 Dec 2026", or "last week (…)" when a word is given).</summary>
    internal static DateRange Make(DateTime from, DateTime until, string? word = null) => Range(from, until, word);

    private static DateRange Range(DateTime from, DateTime until, string? word)
    {
        // Invariant culture: English month names whatever the Windows language. "%d" is the day
        // number; a lone "d" would mean .NET's whole short-date pattern.
        static string F(DateTime d, string format) => d.ToString(format, CultureInfo.InvariantCulture);

        var last = until.AddDays(-1);
        var span = last == from ? F(from, "d MMM yyyy")
            : from.Year != last.Year ? $"{F(from, "d MMM yyyy")} – {F(last, "d MMM yyyy")}"
            : from.Month != last.Month ? $"{F(from, "d MMM")} – {F(last, "d MMM yyyy")}"
            : $"{F(from, "%d")}–{F(last, "d MMM yyyy")}";
        return new DateRange(from, until, word == null ? span : $"{word} ({span})");
    }
}
