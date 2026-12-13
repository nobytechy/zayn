namespace Zayn.ExcelAddin.Smart;

/// <summary>
/// Short answers by default. A skill writes its full answer and puts <see cref="More"/> where
/// the essentials end; the chat shows the part before it, and "how?" / "more" shows the rest
/// (the Excel formula, the full breakdown, tips). Beginners aren't buried in detail, and the
/// detail is one word away for anyone who wants to learn.
/// </summary>
internal static class Answers
{
    /// <summary>Marks where the details start. Never shown.</summary>
    public const string More = "\u0001more\u0001";

    public static (string Shown, string? Details) Split(string text)
    {
        var at = text.IndexOf(More, System.StringComparison.Ordinal);
        if (at < 0)
        {
            return (text, null);
        }

        var details = text.Substring(at + More.Length).Trim();
        return (text.Substring(0, at).TrimEnd(), details.Length == 0 ? null : details);
    }
}
