using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace Zayn.ExcelAddin.Ui;

/// <summary>
/// The conversation: "You · 20:29" / "Zayn · 20:29" above each bubble, formatted answers, a Copy
/// button on every Zayn reply, and a visible "Zayn is thinking…" bubble.
/// </summary>
/// <remarks>
/// Answers use a few plain-text conventions, so every skill gets the same formatting for free
/// and copied text still reads well when pasted anywhere:
///   "# Heading"        → bold heading
///   "  Name: value"    → name on the left, value right-aligned (rankings, totals)
///   "=SUMIFS(…)"       → formula, in a code box
///   "> note"           → small grey note
///   "⚠ …" / "✅ …"      → bold line
///
/// Owner-drawn (one control paints everything): fast, no flicker, and full control of the look.
/// </remarks>
internal sealed class ChatView : Panel
{
    private const int Edge = 12;         // space between bubbles and the panel edge
    private const int Gap = 12;          // space between messages
    private const int PadX = 12;         // inside a bubble, left/right
    private const int PadY = 9;          // inside a bubble, top/bottom
    private const int Radius = 10;
    private const int MetaHeight = 17;   // "Zayn · 20:29" line above a bubble
    private const int FooterHeight = 20; // "Copy" line inside Zayn bubbles
    private const int LineGap = 3;

    private const TextFormatFlags Wrap =
        TextFormatFlags.WordBreak | TextFormatFlags.TextBoxControl | TextFormatFlags.NoPrefix |
        TextFormatFlags.PreserveGraphicsTranslateTransform;   // lets text scroll with the bubbles

    private const TextFormatFlags OneLine =
        TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix | TextFormatFlags.PreserveGraphicsTranslateTransform;

    private static readonly Regex RowPattern = new(@"^\s{2,}(?<key>.+?):\s+(?<value>.+)$", RegexOptions.Compiled);

    private readonly List<Bubble> _bubbles = new();
    private readonly Timer _dotsTimer = new() { Interval = 400 };
    private readonly ToolTip _toast = new();
    private readonly Font _text = new(Brand.FontFamily, 10f);
    private readonly Font _bold = new(Brand.FontFamily, 10f, FontStyle.Bold);
    private readonly Font _meta = new(Brand.FontFamily, 8f);
    private readonly Font _note = new(Brand.FontFamily, 8.5f);
    private readonly Font _code = new("Consolas", 9f);
    private Bubble? _clicked;
    private Rectangle _thinkingBounds;
    private bool _thinking;
    private int _dots = 1;

    public ChatView()
    {
        AutoScroll = true;
        DoubleBuffered = true;
        ResizeRedraw = true;
        BackColor = Brand.ChatBackground;

        _dotsTimer.Tick += (_, _) =>
        {
            _dots = (_dots % 3) + 1;
            Invalidate();
        };

        var menu = new ContextMenuStrip();
        var copyThis = menu.Items.Add("Copy this message", null, (_, _) => Copy(_clicked));
        menu.Opening += (_, _) => copyThis.Enabled = _clicked != null;
        menu.Items.Add("Copy last answer", null, (_, _) => Copy(_bubbles.LastOrDefault(b => !b.FromUser)));
        menu.Items.Add("Copy conversation", null, (_, _) =>
            SetClipboard(string.Join(Environment.NewLine + Environment.NewLine,
                _bubbles.Select(b => $"{(b.FromUser ? "You" : "Zayn")} ({b.Time}): {PlainText(b.Text)}"))));
        ContextMenuStrip = menu;
    }

    public void Add(string text, bool fromUser)
    {
        _bubbles.Add(new Bubble(text, fromUser, DateTime.Now.ToString("HH:mm"), fromUser ? UserLines(text) : Parse(text)));
        Relayout();
        ScrollToEnd();
    }

    /// <summary>Shows or hides the "Zayn is thinking…" bubble.</summary>
    public bool Thinking
    {
        get => _thinking;
        set
        {
            if (_thinking == value)
            {
                return;
            }

            _thinking = value;
            _dots = 1;
            if (value)
            {
                _dotsTimer.Start();
            }
            else
            {
                _dotsTimer.Stop();
            }

            Relayout();
            ScrollToEnd();
        }
    }

    // ───────────────────────────── mouse ─────────────────────────────

    protected override void OnMouseDown(MouseEventArgs e)
    {
        base.OnMouseDown(e);
        _clicked = BubbleAt(e.Location);   // for "Copy this message" on right-click
    }

    protected override void OnMouseMove(MouseEventArgs e)
    {
        base.OnMouseMove(e);
        Cursor = CopyButtonAt(e.Location) != null ? Cursors.Hand : Cursors.Default;
    }

    protected override void OnMouseClick(MouseEventArgs e)
    {
        base.OnMouseClick(e);
        if (e.Button == MouseButtons.Left && CopyButtonAt(e.Location) is { } bubble)
        {
            Copy(bubble);
            _toast.Show("Copied", this, e.Location.X - 20, e.Location.Y - 28, 900);
        }
    }

    protected override void OnMouseDoubleClick(MouseEventArgs e)
    {
        base.OnMouseDoubleClick(e);
        if (BubbleAt(e.Location) is { } bubble)
        {
            Copy(bubble);
            _toast.Show("Copied", this, e.Location.X + 12, e.Location.Y + 12, 900);
        }
    }

    protected override void OnResize(EventArgs eventargs)
    {
        base.OnResize(eventargs);
        Relayout();
    }

    // ───────────────────────────── painting ─────────────────────────────

    protected override void OnPaint(PaintEventArgs e)
    {
        base.OnPaint(e);
        var g = e.Graphics;
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.TranslateTransform(AutoScrollPosition.X, AutoScrollPosition.Y);   // scrolling

        foreach (var bubble in _bubbles)
        {
            DrawMeta(g, bubble.FromUser ? "You" : "Zayn", bubble.Time, bubble.Bounds, bubble.FromUser);
            DrawBubble(g, bubble.Bounds, bubble.FromUser);
            foreach (var (line, rect) in bubble.Layout)
            {
                DrawLine(g, line, rect);
            }

            if (!bubble.FromUser)
            {
                TextRenderer.DrawText(g, "⧉ Copy", _meta, bubble.CopyBounds, Brand.Primary,
                    OneLine | TextFormatFlags.Right | TextFormatFlags.VerticalCenter);
            }
        }

        if (_thinking)
        {
            DrawMeta(g, "Zayn", string.Empty, _thinkingBounds, fromUser: false);
            DrawBubble(g, _thinkingBounds, fromUser: false);
            var text = "Zayn is thinking" + new string('.', _dots);
            TextRenderer.DrawText(g, text, _text, Rectangle.Inflate(_thinkingBounds, -PadX, -PadY), Brand.MutedText, OneLine);
        }
    }

    private void DrawMeta(Graphics g, string who, string time, Rectangle bubble, bool fromUser)
    {
        var meta = new Rectangle(bubble.X, bubble.Y - MetaHeight, bubble.Width, MetaHeight - 2);
        var label = time.Length > 0 ? $"{who} · {time}" : who;
        TextRenderer.DrawText(g, label, _meta, meta, Brand.MutedText,
            OneLine | TextFormatFlags.Bottom | (fromUser ? TextFormatFlags.Right : TextFormatFlags.Left));
    }

    private void DrawLine(Graphics g, Line line, Rectangle rect)
    {
        switch (line.Kind)
        {
            case Kind.Heading:
            case Kind.Strong:
                TextRenderer.DrawText(g, line.Text, _bold, rect, Brand.Text, Wrap);
                break;
            case Kind.Note:
                TextRenderer.DrawText(g, line.Text, _note, rect, Brand.MutedText, Wrap);
                break;
            case Kind.Code:
                using (var box = Rounded(rect, 4))
                using (var fill = new SolidBrush(Brand.CodeBackground))
                {
                    g.FillPath(fill, box);
                }

                TextRenderer.DrawText(g, line.Text, _code, Rectangle.Inflate(rect, -6, -3), Brand.Text, Wrap);
                break;
            case Kind.Row:
                var starred = line.Text.StartsWith("★", StringComparison.Ordinal);
                var valueWidth = TextRenderer.MeasureText(line.Value, _text, Size.Empty, OneLine).Width;
                var keyRect = new Rectangle(rect.X, rect.Y, Math.Max(40, rect.Width - valueWidth - 10), rect.Height);
                TextRenderer.DrawText(g, line.Text, starred ? _bold : _text, keyRect, Brand.Text, Wrap);
                TextRenderer.DrawText(g, line.Value, starred ? _bold : _text, rect, Brand.Text, OneLine | TextFormatFlags.Right);
                break;
            case Kind.Blank:
                break;
            default:
                TextRenderer.DrawText(g, line.Text, _text, rect, Brand.Text, Wrap);
                break;
        }
    }

    private static void DrawBubble(Graphics g, Rectangle bounds, bool fromUser)
    {
        using var path = Rounded(bounds, Radius);
        using var fill = new SolidBrush(fromUser ? Brand.UserBubble : Brand.ZaynBubble);
        g.FillPath(fill, path);
        if (!fromUser)
        {
            using var border = new Pen(Brand.BubbleBorder);
            g.DrawPath(border, path);
        }
    }

    // ───────────────────────────── layout ─────────────────────────────

    /// <summary>Measures every bubble for the current width and sets the scrollable height.</summary>
    private void Relayout()
    {
        var width = ClientSize.Width;
        var maxBubble = Math.Max(160, (int)((width - (2 * Edge)) * 0.88));
        var y = Edge;

        foreach (var bubble in _bubbles)
        {
            y += MetaHeight;
            var structured = bubble.Lines.Any(l => l.Kind is Kind.Row or Kind.Code);
            var inner = structured
                ? maxBubble - (2 * PadX)
                : Math.Min(maxBubble - (2 * PadX), bubble.Lines.Select(l => NaturalWidth(l)).DefaultIfEmpty(20).Max());

            bubble.Layout.Clear();
            var lineY = y + PadY;
            foreach (var line in bubble.Lines)
            {
                var h = LineHeight(line, inner);
                bubble.Layout.Add((line, new Rectangle(Edge + PadX, lineY, inner, h)));
                lineY += h + LineGap;
            }

            var footer = bubble.FromUser ? 0 : FooterHeight;
            var bubbleWidth = inner + (2 * PadX);
            var bubbleHeight = lineY - y - LineGap + PadY + footer;
            var x = bubble.FromUser ? width - Edge - bubbleWidth : Edge;

            // Shift the measured lines to the bubble's real x (user bubbles sit on the right).
            for (var i = 0; i < bubble.Layout.Count; i++)
            {
                var (line, rect) = bubble.Layout[i];
                bubble.Layout[i] = (line, new Rectangle(x + PadX, rect.Y, rect.Width, rect.Height));
            }

            bubble.Bounds = new Rectangle(x, y, bubbleWidth, bubbleHeight);
            bubble.CopyBounds = new Rectangle(x + bubbleWidth - PadX - 70, y + bubbleHeight - FooterHeight - 4, 70, FooterHeight);
            y += bubbleHeight + Gap;
        }

        if (_thinking)
        {
            y += MetaHeight;
            var size = TextRenderer.MeasureText("Zayn is thinking...", _text, Size.Empty, OneLine);
            _thinkingBounds = new Rectangle(Edge, y, size.Width + (2 * PadX) + 6, size.Height + (2 * PadY));
            y += _thinkingBounds.Height + Gap;
        }

        AutoScrollMinSize = new Size(0, y);
        Invalidate();
    }

    private int NaturalWidth(Line line) => line.Kind switch
    {
        Kind.Heading or Kind.Strong => TextRenderer.MeasureText(line.Text, _bold, Size.Empty, OneLine).Width,
        Kind.Note => TextRenderer.MeasureText(line.Text, _note, Size.Empty, OneLine).Width,
        Kind.Blank => 0,
        _ => TextRenderer.MeasureText(line.Text, _text, Size.Empty, OneLine).Width,
    } + 4;

    private int LineHeight(Line line, int width)
    {
        Size Measure(string text, Font font, int w) => TextRenderer.MeasureText(text.Length == 0 ? " " : text, font, new Size(Math.Max(20, w), int.MaxValue), Wrap);

        return line.Kind switch
        {
            Kind.Blank => 4,
            Kind.Heading or Kind.Strong => Measure(line.Text, _bold, width).Height,
            Kind.Note => Measure(line.Text, _note, width).Height,
            Kind.Code => Measure(line.Text, _code, width - 12).Height + 6,
            Kind.Row => Math.Max(
                Measure(line.Text, _text, width - TextRenderer.MeasureText(line.Value, _text, Size.Empty, OneLine).Width - 10).Height,
                _text.Height),
            _ => Measure(line.Text, _text, width).Height,
        };
    }

    private void ScrollToEnd() =>
        AutoScrollPosition = new Point(0, Math.Max(0, AutoScrollMinSize.Height - ClientSize.Height));

    // ───────────────────────────── text → lines ─────────────────────────────

    private enum Kind
    {
        Text,
        Heading,
        Strong,
        Row,
        Code,
        Note,
        Blank,
    }

    private sealed record Line(Kind Kind, string Text, string Value = "");

    private static List<Line> UserLines(string text) =>
        text.Replace("\r", string.Empty).Split('\n').Select(l => new Line(Kind.Text, l)).ToList();

    private static List<Line> Parse(string text)
    {
        var lines = new List<Line>();
        foreach (var raw in text.Replace("\r", string.Empty).Split('\n'))
        {
            var trimmed = raw.Trim();
            if (trimmed.Length == 0)
            {
                lines.Add(new Line(Kind.Blank, string.Empty));
            }
            else if (raw.StartsWith("# ", StringComparison.Ordinal))
            {
                lines.Add(new Line(Kind.Heading, raw.Substring(2).Trim()));
            }
            else if (raw.StartsWith(">", StringComparison.Ordinal))
            {
                lines.Add(new Line(Kind.Note, raw.Substring(1).Trim()));
            }
            else if (trimmed.StartsWith("=", StringComparison.Ordinal))
            {
                lines.Add(new Line(Kind.Code, trimmed));
            }
            else if (RowPattern.Match(raw) is { Success: true } row)
            {
                lines.Add(new Line(Kind.Row, row.Groups["key"].Value.Trim(), row.Groups["value"].Value.Trim()));
            }
            else if (trimmed.StartsWith("⚠", StringComparison.Ordinal) || trimmed.StartsWith("✅", StringComparison.Ordinal))
            {
                lines.Add(new Line(Kind.Strong, trimmed));
            }
            else
            {
                lines.Add(new Line(Kind.Text, trimmed));
            }
        }

        // No blank lines at the very start or end of a bubble.
        while (lines.Count > 0 && lines[0].Kind == Kind.Blank)
        {
            lines.RemoveAt(0);
        }

        while (lines.Count > 0 && lines[lines.Count - 1].Kind == Kind.Blank)
        {
            lines.RemoveAt(lines.Count - 1);
        }

        return lines;
    }

    /// <summary>What gets copied: the answer without the "# " and "> " formatting marks.</summary>
    private static string PlainText(string text) =>
        string.Join(Environment.NewLine, text.Replace("\r", string.Empty).Split('\n')
            .Select(l => l.StartsWith("# ", StringComparison.Ordinal) ? l.Substring(2) : l.StartsWith(">", StringComparison.Ordinal) ? l.Substring(1).TrimStart() : l));

    // ───────────────────────────── helpers ─────────────────────────────

    private Bubble? BubbleAt(Point point)
    {
        var content = new Point(point.X - AutoScrollPosition.X, point.Y - AutoScrollPosition.Y);
        return _bubbles.FirstOrDefault(b => b.Bounds.Contains(content));
    }

    private Bubble? CopyButtonAt(Point point)
    {
        var content = new Point(point.X - AutoScrollPosition.X, point.Y - AutoScrollPosition.Y);
        return _bubbles.FirstOrDefault(b => !b.FromUser && b.CopyBounds.Contains(content));
    }

    private static void Copy(Bubble? bubble)
    {
        if (bubble != null)
        {
            SetClipboard(PlainText(bubble.Text));
        }
    }

    private static void SetClipboard(string text)
    {
        if (text.Length > 0)
        {
            Clipboard.SetText(text);
        }
    }

    private static GraphicsPath Rounded(Rectangle r, int radius)
    {
        var d = Math.Min(radius * 2, Math.Min(r.Width, r.Height));
        var path = new GraphicsPath();
        path.AddArc(r.X, r.Y, d, d, 180, 90);
        path.AddArc(r.Right - d, r.Y, d, d, 270, 90);
        path.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
        path.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
        path.CloseFigure();
        return path;
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            _dotsTimer.Dispose();
            _toast.Dispose();
            _text.Dispose();
            _bold.Dispose();
            _meta.Dispose();
            _note.Dispose();
            _code.Dispose();
        }

        base.Dispose(disposing);
    }

    private sealed class Bubble
    {
        public Bubble(string text, bool fromUser, string time, List<Line> lines)
        {
            Text = text;
            FromUser = fromUser;
            Time = time;
            Lines = lines;
        }

        public string Text { get; }

        public bool FromUser { get; }

        public string Time { get; }

        public List<Line> Lines { get; }

        public List<(Line Line, Rectangle Rect)> Layout { get; } = new();

        public Rectangle Bounds { get; set; }

        public Rectangle CopyBounds { get; set; }
    }
}
