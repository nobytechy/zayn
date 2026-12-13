using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Linq;
using System.Windows.Forms;

namespace Zayn.ExcelAddin.Ui;

/// <summary>
/// A WhatsApp-style conversation: rounded bubbles, the user's on the right in green, Zayn's on
/// the left in white, plus an animated "typing" bubble while Zayn is thinking.
/// </summary>
/// <remarks>
/// Owner-drawn: instead of one WinForms control per message (slow, flickers), this one control
/// measures and paints every bubble itself. Double-buffering removes flicker.
///
/// Layout is recalculated on every resize, so bubbles re-wrap when the pane gets wider or narrower.
/// Painted text can't be selected, so: double-click a bubble to copy it, or right-click for
/// "Copy this message", "Copy last answer" and "Copy conversation".
/// </remarks>
internal sealed class ChatView : Panel
{
    private const int Edge = 12;        // space between bubbles and the panel edge
    private const int Gap = 8;          // space between bubbles
    private const int PadX = 12;        // space inside a bubble, left/right
    private const int PadY = 8;         // space inside a bubble, top/bottom
    private const int Radius = 12;
    private const TextFormatFlags TextFlags =
        TextFormatFlags.WordBreak | TextFormatFlags.TextBoxControl | TextFormatFlags.NoPrefix |
        TextFormatFlags.PreserveGraphicsTranslateTransform;   // lets text scroll with the bubbles

    private readonly List<Bubble> _bubbles = new();
    private readonly Timer _dotsTimer = new() { Interval = 350 };
    private readonly ToolTip _toast = new();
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
        Font = new Font(Brand.FontFamily, 10f);

        _dotsTimer.Tick += (_, _) =>
        {
            _dots = (_dots % 3) + 1;
            Invalidate();
        };

        var menu = new ContextMenuStrip();
        var copyThis = menu.Items.Add("Copy this message", null, (_, _) => Copy(_clicked?.Text));
        menu.Opening += (_, _) => copyThis.Enabled = _clicked != null;
        menu.Items.Add("Copy last answer", null, (_, _) => Copy(_bubbles.LastOrDefault(b => !b.FromUser)?.Text));
        menu.Items.Add("Copy conversation", null, (_, _) =>
            Copy(string.Join(Environment.NewLine + Environment.NewLine,
                _bubbles.Select(b => (b.FromUser ? "You: " : "Zayn: ") + b.Text))));
        ContextMenuStrip = menu;
    }

    public void Add(string text, bool fromUser)
    {
        _bubbles.Add(new Bubble(text, fromUser));
        Relayout();
        ScrollToEnd();
    }

    /// <summary>Shows or hides the animated "● ● ●" bubble.</summary>
    public bool Thinking
    {
        get => _thinking;
        set
        {
            _thinking = value;
            if (value)
            {
                _dots = 1;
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

    /// <summary>Remembers which bubble was right-clicked, for "Copy this message".</summary>
    protected override void OnMouseDown(MouseEventArgs e)
    {
        base.OnMouseDown(e);
        _clicked = BubbleAt(e.Location);
    }

    /// <summary>Double-click a bubble to copy its text.</summary>
    protected override void OnMouseDoubleClick(MouseEventArgs e)
    {
        base.OnMouseDoubleClick(e);
        var bubble = BubbleAt(e.Location);
        if (bubble != null)
        {
            Copy(bubble.Text);
            _toast.Show("Copied", this, e.Location.X + 12, e.Location.Y + 12, 900);
        }
    }

    protected override void OnResize(EventArgs eventargs)
    {
        base.OnResize(eventargs);
        Relayout();
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        base.OnPaint(e);
        var g = e.Graphics;
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.TranslateTransform(AutoScrollPosition.X, AutoScrollPosition.Y);   // scrolling

        foreach (var bubble in _bubbles)
        {
            DrawBubble(g, bubble.Bounds, bubble.FromUser);
            TextRenderer.DrawText(g, bubble.Text, Font, Rectangle.Inflate(bubble.Bounds, -PadX, -PadY), Brand.Text, TextFlags);
        }

        if (_thinking)
        {
            DrawBubble(g, _thinkingBounds, fromUser: false);
            var dots = string.Join(" ", Enumerable.Repeat("●", _dots));
            TextRenderer.DrawText(g, dots, Font, Rectangle.Inflate(_thinkingBounds, -PadX, -PadY), Brand.MutedText, TextFlags);
        }
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            _dotsTimer.Dispose();
            _toast.Dispose();
            Font.Dispose();
        }

        base.Dispose(disposing);
    }

    /// <summary>Measures every bubble for the current width and sets the scrollable height.</summary>
    private void Relayout()
    {
        var width = ClientSize.Width;
        var maxBubble = Math.Max(120, (int)((width - (2 * Edge)) * 0.85));
        var y = Edge;

        foreach (var bubble in _bubbles)
        {
            var text = TextRenderer.MeasureText(bubble.Text, Font, new Size(maxBubble - (2 * PadX), int.MaxValue), TextFlags);
            var w = Math.Min(maxBubble, text.Width + (2 * PadX));
            var h = text.Height + (2 * PadY);
            var x = bubble.FromUser ? width - Edge - w : Edge;
            bubble.Bounds = new Rectangle(x, y, w, h);
            y += h + Gap;
        }

        if (_thinking)
        {
            _thinkingBounds = new Rectangle(Edge, y, 64, Font.Height + (2 * PadY));
            y += _thinkingBounds.Height + Gap;
        }

        AutoScrollMinSize = new Size(0, y);
        Invalidate();
    }

    /// <summary>Screen point → bubble, allowing for the current scroll position.</summary>
    private Bubble? BubbleAt(Point point)
    {
        var content = new Point(point.X - AutoScrollPosition.X, point.Y - AutoScrollPosition.Y);
        return _bubbles.FirstOrDefault(b => b.Bounds.Contains(content));
    }

    private void ScrollToEnd() =>
        AutoScrollPosition = new Point(0, Math.Max(0, AutoScrollMinSize.Height - ClientSize.Height));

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

    private static void Copy(string? text)
    {
        if (!string.IsNullOrEmpty(text))
        {
            Clipboard.SetText(text);
        }
    }

    private sealed class Bubble
    {
        public Bubble(string text, bool fromUser)
        {
            Text = text;
            FromUser = fromUser;
        }

        public string Text { get; }

        public bool FromUser { get; }

        public Rectangle Bounds { get; set; }
    }
}
