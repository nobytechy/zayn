using System.Drawing;
using System.Windows.Forms;

namespace Zayn.ExcelAddin.Ui;

/// <summary>
/// Brand bar: logo, "Zayn", and a status line ("Your data analyst" / "thinking…"), like a
/// chat app shows "online" / "typing…".
/// </summary>
/// <remarks>
/// Painted, not built from Labels: positions come from the measured font heights, so nothing
/// is clipped when Windows display scaling is 125% or 150% (Labels at fixed pixel positions
/// overlapped and hid the subtitle at higher scaling).
/// </remarks>
internal sealed class ChatHeader : Control
{
    private readonly Font _title = new(Brand.FontFamily, 12.5f, FontStyle.Bold);
    private readonly Font _subtitle = new(Brand.FontFamily, 8.5f);
    private readonly Image _logo = Brand.Logo();
    private string _status = "Your data analyst in Excel";

    public ChatHeader()
    {
        DoubleBuffered = true;
        ResizeRedraw = true;
        BackColor = Brand.Primary;
        Height = _title.Height + _subtitle.Height + 24;
    }

    public string Status
    {
        get => _status;
        set
        {
            _status = value;
            Invalidate();
        }
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        base.OnPaint(e);
        var g = e.Graphics;
        g.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;

        var logoSize = Height - 20;
        g.DrawImage(_logo, new Rectangle(14, (Height - logoSize) / 2, logoSize, logoSize));

        var textX = 14 + logoSize + 10;
        var block = _title.Height + _subtitle.Height;
        var top = (Height - block) / 2;
        TextRenderer.DrawText(g, "Zayn", _title, new Point(textX, top), Color.White, TextFormatFlags.NoPrefix);
        TextRenderer.DrawText(g, _status, _subtitle, new Rectangle(textX, top + _title.Height, Width - textX - 8, _subtitle.Height),
            Brand.HeaderSubtitle, TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis | TextFormatFlags.SingleLine);
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            _title.Dispose();
            _subtitle.Dispose();
            _logo.Dispose();
        }

        base.Dispose(disposing);
    }
}
