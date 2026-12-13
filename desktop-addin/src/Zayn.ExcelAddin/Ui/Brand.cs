using System.Drawing;
using System.IO;
using System.Reflection;

namespace Zayn.ExcelAddin.Ui;

/// <summary>
/// Zayn's look in one place: colours, fonts, logo. Change the brand here, not in every screen.
/// </summary>
internal static class Brand
{
    public static readonly Color Primary = Color.FromArgb(15, 123, 95);   // #0F7B5F emerald
    public static readonly Color Text = Color.FromArgb(40, 40, 40);
    public static readonly Color MutedText = Color.FromArgb(110, 110, 110);

    // Chat colours (WhatsApp-inspired: familiar to every user, no training needed)
    public static readonly Color ChatBackground = Color.FromArgb(245, 245, 242);
    public static readonly Color UserBubble = Color.FromArgb(220, 248, 198);   // #DCF8C6
    public static readonly Color ZaynBubble = Color.White;
    public static readonly Color BubbleBorder = Color.FromArgb(227, 227, 227);
    public static readonly Color CodeBackground = Color.FromArgb(243, 244, 246);
    public static readonly Color InputBorder = Color.FromArgb(210, 214, 218);
    public static readonly Color HeaderSubtitle = Color.FromArgb(214, 238, 230);

    public static readonly Color Idle = Color.FromArgb(158, 158, 158);    // grey: not watching
    public static readonly Color Alert = Color.FromArgb(232, 163, 23);    // amber: changes recorded

    public const string FontFamily = "Segoe UI";

    /// <summary>
    /// Draws a round status icon at runtime (coloured circle + white symbol), so the ribbon can
    /// show live state without shipping one image file per state.
    /// </summary>
    public static Bitmap StatusIcon(Color colour, string symbol)
    {
        var bitmap = new Bitmap(32, 32);
        using var g = Graphics.FromImage(bitmap);
        g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
        g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;

        using var fill = new SolidBrush(colour);
        g.FillEllipse(fill, 2, 2, 28, 28);

        using var font = new Font(FontFamily, 15f, FontStyle.Bold, GraphicsUnit.Pixel);
        using var centred = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center };
        g.DrawString(symbol, font, Brushes.White, new RectangleF(0, 1, 32, 32), centred);
        return bitmap;
    }

    /// <summary>
    /// Loads the logo that is embedded inside our DLL (see EmbeddedResource in the .csproj).
    /// Embedding means there's no loose image file to lose or tamper with on the client's PC.
    /// </summary>
    public static Bitmap Logo()
    {
        using var stream = Assembly.GetExecutingAssembly().GetManifestResourceStream("zayn-logo.png")
            ?? throw new FileNotFoundException("Embedded resource zayn-logo.png is missing.");

        // GDI+ quirk: a Bitmap made from a stream needs that stream open for its whole life.
        // Copying it into a new Bitmap lets us close the stream safely.
        using var fromStream = new Bitmap(stream);
        return new Bitmap(fromStream);
    }
}
