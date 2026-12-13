using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace Zayn.ExcelAddin.Ui;

/// <summary>
/// Content of the Zayn side panel (an Excel "custom task pane").
/// For now a welcome screen; the chat arrives once the backend AI is ready.
/// </summary>
/// <remarks>
/// [ComVisible(true)] and a public parameterless constructor are required: Excel creates
/// this control through COM when the task pane is first shown.
/// </remarks>
[ComVisible(true)]
public sealed class ZaynPane : UserControl
{
    public ZaynPane()
    {
        BackColor = Color.White;
        Font = new Font(Brand.FontFamily, 10f);

        var header = new Label
        {
            Text = "Zayn",
            Dock = DockStyle.Top,
            Height = 52,
            BackColor = Brand.Primary,
            ForeColor = Color.White,
            Font = new Font(Brand.FontFamily, 15f, FontStyle.Bold),
            TextAlign = ContentAlignment.MiddleLeft,
            Padding = new Padding(16, 0, 0, 0),
        };

        var welcome = new Label
        {
            Text = "Hi, I'm Zayn.\n\n" +
                   "Soon you'll ask me about your sheet right here, in plain words, like:\n\n" +
                   "  “Total sales per branch this month”\n" +
                   "  “Which cells changed today?”",
            Dock = DockStyle.Fill,
            Padding = new Padding(16),
            ForeColor = Brand.Text,
        };

        var input = new TextBox
        {
            Text = "Ask anything… (coming soon)",
            Enabled = false,
            Dock = DockStyle.Fill,
            ForeColor = Brand.MutedText,
            BorderStyle = BorderStyle.FixedSingle,
        };

        var inputArea = new Panel { Dock = DockStyle.Bottom, Height = 48, Padding = new Padding(12) };
        inputArea.Controls.Add(input);

        // WinForms docking order: the Fill control is added FIRST, then the edges.
        // (Docking is laid out from the last-added control backwards.)
        Controls.Add(welcome);
        Controls.Add(inputArea);
        Controls.Add(header);
    }
}
