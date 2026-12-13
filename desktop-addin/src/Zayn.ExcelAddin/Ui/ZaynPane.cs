using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using ExcelDna.Integration;
using Zayn.ExcelAddin.Diagnostics;
using Zayn.ExcelAddin.Smart;

namespace Zayn.ExcelAddin.Ui;

/// <summary>
/// The Zayn chat, inside Excel's side panel.
/// </summary>
/// <remarks>
/// Layout, top to bottom: brand header · quick-action buttons · conversation · input box.
///
/// Threading: this control lives on Excel's main thread. Skills that read the workbook are
/// queued with QueueAsMacro, so they run when Excel is ready (not while the user is mid-edit),
/// then the answer is added to the conversation.
///
/// This is a native WinForms version: fast, no dependencies, works on Windows 7.
/// A richer WhatsApp-style look can come later by hosting our React UI in WebView2.
/// </remarks>
[ComVisible(true)]
public sealed class ZaynPane : UserControl
{
    private readonly RichTextBox _conversation;
    private readonly TextBox _input;
    private readonly Button _send;
    private bool _busy;

    // Created once and reused: each Font holds a Windows GDI handle, a limited resource.
    // Creating new fonts per message would leak handles over a long chat.
    private readonly Font _nameFont = new(Brand.FontFamily, 9f, FontStyle.Bold);
    private readonly Font _textFont = new(Brand.FontFamily, 10f, FontStyle.Regular);

    public ZaynPane()
    {
        BackColor = Color.White;
        Font = new Font(Brand.FontFamily, 10f);

        var header = new Label
        {
            Text = "Zayn",
            Dock = DockStyle.Top,
            Height = 48,
            BackColor = Brand.Primary,
            ForeColor = Color.White,
            Font = new Font(Brand.FontFamily, 14f, FontStyle.Bold),
            TextAlign = ContentAlignment.MiddleLeft,
            Padding = new Padding(16, 0, 0, 0),
        };

        var quickActions = new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            Height = 44,
            Padding = new Padding(10, 8, 10, 0),
            WrapContents = false,
        };
        quickActions.Controls.Add(QuickButton("Check my sheet"));
        quickActions.Controls.Add(QuickButton("What's the total?"));

        _conversation = new RichTextBox
        {
            Dock = DockStyle.Fill,
            ReadOnly = true,
            BorderStyle = BorderStyle.None,
            BackColor = Color.White,
            ScrollBars = RichTextBoxScrollBars.Vertical,
            DetectUrls = false,
        };

        _input = new TextBox { Dock = DockStyle.Fill, BorderStyle = BorderStyle.FixedSingle };
        _input.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;   // no "ding", no newline
                Send(_input.Text);
            }
        };

        _send = new Button
        {
            Text = "Send",
            Dock = DockStyle.Right,
            Width = 64,
            FlatStyle = FlatStyle.Flat,
            BackColor = Brand.Primary,
            ForeColor = Color.White,
        };
        _send.FlatAppearance.BorderSize = 0;
        _send.Click += (_, _) => Send(_input.Text);

        var inputArea = new Panel { Dock = DockStyle.Bottom, Height = 46, Padding = new Padding(10, 8, 10, 10) };
        inputArea.Controls.Add(_input);
        inputArea.Controls.Add(_send);

        // WinForms docking order: the Fill control is added FIRST, then the edges.
        Controls.Add(_conversation);
        Controls.Add(inputArea);
        Controls.Add(quickActions);
        Controls.Add(header);

        AddMessage("Zayn", Assistant.Greeting);
    }

    private Button QuickButton(string text)
    {
        var button = new Button
        {
            Text = text,
            AutoSize = true,
            FlatStyle = FlatStyle.Flat,
            ForeColor = Brand.Primary,
            BackColor = Color.White,
        };
        button.FlatAppearance.BorderColor = Brand.Primary;
        button.Click += (_, _) => Send(text);
        return button;
    }

    private void Send(string text)
    {
        text = text.Trim();
        if (text.Length == 0 || _busy)
        {
            return;
        }

        AddMessage("You", text);
        _input.Clear();
        SetBusy(true);
        Log.Debug("Chat: message sent");   // never log what was asked

        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            string reply;
            try
            {
                reply = Assistant.Reply(text);
            }
            catch (COMException ex) when (Excel.ExcelBusy.IsBusy(ex))
            {
                reply = Excel.ExcelBusy.UserMessage;
            }
            catch (Exception ex)
            {
                Log.Error("Chat reply failed", ex);
                reply = "Sorry, something went wrong on my side. It's been logged.";
            }

            OnUiThread(() =>
            {
                AddMessage("Zayn", reply);
                SetBusy(false);
            });
        });
    }

    private void AddMessage(string who, string text)
    {
        _conversation.SelectionStart = _conversation.TextLength;
        _conversation.SelectionFont = _nameFont;
        _conversation.SelectionColor = who == "You" ? Brand.MutedText : Brand.Primary;
        _conversation.AppendText(who + Environment.NewLine);

        _conversation.SelectionFont = _textFont;
        _conversation.SelectionColor = Brand.Text;
        _conversation.AppendText(text + Environment.NewLine + Environment.NewLine);
        _conversation.ScrollToCaret();
    }

    private void SetBusy(bool busy)
    {
        _busy = busy;
        _send.Enabled = !busy;
        _send.Text = busy ? "…" : "Send";
    }

    private void OnUiThread(Action action)
    {
        if (InvokeRequired)
        {
            BeginInvoke(action);
        }
        else
        {
            action();
        }
    }
}
