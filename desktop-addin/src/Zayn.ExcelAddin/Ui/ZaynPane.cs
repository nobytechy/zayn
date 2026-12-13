using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows.Forms;
using ExcelDna.Integration;
using Zayn.ExcelAddin.Diagnostics;
using Zayn.ExcelAddin.Smart;

namespace Zayn.ExcelAddin.Ui;

/// <summary>
/// The Zayn chat, inside Excel's side panel.
/// </summary>
/// <remarks>
/// Layout, top to bottom: brand header · quick-action chips · conversation · input row.
///
/// Speed and honesty: answers come from local skills in milliseconds, so we never show a fake
/// delay. The "thinking" dots appear only if an answer takes longer than a quarter of a second,
/// which will mostly happen once the AI brain is connected.
///
/// Threading: this control lives on Excel's main thread. Skills that read the workbook are
/// queued with QueueAsMacro so they run when Excel is ready (not while the user is mid-edit).
/// </remarks>
[ComVisible(true)]
public sealed class ZaynPane : UserControl
{
    private const int ThinkingDelayMs = 250;
    private const int EmSetCueBanner = 0x1501;   // Win32: placeholder text in a TextBox

    private readonly ChatView _chat;
    private readonly TextBox _input;
    private readonly Button _send;
    private readonly Timer _thinkingDelay = new() { Interval = ThinkingDelayMs };
    private bool _busy;

    public ZaynPane()
    {
        BackColor = Color.White;
        Font = new Font(Brand.FontFamily, 10f);

        _chat = new ChatView { Dock = DockStyle.Fill };

        _input = new TextBox
        {
            Dock = DockStyle.Top,
            BorderStyle = BorderStyle.FixedSingle,
            Font = new Font(Brand.FontFamily, 11f),
        };
        _input.HandleCreated += (_, _) => SendMessage(_input.Handle, EmSetCueBanner, (IntPtr)1, "Ask about this sheet…");
        _input.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;   // no "ding", no newline
                Send(_input.Text);
            }
        };

        _send = RoundSendButton();
        _send.Click += (_, _) => Send(_input.Text);

        _thinkingDelay.Tick += (_, _) =>
        {
            _thinkingDelay.Stop();
            if (_busy)
            {
                _chat.Thinking = true;   // only now: the answer is taking a moment
            }
        };

        var inputHolder = new Panel { Dock = DockStyle.Fill, Padding = new Padding(0, 5, 8, 0) };
        inputHolder.Controls.Add(_input);

        var inputRow = new Panel { Dock = DockStyle.Bottom, Height = 56, Padding = new Padding(12, 10, 10, 10), BackColor = Color.White };
        inputRow.Controls.Add(inputHolder);
        inputRow.Controls.Add(_send);

        var chips = new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            Height = 42,
            Padding = new Padding(8, 8, 8, 0),
            WrapContents = false,
            BackColor = Brand.ChatBackground,
        };
        chips.Controls.Add(Chip("Check my sheet"));
        chips.Controls.Add(Chip("What's the total?"));

        // WinForms docking order: the Fill control is added FIRST, then the edges.
        Controls.Add(_chat);
        Controls.Add(inputRow);
        Controls.Add(chips);
        Controls.Add(Header());

        _chat.Add(Assistant.Greeting, fromUser: false);
    }

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern IntPtr SendMessage(IntPtr window, int message, IntPtr wParam, string lParam);

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            _thinkingDelay.Dispose();
        }

        base.Dispose(disposing);
    }

    private static Control Header()
    {
        var header = new Panel { Dock = DockStyle.Top, Height = 58, BackColor = Brand.Primary };
        var logo = new PictureBox
        {
            Location = new Point(14, 13),
            Size = new Size(32, 32),
            SizeMode = PictureBoxSizeMode.Zoom,
            Image = Brand.Logo(),
        };
        var title = new Label
        {
            Text = "Zayn",
            Location = new Point(54, 9),
            AutoSize = true,
            ForeColor = Color.White,
            Font = new Font(Brand.FontFamily, 13f, FontStyle.Bold),
        };
        var subtitle = new Label
        {
            Text = "Your data analyst in Excel",
            Location = new Point(55, 33),
            AutoSize = true,
            ForeColor = Color.FromArgb(220, 240, 234),
            Font = new Font(Brand.FontFamily, 8.5f),
        };
        header.Controls.AddRange(new Control[] { logo, title, subtitle });
        return header;
    }

    private Button Chip(string text)
    {
        var chip = new Button
        {
            Text = text,
            AutoSize = true,
            FlatStyle = FlatStyle.Flat,
            ForeColor = Brand.Primary,
            BackColor = Color.White,
            Cursor = Cursors.Hand,
            Margin = new Padding(0, 0, 6, 0),
            Font = new Font(Brand.FontFamily, 9f),
        };
        chip.FlatAppearance.BorderColor = Brand.Primary;
        chip.Click += (_, _) => Send(text);
        return chip;
    }

    private static Button RoundSendButton()
    {
        var button = new Button
        {
            Text = "➤",
            Dock = DockStyle.Right,
            Width = 36,
            FlatStyle = FlatStyle.Flat,
            BackColor = Brand.Primary,
            ForeColor = Color.White,
            Font = new Font("Segoe UI Symbol", 11f),
            Cursor = Cursors.Hand,
        };
        button.FlatAppearance.BorderSize = 0;

        // Clip the square button to a circle whenever its size is known or changes.
        void MakeRound(object? sender, EventArgs e)
        {
            using var path = new GraphicsPath();
            path.AddEllipse(0, 0, button.Width, button.Height);
            button.Region = new Region(path);
        }

        button.SizeChanged += MakeRound;
        return button;
    }

    private void Send(string text)
    {
        text = text.Trim();
        if (text.Length == 0 || _busy)
        {
            return;
        }

        _chat.Add(text, fromUser: true);
        _input.Clear();
        SetBusy(true);
        _thinkingDelay.Start();
        Log.Debug("Chat: message sent");   // never log what was asked

        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            AssistantResult result;
            try
            {
                result = Assistant.Reply(text);   // main thread: may read/write the sheet
            }
            catch (COMException ex) when (Excel.ExcelBusy.IsBusy(ex))
            {
                result = new AssistantResult(Excel.ExcelBusy.UserMessage);
            }
            catch (Exception ex)
            {
                Log.Error("Chat reply failed", ex);
                result = new AssistantResult("Sorry, something went wrong on my side. It's been logged.");
            }

            if (result.Brain is { } job)
            {
                // The AI can take a second or two. Wait on a background thread so Excel never
                // freezes; the thinking dots show meanwhile. The job holds plain data only, no COM.
                Task.Run(async () =>
                {
                    string reply;
                    try
                    {
                        reply = Assistant.CompleteBrain(job, await BrainClient.AskAsync(job).ConfigureAwait(false));
                    }
                    catch (Exception ex)
                    {
                        Log.Error("Brain answer failed", ex);
                        reply = "Sorry, my AI brain hit a problem. It's been logged.";
                    }

                    OnUiThread(() => Finish(reply));
                });
                return;
            }

            OnUiThread(() => Finish(result.Text ?? string.Empty));
        });
    }

    private void Finish(string reply)
    {
        _thinkingDelay.Stop();
        _chat.Thinking = false;
        _chat.Add(reply, fromUser: false);
        SetBusy(false);
        _input.Focus();
    }

    private void SetBusy(bool busy)
    {
        _busy = busy;
        _send.Enabled = !busy;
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
