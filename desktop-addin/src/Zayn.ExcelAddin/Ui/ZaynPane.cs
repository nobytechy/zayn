using System;
using System.Collections.Generic;
using System.Linq;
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
/// Layout, top to bottom: header (with live status) · quick-action chips · conversation · input.
///
/// Thinking feedback, honestly: local answers take milliseconds, so they show "thinking" only if
/// they ever take longer than a quarter of a second. Questions sent to the AI show the
/// "Zayn is thinking…" bubble and "thinking…" status straight away.
///
/// Threading: this control lives on Excel's main thread. Skills that read the workbook are
/// queued with QueueAsMacro; the AI is awaited on a background thread so Excel never freezes.
/// </remarks>
[ComVisible(true)]
public sealed class ZaynPane : UserControl
{
    private const int ThinkingDelayMs = 250;
    private const string Placeholder = "Ask about this sheet…  (Enter to send, Shift+Enter for a new line)";

    private readonly ChatHeader _header = new() { Dock = DockStyle.Top };
    private readonly ChatView _chat = new() { Dock = DockStyle.Fill };
    private readonly TextBox _input;
    private readonly Label _placeholder;
    private readonly Button _send;
    private readonly FlowLayoutPanel _chips;
    private readonly Timer _thinkingDelay = new() { Interval = ThinkingDelayMs };
    private bool _busy;

    public ZaynPane()
    {
        BackColor = Color.White;
        Font = new Font(Brand.FontFamily, 10f);

        // A real multi-line box: room to type a proper question.
        _input = new TextBox
        {
            Multiline = true,
            WordWrap = true,
            AcceptsReturn = true,
            BorderStyle = BorderStyle.None,
            Dock = DockStyle.Fill,
            Font = new Font(Brand.FontFamily, 10.5f),
            BackColor = Color.White,
        };
        _input.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Enter && !e.Shift)
            {
                e.SuppressKeyPress = true;   // Enter sends; Shift+Enter makes a new line
                Send(_input.Text);
            }
        };

        // Windows' built-in placeholder (cue banner) doesn't work on multi-line boxes, so we
        // overlay a grey label and hide it while there's text.
        _placeholder = new Label
        {
            Text = Placeholder,
            ForeColor = Brand.MutedText,
            BackColor = Color.White,
            AutoSize = false,
            Dock = DockStyle.Fill,
            Font = new Font(Brand.FontFamily, 9.5f),
            Cursor = Cursors.IBeam,
        };
        // Hide the grey prompt the moment the box is clicked or focused, so the blinking cursor
        // shows straight away in the empty box (otherwise the overlay hid it and a click looked dead).
        _placeholder.Click += (_, _) => _input.Focus();
        void SyncPlaceholder() => _placeholder.Visible = _input.TextLength == 0 && !_input.Focused;
        _input.TextChanged += (_, _) => SyncPlaceholder();
        _input.GotFocus += (_, _) => SyncPlaceholder();
        _input.LostFocus += (_, _) => SyncPlaceholder();

        // The input sits in a rounded, bordered box, like modern chat apps.
        var inputBox = new RoundedPanel { Dock = DockStyle.Fill, Padding = new Padding(10, 8, 8, 6) };
        inputBox.Controls.Add(_input);
        inputBox.Controls.Add(_placeholder);
        _placeholder.BringToFront();

        _send = RoundSendButton();
        _send.Click += (_, _) => Send(_input.Text);
        var sendHolder = new Panel { Dock = DockStyle.Right, Width = 48, Padding = new Padding(8, 14, 0, 14) };
        sendHolder.Controls.Add(_send);

        var inputRow = new Panel { Dock = DockStyle.Bottom, Height = 86, Padding = new Padding(10, 8, 10, 10), BackColor = Color.White };
        inputRow.Controls.Add(inputBox);
        inputRow.Controls.Add(sendHolder);

        var chips = _chips = new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            Height = 40,
            Padding = new Padding(8, 7, 8, 0),
            WrapContents = false,
            BackColor = Brand.ChatBackground,
        };
        SetChips(Assistant.CurrentSuggestions);

        // Suggestions for the sheet that's open (read on Excel's main thread).
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            var suggestions = Assistant.SuggestionsForActiveSheet();
            OnUiThread(() => SetChips(suggestions));
        });

        _thinkingDelay.Tick += (_, _) =>
        {
            _thinkingDelay.Stop();
            if (_busy)
            {
                ShowThinking(true);
            }
        };

        // WinForms docking order: the Fill control is added FIRST, then the edges.
        Controls.Add(_chat);
        Controls.Add(inputRow);
        Controls.Add(chips);
        Controls.Add(_header);

        _chat.Add(Assistant.Greeting, fromUser: false);
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            _thinkingDelay.Dispose();
        }

        base.Dispose(disposing);
    }

    /// <summary>The quick buttons: what makes sense to ask on THIS sheet (changes with the sheet).</summary>
    private void SetChips(IEnumerable<string> suggestions)
    {
        _chips.SuspendLayout();
        foreach (Control old in _chips.Controls)
        {
            old.Dispose();
        }

        _chips.Controls.Clear();
        foreach (var text in suggestions.Take(4))
        {
            _chips.Controls.Add(Chip(text));
        }

        _chips.ResumeLayout();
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
            Font = new Font(Brand.FontFamily, 8.5f),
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
            Dock = DockStyle.Fill,
            FlatStyle = FlatStyle.Flat,
            BackColor = Brand.Primary,
            ForeColor = Color.White,
            Font = new Font("Segoe UI Symbol", 11f),
            Cursor = Cursors.Hand,
        };
        button.FlatAppearance.BorderSize = 0;

        // Clip the square button to a circle whenever its size is known or changes.
        button.SizeChanged += (_, _) =>
        {
            var d = Math.Min(button.Width, button.Height);
            using var path = new GraphicsPath();
            path.AddEllipse((button.Width - d) / 2, (button.Height - d) / 2, d, d);
            button.Region = new Region(path);
        };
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
                // The AI takes a moment: show it straight away, and wait on a background thread so
                // Excel never freezes. The job holds plain data only, no COM objects.
                OnUiThread(() => ShowThinking(true));
                Task.Run(async () =>
                {
                    string reply;
                    try
                    {
                        var answer = await BrainClient.AskAsync(job).ConfigureAwait(false);
                        if (answer.Command is { } command)
                        {
                            // The AI understood it as one of Zayn's own skills: run it on Excel's
                            // main thread, exactly as if the user had typed it.
                            ExcelAsyncUtil.QueueAsMacro(() =>
                            {
                                string done;
                                try
                                {
                                    done = Assistant.RunCommand(command);
                                }
                                catch (Exception ex)
                                {
                                    Log.Error("Command from the AI failed", ex);
                                    done = "Sorry, something went wrong on my side. It's been logged.";
                                }

                                OnUiThread(() => Finish(done));
                            });
                            return;
                        }

                        reply = Assistant.CompleteBrain(job, answer);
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

    private void ShowThinking(bool thinking)
    {
        _chat.Thinking = thinking;
        _header.Status = thinking ? "thinking…" : "Your data analyst in Excel";
    }

    private void Finish(string reply)
    {
        _thinkingDelay.Stop();
        ShowThinking(false);
        _chat.Add(reply, fromUser: false);
        SetChips(Assistant.CurrentSuggestions);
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

    /// <summary>A white panel with a thin rounded border, for the input box.</summary>
    private sealed class RoundedPanel : Panel
    {
        public RoundedPanel()
        {
            DoubleBuffered = true;
            ResizeRedraw = true;
            BackColor = Color.White;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            var r = new Rectangle(0, 0, Width - 1, Height - 1);
            using var path = new GraphicsPath();
            const int d = 14;
            path.AddArc(r.X, r.Y, d, d, 180, 90);
            path.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            path.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            path.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            using var pen = new Pen(Brand.InputBorder);
            e.Graphics.DrawPath(pen, path);
        }
    }
}
