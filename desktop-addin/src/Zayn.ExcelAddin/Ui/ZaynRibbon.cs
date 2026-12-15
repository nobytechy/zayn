using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using ExcelDna.Integration.CustomUI;
using Zayn.ExcelAddin.Activity;
using Zayn.ExcelAddin.Diagnostics;
using Zayn.ExcelAddin.Excel;
using Zayn.ExcelAddin.Watching;

namespace Zayn.ExcelAddin.Ui;

/// <summary>
/// The "Zayn" tab on Excel's ribbon.
/// </summary>
/// <remarks>
/// How it works:
/// 1. Excel-DNA finds this class because it derives from <see cref="ExcelRibbon"/>.
/// 2. Excel asks for our ribbon layout: <see cref="GetCustomUI"/> returns it as XML.
/// 3. Excel calls our methods by name: onLoad, getImage, onAction.
///
/// [ComVisible(true)] is required: Excel talks to the ribbon through COM, Windows'
/// old cross-language object system, so this class must be visible to COM.
///
/// Minimalism rule: one big primary action (Ask Zayn); everything else small.
/// </remarks>
[ComVisible(true)]
public sealed class ZaynRibbon : ExcelRibbon
{
    // insertBeforeMso='TabHome' puts Zayn first: right after File, before Home.
    // getImage='GetLogo' asks us for our own picture instead of a built-in Office icon.
    // The 2009/07 schema works in every Excel from 2010 onward (so 2013 → 365).
    private const string RibbonXml = @"
<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui' onLoad='OnRibbonLoad'>
  <ribbon>
    <tabs>
      <tab id='zaynTab' label='Zayn' insertBeforeMso='TabHome'>
        <group id='zaynMain' label='Zayn'>
          <button id='askZayn'
                  label='Ask Zayn'
                  size='large'
                  getImage='GetLogo'
                  screentip='Ask Zayn'
                  supertip='Open the Zayn chat beside your sheet. Ask questions or say &quot;check my sheet&quot;.'
                  onAction='OnAskZayn' />
          <menu id='helpMenu' label='Help' size='large' getImage='GetHelpIcon' itemSize='normal'>
            <button id='whatsApp' label='Chat with us on WhatsApp' onAction='OnWhatsApp' />
            <menuSeparator id='helpSep1' />
            <button id='protectCells' label='Protect selected cells…' onAction='OnProtectCells' />
            <button id='workbookInfo' label='About this workbook' onAction='OnWorkbookInfo' />
            <button id='checkRecords' label='Check Zayn&apos;s records' onAction='OnCheckRecords' />
            <button id='notice' label='What Zayn records' onAction='OnNotice' />
            <button id='connect' label='Connect to the owner&apos;s dashboard…' onAction='OnConnect' />
            <button id='syncNow' label='Send to the dashboard now' onAction='OnSyncNow' />
            <menuSeparator id='helpSep2' />
            <button id='openLogs' label='Open logs (for support)' onAction='OnOpenLogs' />
          </menu>
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";

    /// <summary>Handle to our ribbon, for asking Excel to redraw controls when state changes.</summary>
    public static IRibbonUI? Ui { get; private set; }

    public override string GetCustomUI(string ribbonId) => RibbonXml;

    /// <summary>
    /// Excel is closing. This is the reliable "Excel exits" signal: Excel-DNA doesn't call
    /// AutoClose on exit. Workbooks are already closed by now (the save prompts are done).
    /// </summary>
    public override void OnBeginShutdown(ref Array custom)
    {
        AddIn.Shutdown("Excel closing");
    }

    /// <summary>
    /// Excel hands us a handle to our ribbon once it's built. We keep it so that later we can
    /// ask Excel to redraw a button (for example the "3 alerts" status in step 6).
    /// </summary>
    public void OnRibbonLoad(IRibbonUI ribbon)
    {
        Ui = ribbon;
        Log.Debug("Ribbon loaded");
    }

    public Bitmap GetHelpIcon(IRibbonControl control) => Brand.StatusIcon(Brand.Primary, "?");

    /// <summary>Opens a WhatsApp chat with Zayn support, pre-filled with version details.</summary>
    public void OnWhatsApp(IRibbonControl control)
    {
        try
        {
            Log.Info("Ribbon: WhatsApp support clicked");
            var number = new string(AppInfo.SupportWhatsApp.Where(char.IsDigit).ToArray());
            if (number.Length == 0)
            {
                Show("The support WhatsApp number hasn't been set up yet.");
                return;
            }

            // Version details help support answer faster. Never include workbook data here.
            var message = $"Hi Zayn support, I need help. (Zayn {AppInfo.Version}, Excel {AppInfo.Bitness})";

            // wa.me opens WhatsApp Desktop if installed, otherwise WhatsApp Web in the browser.
            // .NET Framework's Process.Start hands URLs to Windows (ShellExecute), which picks the app.
            Process.Start("https://wa.me/" + number + "?text=" + Uri.EscapeDataString(message));
        }
        catch (Exception ex)
        {
            Log.Error("Could not open WhatsApp", ex);
            Show("Zayn couldn't open WhatsApp on this computer.");
        }
    }

    /// <summary>One question, then done: select cells → click → name them → watched.</summary>
    public void OnProtectCells(IRibbonControl control)
    {
        try
        {
            Log.Info("Ribbon: Protect cells clicked");
            var friendly = Microsoft.VisualBasic.Interaction.InputBox(
                "What are these cells? For example: Cash, Stock, Sales total.\n\n" +
                "Zayn will record every change made to them.",
                "Zayn – Protect cells",
                "Cash");

            if (string.IsNullOrWhiteSpace(friendly))
            {
                return;   // the user pressed Cancel
            }

            var result = WatchSetup.ProtectSelection(friendly);
            if (result.Ok)
            {
                Log.Info("Watch range created");
                ChangeWatcher.RefreshNow();
            }

            Show(result.Message);
        }
        catch (COMException ex) when (ExcelBusy.IsBusy(ex))
        {
            Show(ExcelBusy.UserMessage);
        }
        catch (Exception ex)
        {
            Log.Error("Protect cells failed", ex);
            Show("Sorry, Zayn couldn't protect those cells.\n\n" + ex.Message);
        }
    }

    /// <summary>Supplies the Zayn logo for any control with getImage='GetLogo'.</summary>
    public Bitmap? GetLogo(IRibbonControl control)
    {
        try
        {
            return Brand.Logo();
        }
        catch (Exception ex)
        {
            // A missing image must never break the ribbon; the button just shows no picture.
            Log.Error("Could not load logo", ex);
            return null;
        }
    }

    /// <summary>Called by Excel when "Ask Zayn" is clicked.</summary>
    public void OnAskZayn(IRibbonControl control)
    {
        try
        {
            Log.Info("Ribbon: Ask Zayn clicked");
            if (!TaskPaneManager.ToggleForActiveWindow())
            {
                Show("Open or create a workbook first, then click Ask Zayn.");
            }
        }
        catch (Exception ex)
        {
            Log.Error("Could not open the Zayn panel", ex);
            Show("Sorry, Zayn couldn't open its panel.\n\n" + ex.Message);
        }
    }

    /// <summary>Called by Excel when "This workbook" is clicked.</summary>
    /// <remarks>
    /// Ribbon callbacks run on Excel's main thread, which is where COM calls must happen,
    /// so we can read the workbook directly here.
    /// </remarks>
    public void OnWorkbookInfo(IRibbonControl control)
    {
        try
        {
            Log.Debug("Ribbon: This workbook clicked");
            var summary = WorkbookInspector.ReadActive();
            if (summary == null)
            {
                Show("Open or create a workbook first.");
                return;
            }

            // Privacy rule: log counts only. Sheet and range names can reveal business details.
            Log.Info($"Inspected workbook: {summary.Sheets.Count} sheets, " +
                     $"{summary.NamedRanges.Count} named ranges, {summary.UsedCells} used cells on active sheet");

            Show(Format(summary));
        }
        catch (COMException ex) when (ExcelBusy.IsBusy(ex))
        {
            Log.Debug("Excel busy; workbook info skipped");
            Show(ExcelBusy.UserMessage);
        }
        catch (Exception ex)
        {
            Log.Error("Reading the workbook failed", ex);
            Show("Sorry, Zayn couldn't read this workbook.\n\n" + ex.Message);
        }
    }

    private static string Format(WorkbookSummary s)
    {
        var text = new StringBuilder()
            .AppendLine(s.Name)
            .AppendLine(s.Folder == null ? "Not saved yet" : "Saved in: " + s.Folder)
            .AppendLine("Zayn ID: " + (s.ZaynId ?? "given with the next save"))
            .AppendLine()
            .AppendLine($"Sheets ({s.Sheets.Count}): {string.Join(", ", s.Sheets)}")
            .AppendLine(s.UsedRange == null
                ? $"Active sheet: {s.ActiveSheet} (no cells, e.g. a chart sheet)"
                : $"Active sheet: {s.ActiveSheet}, data in {s.UsedRange} ({s.UsedCells:N0} cells)")
            .AppendLine()
            .Append(s.NamedRanges.Count == 0
                ? "Named ranges: none"
                : $"Named ranges ({s.NamedRanges.Count}): {string.Join(", ", s.NamedRanges)}");
        return text.ToString();
    }

    /// <summary>Checks every signature in the journal: are Zayn's records complete and untouched?</summary>
    public void OnCheckRecords(IRibbonControl control)
    {
        Log.Info("Ribbon: Check records clicked");
        Show(Evidence.Journal.Describe());
    }

    /// <summary>Pairs this PC with the owner's dashboard, using the one-time code the owner made there.</summary>
    /// <summary>Sends everything now instead of waiting for the 2-minute round. Handy when testing.</summary>
    public void OnSyncNow(IRibbonControl control)
    {
        Log.Info("Ribbon: Sync now clicked");
        Cursor.Current = Cursors.WaitCursor;
        ActivityTracker.CheckForClosedWorkbooks();   // a workbook closed a moment ago gets its report first
        Show(Evidence.Sync.Message(Evidence.Sync.RunOnce()));
    }

    public void OnNotice(IRibbonControl control) => StaffNotice.ShowAgain();

    public void OnConnect(IRibbonControl control)
    {
        Log.Info("Ribbon: Connect clicked");
        var already = Evidence.Sync.IsPaired ? "This PC is already connected. A new code connects it again.\n\n" : string.Empty;
        var code = Microsoft.VisualBasic.Interaction.InputBox(
            already + "Type the pairing code from the owner's dashboard (Menu → PCs → Connect a PC):", "Zayn: connect this PC");
        if (code.Trim().Length == 0)
        {
            return;
        }

        Cursor.Current = Cursors.WaitCursor;
        Show(Evidence.Sync.Pair(code));
    }

    /// <summary>Called by Excel when "Open logs" is clicked.</summary>
    public void OnOpenLogs(IRibbonControl control)
    {
        try
        {
            Log.Info("Ribbon: Open logs clicked");
            Directory.CreateDirectory(Log.Folder);

            // Quotes around the path: Windows user folders can contain spaces.
            Process.Start("explorer.exe", $"\"{Log.Folder}\"");
        }
        catch (Exception ex)
        {
            Log.Error("Could not open log folder", ex);
            Show("Zayn couldn't open the log folder:\n\n" + Log.Folder);
        }
    }

    private static void Show(string message) =>
        MessageBox.Show(message, "Zayn", MessageBoxButtons.OK, MessageBoxIcon.Information);
}
