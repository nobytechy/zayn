using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using ExcelDna.Integration.CustomUI;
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
                  supertip='Open the Zayn panel beside your sheet.'
                  onAction='OnAskZayn' />
          <button id='protectCells'
                  label='Protect cells'
                  size='large'
                  imageMso='ReviewProtectSheet'
                  screentip='Protect the selected cells'
                  supertip='Select important cells (cash, stock, totals), click here and give them a name. Zayn records every change to them.'
                  onAction='OnProtectCells' />
          <button id='watchStatus'
                  size='large'
                  getLabel='GetWatchLabel'
                  getImage='GetWatchImage'
                  screentip='Change monitoring'
                  getSupertip='GetWatchSupertip'
                  onAction='OnWatchStatus' />
        </group>
        <group id='zaynHelp' label='Help'>
          <button id='workbookInfo'
                  label='This workbook'
                  imageMso='FileProperties'
                  screentip='About this workbook'
                  supertip='Shows the sheets, data size and named ranges Zayn can see in this workbook.'
                  onAction='OnWorkbookInfo' />
          <button id='openLogs'
                  label='Open logs'
                  imageMso='FileOpen'
                  screentip='Open the Zayn log folder'
                  supertip='Shows the files where Zayn records what it did. Send these to support if something goes wrong.'
                  onAction='OnOpenLogs' />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";

    private IRibbonUI? _ribbon;

    public override string GetCustomUI(string ribbonId) => RibbonXml;

    /// <summary>
    /// Excel hands us a handle to our ribbon once it's built. We keep it so that later we can
    /// ask Excel to redraw a button (for example the "3 alerts" status in step 6).
    /// </summary>
    public void OnRibbonLoad(IRibbonUI ribbon)
    {
        _ribbon = ribbon;

        // Live status: whenever the watcher records something, ask Excel to redraw that one
        // button. Excel then calls GetWatchLabel/GetWatchImage again for fresh values.
        ChangeWatcher.StatusChanged += () => _ribbon?.InvalidateControl("watchStatus");
        Log.Debug("Ribbon loaded");
    }

    public string GetWatchLabel(IRibbonControl control) =>
        ChangeWatcher.ActiveWatchedRanges == 0 ? "Not watching"
        : ChangeWatcher.ChangesThisSession == 0 ? "Watching"
        : ChangeWatcher.ChangesThisSession == 1 ? "1 change"
        : $"{ChangeWatcher.ChangesThisSession} changes";

    public Bitmap GetWatchImage(IRibbonControl control) =>
        ChangeWatcher.ActiveWatchedRanges == 0 ? Brand.StatusIcon(Brand.Idle, "–")
        : ChangeWatcher.ChangesThisSession == 0 ? Brand.StatusIcon(Brand.Primary, "✓")
        : Brand.StatusIcon(Brand.Alert, "!");

    public string GetWatchSupertip(IRibbonControl control) =>
        ChangeWatcher.ActiveWatchedRanges == 0
            ? "No cells are protected in this workbook. Click to see how to protect them."
            : $"Zayn is watching {ChangeWatcher.ActiveWatchedRanges} range(s) in this workbook. Click to see recent changes.";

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

    /// <summary>Shows how to start watching, or the most recent recorded changes.</summary>
    public void OnWatchStatus(IRibbonControl control)
    {
        try
        {
            // Check right now instead of waiting for the next 2-minute scan, so a range named
            // a moment ago is picked up the first time the user clicks.
            ChangeWatcher.RefreshNow();

            if (ChangeWatcher.ActiveWatchedRanges == 0)
            {
                Show("No cells are protected in this workbook yet.\n\n" +
                     "Select the important cells (cash, stock, totals), then click Protect cells.");
                return;
            }

            var recent = ChangeWatcher.RecentChanges;
            if (recent.Count == 0)
            {
                Show($"Watching {ChangeWatcher.ActiveWatchedRanges} range(s). No changes recorded yet this session.");
                return;
            }

            var text = new StringBuilder($"Most recent changes ({ChangeWatcher.ChangesThisSession} this session):\n\n");
            for (var i = recent.Count - 1; i >= Math.Max(0, recent.Count - 10); i--)
            {
                text.AppendLine($"{recent[i].At:HH:mm}  {Describe(recent[i])}");
            }

            Show(text.ToString());
        }
        catch (Exception ex)
        {
            Log.Error("Could not show watch status", ex);
            Show("Sorry, Zayn couldn't show the change list.\n\n" + ex.Message);
        }
    }

    /// <summary>Plain-language description. Shown on this PC only, so values are fine here.</summary>
    private static string Describe(ChangeRecord r) => r.Kind switch
    {
        ChangeKind.Cell when r.FormulaReplacedByValue =>
            $"⚠ {r.Sheet}!{r.Address}: formula {r.BeforeFormula} replaced by typed value {r.After}",
        ChangeKind.Cell => $"{r.Sheet}!{r.Address}: {r.Before} → {r.After}",
        ChangeKind.Unreported => $"⚠ {r.Sheet}!{r.Address}: {r.Before} → {r.After} (Excel never reported this edit)",
        ChangeKind.Bulk => $"⚠ {r.After}",
        ChangeKind.Structural => $"⚠ Rows/columns changed at {r.Sheet}!{r.Address} ({r.RangeName})",
        ChangeKind.WatchDefinition when r.Before == "(did not exist)" => $"✚ Started watching {r.Address}",
        ChangeKind.WatchDefinition => $"⚠ Watch range {r.Address}: {r.Before} → {r.After}",
        _ => $"⚠ {r.Address}: {r.Before} → {r.After}",
    };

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
