using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using Zayn.ExcelAddin.Diagnostics;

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
        </group>
        <group id='zaynHelp' label='Help'>
          <button id='selectedCell'
                  label='Selected cell'
                  imageMso='FindDialog'
                  screentip='Show the selected cell'
                  supertip='Shows the address and value of the selected cell. A quick check that Zayn can read your workbook.'
                  onAction='OnSelectedCell' />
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
        Log.Debug("Ribbon loaded");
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

    /// <summary>Called by Excel when "Selected cell" is clicked.</summary>
    public void OnSelectedCell(IRibbonControl control)
    {
        Log.Debug("Ribbon: Selected cell clicked");

        // Ribbon clicks are not a safe moment to call Excel's C API. QueueAsMacro runs our
        // code as soon as Excel is ready, in a "macro context" where those calls are allowed.
        ExcelAsyncUtil.QueueAsMacro(ShowSelectedCell);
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

    private static void ShowSelectedCell()
    {
        // Rule for every UI entry point: catch everything and show a friendly message.
        // An unhandled exception here could leave the user with a dead button and no clue why.
        try
        {
            if (XlCall.Excel(XlCall.xlfSelection) is not ExcelReference selection)
            {
                Show("Please select a cell first (a chart or picture is selected).");
                return;
            }

            // xlfReftext turns a reference into text like "[Book1]Sheet1!$B$3".
            var address = (string)XlCall.Excel(XlCall.xlfReftext, selection, true);
            var value = selection.GetValue();

            // Privacy rule: log WHAT happened and WHERE, never the cell's contents.
            Log.Debug($"Read selection {address}");

            Show(value is object[,] block
                ? $"{address}\n\n{block.GetLength(0)} rows × {block.GetLength(1)} columns selected."
                : $"{address}\n\nValue: {Describe(value)}");
        }
        catch (Exception ex)
        {
            Log.Error("Reading the selection failed", ex);
            Show("Sorry, Zayn couldn't read the selection.\n\n" + ex.Message);
        }
    }

    /// <summary>Turns Excel's special values into words a person understands.</summary>
    private static string Describe(object value) => value switch
    {
        ExcelEmpty => "(empty)",
        ExcelError err => $"an error ({err})",
        string s => $"\"{s}\" (text)",
        double d => $"{d} (number)",
        bool b => $"{b} (true/false)",
        _ => value?.ToString() ?? "(nothing)",
    };

    private static void Show(string message) =>
        MessageBox.Show(message, "Zayn", MessageBoxButtons.OK, MessageBoxIcon.Information);
}
