using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;

namespace Zayn.ExcelAddin.Ui;

/// <summary>
/// The "Zayn" tab on Excel's ribbon.
/// </summary>
/// <remarks>
/// How it works:
/// 1. Excel-DNA finds this class because it derives from <see cref="ExcelRibbon"/>.
/// 2. Excel asks for our ribbon layout: <see cref="GetCustomUI"/> returns it as XML.
/// 3. When a button is clicked, Excel calls the method named in its onAction attribute.
///
/// [ComVisible(true)] is required: Excel talks to the ribbon through COM, Windows'
/// old cross-language object system, so this class must be visible to COM.
///
/// Minimalism rule: only show buttons that are useful right now.
/// </remarks>
[ComVisible(true)]
public sealed class ZaynRibbon : ExcelRibbon
{
    // The 2009/07 schema works in every Excel from 2010 onward (so 2013 → 365).
    private const string RibbonXml = @"
<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui'>
  <ribbon>
    <tabs>
      <tab id='zaynTab' label='Zayn'>
        <group id='zaynMain' label='Zayn'>
          <button id='selectedCell'
                  label='Selected cell'
                  size='large'
                  imageMso='FindDialog'
                  screentip='Show the selected cell'
                  supertip='Shows the address and value of the selected cell. A first test that Zayn can read your workbook.'
                  onAction='OnSelectedCell' />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";

    public override string GetCustomUI(string ribbonId) => RibbonXml;

    /// <summary>Called by Excel when the "Selected cell" button is clicked.</summary>
    public void OnSelectedCell(IRibbonControl control)
    {
        // Ribbon clicks are not a safe moment to call Excel's C API. QueueAsMacro runs our
        // code as soon as Excel is ready, in a "macro context" where those calls are allowed.
        ExcelAsyncUtil.QueueAsMacro(ShowSelectedCell);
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

            Show(value is object[,] block
                ? $"{address}\n\n{block.GetLength(0)} rows × {block.GetLength(1)} columns selected."
                : $"{address}\n\nValue: {Describe(value)}");
        }
        catch (Exception ex)
        {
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
