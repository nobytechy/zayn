using System;
using System.Windows.Forms;
using Microsoft.Win32;
using Zayn.ExcelAddin.Diagnostics;
using Zayn.ExcelAddin.Evidence;

namespace Zayn.ExcelAddin.Activity;

/// <summary>
/// Tells the people who use this PC that Zayn records their changes in Excel, once per Windows
/// account (and again whenever the wording changes: <see cref="Version"/>).
/// </summary>
/// <remarks>
/// Why: monitoring people without telling them is unfair, and in many places unlawful; a report
/// is only good evidence if the person knew. "I understand" is written to the signed journal, so
/// the owner's dashboard shows who was told, on which PC, and when.
/// Plain words, short sentences: staff may have little education and little experience of computers.
/// </remarks>
internal static class StaffNotice
{
    /// <summary>Raise when <see cref="Text"/> changes in meaning: everyone sees it again.</summary>
    public const int Version = 1;

    public const string Title = "Zayn is on this computer";

    public const string Text =
        "When you change Excel workbooks on this computer, Zayn records what changed, when, " +
        "and on which Windows account. The owner sees these records.\n\n" +
        "Zayn does not read your other files, your emails or the websites you visit.\n\n" +
        "If you have questions, ask your manager.";

    private const string Key = @"Software\Zayn\Notice";

    /// <summary>Shown at Excel's start (on its main thread) when this Windows account hasn't seen this version.</summary>
    public static void ShowIfNeeded()
    {
        try
        {
            if (!NeedsShowing(SeenVersion()))
            {
                return;
            }

            MessageBox.Show(Text, Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
            Acknowledge();
        }
        catch (Exception ex)
        {
            Log.Error("Staff notice failed", ex);   // never stop Excel starting
        }
    }

    /// <summary>Help → What Zayn records: the same words, any time.</summary>
    public static void ShowAgain() =>
        MessageBox.Show(Text, Title, MessageBoxButtons.OK, MessageBoxIcon.Information);

    internal static bool NeedsShowing(int seenVersion) => seenVersion < Version;

    private static void Acknowledge()
    {
        if (Journal.Store == null)
        {
            // No journal to record it in: ask again next time rather than claim they were told.
            Log.Warn("Staff notice shown but not recorded (journal not running)");
            return;
        }

        Journal.Write(Journal.Entry("notice-acknowledged",
            ("user", Environment.UserName), ("machine", Environment.MachineName), ("version", Version)));
        using (var key = Registry.CurrentUser.CreateSubKey(Key))
        {
            key?.SetValue("Version", Version, RegistryValueKind.DWord);
        }

        Log.Info($"Staff notice v{Version} acknowledged");
        Sync.Soon();
    }

    private static int SeenVersion()
    {
        using var key = Registry.CurrentUser.OpenSubKey(Key);
        return key?.GetValue("Version") is int v ? v : 0;
    }
}
