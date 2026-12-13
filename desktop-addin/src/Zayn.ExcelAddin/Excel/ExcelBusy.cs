using System.Runtime.InteropServices;

namespace Zayn.ExcelAddin.Excel;

/// <summary>
/// Recognises the errors Excel gives when it's busy rather than broken.
/// </summary>
/// <remarks>
/// While the user is typing in a cell (edit mode), has a dialog open, or Excel is
/// recalculating, Excel refuses COM calls. These are normal, temporary situations. The right
/// response is "try again in a moment", never a scary error message or a crash.
/// </remarks>
internal static class ExcelBusy
{
    private const int VbaEIgnore = unchecked((int)0x800AC472);          // Excel in edit mode / modal state
    private const int RpcECallRejected = unchecked((int)0x80010001);    // call rejected by callee
    private const int RpcEServerCallRetryLater = unchecked((int)0x8001010A);

    public static bool IsBusy(COMException ex) =>
        ex.HResult is VbaEIgnore or RpcECallRejected or RpcEServerCallRetryLater;

    public const string UserMessage =
        "Excel is busy right now. If you're typing in a cell, press Enter or Esc, then try again.";
}
