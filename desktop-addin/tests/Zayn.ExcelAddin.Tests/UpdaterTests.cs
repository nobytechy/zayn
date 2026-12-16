using Zayn.ExcelAddin.Update;
using Xunit;

namespace Zayn.ExcelAddin.Tests;

public class UpdaterTests
{
    [Theory]
    [InlineData("0.26.2", "0.26.1", true)]
    [InlineData("0.26.2", "0.26.1.0", true)]    // 4-part assembly version vs 3-part release
    [InlineData("0.26.10", "0.26.2", true)]     // numeric, not text: 10 > 2
    [InlineData("0.26.1.0", "0.26.1", false)]   // same version, extra .0
    [InlineData("0.26.1", "0.26.2", false)]
    [InlineData("1.0", "0.99.99", true)]
    public void NewerIsNumeric(string candidate, string current, bool newer) =>
        Assert.Equal(newer, Updater.IsNewer(candidate, current));

    [Fact]
    public void TheSwapScriptBacksUpRetriesAndCleansUp()
    {
        var script = Updater.BuildSwapScript(@"C:\Zayn\Zayn-AddIn64-packed.xll", @"C:\Users\x\AppData\Local\Zayn\update\Zayn-update.xll");
        Assert.Contains(@"set ""DST=C:\Zayn\Zayn-AddIn64-packed.xll""", script);
        Assert.Contains(@"set ""SRC=C:\Users\x\AppData\Local\Zayn\update\Zayn-update.xll""", script);
        Assert.Contains("copy /y \"%DST%\" \"%BAK%\"", script);   // keeps a rollback copy
        Assert.Contains("for /l %%i in (1,1,60)", script);         // retries while Excel holds the file
        Assert.Contains("del \"%SRC%\"", script);                  // removes the staged file
        Assert.Contains("del \"%~f0\"", script);                   // removes itself
    }
}
