using Zayn.ExcelAddin.Activity;
using Xunit;

namespace Zayn.ExcelAddin.Tests;

public class StaffNoticeTests
{
    [Theory]
    [InlineData(0, true)]                       // never seen
    [InlineData(StaffNotice.Version, false)]    // seen this wording
    public void ShownOncePerWording(int seen, bool shown) => Assert.Equal(shown, StaffNotice.NeedsShowing(seen));

    [Fact]
    public void SaysWhatIsRecordedWhoSeesItAndWhatIsNot()
    {
        Assert.Contains("records what changed, when", StaffNotice.Text);
        Assert.Contains("The owner sees", StaffNotice.Text);
        Assert.Contains("does not read your other files", StaffNotice.Text);
    }
}
