using Xunit;

namespace Zayn.ExcelAddin.Tests;

/// <summary>Records (salaries included) must only ever travel encrypted.</summary>
public class SyncTests
{
    [Theory]
    [InlineData("https://zayn-api.onrender.com", true)]
    [InlineData("https://zayn-api.onrender.com/", true)]
    [InlineData("http://127.0.0.1:8765", true)]          // the backend on this PC (development)
    [InlineData("http://localhost:8765", true)]
    [InlineData("http://zayn-api.onrender.com", false)]   // the internet without encryption
    [InlineData("http://192.168.1.20:8765", false)]       // another PC on the network: still in the clear
    [InlineData("ftp://example.com", false)]
    [InlineData("zayn-api.onrender.com", false)]          // no scheme: a typo
    [InlineData("", false)]
    public void OnlyHttpsOrThisPcItself(string url, bool safe)
    {
        Assert.Equal(safe, AppInfo.CloudUrlIsSafe(url));
    }
}
