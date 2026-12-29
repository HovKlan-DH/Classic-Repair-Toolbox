using CRT.Mobile.Data;

namespace CRT.Mobile.Tests.Data;

public sealed class MobileDataTests
{
    // *** WITH A VPN ON, HOME WI-FI READ AS MOBILE DATA (code review, seen on Android 16, 2026-12-29)
    // ***, as Android says of a VPN that it costs - and "Download over Wi-Fi only" then never updated a
    // board. A VPN over mobile data is still that, and so is another phone's hotspot.
    [Theory]
    [InlineData("Wi-Fi", false, false, false, false)]
    [InlineData("a hotspot", false, false, true, true)]
    [InlineData("mobile data", true, false, true, true)]
    [InlineData("mobile data without a limit", true, false, false, true)]
    [InlineData("a VPN over Wi-Fi", false, true, true, false)]
    [InlineData("a VPN over mobile data", true, true, true, true)]
    public void Androids_answers_are_mobile_data_or_not(string network, bool cellular, bool vpn, bool costs, bool isMobileData)
    {
        Assert.True(isMobileData == MobileData.OnAndroid(cellular, vpn, costs), $"{network} is read as {(isMobileData ? "Wi-Fi" : "mobile data")}.");
    }
}
