using CRT.Mobile.Logic;

namespace CRT.Mobile.Tests.Logic;

// The feedback mail's "Hardware:" line on Android: the maker and the model code, as the phone gives them.
public sealed class AndroidDevicesTests
{
    [Theory]
    [InlineData("samsung", "SM-A176B", "Samsung SM-A176B")]
    [InlineData("Google", "Pixel 9", "Google Pixel 9")]
    [InlineData("motorola", "motorola edge 50", "Motorola edge 50")] // the maker in the model too: said once
    [InlineData("HTC", "HTC One", "HTC One")]
    [InlineData(" Xiaomi ", " 25028RN03Y ", "Xiaomi 25028RN03Y")]
    public void A_phone_is_its_maker_and_model(string maker, string model, string name)
    {
        Assert.Equal(name, AndroidDevices.NameOf(maker, model));
    }

    // A phone need not say: a home-made Android leaves them out.
    [Theory]
    [InlineData(null, null, "Android")]
    [InlineData("", " ", "Android")]
    [InlineData(null, "Pixel 9", "Pixel 9")]
    [InlineData("samsung", null, "Samsung")]
    public void What_a_phone_leaves_out_is_left_out(string? maker, string? model, string name)
    {
        Assert.Equal(name, AndroidDevices.NameOf(maker, model));
    }

    // The feedback goes through the iPhones' names on its way (ThisDevice.Hardware), which know no Android phone.
    [Fact]
    public void An_android_phones_name_is_none_of_the_iphones()
    {
        Assert.Equal("Samsung SM-A176B", AppleDevices.NameOf(AndroidDevices.NameOf("samsung", "SM-A176B")));
    }
}
