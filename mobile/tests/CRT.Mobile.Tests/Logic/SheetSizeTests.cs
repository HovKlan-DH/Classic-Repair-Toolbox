using CRT.Mobile.Logic;

namespace CRT.Mobile.Tests.Logic;

public sealed class SheetSizeTests
{
    [Theory]
    [InlineData(500, 1000, 0.5)]
    [InlineData(10, 1000, SheetSize.Smallest)]
    [InlineData(2000, 1000, SheetSize.Largest)]
    [InlineData(500, 0, SheetSize.Default)]
    public void The_panel_takes_its_share_of_the_page_within_bounds(double height, double pageHeight, double share)
    {
        Assert.Equal(share, SheetSize.ShareOf(height, pageHeight), precision: 9);
    }

    [Fact]
    public void A_share_that_is_no_number_is_the_default()
    {
        Assert.Equal(SheetSize.Default, SheetSize.Clamp(double.NaN));
        Assert.Equal(SheetSize.Default, SheetSize.Clamp(double.PositiveInfinity));
    }
}
