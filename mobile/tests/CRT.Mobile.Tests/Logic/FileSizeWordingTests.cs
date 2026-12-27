using CRT.Mobile.Logic;

namespace CRT.Mobile.Tests.Logic;

// The desktop CRT's wording of a size: 1024-based, one decimal, the same in every locale.
public sealed class FileSizeWordingTests
{
    [Theory]
    [InlineData(0L, "0 bytes")]
    [InlineData(1L, "1 byte")]
    [InlineData(1023L, "1023 bytes")]
    [InlineData(1024L, "1.0 KB")]
    [InlineData(43_110L, "42.1 KB")]
    [InlineData(1_048_575L, "1024.0 KB")]
    [InlineData(1_048_576L, "1.0 MB")]
    [InlineData(152_358_912L, "145.3 MB")]
    [InlineData(1_061_368_627L, "1012.2 MB")]
    public void A_size_is_said_as_the_desktop_says_it(long bytes, string words) =>
        Assert.Equal(words, FileSizeWording.Format(bytes));

    [Fact]
    public void The_decimal_point_is_a_point_in_every_locale()
    {
        System.Globalization.CultureInfo before = System.Globalization.CultureInfo.CurrentCulture;

        try
        {
            System.Globalization.CultureInfo.CurrentCulture = new System.Globalization.CultureInfo("da-DK");
            Assert.Equal("1.5 MB", FileSizeWording.Format(1_572_864));
        }
        finally
        {
            System.Globalization.CultureInfo.CurrentCulture = before;
        }
    }
}
