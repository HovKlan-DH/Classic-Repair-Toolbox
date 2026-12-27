using Avalonia.Media;
using CRT.Mobile.Logic;

namespace CRT.Mobile.Tests.Logic;

// The same reading as the desktop CRT's, so a schematic looks the same in both.
public sealed class HighlightStyleTests
{
    [Fact]
    public void A_named_or_hex_colour_is_read()
    {
        Assert.Equal(Colors.Red, HighlightStyle.ColorOf("Red"));
        Assert.Equal(Color.FromRgb(0xFF, 0x88, 0x00), HighlightStyle.ColorOf(" #FF8800 "));
    }

    [Theory]
    [InlineData("")]
    [InlineData("   ")]
    [InlineData("not a colour")]
    public void A_missing_or_unreadable_colour_is_the_desktop_default(string text)
    {
        Assert.Equal(Colors.IndianRed, HighlightStyle.ColorOf(text));
    }

    [Theory]
    [InlineData("30%", 0.30)]
    [InlineData("0.3", 0.30)]
    [InlineData("30", 0.30)]
    [InlineData("1", 1.00)]
    [InlineData("1%", 0.01)]
    [InlineData(" 100 % ", 1.00)]
    [InlineData("150%", 1.00)]
    [InlineData("-5", 0.00)]
    [InlineData("", 0.20)]
    [InlineData("half", 0.20)]
    public void An_opacity_is_read_as_a_fraction_or_a_percentage(string text, double expected)
    {
        Assert.Equal(expected, HighlightStyle.OpacityOf(text), precision: 6);
    }
}
