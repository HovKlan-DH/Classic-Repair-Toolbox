using Handlers.DataHandling;

namespace ClassicRepairToolbox.Tests;

// The micro sign a setting is shown with (MicroSign; owner request, 2026-12-03) - what is stored keeps its "u".
public sealed class MicroSignTests
{
    [Theory]
    [InlineData("50us", "50µs")]
    [InlineData("-0.2 uS", "-0.2 µS")]
    [InlineData("16.7uV", "16.7µV")]
    [InlineData("T/DIV 1us | V/DIV 500mV", "T/DIV 1µs | V/DIV 500mV")]
    [InlineData("0.1uF and 10uH", "0.1µF and 10µH")]
    [InlineData("50ms", "50ms")]
    // Words are left alone, a number before them or not.
    [InlineData("bus", "bus")]
    [InlineData("6 user pins", "6 user pins")]
    [InlineData("2 USB", "2 USB")]
    [InlineData("U8 us", "U8 µs")]
    [InlineData("3use", "3use")]
    [InlineData("", "")]
    [InlineData(null, "")]
    public void A_u_between_a_number_and_a_unit_is_shown_as_the_sign(string? stored, string shown) =>
        Assert.Equal(shown, MicroSign.Shown(stored));
}
