using System.Globalization;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// The numbers that turn a Rigol's raw points into volts and seconds (WaveformPreamble).
// The answer below is a DS2202A's own, at 200 us/div and 2 V/div, 2026-11-30.
public sealed class WaveformPreambleTests
{
    private const string Ds2202a = "0,0,1400,1,2.000000e-06,-1.400000e-03,0,8.000000e-02,-75,127";

    [Fact]
    public void A_Rigol_preamble_is_read_as_its_numbers()
    {
        WaveformPreamble? preamble = WaveformPreamble.TryParse(Ds2202a);

        Assert.NotNull(preamble);
        Assert.Equal(1400, preamble.Points);
        Assert.Equal(2e-6, preamble.XIncrement, 12);
        Assert.Equal(-1.4e-3, preamble.XOrigin, 12);
        Assert.Equal(0, preamble.XReference);
        Assert.Equal(0.08, preamble.YIncrement, 12);
        Assert.Equal(-75, preamble.YOrigin);
        Assert.Equal(127, preamble.YReference);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("0,0,1400")]
    [InlineData("0,0,1400,1,2e-06,-1.4e-03,0,8e-02,-75,127,9")]
    [InlineData("0,0,1400,1,x,-1.4e-03,0,8e-02,-75,127")]
    [InlineData("0,0,1400,1,0,-1.4e-03,0,8e-02,-75,127")]
    [InlineData("0,0,1400,1,2e-06,-1.4e-03,0,-8e-02,-75,127")]
    [InlineData("0,0,1400,1,2e-06,-1.4e-03,0,NaN,-75,127")]
    public void Anything_but_ten_numbers_with_positive_increments_is_no_preamble(string? answer)
    {
        Assert.Null(WaveformPreamble.TryParse(answer));
    }

    // The numbers are SCPI's, a point before the decimals - never the computer's own way of writing them.
    [Fact]
    public void A_preamble_reads_the_same_where_a_comma_is_the_decimal_point()
    {
        CultureInfo before = CultureInfo.CurrentCulture;
        try
        {
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("da-DK");
            Assert.Equal(0.08, WaveformPreamble.TryParse(Ds2202a)!.YIncrement, 12);
        }
        finally
        {
            CultureInfo.CurrentCulture = before;
        }
    }

    // Rigol's rule: (code - y origin - y reference) x y increment. Code 52 is the channel's 0 V there (offset -6 V).
    [Fact]
    public void A_point_reads_as_volts_by_Rigols_rule()
    {
        double[] volts = WaveformPreamble.TryParse(Ds2202a)!.VoltsOf([52, 127, 0, 255]);

        Assert.Equal(0, volts[0], 9);
        Assert.Equal(6.0, volts[1], 9);
        Assert.Equal(-4.16, volts[2], 9);
        Assert.Equal(16.24, volts[3], 9);
    }

    [Fact]
    public void A_points_moment_counts_from_the_trigger()
    {
        WaveformPreamble preamble = WaveformPreamble.TryParse(Ds2202a)!;

        Assert.Equal(-1.4e-3, preamble.SecondsAt(0), 12);
        Assert.Equal(0, preamble.SecondsAt(700), 12);
        Assert.Equal(1.398e-3, preamble.SecondsAt(1399), 12);
    }
}
