using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// The duty cycle of a recording, over its whole cycles (CycleDuty; owner requests, 2026-12-04: in the bottom row along the other values -
// "Isn't "Duty" more for the general picture, and not one-frame?").
public sealed class CycleDutyTests
{
    // Code 100 is 0 V and a code 0.1 V, a point a microsecond.
    private static DeepTrace Trace(byte[] codes) =>
        DeepTraceTests.Trace(codes, new WaveformPreamble(codes.Length, 1e-6, 0, 0, 0.1, 100, 0));

    // `cycles` times: `high` points at 4 V, then `low` at the low level.
    private static byte[] Square(int cycles, int high, int low, byte lowCode = 100) =>
        Enumerable.Range(0, cycles).SelectMany(_ => Enumerable.Repeat((byte)140, high).Concat(Enumerable.Repeat(lowCode, low))).ToArray();

    // High two points of every eight: a quarter - from its first rising edge to its last, the part before the first not a whole cycle.
    [Fact]
    public void A_signal_high_a_quarter_of_its_time_is_25_percent() =>
        Assert.Equal(0.25, CycleDuty.Of(Trace(Square(10, 2, 6)))!.Value, 9);

    // Of every whole cycle together: three of a quarter... then three of three quarters, from the rising edge at point 8 to the one at 48 -
    // 22 of its 40 points high.
    [Fact]
    public void A_recording_says_the_duty_of_all_its_whole_cycles()
    {
        byte[] codes = [.. Square(3, 2, 6), .. Square(3, 6, 2), .. Square(1, 2, 6)];

        Assert.Equal(22.0 / 40, CycleDuty.Of(Trace(codes))!.Value, 9);
    }

    // Not "not 0 V": a low sitting at 0.3 V is low, and the middle between the levels says high from low.
    [Fact]
    public void A_low_above_0V_is_still_low() =>
        Assert.Equal(0.5, CycleDuty.Of(Trace(Square(10, 4, 4, lowCode: 103)))!.Value, 9);

    // Noise on a level - here a twentieth of the swing - is no edge.
    [Fact]
    public void Noise_on_a_level_is_no_edge()
    {
        byte[] codes = Square(10, 2, 6);
        for (int i = 0; i < codes.Length; i++)
        {
            codes[i] = (byte)(codes[i] + (i % 2 == 0 ? 0 : codes[i] > 120 ? -2 : 2));
        }

        Assert.Equal(0.25, CycleDuty.Of(Trace(codes))!.Value, 2);
    }

    // A slow edge counts where it crosses the middle: high from halfway up to halfway down, a point on the middle half high.
    [Fact]
    public void A_slow_edge_counts_where_it_crosses_the_middle()
    {
        byte[] cycle = [100, 120, 140, 140, 120, 100, 100, 100];
        byte[] codes = Enumerable.Range(0, 6).SelectMany(_ => cycle).ToArray();

        Assert.Equal(3.0 / 8, CycleDuty.Of(Trace(codes))!.Value, 9);
    }

    // Of the points asked for alone.
    [Fact]
    public void It_says_the_duty_of_the_points_asked_for()
    {
        byte[] codes = [.. Square(4, 2, 6), .. Square(4, 6, 2)];
        DeepTrace trace = Trace(codes);

        Assert.Equal(0.25, CycleDuty.Of(trace, 0, 32)!.Value, 9);
        Assert.Equal(0.75, CycleDuty.Of(trace, 31, codes.Length)!.Value, 9);
    }

    // Nothing to say of a steady level, nor with fewer than two rising edges - one cycle is no whole one counted from both its ends.
    [Fact]
    public void A_steady_level_or_fewer_than_two_rising_edges_has_none()
    {
        Assert.Null(CycleDuty.Of(Trace(Enumerable.Repeat((byte)140, 80).ToArray())));
        Assert.Null(CycleDuty.Of(Trace(Square(1, 2, 6))));
        Assert.Null(CycleDuty.Of(Trace(Square(2, 2, 6))));

        DeepTrace trace = Trace(Square(10, 2, 6));
        Assert.Null(CycleDuty.Of(trace, 26, 34));
        Assert.Null(CycleDuty.Of(trace, 28, 30));
        Assert.Null(CycleDuty.Of(trace, 90, 120));
    }
}
