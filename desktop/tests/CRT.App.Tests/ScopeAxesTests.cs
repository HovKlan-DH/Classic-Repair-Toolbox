using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// The values along the axes of CRT's oscilloscope screen (ScopeAxes; owner request, 2026-12-02).
public sealed class ScopeAxesTests
{
    private static List<string> Texts(IEnumerable<ScopeAxisLabel> labels) => [.. labels.Select(label => label.Text)];

    // 20 us a division, 14 divisions: 15 lines, one unit, the middle 0 - whatever moment is shown there (owner request, 2026-12-02).
    [Fact]
    public void Every_vertical_line_has_its_time_from_the_middle()
    {
        IReadOnlyList<ScopeAxisLabel> labels = ScopeAxes.Times(2e-5, 14);

        Assert.Equal(
            ["-140µs", "-120µs", "-100µs", "-80µs", "-60µs", "-40µs", "-20µs", "0µs", "20µs", "40µs", "60µs", "80µs", "100µs", "120µs", "140µs"],
            Texts(labels));
        Assert.Equal((0.0, 0.5, 1.0), (labels[0].At, labels[7].At, labels[14].At));
    }

    // Zoomed where the pointer was, the trigger off the middle (owner request, 2026-12-04): each line's time is still from the trigger - the
    // middle's 45 us after it, a tenth of a division off a whole one - in the unit the furthest of them needs.
    [Fact]
    public void Off_the_middle_every_line_has_its_time_from_the_trigger()
    {
        List<string> labels = Texts(ScopeAxes.Times(5e-6, 14, 45e-6));

        Assert.Equal("10µs", labels[0]);
        Assert.Equal("45µs", labels[7]);
        Assert.Equal("80µs", labels[14]);
        Assert.Equal("-2.05ms", Texts(ScopeAxes.Times(2.5e-4, 14, -3e-4))[0]);
        Assert.Empty(ScopeAxes.Times(1e-6, 14, double.NaN));
    }

    // Zoomed with the wheel a division is no round time: the digits go as far as a tenth of one, and no further.
    [Theory]
    [InlineData(7.49e-7, "0µs", "0.75µs", "-5.24µs")]
    [InlineData(5e-4, "0ms", "0.5ms", "-3.5ms")]
    [InlineData(2.5e-9, "0ns", "2.5ns", "-17.5ns")]
    [InlineData(1, "0s", "1s", "-7s")]
    [InlineData(0.1, "0ms", "100ms", "-700ms")]
    public void A_time_has_the_digits_a_division_needs(double secondsPerDivision, string middle, string next, string first)
    {
        List<string> labels = Texts(ScopeAxes.Times(secondsPerDivision, 14));

        Assert.Equal((middle, next, first), (labels[7], labels[8], labels[0]));
    }

    // 0 V two divisions under the middle of eight: 6 V at the top, -2 V at the bottom.
    [Theory]
    [InlineData(-2, 1, "6V,5V,4V,3V,2V,1V,0V,-1V,-2V")]
    [InlineData(0, 0.5, "2V,1.5V,1V,0.5V,0V,-0.5V,-1V,-1.5V,-2V")]
    [InlineData(0, 0.02, "80mV,60mV,40mV,20mV,0mV,-20mV,-40mV,-60mV,-80mV")]
    [InlineData(-2.98, 1, "7V,6V,5V,4V,3V,2V,1V,0V,-1V")]
    [InlineData(-0.4, 1, "4.4V,3.4V,2.4V,1.4V,0.4V,-0.6V,-1.6V,-2.6V,-3.6V")]
    public void Every_horizontal_line_has_its_volts(double offset, double voltsPerDivision, string labels) =>
        Assert.Equal(labels.Split(','), Texts(ScopeAxes.Volts(offset, voltsPerDivision)));

    // A grid too small for each shows every second or third - the middle line's always.
    [Theory]
    [InlineData(30, 40, "0,1,2,3,4,5,6,7,8,9,10,11,12,13,14")]
    [InlineData(40, 30, "1,3,5,7,9,11,13")]
    [InlineData(70, 30, "1,4,7,10,13")]
    [InlineData(900, 30, "7")]
    public void As_many_are_shown_as_there_is_room_for(double size, double division, string lines)
    {
        IReadOnlyList<ScopeAxisLabel> labels = ScopeAxes.Times(1e-6, 14);

        Assert.Equal(lines.Split(',').Select(line => labels[int.Parse(line)].Text), Texts(ScopeAxes.Shown(labels, size, division)));
    }

    // A channel switched off answers 0 V a division; a made-up view can say anything.
    [Fact]
    public void With_no_scale_there_are_none()
    {
        Assert.Empty(ScopeAxes.Times(0, 14));
        Assert.Empty(ScopeAxes.Times(double.NaN, 14));
        Assert.Empty(ScopeAxes.Times(1, 0));
        Assert.Empty(ScopeAxes.Volts(0, 0));
        Assert.Empty(ScopeAxes.Volts(double.PositiveInfinity, 1));
        Assert.Empty(ScopeAxes.Shown(ScopeAxes.Volts(0, 1), 10, 0));
    }
}
