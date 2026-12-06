using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// What a replay reads where the pointer is (ReplayCursor; owner request, 2026-12-02) - snapped (2026-12-03).
public sealed class ReplayCursorTests
{
    // Ten points a microsecond apart, the first seven of them before the trigger: a screen of 14 us starts at the first. Code 100 is 0 V
    // and a code 0.1 V.
    private static DeepTrace Trace(params byte[] codes) =>
        DeepTraceTests.Trace(codes, new WaveformPreamble(codes.Length, 1e-6, -7e-6, 0, 0.1, 100, 0));

    private static readonly ReplayView View = new(1e-6, 1, 0.75);

    // Zoomed in, the line between the two points either side - as it is drawn.
    [Fact]
    public void Zoomed_in_it_reads_the_line_between_two_points()
    {
        DeepTrace trace = Trace(100, 110, 130, 130);

        ReplayCursor cursor = ReplayCursor.At(trace, View, 0, 1.5 / 14, 1400);

        Assert.Equal(-5.5e-6, cursor.Seconds, 12);
        Assert.Equal(1.5 / 14, cursor.Across, 9);
        Assert.Equal(2.0, cursor.Least!.Value, 9);
        Assert.Equal(cursor.Least, cursor.Most);
    }

    // Snapped to a fiftieth of a division (owner request, 2026-12-04: "not snap so much, as I sometimes want to be more precise"): the
    // moment, where its line stands, and what is read there - 0.46 of the way from 1 V to 3 V.
    [Theory]
    [InlineData(1.455)]
    [InlineData(1.464)]
    public void It_snaps_to_a_fiftieth_of_a_division(double divisions)
    {
        ReplayCursor cursor = ReplayCursor.At(Trace(100, 110, 130, 130), View, 0, divisions / 14, 1400);

        Assert.Equal(-5.54e-6, cursor.Seconds, 12);
        Assert.Equal(1.46 / 14, cursor.Across, 9);
        Assert.Equal(1.92, cursor.Least!.Value, 9);
    }

    // Zoomed out, a column's points swing from low to high: both are said, not the one that happens to be at the middle.
    [Fact]
    public void Zoomed_out_it_reads_the_least_to_the_most_of_its_column()
    {
        byte[] codes = Enumerable.Range(0, 14_000).Select(i => (byte)(i % 10 < 5 ? 100 : 150)).ToArray();
        DeepTrace trace = DeepTraceTests.Trace(codes, new WaveformPreamble(codes.Length, 1e-9, -7e-6, 0, 0.1, 100, 0));

        ReplayCursor cursor = ReplayCursor.At(trace, View, 0, 0.5, 140);

        Assert.Equal((0, 5), (cursor.Least!.Value, cursor.Most!.Value));
        Assert.Equal(0, cursor.Seconds, 12);
    }

    // Its moment is from the trigger in the middle of the screen, whichever of the recording's that is.
    [Fact]
    public void Its_moment_is_from_the_trigger_in_the_middle()
    {
        DeepTrace trace = Trace(100, 100, 100, 150, 150, 150);

        ReplayCursor cursor = ReplayCursor.At(trace, View, 2e-6, 1.0 / 14, 1400);

        Assert.Equal(-6e-6, cursor.Seconds, 12);
        Assert.Equal(5, cursor.Least!.Value, 9);
    }

    // What it measures there (owner request, 2026-12-03: "Vpp ... Vmax ... Vavg ... Vmin"): the tenth of a division it snaps to, not the
    // screen - a screen of two levels reads each of them at its own place.
    [Fact]
    public void It_measures_the_place_pointed_at()
    {
        byte[] codes = Enumerable.Range(0, 14_000).Select(i => (byte)(i < 7_000 ? 100 : i % 10 < 5 ? 110 : 150)).ToArray();
        DeepTrace trace = DeepTraceTests.Trace(codes, new WaveformPreamble(codes.Length, 1e-9, -7e-6, 0, 0.1, 100, 0));

        Assert.Equal(new CursorReading(0, 0, 0), ReplayCursor.At(trace, View, 0, 0.25, 140).Reading);

        CursorReading right = ReplayCursor.At(trace, View, 0, 0.75, 140).Reading!;
        Assert.Equal((5, 1, 4), (right.Most, right.Least, right.PeakToPeak));
        Assert.Equal(3, right.Average, 0.1);

        // Zoomed in to fewer points than a tenth of a division holds: the line between them.
        CursorReading between = ReplayCursor.At(Trace(100, 110, 130, 130), View, 0, 1.5 / 14, 1400).Reading!;
        Assert.Equal((2, 2, 0), (Math.Round(between.Average, 9), Math.Round(between.Most, 9), between.PeakToPeak));

        // Outside the recording there is nothing to measure.
        Assert.Null(ReplayCursor.At(Trace(100, 110, 130), View, 0, 13.0 / 14, 1400).Reading);
        Assert.Null(ReplayCursor.At(trace, View, 1, 0.5, 140).Reading);
    }

    // Before the recording's first point and after its last there is no trace, so no volts - the moment stands.
    [Theory]
    [InlineData(0.5 / 14, -8e-6)]
    [InlineData(13.0 / 14, 0)]
    public void Outside_the_recording_it_reads_no_volts(double across, double trigger)
    {
        Assert.Equal((null, null), Volts(ReplayCursor.At(Trace(100, 110, 130), View, trigger, across, 1400)));
        Assert.Equal((null, null), Volts(ReplayCursor.At(Trace(100, 110, 130), View, trigger, across, 5)));
    }

    // Zoomed where the pointer was, the trigger stands off the middle (owner request, 2026-12-04): its moment is still from the trigger, and
    // it reads the trace where it is drawn - 3 us after the trigger in the middle of the screen, the point at 3 us.
    [Fact]
    public void Off_the_middle_its_moment_is_still_from_the_trigger()
    {
        DeepTrace trace = Trace(100, 100, 100, 100, 100, 100, 100, 100, 100, 100, 150);

        ReplayCursor middle = ReplayCursor.At(trace, View with { TimeOffset = 3e-6 }, 0, 0.5, 1400);
        Assert.Equal(3e-6, middle.Seconds, 12);
        Assert.Equal(0.5, middle.Across, 9);
        Assert.Equal(5.0, middle.Least!.Value, 9);

        ReplayCursor left = ReplayCursor.At(trace, View with { TimeOffset = 3e-6 }, 0, 0, 1400);
        Assert.Equal(-4e-6, left.Seconds, 12);
        Assert.Equal(0.0, left.Least!.Value, 9);
    }

    private static (double?, double?) Volts(ReplayCursor cursor) => (cursor.Least, cursor.Most);
}
