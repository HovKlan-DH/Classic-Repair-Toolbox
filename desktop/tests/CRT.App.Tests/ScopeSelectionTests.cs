using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// A part of the screen's time selected with SHIFT and a drag, and what it measures (ScopeSelection; owner request, 2026-12-04: "the bottom
// row of data should show data for this selected area only").
public sealed class ScopeSelectionTests
{
    // Code 100 is 0 V and a code 0.1 V, a point a microsecond.
    private static DeepTrace Trace(byte[] codes) =>
        DeepTraceTests.Trace(codes, new WaveformPreamble(codes.Length, 1e-6, 0, 0, 0.1, 100, 0));

    // `cycles` times: `high` points at 4 V, then `low` at 0 V.
    private static byte[] Square(int cycles, int high, int low) =>
        Enumerable.Range(0, cycles).SelectMany(_ => Enumerable.Repeat((byte)140, high).Concat(Enumerable.Repeat((byte)100, low))).ToArray();

    // Either way round, each end where the crosshair stands - a fiftieth of a division at 1 us a division - and nothing where the two are one.
    [Fact]
    public void A_selection_goes_from_the_earlier_end_snapped_as_the_crosshair_stands()
    {
        ScopeSelection selected = ScopeSelection.Between(3.044e-6, -1.963e-6, 1e-6)!.Value;

        Assert.Equal(-1.96e-6, selected.From, 12);
        Assert.Equal(3.04e-6, selected.To, 12);
        Assert.Equal(5e-6, selected.Seconds, 12);
        Assert.Null(ScopeSelection.Between(1e-6, 1.005e-6, 1e-6));
        Assert.Null(ScopeSelection.Between(double.NaN, 1e-6, 1e-6));
    }

    // Its own frequency and duty cycle: of three cycles high three quarters of their time, in a recording high just over half of it.
    [Fact]
    public void A_selection_measures_its_own_points_alone()
    {
        DeepTrace trace = Trace([.. Square(3, 2, 6), .. Square(3, 6, 2), .. Square(1, 2, 6)]);

        TraceMeasurements measured = new ScopeSelection(24e-6, 48e-6).Measure(trace, 0, 200_000)!;

        Assert.Equal(0.75, measured.Duty!.Value, 9);
        Assert.Equal(125e3, measured.Frequency!.Value, 0);
        Assert.Equal(22.0 / 40, CycleDuty.Of(trace)!.Value, 9);

        // Its times are from the trigger.
        Assert.Equal(0.75, new ScopeSelection(0, 24e-6).Measure(trace, 24e-6, 200_000)!.Duty!.Value, 9);
    }

    // On one level only it is steady - no frequency, no duty cycle - and outside the recording it measures nothing.
    [Fact]
    public void A_selection_on_one_level_is_steady_and_one_outside_the_recording_measures_nothing()
    {
        DeepTrace trace = Trace(Square(10, 4, 4));

        TraceMeasurements high = new ScopeSelection(0, 3e-6).Measure(trace, 0, 200_000)!;
        Assert.True(high.IsSteady);
        Assert.Equal(0, high.PeakToPeak, 9);
        Assert.Null(high.Frequency);

        Assert.Null(new ScopeSelection(1, 2).Measure(trace, 0, 200_000));
        Assert.Null(new ScopeSelection(-2, -1).Measure(trace, 0, 200_000));
    }
}
