using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// One long trace from the deep memory (DeepTrace): its points a byte each, and the least and most of any stretch of them -
// read off whole blocks where it can - exactly as a look at every point would find them.
public sealed class DeepTraceTests
{
    private static readonly WaveformPreamble Part = WaveformPreamble.TryParse("0,2,5000,1,1e-07,-2.5e-04,0,4e-02,-76,127")!;

    internal static DeepTrace Trace(byte[] codes, WaveformPreamble? preamble = null)
    {
        WaveformPreamble part = preamble ?? Part;
        var channel = new VirtualScopeChannelSettings(1, 1, -3, "DC", part);
        var settings = new VirtualScopeSettings(5e-5, 0, 2e9, "EDGE", "CHAN1", 0.75, "POS", "TD", [channel]);
        return new DeepTrace(codes, part, settings, channel, 56_000_000, 14);
    }

    private static byte[] Noise(int count, int seed)
    {
        var random = new Random(seed);
        var codes = new byte[count];
        random.NextBytes(codes);
        return codes;
    }

    // Stretches starting and ending in the middle of blocks, spanning several, inside one, at the ends.
    [Theory]
    [InlineData(0, 5000)]
    [InlineData(0, 1)]
    [InlineData(1023, 1025)]
    [InlineData(1000, 4100)]
    [InlineData(2048, 3072)]
    [InlineData(4990, 5000)]
    [InlineData(-50, 30)]
    [InlineData(4900, 9000)]
    public void The_least_and_most_of_a_stretch_are_what_every_point_says(long from, long to)
    {
        byte[] codes = DeepTraceTests.Noise(5000, 11);
        DeepTrace trace = DeepTraceTests.Trace(codes);

        Assert.True(trace.TryMinMax(from, to, out byte least, out byte most));

        byte[] stretch = codes[(int)Math.Max(0, from)..(int)Math.Min(5000, to)];
        Assert.Equal(stretch.Min(), least);
        Assert.Equal(stretch.Max(), most);
    }

    // A glitch of one point among thousands is found - what a column of the screen must show.
    [Fact]
    public void A_single_point_glitch_is_found_among_thousands()
    {
        byte[] codes = Enumerable.Repeat((byte)100, 5000).ToArray();
        codes[3333] = 250;
        DeepTrace trace = DeepTraceTests.Trace(codes);

        Assert.True(trace.TryMinMax(0, 5000, out byte least, out byte most));
        Assert.Equal(100, least);
        Assert.Equal(250, most);
    }

    [Theory]
    [InlineData(5000, 6000)]
    [InlineData(-10, 0)]
    [InlineData(300, 300)]
    public void A_stretch_with_nothing_of_the_trace_in_it_has_no_least_or_most(long from, long to)
    {
        Assert.False(DeepTraceTests.Trace(new byte[5000]).TryMinMax(from, to, out _, out _));
    }

    // Its first point is at -250 us, 0.1 us apart: the trigger is point 2,500.
    [Fact]
    public void Its_points_are_placed_in_time_from_the_trigger()
    {
        DeepTrace trace = DeepTraceTests.Trace(new byte[5000]);

        Assert.Equal(1e7, trace.SampleRate, 6);
        Assert.Equal(-2.5e-4, trace.SecondsAt(0), 12);
        Assert.Equal(2500, trace.IndexAt(0));
        Assert.Equal(2500, trace.IndexAt(0.05e-6));
        Assert.Equal(0, trace.IndexAt(-2.5e-4));
        Assert.Equal(-1, trace.IndexAt(-2.5e-4 - 0.05e-6));
    }

    // Rigol's rule, as a snapshot's: (code - y origin - y reference) x y increment.
    [Fact]
    public void Its_points_read_as_volts_only_as_they_are_asked_for()
    {
        DeepTrace trace = DeepTraceTests.Trace([51, 51, 76, 101]);

        Assert.Equal(0, trace.VoltsOf(51), 9);
        double[] volts = trace.VoltsBetween(2, 10);
        Assert.Equal(2, volts.Length);
        Assert.Equal(1.0, volts[0], 9);
        Assert.Equal(2.0, volts[1], 9);
        Assert.Empty(trace.VoltsBetween(4, 10));
        Assert.Equal([0.0, 2.0], trace.VoltsBetween(0, 4, 3));
    }

    // A square wave of 10 us (50 points low, 50 high) with one 5 V glitch at a point the measuring passes over.
    private static DeepTrace SquareWithGlitch()
    {
        var codes = new byte[5000];
        for (int i = 0; i < codes.Length; i++)
        {
            codes[i] = (byte)(i % 100 < 50 ? 51 : 126);
        }

        codes[2001] = 176;
        return DeepTraceTests.Trace(codes);
    }

    // Few enough points are all measured, as a snapshot's.
    [Fact]
    public void Few_enough_points_on_screen_are_all_measured()
    {
        DeepTrace trace = DeepTraceTests.SquareWithGlitch();

        Assert.Equal(
            TraceMeasurements.Of(trace.VoltsBetween(0, 5000), trace.Preamble.XIncrement),
            trace.MeasureBetween(0, 5000, 10_000));
    }

    // More are measured every so many - the frequency as it is - their maximum and minimum of every point: the glitch
    // between two measured points counts, as the screen shows it.
    [Fact]
    public void Many_points_are_measured_every_so_many_their_maximum_of_every_point()
    {
        DeepTrace trace = DeepTraceTests.SquareWithGlitch();

        TraceMeasurements measured = trace.MeasureBetween(0, 5000, 1000)!;

        Assert.Equal(5.0, measured.Maximum, 9);
        Assert.Equal(0.0, measured.Minimum, 9);
        Assert.InRange(measured.Frequency!.Value, 99_000, 101_000);
        Assert.InRange(measured.Duty!.Value, 0.45, 0.55);
        Assert.Null(trace.MeasureBetween(4999, 6000, 1000));
    }

    // A pin that never triggers: its screen kept as a trace - the same volts, as far apart, all of it a screen. It has no trigger to be drawn
    // around, so its middle is the screen's, wherever that had been moved to: around 0 s, a screen moved far away was not seen at all.
    [Fact]
    public void A_live_screen_is_a_trace_of_its_own_points()
    {
        WaveformPreamble scale = WaveformPreamble.TryParse("0,0,1400,1,1e-08,-7e-06,20,4e-02,-76,127")!;
        byte[] codes = DeepTraceTests.Noise(1400, 3);
        var channel = new VirtualScopeChannelSettings(1, 1, -3, "DC", scale);
        var settings = new VirtualScopeSettings(1e-6, 0, 1e9, "EDGE", "CHAN1", 0.75, "POS", "AUTO", [channel]);
        var frame = new VirtualScopeFrame(settings, [new VirtualScopeChannel(channel, codes, scale.VoltsOf(codes))]);

        DeepTrace trace = DeepTrace.OfScreen(frame, frame.Channels[0], 14);

        Assert.Equal((1400, 1400L, 14), (trace.Count, trace.MemoryPoints, trace.ScreenDivisions));
        Assert.Equal(frame.Channels[0].Volts, trace.VoltsBetween(0, 1400));
        Assert.Equal(-7e-6, trace.SecondsAt(0), 15);
        Assert.Equal(scale.SecondsAt(1399) - scale.SecondsAt(0), trace.SecondsAt(1399) - trace.SecondsAt(0), 15);
        Assert.Equal(ReplayView.Of(trace), ReplayView.Of(RecordingTrace.Read(RecordingTrace.Write(trace), out _)!));
    }

    // A capture the oscilloscope took on a pulse (owner request, 2026-12-04): its replay starts on that pulse, read back from its recording.
    [Fact]
    public void A_capture_triggered_on_a_pulse_is_replayed_on_it()
    {
        WaveformPreamble scale = WaveformPreamble.TryParse("0,0,1400,1,1e-08,-7e-06,20,4e-02,-76,127")!;
        byte[] codes = DeepTraceTests.Noise(1400, 3);
        var channel = new VirtualScopeChannelSettings(1, 1, -3, "DC", scale);
        var pulse = new PulseTrigger(true, false, 3e-7);
        var settings = new VirtualScopeSettings(1e-6, 0, 1e9, "PULS", "CHAN1", 0.75, TriggerEdges.Falling, "TD", [channel], Pulse: pulse);
        var frame = new VirtualScopeFrame(settings, [new VirtualScopeChannel(channel, codes, scale.VoltsOf(codes))]);
        DeepTrace trace = DeepTrace.OfScreen(frame, frame.Channels[0], 14);

        DeepTrace read = RecordingTrace.Read(RecordingTrace.Write(trace), out string reason)!;

        Assert.True(read is not null, reason);
        Assert.Equal(pulse, read.Settings.Pulse);
        Assert.Equal(pulse, ReplayView.Of(read).Pulse);
        Assert.Equal(ReplayView.Of(trace), ReplayView.Of(read));
    }

    // What the crosshair reads of the live screen (owner request, 2026-12-04: "I would like to see the same panel for the numbers"): its points
    // where they are drawn - the middle of the screen, its time offset, at 0 s.
    [Fact]
    public void The_live_screen_is_read_where_it_is_drawn()
    {
        WaveformPreamble scale = WaveformPreamble.TryParse("0,0,1400,1,1e-08,-7e-06,20,4e-02,-76,127")!;
        byte[] codes = DeepTraceTests.Noise(1400, 3);
        var channel = new VirtualScopeChannelSettings(1, 1, -3, "DC", scale);
        var settings = new VirtualScopeSettings(1e-6, 2e-6, 1e9, "EDGE", "CHAN1", 0.75, "POS", "AUTO", [channel]);
        var frame = new VirtualScopeFrame(settings, [new VirtualScopeChannel(channel, codes, scale.VoltsOf(codes))]);

        DeepTrace trace = DeepTrace.OfLive(frame, frame.Channels[0], 14);

        Assert.Equal((1400, 14), (trace.Count, trace.ScreenDivisions));
        Assert.Equal(frame.Channels[0].Volts, trace.VoltsBetween(0, 1400));
        Assert.Equal(scale.SecondsAt(0) - 2e-6, trace.SecondsAt(0), 15);
        Assert.Equal(scale.SecondsAt(1399) - 2e-6, trace.SecondsAt(1399), 15);
    }
}
