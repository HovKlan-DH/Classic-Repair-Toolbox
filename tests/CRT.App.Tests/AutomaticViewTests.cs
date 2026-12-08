using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// What CRT makes of a round's deep capture going by the probe alone (AutomaticView; owner requests, 2026-12-08): the view its picture is
// shown by - one repeat of the slowest pattern a division, the volts the trace fills the screen at with its 0 V where it stands, the trigger
// in the middle of its swing - and a longer time per division to capture it again at where that pattern does not repeat in the recording.
public sealed class AutomaticViewTests
{
    private const byte High = 175;
    private const byte Low = 100;

    // 1 ns a point, 0.04 V a code, 0 V at code 100 (High is 3 V) - captured at `secondsPerDivision`, `volts` a division with 0 V `offset`
    // volts above the middle (as the oscilloscope says it), 14 divisions across, 8 down.
    private static DeepTrace Trace(byte[] codes, double secondsPerDivision = 1e-4, double volts = 1, double offset = 0)
    {
        var preamble = new WaveformPreamble(codes.Length, 1e-9, -codes.Length / 2 * 1e-9, 0, 0.04, 100, 0);
        var channel = new VirtualScopeChannelSettings(1, volts, offset, "DC", preamble);
        var settings = new VirtualScopeSettings(secondsPerDivision, 0, 1e9, "EDGE", "CHAN1", 1.5, "POS", "TD", [channel]);
        return new DeepTrace(codes, preamble, settings, channel, codes.Length, 14);
    }

    // `count` points of a clock of `period` points, `high` its first half - held low where `held` says.
    private static byte[] ClockCodes(int period, int count, Func<int, bool>? held = null, byte high = High)
    {
        var codes = new byte[count];

        for (int i = 0; i < count; i++)
        {
            codes[i] = held?.Invoke(i) != true && i % period < period / 2 ? high : Low;
        }

        return codes;
    }

    private static DeepTrace Clock(int period, int count, Func<int, bool>? held = null) => Trace(ClockCodes(period, count, held));

    // The view `trace`'s picture is shown by.
    private static ReplayView Shown(DeepTrace trace, OscilloscopeEntry? model = null) =>
        ReplayView.OfPicture(trace, AutomaticView.Judge(trace, model).View).View;

    private static double? RepeatOf(DeepTrace trace) => AutomaticView.RepeatOf(trace, AutomaticView.Measured(trace)!);

    // A regular clock: one period a division - as a PHI2 of 1 MHz is published at 1 us/div - and nothing captured again.
    [Fact]
    public void A_clock_is_shown_a_period_a_division()
    {
        DeepTrace trace = Clock(1000, 500_000);
        AutomaticCapture judged = AutomaticView.Judge(trace, null);
        ReplayView view = Shown(trace);

        Assert.Equal(1e-6, view.SecondsPerDivision, 15);
        Assert.Equal(0, view.TimeOffset);
        Assert.Null(judged.CaptureAgainAt);

        // 0 to 3 V fills the screen at 1 V a division, triggered in the middle of it.
        Assert.Equal(1.0, view.VoltsPerDivision);
        Assert.Equal(1.5, view.TriggerLevel);
        Assert.Equal(0, view.ZeroDivisions);
    }

    // A clock held low for a while at regular times - AEC on a C64's bad lines - is that slower pattern a division, not the clock.
    [Fact]
    public void A_clock_held_low_now_and_then_is_shown_a_repeat_of_that()
    {
        // 40 periods of 1 us, then held low for 8: a repeat of 48 us, shown at the step nearest, 50 us.
        DeepTrace trace = Clock(1000, 2_000_000, i => i % 48_000 >= 40_000);

        Assert.Equal(48e-6, RepeatOf(trace)!.Value, 12);
        Assert.Equal(5e-5, Shown(trace).SecondsPerDivision, 15);
    }

    // A data line's random bits swing from one window to the next, but no two windows alike: no slower pattern - a few bits a division,
    // never the whole recording, where they are a solid block.
    [Fact]
    public void A_data_lines_random_bits_are_shown_a_few_of_them_a_division()
    {
        var random = new Random(8);
        var codes = new byte[1_000_000];

        for (int bit = 0; bit < codes.Length / 1000; bit++)
        {
            Array.Fill(codes, random.Next(2) == 0 ? Low : High, bit * 1000, 1000);
        }

        DeepTrace trace = Trace(codes);

        Assert.InRange(Shown(trace).SecondsPerDivision, 1e-6, 1e-5);
        Assert.Null(AutomaticView.Judge(trace, null).CaptureAgainAt);
    }

    // A pattern slower than the recording - a clock that stops halfway - is shown whole, the first step that holds it all, and captured
    // again at ten times the time per division it was captured at.
    [Fact]
    public void A_pattern_slower_than_the_recording_shows_it_whole_and_is_captured_again_longer()
    {
        DeepTrace trace = Trace(ClockCodes(1000, 1_000_000, i => i >= 500_000), secondsPerDivision: 1e-6);
        AutomaticCapture judged = AutomaticView.Judge(trace, null);

        Assert.Equal(double.PositiveInfinity, RepeatOf(trace));
        Assert.Equal(1e-4, Shown(trace).SecondsPerDivision, 15);
        Assert.Equal(1e-5, judged.CaptureAgainAt!.Value, 15);
    }

    // The longer time per division: ten times the one captured at, a step the oscilloscope has, never past 20 ms - and none where the one
    // captured at is that already.
    [Theory]
    [InlineData(5e-4, 5e-3)]
    [InlineData(2e-3, 0.02)]
    [InlineData(5e-3, 0.02)]
    public void The_longer_time_per_division_is_ten_times_at_most_20_ms(double captured, double longer)
    {
        Assert.Equal(longer, AutomaticView.LongerTimeDiv(null, captured)!.Value, 15);
    }

    [Fact]
    public void Captured_at_20_ms_or_the_oscilloscopes_longest_nothing_is_longer()
    {
        var model = new OscilloscopeEntry { TimeDivList = "1mS,2mS,5mS" };

        Assert.Null(AutomaticView.LongerTimeDiv(null, 0.02));
        Assert.Equal(5e-3, AutomaticView.LongerTimeDiv(model, 1e-3)!.Value, 15);
        Assert.Null(AutomaticView.LongerTimeDiv(model, 5e-3));
    }

    // One with too few edges to tell anything by stays as captured - and is not captured again.
    [Fact]
    public void A_pin_with_too_few_edges_stays_as_captured()
    {
        Assert.Same(AutomaticCapture.AsCaptured, AutomaticView.Judge(Clock(400_000, 1_000_000), null));
    }

    // A STEADY PIN'S TRIGGER LEVEL IS WHERE IT SITS (owner request, 2026-12-08: "When reading is either HIGH or LOW, then ideally the
    // trigger level is still set in a way so it will trigger something"): a pin at 3 V, its noise 0.24 V from top to bottom, captured at
    // 0.2 V a division and triggered at 1.5 V - nowhere near it - is shown as captured but triggered at 3 V, where the noise crosses, and
    // the row keeps that. Not captured again.
    [Fact]
    public void A_steady_pins_trigger_level_is_where_it_sits_and_its_noise_crosses()
    {
        var codes = new byte[200_000];

        for (int i = 0; i < codes.Length; i++)
        {
            codes[i] = (byte)(i / 500 % 2 == 0 ? High - 3 : High + 3);
        }

        DeepTrace trace = Trace(codes, volts: 0.2);
        AutomaticCapture judged = AutomaticView.Judge(trace, null);
        ReplayView view = ReplayView.OfPicture(trace, judged.View).View;

        Assert.Equal(3.0, view.TriggerLevel!.Value, 9);
        Assert.NotEmpty(new DeepReplay(trace).TriggersOf(view));
        Assert.Equal((1e-4, 0.2), (view.SecondsPerDivision, view.VoltsPerDivision));
        Assert.Equal(3.0, judged.Settings!.TriggerLevelVolts!.Value, 9);
        Assert.Null(judged.CaptureAgainAt);

        // With no noise at all, nothing crosses anywhere - triggered where it sits all the same.
        Assert.Equal(3.0, Shown(Trace(Enumerable.Repeat(High, 100_000).ToArray())).TriggerLevel!.Value, 9);
    }

    // The steps the oscilloscope has: the nearest of its own.
    [Fact]
    public void The_step_is_one_the_oscilloscope_has()
    {
        DeepTrace trace = Clock(1000, 500_000);

        Assert.Equal(2e-6, Shown(trace, new OscilloscopeEntry { TimeDivList = "2uS,5uS,10uS,20uS" }).SecondsPerDivision, 15);
        Assert.Equal(1e-6, Shown(trace, new OscilloscopeEntry { TimeDivList = "500nS,1uS,2uS" }).SecondsPerDivision, 15);
    }

    // THE 0 V POSITION STAYS WHERE IT WAS SET (owner request, 2026-12-08: "leave the 0V position as-is"): 0 V three divisions below the
    // middle, a signal of 0 to 1.4 V is shown at the fewest volts a division that keep it inside the screen above it - 0.5 V - triggered
    // in its middle, in the trigger level's steps of 0.1 V (owner request, 2026-12-08 - 0.25 V until then).
    [Fact]
    public void The_volts_fill_the_screen_above_0_V_where_it_was_set()
    {
        DeepTrace trace = Trace(ClockCodes(1000, 500_000, high: 135), offset: -3);
        ReplayView view = Shown(trace);

        Assert.Equal(0.5, view.VoltsPerDivision);
        Assert.Equal(0.7, view.TriggerLevel);
        Assert.Equal(0, view.ZeroDivisions);
        Assert.Equal(-3, view.OffsetFor(trace.Channel) / view.VoltsPerDivision, 9);
    }

    // No finer than five times the volts it was captured at - the oscilloscope's steps of its codes would show: captured at 1 V a
    // division with 0 V three divisions below the middle, 0 to 0.64 V would fit at 0.1 V, and is shown at 0.2 V.
    [Fact]
    public void The_volts_are_no_finer_than_five_times_the_ones_captured_at()
    {
        DeepTrace trace = Trace(ClockCodes(1000, 500_000, high: 116), offset: -3);

        Assert.Equal(0.2, Shown(trace).VoltsPerDivision);
    }

    // A FEW SPIKES MAY GO OFF THE SCREEN (owner request, 2026-12-08: "it is also okay even if a few spikes would surpass +7V, as long as
    // the overal graph is within normal view"): 0 to 1.4 V fills it at 0.5 V a division, spikes to 3.6 V or not, while they are no more
    // than a tenth of a percent of the points - more of them, a part of the signal, keep it at 1 V. (190 is 3.6 V.)
    [Theory]
    [InlineData(20, 0.5)]
    [InlineData(500, 1.0)]
    public void A_few_spikes_go_off_the_screen_but_no_more(int spikeLength, double volts)
    {
        byte[] codes = ClockCodes(1000, 1_000_000, high: 135);

        for (int start = 100; start < codes.Length; start += 50_000)
        {
            Array.Fill(codes, (byte)190, start, spikeLength);
        }

        Assert.Equal(volts, Shown(Trace(codes)).VoltsPerDivision);
    }

    // The share of points off the screen is counted on every point: a tenth of them above 2 V, none below -2 V.
    [Fact]
    public void The_share_off_the_screen_counts_every_point_above_or_below_it()
    {
        byte[] codes = new byte[1000];
        Array.Fill(codes, (byte)100);
        Array.Fill(codes, (byte)175, 0, 100);
        DeepTrace trace = Trace(codes);

        Assert.Equal(0.1, AutomaticView.ShareOffScreen(trace, AutomaticView.CodeCounts(trace), -2, 2), 12);
        Assert.Equal(0, AutomaticView.ShareOffScreen(trace, AutomaticView.CodeCounts(trace), -2, 3), 12);
    }

    // What the row keeps: the view its picture is drawn by, and the settings beside it that view's - none where that is as captured.
    [Fact]
    public void The_row_keeps_the_view_and_its_settings_and_nothing_as_captured()
    {
        DeepTrace trace = Trace(ClockCodes(1000, 500_000, high: 135), offset: -3);
        AutomaticCapture judged = AutomaticView.Judge(trace, null);

        Assert.Equal(1e-6, ReplayView.OfPicture(trace, judged.View).View.SecondsPerDivision, 15);
        Assert.Equal(1e-6, judged.Settings!.TimeDivSeconds!.Value, 15);
        Assert.Equal(0.5, judged.Settings.VoltsDivVolts);
        Assert.Equal(0.7, judged.Settings.TriggerLevelVolts);

        // A clock of 100 us, captured at 100 us/div, 1 V a division and triggered at 1.5 V: picked as it was captured.
        AutomaticCapture asCaptured = AutomaticView.Judge(Clock(100_000, 2_000_000), null);
        Assert.Equal(string.Empty, asCaptured.View);
        Assert.Null(asCaptured.Settings);
        Assert.Null(asCaptured.CaptureAgainAt);
    }
}
