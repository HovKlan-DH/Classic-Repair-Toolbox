using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// What CRT makes of a round's deep capture going by the probe alone (AutomaticView; owner requests, 2026-12-08): the view its picture is
// shown by - one repeat of the slowest pattern a division, 1 V a division with 0 V three divisions below the middle (more volts only where
// the trace needs them), the trigger in the middle of its swing - and a longer time per division to capture it again at where that pattern
// cannot be shown so in the recording.
public sealed class AutomaticViewTests
{
    private const byte High = 175;
    private const byte Low = 100;

    // `pointSeconds` a point (1 ns), `voltsPerCode` a code (0.04 V), 0 V at code 100 (High is 3 V) - captured at `secondsPerDivision`,
    // `volts` a division with 0 V `offset` volts above the middle (as the oscilloscope says it), 14 divisions across, 8 down.
    private static DeepTrace Trace(
        byte[] codes, double secondsPerDivision = 1e-4, double volts = 1, double offset = 0, double trigger = 1.5, PulseTrigger? pulse = null,
        double pointSeconds = 1e-9, double voltsPerCode = 0.04)
    {
        var preamble = new WaveformPreamble(codes.Length, pointSeconds, -codes.Length / 2 * pointSeconds, 0, voltsPerCode, 100, 0);
        var channel = new VirtualScopeChannelSettings(1, volts, offset, "DC", preamble);
        var settings = new VirtualScopeSettings(
            secondsPerDivision, 0, 1e9, pulse is null ? "EDGE" : "PULSE", "CHAN1", trigger, "POS", "TD", [channel], Pulse: pulse);
        return new DeepTrace(codes, preamble, settings, channel, codes.Length, 14);
    }

    // ###########################################################################################
    // A C64's paddle line (the 250425's U28, pin 2, captured by the owner 2026-12-08): held at 0 V by the SID for the first half of every
    // `period` points, then an RC ramp up toward 1.4 V, `ramp` points its time constant - `count` points of it, 1 ns each by the
    // defaults, starting `start` points into a period.
    // ###########################################################################################
    internal static byte[] PaddleCodes(int count, int period = 512_000, int start = 0, double ramp = 40_000)
    {
        var codes = new byte[count];

        for (int i = 0; i < count; i++)
        {
            int at = (i + start) % period - period / 2;
            double volts = at < 0 ? 0 : 1.4 * (1 - Math.Exp(-at / ramp));
            codes[i] = (byte)(Low + Math.Round(volts / 0.04));
        }

        return codes;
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

        // 0 to 3 V at 1 V a division, 0 V moved from the middle, where it was captured, three divisions down; triggered in the middle of it.
        Assert.Equal(1.0, view.VoltsPerDivision);
        Assert.Equal(1.5, view.TriggerLevel);
        Assert.Equal(-3, view.ZeroDivisions);
        Assert.Equal(-3, view.OffsetFor(trace.Channel), 9);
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

    // ###########################################################################################
    // TOO FEW EDGES TO TELL ITS PATTERN BY (owner requests: 2026-12-08, the paddle line "should much better use 500uS to capture many more of
    // those spikes and then it should have its trigger level adjusted so it is within range of the measurement"; 2026-12-09, "I would rather
    // start out in a higher T/DIV and then have less details in the lower T/DIVs but then being capable of viewing the overal trend"):
    // captured at 10 us/div into 0.7 ms - one emptying, under a trigger at 2.1 V above all of its 0 to 1.4 V - it is captured again as long
    // as can be, 20 ms/div, triggered in the middle of its swing; shown whole meanwhile. Captured so, 280 ms of it at 200 ns a point, it
    // is shown a repeat a division - 500 us - and not captured again.
    // ###########################################################################################
    [Fact]
    public void A_paddle_line_with_too_few_edges_is_captured_again_as_long_as_can_be_and_shown_a_repeat_a_division()
    {
        DeepTrace trace = Trace(PaddleCodes(700_000, start: 300_000), secondsPerDivision: 1e-5, trigger: 2.1);
        AutomaticCapture judged = AutomaticView.Judge(trace, null);

        Assert.Equal(0.02, judged.CaptureAgainAt!.Value, 15);
        Assert.Equal(0.7, judged.TriggerAgainAt!.Value, 9);
        Assert.Equal(5e-5, Shown(trace).SecondsPerDivision, 15);

        DeepTrace longer = Trace(PaddleCodes(1_400_000, period: 2560, ramp: 200), secondsPerDivision: 0.02, trigger: 0.7, pointSeconds: 2e-7);
        AutomaticCapture zoomed = AutomaticView.Judge(longer, null);

        Assert.Null(zoomed.CaptureAgainAt);
        Assert.Equal(5e-4, ReplayView.OfPicture(longer, zoomed.View).View.SecondsPerDivision, 15);

        // Captured at 500 us/div, 7 ms of it holds a repeat a division: nothing more.
        Assert.Null(AutomaticView.Judge(Trace(PaddleCodes(7_000_000), secondsPerDivision: 5e-4, trigger: 0.7), null).CaptureAgainAt);
    }

    // Two edges a third of the recording apart: too few to tell a pattern by - captured again as long as can be, 20 ms/div (its narrowest
    // run, 200 us high, is five points of 1M up to 2.9 s/div). Three, 250 us apart: at the step nearest the stretch, 200 us. And a pulse
    // trigger, whose width no level says anything of, is left as it is.
    [Fact]
    public void Two_edges_are_captured_again_as_long_as_can_be_three_at_the_step_nearest_their_stretch()
    {
        AutomaticCapture judged = AutomaticView.Judge(Clock(400_000, 1_000_000), null);

        Assert.Equal(0.02, judged.CaptureAgainAt!.Value, 15);
        Assert.Equal(1.5, judged.TriggerAgainAt);

        Assert.Equal(2e-4, AutomaticView.Judge(Clock(250_000, 1_000_000), null).CaptureAgainAt!.Value, 15);

        DeepTrace pulsed = Trace(ClockCodes(400_000, 1_000_000), pulse: new PulseTrigger(High: true, Longer: true, Seconds: 1e-6));
        AutomaticCapture leftAsItIs = AutomaticView.Judge(pulsed, null);

        Assert.Equal(0.02, leftAsItIs.CaptureAgainAt!.Value, 15);
        Assert.Null(leftAsItIs.TriggerAgainAt);
    }

    // ###########################################################################################
    // What few edges say of the pattern: the longest stretch without one - between two, or before the first or after the last - none
    // that it is longer than the recording, and as many as the screen has divisions nothing: those it can show a division of. (1 ns a
    // point, the recording -0.5 ms to 0.5 ms.)
    // ###########################################################################################
    [Fact]
    public void Few_edges_say_the_longest_stretch_without_one()
    {
        static FewEdges? FewOf(int period, int count)
        {
            DeepTrace trace = Trace(ClockCodes(period, count));
            return AutomaticView.FewEdgesPattern(trace, AutomaticView.Measured(trace)!);
        }

        // Rising at -0.1 ms and 0.3 ms: 0.4 ms between them, 0.4 ms before, 0.2 ms after.
        Assert.Equal(4e-4, FewOf(400_000, 1_000_000)!.Value.Stretch, 6);
        Assert.Equal(2, FewOf(400_000, 1_000_000)!.Value.Edges);

        // 13 rising edges a period of 70 us apart - and 14.
        Assert.Equal(7e-5, FewOf(70_000, 13 * 70_000 + 1)!.Value.Stretch, 6);
        Assert.Equal(13, FewOf(70_000, 13 * 70_000 + 1)!.Value.Edges);
        Assert.Null(FewOf(70_000, 14 * 70_000 + 1));

        // High, then low to the end: no rising edge, a pattern longer than the recording.
        byte[] fallsOnce = Enumerable.Repeat(High, 600).Concat(Enumerable.Repeat(Low, 400)).ToArray();
        DeepTrace once = Trace(fallsOnce);
        Assert.Equal(new FewEdges(double.PositiveInfinity, 0), AutomaticView.FewEdgesPattern(once, AutomaticView.Measured(once)!));
    }

    // ###########################################################################################
    // The narrowest run on one side of the middle: between two crossings of it - the stretches to the recording's ends are only what it
    // held at least - else the longer of those around the one crossing, else the whole recording.
    // ###########################################################################################
    [Fact]
    public void The_narrowest_run_is_between_two_crossings_else_what_it_held_at_least()
    {
        static double NarrowestOf(byte[] codes)
        {
            DeepTrace trace = Trace(codes);
            return AutomaticView.NarrowestRun(trace, AutomaticView.Measured(trace)!);
        }

        // High 200 us, low 200 us, ... from -0.5 ms: the runs between crossings are 200 us - the 100 us before the first is no run.
        Assert.Equal(2e-4, NarrowestOf(ClockCodes(400_000, 1_100_000).Skip(300_000).ToArray()), 6);

        // One fall, at 600 of 1000 points: the 600 before it, to the middle of its step.
        Assert.InRange(NarrowestOf([.. Enumerable.Repeat(High, 600).Concat(Enumerable.Repeat(Low, 400))]), 5.9e-7, 6.0e-7);
    }

    // ###########################################################################################
    // The step a pattern told by few edges is captured again at: with LeastEdges or more the nearest the oscilloscope has to their stretch,
    // with fewer the longest - at most 20 ms, and never so long that the narrowest run seen is fewer than five points - none where the
    // recording holds a repeat a division already (its own division, or the one captured at, a step short of it by less than HoldsAlready -
    // 7 ms at 500 us/div is a point short of 500 us a division).
    // ###########################################################################################
    [Fact]
    public void The_step_to_capture_again_at_is_the_nearest_or_the_longest_unless_the_recording_holds_it()
    {
        DeepTrace tenMicro = Trace(new byte[700_000], secondsPerDivision: 1e-5);
        DeepTrace fiveHundredMicro = Trace(new byte[7_000_000], secondsPerDivision: 5e-4);
        const double Wide = 1;

        Assert.Equal(5e-4, AutomaticView.AgainAt(tenMicro, null, new FewEdges(4.2e-4, 3), Wide)!.Value, 15);
        Assert.Equal(2e-4, AutomaticView.AgainAt(tenMicro, null, new FewEdges(2.5e-4, 5), Wide)!.Value, 15);
        Assert.Equal(0.02, AutomaticView.AgainAt(tenMicro, null, new FewEdges(0.5, 3), Wide)!.Value, 15);
        Assert.Null(AutomaticView.AgainAt(tenMicro, null, new FewEdges(5e-5, 13), Wide));
        Assert.Null(AutomaticView.AgainAt(fiveHundredMicro, null, new FewEdges(5.12e-4, 13), Wide));
        Assert.Equal(1e-3, AutomaticView.AgainAt(fiveHundredMicro, new OscilloscopeEntry { TimeDivList = "500uS,1mS,5mS" }, new FewEdges(2.1e-3, 4), Wide)!.Value, 15);

        // Too few edges to tell - or none, a pattern longer than the recording: the longest step, of the oscilloscope's own.
        Assert.Equal(0.02, AutomaticView.AgainAt(tenMicro, null, new FewEdges(4.2e-4, 2), Wide)!.Value, 15);
        Assert.Equal(0.02, AutomaticView.AgainAt(tenMicro, null, new FewEdges(double.PositiveInfinity, 0), Wide)!.Value, 15);
        Assert.Equal(5e-3, AutomaticView.AgainAt(fiveHundredMicro, new OscilloscopeEntry { TimeDivList = "500uS,1mS,5mS" }, new FewEdges(1e-3, 1), Wide)!.Value, 15);

        // The narrowest run five points at the longest, of 700k points across 14 divisions: 1 us at 10 ms/div, 20 ns at 200 us/div - and
        // 2 ns at 20 us/div, shorter than the recording's own 50 us a division.
        Assert.Equal(1e-2, AutomaticView.AgainAt(tenMicro, null, new FewEdges(4.2e-4, 1), 1e-6)!.Value, 15);
        Assert.Equal(2e-4, AutomaticView.AgainAt(tenMicro, null, new FewEdges(0.5, 3), 2e-8)!.Value, 15);
        Assert.Null(AutomaticView.AgainAt(tenMicro, null, new FewEdges(0.5, 3), 2e-9));
    }

    // ###########################################################################################
    // A LINE SITTING AT ONE LOGIC LEVEL THAT NOW AND THEN GOES TO THE OTHER IS NO STEADY PIN (owner report, 2026-12-09: the 250425's U28
    // pin 6 - a C64's CIA line to its 4066, high and pulled low for 39 us 60 times a second - one dip in 7 ms at 500 us/div, kept as a
    // steady 5 V: "this one dip here, do not say much, but if I could see its repetative pattern, then that would make more sense to me"):
    // measured from where it sits to where it goes, it is captured again as long as can be, 20 ms/div, triggered halfway between. Captured
    // so - 280 ms of it at 200 ns a point, a dip every 16.7 ms - it is shown a dip a division, at 20 ms, and not captured again.
    // ###########################################################################################
    [Fact]
    public void A_line_that_dips_to_the_other_level_now_and_then_is_captured_again_as_long_as_can_be()
    {
        // 5 V is code 225; noise of 0.08 V either way, every 500 points.
        static byte[] SitsHigh(int count) => [.. Enumerable.Range(0, count).Select(i => (byte)(i / 500 % 2 == 0 ? 223 : 227))];

        byte[] codes = SitsHigh(1_400_000);
        Array.Fill(codes, Low, 700_000, 39_000);
        DeepTrace trace = Trace(codes, trigger: 0.9);

        // From the edge of its noise on that side, 4.92 V, to 0 V.
        TraceMeasurements measured = AutomaticView.Measured(trace)!;
        Assert.Equal((4.92, 0.0), (Math.Round(measured.Top, 2), Math.Round(measured.Base, 2)));

        AutomaticCapture judged = AutomaticView.Judge(trace, null);
        Assert.Equal(0.02, judged.CaptureAgainAt!.Value, 15);
        Assert.Equal(2.5, judged.TriggerAgainAt!.Value, 9);

        byte[] longer = SitsHigh(1_400_000);
        for (int dip = 0; dip < longer.Length; dip += 83_333)
        {
            Array.Fill(longer, Low, dip, 195);
        }

        DeepTrace captured = Trace(longer, secondsPerDivision: 0.02, trigger: 2.5, pointSeconds: 2e-7);
        AutomaticCapture shown = AutomaticView.Judge(captured, null);

        Assert.Null(shown.CaptureAgainAt);
        Assert.Equal(0.02, ReplayView.OfPicture(captured, shown.View).View.SecondsPerDivision, 15);
    }

    // Narrow dips - the PLA's /I/O, 0.3 us twice in 1.4 ms - are captured again only as long as they are still five points at: 6 ms of
    // 1.4M points across 14 divisions, so 5 ms.
    [Fact]
    public void Narrow_dips_are_captured_again_only_as_long_as_they_still_show()
    {
        byte[] codes = new byte[1_400_000];
        Array.Fill(codes, (byte)225);
        Array.Fill(codes, Low, 700_000, 300);
        Array.Fill(codes, Low, 739_000, 300);

        Assert.Equal(5e-3, AutomaticView.Judge(Trace(codes, secondsPerDivision: 1e-5), null).CaptureAgainAt!.Value, 15);
    }

    // Noise and glitches leave a pin steady (measured on the owner's 64 deep captures of a C64, 2026-12-09: noise at most 0.48 V from where
    // a steady pin sat for two points or more, or 0.72 V for 8 ns): noise of 0.4 V from top to bottom going to 0.8 V for a single point;
    // spikes to 0.72 V for 8 ns; and a dip to 0 V of 20 ns on a high pin - each under ExcursionLeast.
    [Fact]
    public void Noise_and_glitches_leave_a_pin_steady()
    {
        byte[] noise = [.. Enumerable.Range(0, 1_000_000).Select(i => (byte)(i / 500 % 2 == 0 ? Low - 5 : Low + 5))];

        for (int at = 1000; at < noise.Length; at += 10_000)
        {
            noise[at] = Low + 20;
        }

        byte[] spikes = new byte[1_000_000];
        Array.Fill(spikes, Low);

        for (int start = 1000; start < spikes.Length; start += 100_000)
        {
            Array.Fill(spikes, (byte)(Low + 18), start, 8);
        }

        byte[] glitch = new byte[1_000_000];
        Array.Fill(glitch, (byte)225);
        Array.Fill(glitch, Low, 500_000, 20);

        Assert.Null(AutomaticView.Measured(Trace(noise)));
        Assert.Null(AutomaticView.Measured(Trace(spikes)));
        Assert.Null(AutomaticView.Measured(Trace(glitch)));

        // Steady, so looked at again at the longest only for what it does now and then - not for a pattern of its own.
        AutomaticCapture judged = AutomaticView.Judge(Trace(glitch), null);
        Assert.True(judged.IsSteady);
        Assert.Null(judged.TriggerAgainAt);
    }

    // ###########################################################################################
    // A PIN GOING AWAY FROM WHERE IT SITS NOW AND THEN IS NO STEADY PIN, HOWEVER LITTLE IT GOES (owner question, 2026-12-09, of the
    // 250425's U28 pin 1 - a switch of the 4066 picking up the keyboard scan as humps to 0.64 V of 130 to 275 us, 60 times a second, shown
    // at 5 ms/div: "wouldn't 10ms be better, so I can see more of those spikes? How to detect spikes/dips better, and then make sure we have
    // "enough" of them shown?"): captured at 5 ms/div - 70 ms, its noise 0.32 V from top to bottom, four humps of 150 us wobbling across
    // their middle, each ringing three times after it - it is measured from where it sits to where it goes, each hump and its ringing ONE
    // going, and captured again at the step nearest the 16.7 ms between them, 20 ms, triggered halfway up. Captured so - 280 ms, seventeen
    // humps - it is shown a hump a division, at 20 ms, and not captured again.
    // ###########################################################################################
    [Fact]
    public void A_pin_humping_now_and_then_is_captured_again_to_show_enough_of_its_humps()
    {
        // 0 V with 0.16 V of noise either way, and every `period` points a hump of `width` to 0.64 V, wobbling 0.2 V either way every
        // `wobble` points, then three spikes to 0.64 V of a twentieth of the hump, `wobble` apart.
        static byte[] Humps(int count, int period, int width, int wobble)
        {
            byte CodeAt(int i)
            {
                int at = ((i - 100_000) % period + period) % period;
                int after = at - width;

                return at < width ? (byte)Math.Round(Low + 16 + 5 * Math.Sin(2 * Math.PI * at / wobble))
                    : after < 6 * wobble && after % (2 * wobble) >= wobble && after % (2 * wobble) < wobble + width / 20 ? (byte)(Low + 16)
                    : (byte)(i / 500 % 2 == 0 ? Low - 4 : Low + 4);
            }

            return [.. Enumerable.Range(0, count).Select(CodeAt)];
        }

        DeepTrace trace = Trace(Humps(1_400_000, 333_333, 3000, 200), secondsPerDivision: 5e-3, trigger: 0.3, pointSeconds: 5e-8);
        TraceMeasurements measured = AutomaticView.Measured(trace)!;

        // From the edge of its noise on that side, 0.16 V, to where the humps go.
        Assert.InRange(measured.Top, 0.6, 0.8);
        Assert.Equal(0.16, measured.Base, 9);
        Assert.Equal(4, AutomaticView.ExcursionsOf(trace, trace.MeasureBetween(0, trace.Count, 200_000)!)!.Starts.Length);

        AutomaticCapture judged = AutomaticView.Judge(trace, null);
        Assert.Equal(0.02, judged.CaptureAgainAt!.Value, 15);
        Assert.Equal(0.4, judged.TriggerAgainAt!.Value, 9);

        DeepTrace longer = Trace(Humps(1_400_000, 83_333, 750, 50), secondsPerDivision: 0.02, trigger: 0.3, pointSeconds: 2e-7);
        AutomaticCapture shown = AutomaticView.Judge(longer, null);

        Assert.Null(shown.CaptureAgainAt);
        Assert.Equal(0.02, ReplayView.OfPicture(longer, shown.View).View.SecondsPerDivision, 15);
    }

    // A going joins the one before it where it starts sooner after that ends than either lasted - a hump's ringing, a burst of spikes -
    // and stands on its own after a longer while.
    [Fact]
    public void A_going_soon_after_another_is_one_with_it()
    {
        Assert.Equal(
            [(0L, 310L), (10_000L, 10_100L)],
            AutomaticView.Joined([(0, 99), (150, 160), (300, 310), (10_000, 10_005), (10_008, 10_100)]));
        Assert.Equal([(0L, 10L), (100L, 110L)], AutomaticView.Joined([(0, 10), (100, 110)]));
        Assert.Empty(AutomaticView.Joined([]));
    }

    // A STEADY PIN'S TRIGGER LEVEL IS WHERE IT SITS (owner request, 2026-12-08: "When reading is either HIGH or LOW, then ideally the
    // trigger level is still set in a way so it will trigger something"): a pin at 3 V, its noise 0.24 V from top to bottom, captured at
    // 0.2 V a division and triggered at 1.5 V - nowhere near it - is shown at the time per division it was captured at, at 1 V a division,
    // triggered at 3 V, where the noise crosses, and the row keeps that - should the look at 20 ms a division it is captured again for (the
    // owner's decision of 2026-12-10, below) find it steady too.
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
        Assert.Equal((1e-4, 1.0), (view.SecondsPerDivision, view.VoltsPerDivision));
        Assert.Equal(3.0, judged.Settings!.TriggerLevelVolts!.Value, 9);
        Assert.True(judged.IsSteady);
        Assert.Equal(0.02, judged.CaptureAgainAt!.Value, 15);

        // With no noise at all, nothing crosses anywhere - triggered where it sits all the same.
        Assert.Equal(3.0, Shown(Trace(Enumerable.Repeat(High, 100_000).ToArray())).TriggerLevel!.Value, 9);

        // A ground pin a hair under 0 V is triggered at 0 V - never "-0", as the view and the oscilloscope's command would write it.
        double ground = AutomaticView.SteadyTriggerLevel(Trace([.. Enumerable.Range(0, 100_000).Select(i => (byte)(i / 500 % 2 == 0 ? Low - 1 : Low))]))!.Value;
        Assert.False(double.IsNegative(ground));
    }

    // ###########################################################################################
    // EVERY PIN IS CAPTURED FIRST AT THE DETAIL TIME PER DIVISION (owner report, 2026-12-10, of the 250425's U18 - every pin captured at
    // 10 ms/div, 10 MSa/s): the longest step at which the pin's depth still fills at the fastest sample rate. Measured on the owner's
    // DS2202A that day - 1.4M points at 2 GSa/s hold 0.7 ms at 10, 20 and 50 us/div, and 100 us/div takes 1 GSa/s - so 50 us/div there;
    // 20 us/div at 5 GSa/s, 100 us/div at 1 GSa/s; a model with no 50 us step its next shorter one; the shortest step where none is that
    // short.
    // ###########################################################################################
    [Fact]
    public void The_detail_time_per_division_is_the_longest_at_which_the_memory_fills_at_the_fastest_rate()
    {
        static DeepMemoryProfile Profile(double rate, params long[] depths) => new("Rigol DS", depths, 14, rate, 250_000, 182_000);

        DeepMemoryProfile ds2202a = Profile(2e9, 14_000, 140_000, 1_400_000, 14_000_000, 56_000_000);

        Assert.Equal(1_400_000, ds2202a.PinDepth);
        Assert.Equal(5e-5, AutomaticView.DetailTimeDiv(null, ds2202a)!.Value, 15);
        Assert.Equal(2e-5, AutomaticView.DetailTimeDiv(null, Profile(5e9, 1_400_000))!.Value, 15);
        Assert.Equal(1e-4, AutomaticView.DetailTimeDiv(null, Profile(1e9, 1_400_000))!.Value, 15);
        Assert.Equal(2e-5, AutomaticView.DetailTimeDiv(new OscilloscopeEntry { TimeDivList = "10uS,20uS,100uS,1mS" }, ds2202a)!.Value, 15);
        Assert.Equal(1e-5, AutomaticView.DetailTimeDiv(new OscilloscopeEntry { TimeDivList = "10uS,20uS" }, Profile(2e9, 1_000))!.Value, 15);
    }

    // ###########################################################################################
    // A STEADY PIN IS LOOKED AT AGAIN AT THE LONGEST (owner decision, 2026-12-10: "Detail, then a long look" - U18's pin 8 has "periodic
    // spikes from HIGH to LOW'ish", which 0.7 ms at 50 us/div may not hold one of): captured at 50 us/div it is captured again at 20 ms a
    // division, steady - the window keeps this capture should that one read steady too (U18's pin 1, "all HIGH", in full detail).
    // Captured at 20 ms it is not captured again; one that dips now and then there is no steady pin, and is kept from that look.
    // ###########################################################################################
    [Fact]
    public void A_steady_pin_captured_in_detail_is_looked_at_again_at_the_longest_for_what_it_does_now_and_then()
    {
        static byte[] Sitting(int count) => [.. Enumerable.Range(0, count).Select(i => (byte)(i / 500 % 2 == 0 ? High - 3 : High + 3))];

        AutomaticCapture detail = AutomaticView.Judge(Trace(Sitting(1_400_000), secondsPerDivision: 5e-5, pointSeconds: 5e-10), null);

        Assert.True(detail.IsSteady);
        Assert.Equal(0.02, detail.CaptureAgainAt!.Value, 15);
        Assert.Null(detail.TriggerAgainAt);
        Assert.NotEqual(string.Empty, detail.View);

        AutomaticCapture longLook = AutomaticView.Judge(Trace(Sitting(1_400_000), secondsPerDivision: 0.02, pointSeconds: 2e-7), null);

        Assert.True(longLook.IsSteady);
        Assert.Null(longLook.CaptureAgainAt);

        // Low for three points (0.6 us) every 20 ms - fourteen times in the 280 ms.
        byte[] dipping = Sitting(1_400_000);

        for (int at = 50_000; at < dipping.Length; at += 100_000)
        {
            Array.Fill(dipping, Low, at, 3);
        }

        Assert.False(AutomaticView.Judge(Trace(dipping, secondsPerDivision: 0.02, pointSeconds: 2e-7), null).IsSteady);

        // A clock is no steady pin.
        Assert.False(AutomaticView.Judge(Clock(1000, 500_000), null).IsSteady);
    }

    // The steps the oscilloscope has: the nearest of its own.
    [Fact]
    public void The_step_is_one_the_oscilloscope_has()
    {
        DeepTrace trace = Clock(1000, 500_000);

        Assert.Equal(2e-6, Shown(trace, new OscilloscopeEntry { TimeDivList = "2uS,5uS,10uS,20uS" }).SecondsPerDivision, 15);
        Assert.Equal(1e-6, Shown(trace, new OscilloscopeEntry { TimeDivList = "500nS,1uS,2uS" }).SecondsPerDivision, 15);
    }

    // ###########################################################################################
    // 1 V A DIVISION, 0 V THREE DIVISIONS BELOW THE MIDDLE (owner request, 2026-12-09, of the 250425's U28 pin 2, a paddle line of 0 to
    // 1.4 V shown at 200 mV a division: "default V/DIV must be 1V and the 0V position should be -3V"): so whatever it was captured at -
    // 0 V three divisions down already, or in the middle at 0.2 V a division - triggered in its middle, in the trigger level's steps of 0.1 V
    // (owner request, 2026-12-08 - 0.25 V until then).
    // ###########################################################################################
    [Fact]
    public void A_view_is_1_V_a_division_with_0_V_three_divisions_below_the_middle()
    {
        DeepTrace trace = Trace(ClockCodes(1000, 500_000, high: 135), offset: -3);
        ReplayView view = Shown(trace);

        Assert.Equal(1.0, view.VoltsPerDivision);
        Assert.Equal(0.7, view.TriggerLevel);
        Assert.Equal(0, view.ZeroDivisions);
        Assert.Equal(-3, view.OffsetFor(trace.Channel), 9);

        DeepTrace fine = Trace(ClockCodes(1000, 500_000, high: 135), volts: 0.2);
        ReplayView moved = Shown(fine);

        Assert.Equal(1.0, moved.VoltsPerDivision);
        Assert.Equal(-3, moved.ZeroDivisions);
        Assert.Equal(-3, moved.OffsetFor(fine.Channel), 9);
    }

    // ###########################################################################################
    // MORE VOLTS ONLY WHERE THE TRACE NEEDS THEM (owner request, 2026-12-09: "only in some cases where needed, this should be changed to
    // 2V V/DIV - e.g. where it uses 12V or has some 9V power"): 0 to 12 V at 2 V a division, 0 V three divisions down - 6 V - so 12 V is
    // on the screen; a 9 V AC line, 12.8 V either way, with 0 V in the middle at 5 V a division, as three divisions down would take 20 V.
    // (0.1 V a code, and 0.2 V.)
    // ###########################################################################################
    [Fact]
    public void Twelve_volts_are_shown_at_2_V_a_division_and_9_V_AC_with_0_V_in_the_middle()
    {
        DeepTrace twelve = Trace(ClockCodes(1000, 500_000, high: 220), offset: -3, voltsPerCode: 0.1);
        ReplayView twelveShown = Shown(twelve);

        Assert.Equal(2.0, twelveShown.VoltsPerDivision);
        Assert.Equal(-6, twelveShown.OffsetFor(twelve.Channel), 9);
        Assert.Equal(6.0, twelveShown.TriggerLevel!.Value, 9);

        byte[] alternating = [.. Enumerable.Range(0, 500_000).Select(i => (byte)(i % 1000 < 500 ? Low + 64 : Low - 64))];
        DeepTrace nineAc = Trace(alternating, offset: -3, trigger: 0, voltsPerCode: 0.2);
        ReplayView nineShown = Shown(nineAc);

        Assert.Equal(5.0, nineShown.VoltsPerDivision);
        Assert.Equal(3, nineShown.ZeroDivisions);
        Assert.Equal(0, nineShown.OffsetFor(nineAc.Channel), 9);
    }

    // No finer than five times the volts it was captured at - the oscilloscope's steps of its codes would show: captured at 10 V a
    // division, 0 to 3 V would be shown at 1 V, and is shown at 2 V.
    [Fact]
    public void The_volts_are_no_finer_than_five_times_the_ones_captured_at()
    {
        DeepTrace trace = Trace(ClockCodes(1000, 500_000), volts: 10, offset: -30);

        Assert.Equal(2.0, Shown(trace).VoltsPerDivision);
    }

    // A FEW SPIKES MAY GO OFF THE SCREEN (owner request, 2026-12-08: "I understand that there could be a few spikes going below -1V ...
    // this is okay"): 0 to 1.4 V is shown at 1 V a division, spikes to -1.6 V - under the screen's -1 V - or not, while they are no more
    // than a tenth of a percent of the points; more of them, a part of the signal, take it to 2 V, 0 V still three divisions down. (60 is
    // -1.6 V.)
    [Theory]
    [InlineData(20, 1.0)]
    [InlineData(500, 2.0)]
    public void A_few_spikes_go_off_the_screen_but_no_more(int spikeLength, double volts)
    {
        byte[] codes = ClockCodes(1000, 1_000_000, high: 135);

        for (int start = 100; start < codes.Length; start += 50_000)
        {
            Array.Fill(codes, (byte)60, start, spikeLength);
        }

        DeepTrace trace = Trace(codes);
        ReplayView view = Shown(trace);

        Assert.Equal(volts, view.VoltsPerDivision);
        Assert.Equal(-3 * volts, view.OffsetFor(trace.Channel), 9);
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
        Assert.Equal(1.0, judged.Settings.VoltsDivVolts);
        Assert.Equal(0.7, judged.Settings.TriggerLevelVolts);

        // A clock of 100 us, captured at 100 us/div, 1 V a division with 0 V three divisions down and triggered at 1.5 V: picked as it was
        // captured.
        AutomaticCapture asCaptured = AutomaticView.Judge(Trace(ClockCodes(100_000, 2_000_000), offset: -3), null);
        Assert.Equal(string.Empty, asCaptured.View);
        Assert.Null(asCaptured.Settings);
        Assert.Null(asCaptured.CaptureAgainAt);
    }
}
