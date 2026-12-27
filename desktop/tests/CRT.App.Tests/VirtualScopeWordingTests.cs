using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// The words of the live screen, a deep capture and its replay (VirtualScopeWording) - settings spelt as a baseline stores them.
public sealed class VirtualScopeWordingTests
{
    private static VirtualScopeSettings Settings(string mode = "EDGE", double? level = 1.75) =>
        new(2e-4, 0, 2e9, mode, mode == "EDGE" ? "CHAN1" : string.Empty, level, mode == "EDGE" ? "POS" : string.Empty, "TD", []);

    [Fact]
    public void The_settings_line_says_the_time_the_sample_rate_and_the_trigger()
    {
        Assert.Equal(
            "200µs/div | 2 GSa/s | Trigger CH1 rising 1.75V | triggered",
            VirtualScopeWording.SettingsLine(VirtualScopeWordingTests.Settings()));
    }

    [Fact]
    public void A_trigger_other_than_an_edge_is_said_by_its_mode()
    {
        Assert.Equal(
            "200µs/div | 2 GSa/s | Trigger puls | triggered",
            VirtualScopeWording.SettingsLine(VirtualScopeWordingTests.Settings(mode: "PULS", level: null)));
    }

    // "show me how many KBytes or Bytes every capture takes"
    [Theory]
    [InlineData(1400, "1,400 bytes")]
    [InlineData(9800, "9,800 bytes")]
    [InlineData(70000, "68.4 KB")]
    [InlineData(4_900_000, "4.7 MB")]
    public void A_size_is_said_in_bytes_KB_or_MB(long bytes, string text)
    {
        Assert.Equal(text, VirtualScopeWording.SizeText(bytes));
    }

    [Theory]
    [InlineData(14_000, "14k points")]
    [InlineData(1_400_000, "1.4M points")]
    [InlineData(56_000_000, "56M points")]
    public void A_depth_is_said_in_k_or_M_points(long points, string text)
    {
        Assert.Equal(text, VirtualScopeWording.DepthText(points));
    }

    // The replay's state on the bar: how many triggers it plays, or why it stands still and what turns it.
    [Fact]
    public void The_deep_replay_says_how_it_plays_or_why_it_stands_still()
    {
        DeepTrace trace = DeepTraceTests.Trace(new byte[5000]);
        const string Capture = "500 µs at 10 MSa/s, 5k points - ";

        Assert.Equal(
            Capture + "replaying 250 of its 2,345 triggers",
            VirtualScopeWording.DeepReplayLine(trace, new DeepReplayFrames(new double[250], 0, 2345, DeepReplayStill.Plays), View(0.75)));
        Assert.Equal(
            Capture + "replaying its 36 triggers",
            VirtualScopeWording.DeepReplayLine(trace, new DeepReplayFrames(new double[36], 0, 36, DeepReplayStill.Plays), View(0.75)));
        Assert.Equal(
            Capture + "replaying its one trigger",
            VirtualScopeWording.DeepReplayLine(trace, new DeepReplayFrames(new double[1], 0, 1, DeepReplayStill.Plays), View(0.75)));
        Assert.Equal(
            Capture + "nothing crosses the trigger level of 5V: turn it to replay it",
            VirtualScopeWording.DeepReplayLine(trace, DeepReplayFrames.StillFor(DeepReplayStill.NothingCrosses), View(5)));
        Assert.Equal(
            Capture + "all of it is on the screen: a shorter time per division replays it",
            VirtualScopeWording.DeepReplayLine(trace, DeepReplayFrames.StillFor(DeepReplayStill.WholeOnScreen), View(0.75)));
        Assert.Equal(
            Capture + "no trigger has a whole screen of it round it: a shorter time per division replays it",
            VirtualScopeWording.DeepReplayLine(trace, DeepReplayFrames.StillFor(DeepReplayStill.TooNearTheEnds), View(0.75)));
        Assert.Equal(
            Capture + "the trigger level is not known, so it is not replayed",
            VirtualScopeWording.DeepReplayLine(trace, DeepReplayFrames.StillFor(DeepReplayStill.NoTriggerLevel), View(null)));

        // Pulses, none of them as short or as long as asked.
        Assert.Equal(
            Capture + "no high pulse is shorter than 500ns",
            VirtualScopeWording.DeepReplayLine(
                trace, DeepReplayFrames.StillFor(DeepReplayStill.NoSuchPulse), View(0.75) with { Pulse = new PulseTrigger(true, false, 5e-7) }));
        Assert.Equal(
            Capture + "no low pulse is longer than 1.2µs",
            VirtualScopeWording.DeepReplayLine(
                trace, DeepReplayFrames.StillFor(DeepReplayStill.NoSuchPulse), View(0.75) with { Pulse = new PulseTrigger(false, true, 1.2e-6) }));

        static ReplayView View(double? level) => new(1e-6, 1, level);
    }

    // A time per division set fine on the oscilloscope: three digits of it are said.
    [Theory]
    [InlineData(2e-4, "200µs")]
    [InlineData(1.6e-6, "1.6µs")]
    [InlineData(1.24613e-6, "1.25µs")]
    [InlineData(1.24613e-4, "125µs")]
    [InlineData(4.2857e-10, "0.429ns")]
    [InlineData(null, "-")]
    public void A_time_per_division_is_said_to_three_digits(double? seconds, string text) =>
        Assert.Equal(text, VirtualScopeWording.TimeDiv(seconds));

    [Theory]
    [InlineData(-2.5, "-2.5V")]
    [InlineData(1.0, "1V")]
    [InlineData(0.0, "0V")]
    [InlineData(-0.004, "0V")]
    [InlineData(-0.05, "-0.05V")]
    [InlineData(double.NaN, "-")]
    [InlineData(null, "-")]
    public void The_zero_position_is_said_in_volts(double? volts, string text) =>
        Assert.Equal(text, VirtualScopeWording.ZeroText(volts));

    // What stands under the graph (owner request, 2026-12-03) - its duty cycle (owner request, 2026-12-04: "add the "Duty" also to the bottom
    // row, along the other values there") and then its frequency (the same day: "move this as the last in the row, after "Duty"").
    [Fact]
    public void The_readings_are_the_volts_the_duty_cycle_and_the_frequency()
    {
        var pulsing = new TraceMeasurements(4.72, -1.08, 1.87, 4, 0, 985_249, 0.4986);
        Assert.Equal(
            [("Vpp", "5.8V"), ("Vmax", "4.72V"), ("Vavg", "1.87V"), ("Vmin", "-1.08V"), ("Duty", "49.9%"), ("Frequency", "985.249 kHz")],
            VirtualScopeWording.Readings(pulsing));

        // A steady level has none, whatever its noise was counted as - nor has a trace with one edge.
        TraceMeasurements steady = pulsing with { Top = 3.1, Base = 3 };
        Assert.Equal(("Frequency", "-"), VirtualScopeWording.Readings(steady)[^1]);
        Assert.Equal(("Duty", "-"), VirtualScopeWording.Readings(steady)[4]);
        Assert.Equal(("Duty", "-"), VirtualScopeWording.Readings(pulsing with { Duty = null })[4]);

        Assert.All(VirtualScopeWording.Readings(null), reading => Assert.Equal("-", reading.Value));
    }

    // The controls in the screen (owner requests, 2026-12-03, and 2026-12-04: "please show the controls in this order: T/DIV V/DIV Trigger
    // level Tigger type 0V position"), each "-" while it is not known.
    [Fact]
    public void The_controls_say_how_it_is_set()
    {
        Assert.Equal(["20µs", "500mV", "1.75V", "Falling", "-2V"], VirtualScopeWording.ControlValues(1.75, 2e-5, 0.5, -2, "Falling"));
        Assert.Equal(["-", "-", "-", "-", "-"], VirtualScopeWording.ControlValues(null, null, null, null));
        Assert.Equal(VirtualScopeWording.ControlNames.Length, VirtualScopeWording.ControlValues(null, null, null, null).Count);
        Assert.Equal(["T/DIV", "V/DIV", "Trigger level", "Trigger type", "0V position"], VirtualScopeWording.ControlNames);
        Assert.Equal("Trigger type", VirtualScopeWording.ControlNames[VirtualScopeWording.TriggerTypeControl]);
    }

    // ###########################################################################################
    // A moment is said as finely as the crosshair stands, whatever its distance from the trigger - and always as finely on one screen, or
    // it would jump about beside the line.
    // ###########################################################################################
    [Theory]
    [InlineData(3.5e-4, 2e-4, "350µs")]
    [InlineData(-3.5e-4, 2e-4, "-350µs")]
    [InlineData(1.1e-3, 2e-4, "1.100ms")]
    [InlineData(-7e-6, 2e-6, "-7.00µs")]
    [InlineData(3.5012e-4, 1e-9, "350.12000µs")]
    [InlineData(0, 2e-6, "0.00µs")]
    [InlineData(-1e-12, 2e-6, "0.00µs")]
    [InlineData(1.5, 0.5, "1.50s")]
    [InlineData(2.5e-9, 1e-9, "2.50ns")]
    public void A_moment_is_said_as_finely_as_the_crosshair_stands(double seconds, double secondsPerDivision, string text) =>
        Assert.Equal(text, VirtualScopeWording.MomentText(seconds, secondsPerDivision));

    // "Time: -0.2uS, Vpp: 4.32V, Vmax: 3.72V, Vavg: 1.84V, Vmin: -400mV" (owner request, 2026-12-03) - always the five lines of it. No duty
    // cycle: that is the recording's, under the graph (owner request, 2026-12-04: "Isn't "Duty" more for the general picture, and not one-frame?").
    [Fact]
    public void The_crosshair_says_the_time_and_what_the_trace_measures_there()
    {
        Assert.Equal(
            [("Time", "-0.20µs"), ("Vpp", "4.12V"), ("Vmax", "3.72V"), ("Vavg", "1.84V"), ("Vmin", "-400mV")],
            VirtualScopeWording.CursorLines(new ReplayCursor(-2e-7, 0.5, -0.4, 3.72, new CursorReading(3.72, 1.84, -0.4)), 1e-6));
        Assert.Equal(
            [("Time", "1.00µs"), ("Vpp", "-"), ("Vmax", "-"), ("Vavg", "-"), ("Vmin", "-")],
            VirtualScopeWording.CursorLines(new ReplayCursor(1e-6, 0.5, null, null), 1e-6));
    }

    [Theory]
    [InlineData(0.25, "25.0%")]
    [InlineData(1.0, "100.0%")]
    [InlineData(0.49849, "49.8%")]
    [InlineData(null, "-")]
    public void A_duty_cycle_is_said_to_a_tenth_of_a_percent(double? duty, string text) =>
        Assert.Equal(text, VirtualScopeWording.DutyText(duty));

    // The box is as wide as the widest of them, so it never changes its width as it plays: the screen's ends, a voltage with a sign.
    [Theory]
    [InlineData(1e-6, "-8.88µs")]
    [InlineData(2e-5, "-888.8µs")]
    [InlineData(5e-9, "-88.8ns")]
    public void The_widest_the_crosshair_says_is_known(double secondsPerDivision, string widest)
    {
        List<string> said = VirtualScopeWording.WidestCursorValues(secondsPerDivision, 14).ToList();
        Assert.Contains(widest, said);

        foreach (double volts in new[] { -0.0999, 0.888, -8.88, 4.321, -0.0004 })
        {
            Assert.Contains(said, each => each.Length >= VirtualScopeWording.Volts(volts).Length);
        }
    }

    // "Oscilloscope memory being fetched: Reading 1.3 MB; about 4.4 secs left" (owner requests, 2026-12-04: "including showing e.g. "0.4
    // secs left"", and then that line, how much was read already left out).
    [Fact]
    public void The_read_says_how_much_and_what_is_left_to_a_tenth_of_a_second()
    {
        Assert.Equal(
            "Oscilloscope memory being fetched: Reading 1.3 MB; about 4.5 secs left",
            VirtualScopeWording.DeepReading(500_000, 1_400_000, 4.5));
        Assert.Equal(
            "Oscilloscope memory being fetched: Reading 1.3 MB; about 0.4 secs left",
            VirtualScopeWording.DeepReading(1_320_000, 1_400_000, 0.4));
        Assert.Equal(
            "Oscilloscope memory being fetched: Reading 1.3 MB; almost done",
            VirtualScopeWording.DeepReading(1_400_000, 1_400_000, 0));
        Assert.Equal("Oscilloscope memory being fetched", VirtualScopeWording.DeepReading(0, 0, 0));
        Assert.Equal(
            "Oscilloscope memory being fetched: Reading 1.3 MB; about 4.5 secs left",
            VirtualScopeWording.DeepStep(new DeepCaptureProgress(DeepCaptureStage.Reading, 500_000, 1_400_000), 200_000));
    }

    [Theory]
    [InlineData(0.028, "28 ms")]
    [InlineData(0.0007, "700 µs")]
    [InlineData(1.4, "1.4 s")]
    [InlineData(3.5e-4, "350 µs")]
    [InlineData(5e-8, "50 ns")]
    public void A_duration_is_said_in_its_unit(double seconds, string text)
    {
        Assert.Equal(text, VirtualScopeWording.DurationText(seconds));
    }

    // Three significant digits, as an oscilloscope's own readouts - a DS2202A's floating probe averaged "-16.729mV".
    [Theory]
    [InlineData(3.08, "3.08V")]
    [InlineData(1.4999, "1.5V")]
    [InlineData(-0.016729, "-16.7mV")]
    [InlineData(-0.245543, "-246mV")]
    [InlineData(-0.08, "-80mV")]
    [InlineData(12.345, "12.3V")]
    [InlineData(0.0000042, "4.2µV")]
    [InlineData(0, "0V")]
    public void A_measured_voltage_has_three_significant_digits(double volts, string text)
    {
        Assert.Equal(text, VirtualScopeWording.Volts(volts));
    }

    [Fact]
    public void Every_step_of_a_deep_capture_is_said()
    {
        Assert.Equal(VirtualScopeWording.DeepWaitingForTrigger, VirtualScopeWording.DeepStep(new(DeepCaptureStage.Waiting), 1));
        Assert.Equal(VirtualScopeWording.DeepTriggered, VirtualScopeWording.DeepStep(new(DeepCaptureStage.Triggered), 1));
        Assert.Equal(VirtualScopeWording.DeepSteady, VirtualScopeWording.DeepStep(new(DeepCaptureStage.Steady), 1));
        Assert.Equal(
            VirtualScopeWording.DeepReading(400_000, 1_400_000, 5.0), VirtualScopeWording.DeepStep(new(DeepCaptureStage.Reading, 400_000, 1_400_000), 200_000));
        Assert.Equal(VirtualScopeWording.DeepFetching, VirtualScopeWording.DeepStep(new(DeepCaptureStage.Full), 200_000));
    }

    [Theory]
    [InlineData(2e9, "2 GSa/s")]
    [InlineData(1 / 1e-9, "1 GSa/s")]
    [InlineData(5e8, "500 MSa/s")]
    [InlineData(1e5, "100 kSa/s")]
    [InlineData(500, "500 Sa/s")]
    public void A_sample_rate_is_said_in_its_unit(double samplesPerSecond, string text)
    {
        Assert.Equal(text, VirtualScopeWording.SampleRateText(samplesPerSecond));
    }

    // "Trigger type" in the screen (owner request, 2026-12-04): a rising edge, a falling one or a pulse - and "-" for a kind CRT neither
    // shows nor sets, or an edge either way.
    [Theory]
    [InlineData("EDGE", "POS", false, "Rising")]
    [InlineData("EDGE", "NEG", false, "Falling")]
    [InlineData("EDGE", "RFAL", false, "-")]
    [InlineData("PULS", "NEG", true, "Pulse")]
    [InlineData("VID", "", false, "-")]
    [InlineData("", "POS", false, "Rising")]
    public void The_trigger_type_says_what_is_triggered_on(string mode, string slope, bool isPulse, string type) =>
        Assert.Equal(type, VirtualScopeWording.TriggerTypeOf(mode, slope, isPulse ? new PulseTrigger(true, true, 1e-6) : null));

    [Fact]
    public void A_pulse_trigger_is_said_in_words()
    {
        Assert.Equal("high pulse longer than 1µs", VirtualScopeWording.PulseWords(new PulseTrigger(true, true, 1e-6)));
        Assert.Equal("low pulse shorter than 500ns", VirtualScopeWording.PulseWords(new PulseTrigger(false, false, 5e-7)));
    }

    // A pin quiet as it is touched, looked at on the oscilloscope's own screen first (LiveScout): said as the hold is, the time per
    // division in bold.
    [Fact]
    public void The_quick_look_says_to_hold_and_at_what_time_per_division()
    {
        Assert.Equal("Hold the probe still - a quick look at <b>20ms</b> a division first", VirtualScopeWording.RunQuickLook("20ms"));
        Assert.StartsWith(VirtualScopeWording.RunHold, VirtualScopeWording.RunQuickLook("20ms"), StringComparison.Ordinal);
    }

    // A pin whose screen is cut off, the oscilloscope's volts raised for it first (ScreenClipping): said as the hold is, the volts a
    // division in bold.
    [Fact]
    public void A_pin_past_the_screen_says_to_hold_and_at_what_volts_a_division()
    {
        Assert.Equal("Hold the probe still - the pin reads past the screen, so <b>2V</b> a division first", VirtualScopeWording.RunWidening("2V"));
        Assert.StartsWith(VirtualScopeWording.RunHold, VirtualScopeWording.RunWidening("2V"), StringComparison.Ordinal);
    }

    // A pin captured long at once, as its live screens ask (LiveScout) - said as the hold is - and one of them that reads
    // steady after all, captured again at the detail: each with the time per division in bold.
    [Fact]
    public void A_capture_long_at_once_and_one_taken_again_for_its_detail_say_at_what_time_per_division()
    {
        Assert.Equal("Hold the probe still - captured at <b>20ms</b> a division, as its live screen asks", VirtualScopeWording.RunLongAtOnce("20ms"));
        Assert.StartsWith(VirtualScopeWording.RunHold, VirtualScopeWording.RunLongAtOnce("20ms"), StringComparison.Ordinal);
        Assert.Equal(
            "It reads steady after all - touch pin <b>5</b> again, captured at <b>50us</b> a division for its detail",
            VirtualScopeWording.RunSteadyShorter("pin <b>5</b>", "50us"));
    }
}
