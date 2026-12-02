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
            "200us/div | 2 GSa/s | Trigger CH1 rising 1.75V | triggered",
            VirtualScopeWording.SettingsLine(VirtualScopeWordingTests.Settings()));
    }

    [Fact]
    public void A_trigger_other_than_an_edge_is_said_by_its_mode()
    {
        Assert.Equal(
            "200us/div | 2 GSa/s | Trigger puls | triggered",
            VirtualScopeWording.SettingsLine(VirtualScopeWordingTests.Settings(mode: "PULS", level: null)));
    }

    [Fact]
    public void The_measured_line_says_the_numbers_an_oscilloscope_shows()
    {
        var measured = new TraceMeasurements(3.08, -0.08, 1.5, 3.06, -0.06, 1000, 0.5);

        Assert.Equal("Max 3.08V   Min -80mV   Vpp 3.16V   Avg 1.5V", VirtualScopeWording.MeasuredLine(measured));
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
        const string Capture = "500 us at 10 MSa/s, 5k points - ";

        Assert.Equal(
            Capture + "replaying 250 of its 2,345 triggers",
            VirtualScopeWording.DeepReplayLine(trace, new DeepReplayFrames(new double[250], 0, 2345, DeepReplayStill.Plays), 0.75));
        Assert.Equal(
            Capture + "replaying its 36 triggers",
            VirtualScopeWording.DeepReplayLine(trace, new DeepReplayFrames(new double[36], 0, 36, DeepReplayStill.Plays), 0.75));
        Assert.Equal(
            Capture + "replaying its one trigger",
            VirtualScopeWording.DeepReplayLine(trace, new DeepReplayFrames(new double[1], 0, 1, DeepReplayStill.Plays), 0.75));
        Assert.Equal(
            Capture + "nothing crosses the trigger level of 5V: turn it to replay it",
            VirtualScopeWording.DeepReplayLine(trace, DeepReplayFrames.StillFor(DeepReplayStill.NothingCrosses), 5));
        Assert.Equal(
            Capture + "all of it is on the screen: a shorter time per division replays it",
            VirtualScopeWording.DeepReplayLine(trace, DeepReplayFrames.StillFor(DeepReplayStill.WholeOnScreen), 0.75));
        Assert.Equal(
            Capture + "moved past the recording: drag back toward the trigger, or press \"As captured\"",
            VirtualScopeWording.DeepReplayLine(trace, DeepReplayFrames.StillFor(DeepReplayStill.OutsideRecording), 0.75));
        Assert.Equal(
            Capture + "the trigger level is not known, so it is not replayed",
            VirtualScopeWording.DeepReplayLine(trace, DeepReplayFrames.StillFor(DeepReplayStill.NoTriggerLevel), null));
    }

    // Said only once it is turned from how it was captured - where in time it is looked at is no setting.
    [Fact]
    public void A_replay_turned_says_what_it_is_replayed_at()
    {
        DeepTrace trace = DeepTraceTests.Trace(new byte[5000]);
        ReplayView captured = ReplayView.Of(trace);

        Assert.Null(VirtualScopeWording.ReplayedAt(captured, trace));
        Assert.Null(VirtualScopeWording.ReplayedAt(captured.PannedBy(3), trace));
        Assert.Equal(
            "Replayed at 1s/div, 500mV/div, trigger 2V",
            VirtualScopeWording.ReplayedAt(new ReplayView(1, 0.5, 2), trace));
    }

    [Fact]
    public void The_read_says_how_far_it_is_and_what_is_left()
    {
        Assert.Equal(
            "Memory full - you can lift the probe. Reading 488.3 KB of 1.3 MB - about 5 s left",
            VirtualScopeWording.DeepReading(500_000, 1_400_000, 200_000));
        Assert.EndsWith("under a second left", VirtualScopeWording.DeepReading(1_350_000, 1_400_000, 200_000), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(0.028, "28 ms")]
    [InlineData(0.0007, "700 us")]
    [InlineData(1.4, "1.4 s")]
    [InlineData(3.5e-4, "350 us")]
    [InlineData(5e-8, "50 ns")]
    public void A_duration_is_said_in_its_unit(double seconds, string text)
    {
        Assert.Equal(text, VirtualScopeWording.DurationText(seconds));
    }

    [Theory]
    [InlineData(0.5, "under a second")]
    [InlineData(7.1, "about 7 s")]
    [InlineData(280, "about 4.7 min")]
    public void A_read_time_is_said_as_people_say_it(double seconds, string text)
    {
        Assert.Equal(text, VirtualScopeWording.ReadTimeText(seconds));
    }

    // Three significant digits, as an oscilloscope's own readouts - a DS2202A's floating probe averaged "-16.729mV".
    [Theory]
    [InlineData(3.08, "3.08V")]
    [InlineData(1.4999, "1.5V")]
    [InlineData(-0.016729, "-16.7mV")]
    [InlineData(-0.245543, "-246mV")]
    [InlineData(-0.08, "-80mV")]
    [InlineData(12.345, "12.3V")]
    [InlineData(0.0000042, "4.2uV")]
    [InlineData(0, "0V")]
    public void A_measured_voltage_has_three_significant_digits(double volts, string text)
    {
        Assert.Equal(text, VirtualScopeWording.Volts(volts));
    }

    [Theory]
    [InlineData(2e9, "2 GSa/s")]
    [InlineData(5e8, "500 MSa/s")]
    [InlineData(1e5, "100 kSa/s")]
    [InlineData(500, "500 Sa/s")]
    public void A_sample_rate_is_said_in_its_unit(double samplesPerSecond, string text)
    {
        Assert.Equal(text, VirtualScopeWording.SampleRateText(samplesPerSecond));
    }
}
