using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// Whether the probe slipped off as it was captured (ProbeSlip; owner report, 2026-12-02) - told from the capture's part round its
// trigger, against the live screen the touch was felt on.
public sealed class ProbeSlipTests
{
    // 1,400 points of 10 ns round the trigger, 0.04 V a code, 0 V at code 100.
    private static VirtualScopeChannel Felt(Func<double, double> voltsAt)
    {
        var scale = new WaveformPreamble(1400, 1e-8, -7e-6, 0, 0.04, 100, 0);
        byte[] codes = Codes(1400, i => voltsAt(scale.SecondsAt(i)));
        return new VirtualScopeChannel(new VirtualScopeChannelSettings(1, 1, 0, "DC", scale), codes, scale.VoltsOf(codes));
    }

    // 50,000 points of 0.5 ns round the trigger: 12.5 us either way.
    private static DeepTrace Part(Func<double, double> voltsAt, int count = 50_000, double secondsPerPoint = 5e-10)
    {
        var preamble = new WaveformPreamble(count, secondsPerPoint, -count / 2 * secondsPerPoint, 0, 0.04, 100, 0);
        byte[] codes = Codes(count, i => voltsAt(preamble.SecondsAt(i)));
        var channel = new VirtualScopeChannelSettings(1, 1, 0, "DC", preamble);
        var settings = new VirtualScopeSettings(1e-6, 0, 2e9, "EDGE", "CHAN1", 1.5, "POS", "TD", [channel]);
        return new DeepTrace(codes, preamble, settings, channel, 1_400_000, 14);
    }

    private static byte[] Codes(int count, Func<int, double> volts) =>
        [.. Enumerable.Range(0, count).Select(i => (byte)Math.Round(100 + (volts(i) / 0.04)))];

    // A 1 MHz square wave of 0 V and 3 V.
    private static double Square(double seconds) => Math.Floor(seconds * 2e6) % 2 == 0 ? 3 : 0;

    private static double AirAt(double seconds) => 0.02;

    [Fact]
    public void The_same_signal_is_no_slip() => Assert.False(ProbeSlip.HasSlipped(Felt(Square), 0, Part(Square)));

    // Nothing but the air: the trigger was forced.
    [Fact]
    public void The_air_alone_is_a_slip() => Assert.True(ProbeSlip.HasSlipped(Felt(Square), 0, Part(AirAt)));

    // Put back on the pin, which is what it triggered on: the air before the trigger. Slipped right after it: the air behind.
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void The_air_before_the_trigger_or_after_it_is_a_slip(bool before)
    {
        Assert.True(ProbeSlip.HasSlipped(Felt(Square), 0, Part(seconds => seconds < 0 == before ? 0.02 : Square(seconds))));
    }

    // A pin low until its rare pulse reads as the air before its trigger - on the live screen too, so it is no slip.
    [Fact]
    public void A_pin_that_is_low_before_its_pulse_is_no_slip()
    {
        double Pulse(double seconds) => seconds is >= 0 and < 2e-6 ? 3 : 0.05;

        Assert.False(ProbeSlip.HasSlipped(Felt(Pulse), 0, Part(Pulse)));
    }

    // A pin at 5 V: slipped, it reads 0 V; held, it is no slip - a level is as good as a swing.
    [Fact]
    public void A_steady_level_lost_is_a_slip()
    {
        Assert.False(ProbeSlip.HasSlipped(Felt(_ => 5), 0, Part(_ => 5)));
        Assert.True(ProbeSlip.HasSlipped(Felt(_ => 5), 0, Part(AirAt)));
        Assert.True(ProbeSlip.HasSlipped(Felt(_ => 5), 0, Part(seconds => seconds > 0 ? 0.02 : 5)));
    }

    // The part as short as a few divisions of the live screen, and one as long as ten of it: the same stretch is compared, or the half
    // of the screen there is.
    [Theory]
    [InlineData(5e-11)]
    [InlineData(1e-11)]
    [InlineData(1e-8)]
    public void Whatever_stretch_is_read_the_live_screen_has_one_to_compare(double secondsPerPoint)
    {
        Assert.False(ProbeSlip.HasSlipped(Felt(_ => 5), 0, Part(_ => 5, secondsPerPoint: secondsPerPoint)));
        Assert.True(ProbeSlip.HasSlipped(Felt(_ => 5), 0, Part(AirAt, secondsPerPoint: secondsPerPoint)));
    }
}
