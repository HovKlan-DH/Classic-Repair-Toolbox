using Handlers.DataHandling;
using Handlers.Oscilloscope;
using System.IO.Compression;

namespace ClassicRepairToolbox.Tests;

// The time per division a pin's deep capture is taken at, told from its live screens while the probe is held on it (LiveScout; owner
// request, 2026-12-11: "re-investigate if you can come with a solid method for me holding down the probe on a pin, and then you
// evaluate via the incoming live-data what is the best T/DIV to capture this deep capture in. The idea is to get the most details in
// the lowest possible T/DIV (50 us) - but if there are sporadic dips/spikes then a higher T/DIV is needed"). The pins are the owner's
// C64 250425's, their screens as the DS2202A sent them (LiveScoutScreens), held against the T/DIVs the owner set by hand in the
// published baselines; what nobody had screens of is made up, a column at a time.
public sealed class LiveScoutTests
{
    // The round's two scales on the DS2202A: the detail, and the look at the longest.
    private const double Detail = 5e-5;
    private const double Look = 2e-2;
    private const int Columns = 700;

    private static readonly OscilloscopeEntry Model = new()
    {
        TimeDivList = "1uS,2uS,5uS,10uS,20uS,50uS,100uS,200uS,500uS,1mS,2mS,5mS,10mS,20mS,50mS",
        VoltsDivList = "500mV,1V,2V",
    };

    // A screen as the oscilloscope sent it: 0.04 V a code, 0 V at code 52, 1 V a division, 14 divisions across.
    private static ScoutScreen Real(string packed, double secondsPerDivision)
    {
        using var deflated = new DeflateStream(new MemoryStream(Convert.FromBase64String(packed)), CompressionMode.Decompress);
        using var codes = new MemoryStream();
        deflated.CopyTo(codes);
        double[] volts = [.. codes.ToArray().Select(code => (code - 52) * 0.04)];
        Assert.Equal(Columns * 2, volts.Length);
        return new ScoutScreen(volts, secondsPerDivision * 14 / volts.Length, 1);
    }

    // A made-up screen: each column's least and most.
    private static ScoutScreen Made(Func<int, (double Least, double Most)> columnAt, double secondsPerDivision)
    {
        double[] volts = new double[Columns * 2];

        for (int i = 0; i < Columns; i++)
        {
            (volts[2 * i], volts[(2 * i) + 1]) = columnAt(i);
        }

        return new ScoutScreen(volts, secondsPerDivision * 14 / volts.Length, 1);
    }

    private static readonly (double, double) High = (4.8, 4.9);
    private static readonly (double, double) Low = (0.1, 0.2);
    private static readonly (double, double) Dipped = (0.2, 4.9);

    private static ScoutScreen Steady(double secondsPerDivision) => Made(_ => High, secondsPerDivision);

    private static ScoutChoice Of(ScoutScreen[] detail, ScoutScreen[] look) => LiveScout.Of(detail, look, Model, Detail, Look);

    // ---- the owner's pins ------------------------------------------------------------------------

    // By hand at 1 us: the most detail there is.
    [Fact]
    public void A_steady_pin_is_captured_at_the_detail()
    {
        ScoutChoice choice = Of([Real(LiveScoutScreens.U18Pin1Detail, Detail)], [Real(LiveScoutScreens.U18Pin1Look, Look)]);

        Assert.Equal(ScoutKind.Steady, choice.Kind);
        Assert.Equal(Detail, choice.TimeDiv);
        Assert.Null(choice.Trigger);
        Assert.True(choice.IsSure);
    }

    // PHI2, R/W, an address and a data line - by hand at 1 to 50 us. A detail capture shows what they do: no look is made.
    [Theory]
    [InlineData(LiveScoutScreens.U18Pin6Detail)]
    [InlineData(LiveScoutScreens.U18Pin7Detail)]
    [InlineData(LiveScoutScreens.U18Pin9Detail1)]
    [InlineData(LiveScoutScreens.U18Pin9Detail2)]
    [InlineData(LiveScoutScreens.U18Pin15Detail)]
    public void A_clock_and_the_bus_lines_are_busy_at_the_touch(string screen)
    {
        Assert.True(LiveScout.IsBusy([Real(screen, Detail)]));
    }

    // An address line's ringing wanders by half a volt and more from one stretch of the look to the next - which read as "something every
    // few milliseconds" while the look was asked first, and captured it at 1 to 10 ms where the owner set 20 us.
    [Fact]
    public void A_busy_pin_is_captured_at_the_detail_whatever_a_look_would_show()
    {
        ScoutChoice choice = Of(
            [Real(LiveScoutScreens.U18Pin9Detail1, Detail), Real(LiveScoutScreens.U18Pin9Detail2, Detail)],
            [Real(LiveScoutScreens.U18Pin9Look, Look)]);

        Assert.Equal(ScoutKind.Busy, choice.Kind);
        Assert.Equal(Detail, choice.TimeDiv);
    }

    // /RES, /CS and a control line of the 4066: steady under half a volt to a volt of noise, which crosses its own middle hundreds of
    // times a screen - told from a busy line by how little it swings.
    [Theory]
    [InlineData(LiveScoutScreens.U18Pin5Detail1)]
    [InlineData(LiveScoutScreens.U18Pin5Detail2)]
    [InlineData(LiveScoutScreens.U18Pin8Detail1)]
    [InlineData(LiveScoutScreens.U18Pin8Detail2)]
    [InlineData(LiveScoutScreens.U28Pin5Detail)]
    [InlineData(LiveScoutScreens.U18Pin1Detail)]
    public void Noise_is_not_busy_however_often_it_crosses_its_middle(string screen)
    {
        Assert.False(LiveScout.IsBusy([Real(screen, Detail)]));
    }

    // Busy only while every screen of the touch is: a line busy in bursts is looked at.
    [Fact]
    public void A_pin_busy_on_some_screens_of_the_touch_only_is_not_busy()
    {
        Assert.False(LiveScout.IsBusy([Real(LiveScoutScreens.U18Pin9Detail1, Detail), Real(LiveScoutScreens.U18Pin1Detail, Detail)]));
        Assert.False(LiveScout.IsBusy([]));
    }

    // /CS: by hand at 5 ms. Its spikes are narrower than 200 ns - no detail screen of the touch holds one - and come with the keyboard
    // scan, every 16.8 ms: four of them across the screen at 5 ms a division.
    [Fact]
    public void A_chip_selects_spikes_every_scan_are_captured_at_5_ms()
    {
        ScoutChoice choice = Of(
            [Real(LiveScoutScreens.U18Pin8Detail1, Detail), Real(LiveScoutScreens.U18Pin8Detail2, Detail)],
            [Real(LiveScoutScreens.U18Pin8Look1, Look), Real(LiveScoutScreens.U18Pin8Look2, Look), Real(LiveScoutScreens.U18Pin8Look3, Look)]);

        Assert.Equal(ScoutKind.Pattern, choice.Kind);
        Assert.Equal(5e-3, choice.TimeDiv);
        Assert.InRange(choice.Every!.Value, 16e-3, 17.5e-3);
        Assert.True(choice.IsSure);

        // Halfway down its spikes, clear of its noise.
        Assert.InRange(choice.Trigger!.Value, 2.0, 4.0);
    }

    // U28's pin 1: by hand at 5 ms (NTSC). Dips of half a volt - right at what a capture's own judgement counts as going away, so one
    // long capture in three read steady and was taken again at the detail, losing them.
    [Fact]
    public void A_switch_lines_half_volt_dips_every_scan_are_captured_at_5_ms()
    {
        ScoutChoice choice = Of(
            [Real(LiveScoutScreens.U28Pin1Detail, Detail)],
            [Real(LiveScoutScreens.U28Pin1Look1, Look), Real(LiveScoutScreens.U28Pin1Look2, Look)]);

        Assert.Equal(ScoutKind.Pattern, choice.Kind);
        Assert.Equal(5e-3, choice.TimeDiv);
        Assert.InRange(choice.Every!.Value, 16e-3, 17.5e-3);
        Assert.True(choice.IsSure);
        Assert.InRange(choice.Trigger!.Value, -0.5, -0.1);
    }

    // A paddle line: by hand at 200 and 500 us. A ramp every 0.52 ms - at the look every column holds one, so the look is flat, and the
    // detail screens, each a ramp and a third, tell. (Judged as a capture it has too few edges to tell, and went to 20 ms.)
    [Fact]
    public void A_paddle_lines_ramp_is_captured_at_200_us()
    {
        ScoutChoice choice = Of(
            [Real(LiveScoutScreens.U18Pin23Detail1, Detail), Real(LiveScoutScreens.U18Pin23Detail2, Detail)],
            [Real(LiveScoutScreens.U18Pin23Look, Look)]);

        Assert.Equal(ScoutKind.Pattern, choice.Kind);
        Assert.Equal(2e-4, choice.TimeDiv);
        Assert.InRange(choice.Every!.Value, 0.5e-3, 0.71e-3);
        Assert.True(choice.IsSure);

        // Within the ramp's 0 to 1.4 V.
        Assert.InRange(choice.Trigger!.Value, 0.2, 1.2);
    }

    // /RES and the 4066's control line: noise only, by hand at 1 us. The noise of /RES comes and goes with the raster lines - a pattern
    // far shorter than the detail shows a few of - and neither is a reason for a longer capture.
    [Fact]
    public void A_noisy_steady_pin_is_captured_at_the_detail()
    {
        ScoutChoice reset = Of(
            [Real(LiveScoutScreens.U18Pin5Detail1, Detail), Real(LiveScoutScreens.U18Pin5Detail2, Detail)],
            [Real(LiveScoutScreens.U18Pin5Look, Look)]);
        ScoutChoice control = Of([Real(LiveScoutScreens.U28Pin5Detail, Detail)], [Real(LiveScoutScreens.U28Pin5Look, Look)]);

        Assert.Equal(Detail, reset.TimeDiv);
        Assert.Equal(Detail, control.TimeDiv);
        Assert.Equal(ScoutKind.Steady, control.Kind);
    }

    // ---- what nobody had screens of --------------------------------------------------------------

    // BA: by hand at 5 ms. Low for a bad line every 0.51 ms through the 12.8 ms of the picture, high through the 7.2 ms of the vertical
    // blank - at the look four columns of five in the picture hold a bad line. Read by the long runs alone, the blank's: every frame.
    // (Read by every run, it would be the 2 ms the bad lines happen to fall on the columns at.)
    [Fact]
    public void A_picture_of_bad_lines_is_read_by_its_frames()
    {
        ScoutScreen look = Made(at => at % 50 < 32 && at % 5 != 4 ? Dipped : High, Look);
        ScoutChoice choice = Of([Steady(Detail)], [look, look]);

        Assert.Equal(20e-3, choice.Every!.Value, 6);
        Assert.Equal(5e-3, choice.TimeDiv);
        Assert.InRange(choice.Trigger!.Value, 2.0, 3.0);
    }

    // The same whichever of the two - a bad line or none - most columns hold.
    [Fact]
    public void A_picture_of_bad_lines_reads_the_same_with_fewer_of_them()
    {
        ScoutScreen look = Made(at => at % 50 < 20 && at % 5 != 4 ? Dipped : High, Look);

        Assert.Equal(20e-3, Of([Steady(Detail)], [look, look]).Every!.Value, 6);
    }

    // A spike every 42 columns, one in four not there: still every 16.8 ms.
    [Fact]
    public void A_spike_missed_now_and_then_does_not_double_the_pattern()
    {
        ScoutScreen look = Made(at => at % 42 == 7 && at / 42 % 4 != 2 ? Dipped : High, Look);
        ScoutChoice choice = Of([Steady(Detail)], [look, look]);

        Assert.Equal(16.8e-3, choice.Every!.Value, 6);
        Assert.Equal(5e-3, choice.TimeDiv);
    }

    // A burst of chip selects with every scan - three columns of the look wide - is one going each.
    [Fact]
    public void A_burst_every_scan_is_read_by_its_bursts()
    {
        ScoutScreen look = Made(at => at % 42 is 7 or 8 or 9 ? Dipped : High, Look);

        Assert.Equal(5e-3, Of([Steady(Detail)], [look, look]).TimeDiv);
    }

    // A 50 Hz line - 25 columns low, 25 high: every 20 ms, by its low stretches or its high ones, never by both.
    [Fact]
    public void A_slow_square_wave_is_read_by_its_period()
    {
        ScoutScreen look = Made(at => at % 50 < 25 ? Low : High, Look);
        ScoutChoice choice = Of([Steady(Detail)], [look, look]);

        Assert.Equal(20e-3, choice.Every!.Value, 6);
        Assert.Equal(5e-3, choice.TimeDiv);
        Assert.InRange(choice.Trigger!.Value, 2.0, 3.0);
    }

    // Slower than the look holds two of: the look's own time per division, the longest a capture is taken at.
    [Fact]
    public void A_pin_changing_once_in_the_look_is_captured_at_the_longest()
    {
        ScoutScreen look = Made(at => at < 300 ? Low : High, Look);
        ScoutChoice choice = Of([Steady(Detail)], [look, look]);

        Assert.Equal(ScoutKind.Pattern, choice.Kind);
        Assert.Equal(Look, choice.TimeDiv);
    }

    // A single dip on one screen of the look and none on the next - once in half a second, or the probe moving: captured at the longest
    // all the same, and not sure, so a capture that reads steady after all is taken again at the detail. On both screens it is sure.
    [Fact]
    public void What_one_screen_of_the_look_alone_shows_is_not_sure()
    {
        ScoutScreen dipped = Made(at => at == 300 ? Dipped : High, Look);

        ScoutChoice once = Of([Steady(Detail)], [Steady(Look), dipped]);
        ScoutChoice twice = Of([Steady(Detail)], [dipped, dipped]);
        ScoutChoice alone = Of([Steady(Detail)], [dipped]);

        Assert.Equal(Look, once.TimeDiv);
        Assert.False(once.IsSure);
        Assert.True(twice.IsSure);
        Assert.True(alone.IsSure);
    }

    // What one screen of the touch alone shows may be the probe settling on the pin: it tells nothing.
    [Fact]
    public void What_one_screen_of_the_touch_alone_shows_tells_nothing()
    {
        ScoutScreen settling = Made(at => at < 40 ? Low : High, Detail);

        Assert.Equal(ScoutKind.Steady, Of([settling, Steady(Detail), Steady(Detail)], [Steady(Look), Steady(Look)]).Kind);
        Assert.Equal(ScoutKind.Pattern, Of([settling, settling, Steady(Detail)], [Steady(Look), Steady(Look)]).Kind);
    }

    // One or two columns a little off are the noise's own extremes; three are not, nor is one far off.
    [Fact]
    public void A_screen_is_flat_with_fewer_than_three_columns_away_and_none_far_away()
    {
        (double, double) weak = (4.4, 4.9);
        (double, double) strong = (3.8, 4.9);

        ScoutChoice OfLook(Func<int, (double, double)> columnAt) => Of([Steady(Detail)], [Made(columnAt, Look), Made(columnAt, Look)]);

        Assert.Equal(ScoutKind.Steady, OfLook(at => at == 100 ? weak : High).Kind);
        Assert.Equal(ScoutKind.Steady, OfLook(at => at is 100 or 300 ? weak : High).Kind);
        Assert.Equal(ScoutKind.Pattern, OfLook(at => at is 100 or 300 or 500 ? weak : High).Kind);
        Assert.Equal(ScoutKind.Pattern, OfLook(at => at == 100 ? strong : High).Kind);
    }

    // A wide band's edges wander by a share of its height - a bus line's ringing, a noisy pin's noise: half the band's own height is
    // what counts as away on it, where 0.3 V does on a quiet line.
    [Fact]
    public void How_far_is_away_grows_with_the_bands_own_height()
    {
        (double, double) band = (4.0, 5.0);
        (double, double) wider = (3.6, 5.0);

        ScoutChoice OfLook(Func<int, (double, double)> columnAt) => Of([Steady(Detail)], [Made(columnAt, Look), Made(columnAt, Look)]);

        Assert.Equal(ScoutKind.Steady, OfLook(at => at % 42 == 7 ? wider : band).Kind);
        Assert.Equal(ScoutKind.Pattern, OfLook(at => at % 42 == 7 ? (3.4, 5.0) : band).Kind);
    }

    // A slow ramp's noise does not flicker at the band's edge: away until it is back within half of the threshold.
    [Fact]
    public void A_ramp_with_noise_is_one_going_a_ramp()
    {
        // 0 to 1.4 V every 520 columns, a noise of 0.1 V alternating from column to column.
        ScoutScreen First(int from) => Made(
            at =>
            {
                double volts = 1.4 * ((at + from) % 520) / 520 + (at % 2 == 0 ? 0.05 : -0.05);
                return (volts - 0.05, volts + 0.05);
            },
            Detail);

        ScoutChoice choice = Of([First(0), First(200)], [Made(_ => (0.0, 1.45), Look)]);

        Assert.Equal(2e-4, choice.TimeDiv);
        Assert.InRange(choice.Every!.Value, 0.5e-3, 0.71e-3);
    }

    // Runs starting two columns apart are more than the look can tell apart - denser than it tells, and slower than a detail screen
    // holds, as the touch's screens are flat: a detail screen's length, 0.7 ms.
    [Fact]
    public void Denser_than_the_look_tells_is_a_detail_screens_length()
    {
        ScoutScreen look = Made(at => at % 2 == 0 ? Dipped : High, Look);
        ScoutChoice choice = Of([Steady(Detail)], [look, look]);

        Assert.Equal(ScoutKind.Pattern, choice.Kind);
        Assert.Equal(0.7e-3, choice.Every!.Value, 9);
        Assert.Equal(2e-4, choice.TimeDiv);
    }

    // The level a capture is triggered at: halfway between where the pin sits and where it goes.
    [Fact]
    public void The_trigger_level_is_halfway_to_where_the_pin_goes()
    {
        double? Trigger(Func<int, (double, double)> columnAt) => Of([Steady(Detail)], [Made(columnAt, Look), Made(columnAt, Look)]).Trigger;

        // Dips from 4.8 V to 0.2 V; spikes from 0.2 V up to 4.9 V.
        Assert.Equal(2.5, Trigger(at => at % 42 == 7 ? Dipped : High)!.Value, 6);
        Assert.Equal(2.6, Trigger(at => at % 42 == 7 ? (0.1, 5.0) : Low)!.Value, 6);

        // 0.6 V down from 4.8 V.
        Assert.Equal(4.5, Trigger(at => at % 42 == 7 ? (4.2, 4.9) : High)!.Value, 6);

        // A line full of pulses that stays low now and then: its top gone, nothing lower.
        Assert.Equal(2.6, Trigger(at => at % 50 < 5 ? (0.2, 0.2) : (0.2, 5.0))!.Value, 6);
    }

    // Never under the detail - a pattern a detail capture holds hundreds of - nor over the look's.
    [Fact]
    public void The_capture_is_never_taken_under_the_detail_nor_over_the_look()
    {
        // A volt of swing every 10 columns of the touch: 10 us.
        ScoutScreen fast = Made(at => at % 10 < 5 ? (3.9, 4.0) : High, Detail);
        ScoutChoice quick = Of([fast, fast], [Steady(Look)]);

        Assert.Equal(ScoutKind.Pattern, quick.Kind);
        Assert.Equal(Detail, quick.TimeDiv);

        // One change in the look: 280 ms, a third of it 93 ms - and the model has 50 ms.
        ScoutScreen slow = Made(at => at < 300 ? Low : High, Look);
        Assert.Equal(Look, Of([Steady(Detail)], [slow, slow]).TimeDiv);
    }

    // The step nearest a third of the pattern's time, of the model's own.
    [Fact]
    public void The_capture_is_taken_at_the_models_step_nearest_a_third_of_the_pattern()
    {
        ScoutScreen look = Made(at => at % 42 == 7 ? Dipped : High, Look);
        var coarse = new OscilloscopeEntry { TimeDivList = "50uS,1mS,10mS,20mS", VoltsDivList = "1V" };

        Assert.Equal(1e-2, LiveScout.Of([Steady(Detail)], [look, look], coarse, Detail, Look).TimeDiv);
    }

    // Too few points say nothing of a pin: neither busy nor anything else.
    [Fact]
    public void A_screen_of_too_few_points_says_nothing()
    {
        var few = new ScoutScreen([.. Enumerable.Range(0, LiveScout.LeastPoints - 1).Select(at => at % 2 == 0 ? 0.2 : 4.8)], 1e-6, 1);

        Assert.False(LiveScout.IsBusy([few]));
        Assert.Equal(ScoutKind.Steady, Of([few], [few]).Kind);
        Assert.Equal(ScoutKind.Steady, Of([], []).Kind);
    }

    // ---- the look itself, and a screen's time ------------------------------------------------------

    // The look is made at the longest of the model's steps, 20 ms at most - and takes a screen's time, 14 divisions of it.
    [Fact]
    public void The_look_is_at_the_models_longest_step_up_to_20_ms()
    {
        var shortModel = new OscilloscopeEntry { TimeDivList = "500nS,1uS,2uS,5uS,10uS", VoltsDivList = "1V" };

        Assert.Equal(0.02, LiveScout.LookTimeDivOf(Model)!.Value, 12);
        Assert.Equal(1e-5, LiveScout.LookTimeDivOf(shortModel)!.Value, 12);
        Assert.Equal(TimeSpan.FromMilliseconds(280), LiveScout.ScreenTime(0.02, 14));
    }

    // A screen is read at the time per division the oscilloscope SAID - the scale that comes with its points follows a new time per
    // division a moment later (measured: the 20 ms screen's time step for 0.1 s after 50 us was set).
    [Fact]
    public void A_screen_is_read_at_the_time_per_division_the_oscilloscope_said()
    {
        WaveformPreamble stale = WaveformPreamble.TryParse("0,0,1400,1,2e-04,-0.14,0,4e-02,-75,127")!;
        var settings = new VirtualScopeChannelSettings(1, 2, 0, "DC", stale);
        var channel = new VirtualScopeChannel(settings, new byte[1400], new double[1400]);

        ScoutScreen screen = ScoutScreen.Of(channel, 5e-5, 14);

        Assert.Equal(5e-7, screen.SecondsPerPoint, 12);
        Assert.Equal(2, screen.VoltsPerDivision);
    }
}
