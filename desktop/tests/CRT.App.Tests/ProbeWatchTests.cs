using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// What an automatic run's probe does, told from one live reading after the other (ProbeWatch; the deep capture plan, phase 4):
// in the air first, then held on a pin - felt, or slipped off - then in the air again.
public sealed class ProbeWatchTests
{
    private static TraceMeasurements Reading(double average, double peakToPeak = 0.12) =>
        new(average + (peakToPeak / 2), average - (peakToPeak / 2), average, average + 0.04, average - 0.04, null, null);

    private static readonly TraceMeasurements Pulsing = new(3.3, 0, 1.6, 3.2, 0.1, 1_000_000, 0.5);

    // A chip's ground pin and the air, as a DS2202A read them at 1 V/div on 2026-12-02.
    private static readonly double[] GroundNoise = [0.32, 0.32, 0.28, 0.32, 0.28, 0.32, 0.32, 0.36, 0.32, 0.28];
    private static readonly double[] AirNoise = [0.12, 0.12, 0.16, 0.12, 0.16, 0.12, 0.12, 0.16, 0.12, 0.12];

    // Readings a tenth of a second apart, from `from`: what each told.
    private static List<ProbeSign> Observe(ProbeWatch watch, double from, int readings, string status, TraceMeasurements? level) =>
        [.. Enumerable.Range(0, readings).Select(i => watch.Observe(TimeSpan.FromSeconds(from + (i * 0.1)), status, level))];

    private static List<ProbeSign> Noise(ProbeWatch watch, double from, double[] noise, int readings) =>
        [.. Enumerable.Range(0, readings).Select(i => watch.Observe(TimeSpan.FromSeconds(from + (i * 0.1)), "AUTO", Reading(0.005, noise[i % noise.Length])))];

    private static ProbeWatch InTheAir(double from = 0)
    {
        var watch = new ProbeWatch();
        Assert.Contains(ProbeSign.InTheAir, Noise(watch, from, AirNoise, 8));
        return watch;
    }

    // In the air for two tenths of a second: told once. Then a pin at 5 V: felt at once, touched a quarter of a second later - and
    // not again while it is held.
    [Fact]
    public void The_air_then_a_pin_held_are_told_once_each()
    {
        var watch = new ProbeWatch();

        Assert.Equal([ProbeSign.None, ProbeSign.None, ProbeSign.InTheAir, ProbeSign.None], Observe(watch, 0, 4, "AUTO", Reading(0.02)));
        Assert.True(watch.IsReady);

        Assert.Equal([ProbeSign.Held, ProbeSign.None, ProbeSign.None, ProbeSign.Touched, ProbeSign.None], Observe(watch, 1, 5, "AUTO", Reading(5)));
        Assert.False(watch.TouchedFaintly);
        Assert.False(watch.IsReady);
        Assert.DoesNotContain(ProbeSign.Touched, Observe(watch, 2, 20, "TD", Pulsing));

        // Lifted: the air again, and the next touch counts.
        Assert.Contains(ProbeSign.InTheAir, Observe(watch, 5, 6, "AUTO", Reading(0)));
        Assert.Contains(ProbeSign.Touched, Observe(watch, 6, 6, "TD", Pulsing));
    }

    // On a pin from the start, or still on the pin captured last: no touch until it was in the air.
    [Fact]
    public void A_probe_on_a_pin_already_is_no_touch()
    {
        var watch = new ProbeWatch();

        Assert.All(Observe(watch, 0, 30, "TD", Pulsing), sign => Assert.Equal(ProbeSign.None, sign));
        Assert.All(Observe(watch, 3, 30, "AUTO", Reading(5)), sign => Assert.Equal(ProbeSign.None, sign));
        Assert.Contains(ProbeSign.InTheAir, Observe(watch, 6, 6, "AUTO", Reading(0)));
    }

    // Another pin shown while the probe is in the air: it has to be seen there again.
    [Fact]
    public void Another_pin_shown_wants_the_air_seen_again()
    {
        ProbeWatch watch = InTheAir();

        watch.SeeAirFirst();

        Assert.DoesNotContain(ProbeSign.Touched, Observe(watch, 1, 6, "AUTO", Reading(5)));
        Assert.Contains(ProbeSign.InTheAir, Observe(watch, 2, 6, "AUTO", Reading(0)));
    }

    // ###########################################################################################
    // Owner report, 2026-12-02: the probe slipped as it was put on, and the pin was not measured when it was put back. Felt and let
    // go of before it was held long enough, it has SLIPPED - told once - and the same pin is felt again, no air asked for.
    // ###########################################################################################
    [Fact]
    public void Slipped_off_before_it_was_held_is_told_and_the_pin_is_felt_again()
    {
        ProbeWatch watch = InTheAir();

        Assert.Equal([ProbeSign.Held, ProbeSign.None], Observe(watch, 1, 2, "AUTO", Reading(5)));
        Assert.Equal([ProbeSign.None, ProbeSign.None, ProbeSign.None, ProbeSign.Slipped, ProbeSign.None], Observe(watch, 1.2, 5, "AUTO", Reading(0)));
        Assert.True(watch.IsReady);
        Assert.Equal([ProbeSign.Held, ProbeSign.None, ProbeSign.None, ProbeSign.Touched], Observe(watch, 2, 4, "AUTO", Reading(5)));
    }

    // Slipped as it was captured: back on the pin already or not, it is felt again at once.
    [Fact]
    public void Touched_again_after_a_slip_the_probe_need_not_be_seen_in_the_air()
    {
        ProbeWatch watch = InTheAir();
        Assert.Contains(ProbeSign.Touched, Observe(watch, 1, 6, "TD", Pulsing));

        watch.TouchAgain();

        Assert.Equal([ProbeSign.Held, ProbeSign.None, ProbeSign.None, ProbeSign.Touched], Observe(watch, 2, 4, "TD", Pulsing));
    }

    // A signal that triggers only now and then is a touch, though some readings look like the air.
    [Fact]
    public void A_signal_seen_now_and_then_is_a_touch()
    {
        ProbeWatch watch = InTheAir();
        var signs = new List<ProbeSign>();

        for (int i = 0; i < 4; i++)
        {
            signs.Add(watch.Observe(TimeSpan.FromSeconds(3 + (i * 0.2)), "TD", Pulsing));
            signs.Add(watch.Observe(TimeSpan.FromSeconds(3.1 + (i * 0.2)), "AUTO", Reading(0)));
        }

        Assert.Contains(ProbeSign.Touched, signs);
        Assert.DoesNotContain(ProbeSign.Slipped, signs);
    }

    // ###########################################################################################
    // Owner report, 2026-12-02: "how to deal with measuring a GND pin, as it will never trigger". By the noise a probe on the board's
    // ground picks up - the very readings of that day - felt and, held longer, touched; lifted, the air again.
    // ###########################################################################################
    [Fact]
    public void A_ground_pin_is_felt_by_its_noise()
    {
        ProbeWatch watch = InTheAir();

        List<ProbeSign> onGround = Noise(watch, 1, GroundNoise, 10);

        Assert.Equal(ProbeSign.Held, onGround.First(sign => sign != ProbeSign.None));
        Assert.Equal(1, onGround.Count(sign => sign == ProbeSign.Touched));
        Assert.InRange(onGround.IndexOf(ProbeSign.Touched), 6, 8);
        Assert.True(watch.TouchedFaintly);

        // Still on it, it is not the air - the next pin is not felt on this one.
        Assert.DoesNotContain(ProbeSign.InTheAir, Noise(watch, 2, GroundNoise, 20));
        Assert.Contains(ProbeSign.InTheAir, Noise(watch, 4, AirNoise, 8));
    }

    // Brushed, a ground pin is not felt - and the air's own noise never is, however long.
    [Fact]
    public void The_airs_noise_is_no_touch_and_neither_is_a_ground_pin_brushed()
    {
        ProbeWatch watch = InTheAir();

        Assert.All(Noise(watch, 1, AirNoise, 200), sign => Assert.Equal(ProbeSign.None, sign));
        Assert.All(Noise(watch, 21, GroundNoise, 3), sign => Assert.Equal(ProbeSign.None, sign));
        Assert.All(Noise(watch, 21.3, AirNoise, 20), sign => Assert.Equal(ProbeSign.None, sign));
    }

    // A logic low a little above 0 V, with no more noise than the air: felt by its level.
    [Fact]
    public void A_low_level_is_felt_by_a_tenth_of_a_volt()
    {
        ProbeWatch watch = InTheAir();

        Assert.DoesNotContain(ProbeSign.Held, Observe(watch, 1, 20, "AUTO", Reading(0.06)));
        Assert.Contains(ProbeSign.Touched, Observe(watch, 3, 10, "AUTO", Reading(0.18)));
        Assert.True(watch.TouchedFaintly);
    }

    // At another scale the air is learned anew: at 2 V/div its noise is twice as many volts, and no touch.
    [Fact]
    public void At_another_scale_the_air_is_learned_anew()
    {
        ProbeWatch watch = InTheAir();
        watch.SeeAirFirst();

        var signs = new List<ProbeSign>();
        for (int i = 0; i < 10; i++)
        {
            signs.Add(watch.Observe(TimeSpan.FromSeconds(1 + (i * 0.1)), "AUTO", Reading(0, 2 * AirNoise[i]), 0.08, "2 V/div"));
        }

        Assert.Equal([ProbeSign.InTheAir], signs.Where(sign => sign != ProbeSign.None));
    }

    // The room gone noisier for good, the air is learned anew - or the run would wait for an air that is no more.
    [Fact]
    public void An_air_that_stays_noisier_is_learned_anew()
    {
        ProbeWatch watch = InTheAir();
        watch.SeeAirFirst();

        Assert.Contains(ProbeSign.InTheAir, Noise(watch, 1, GroundNoise, 50));
    }

    // The air's own drift with the probe in it is followed - and triggering on its noise is no touch.
    [Fact]
    public void The_airs_drift_is_no_touch()
    {
        var watch = new ProbeWatch();
        var signs = new List<ProbeSign>();

        for (int i = 0; i < 100; i++)
        {
            signs.Add(watch.Observe(TimeSpan.FromSeconds(i * 0.1), i % 3 == 0 ? "TD" : "AUTO", Reading(i * 0.005)));
        }

        Assert.Equal([ProbeSign.InTheAir], signs.Where(sign => sign != ProbeSign.None));
        Assert.Contains(ProbeSign.Touched, Observe(watch, 10, 6, "AUTO", Reading(2)));
    }

    // A level at first is told from the air by being far off 0 V - nothing is known of the air yet.
    [Fact]
    public void With_nothing_known_of_the_air_it_is_near_0_V()
    {
        Assert.DoesNotContain(ProbeSign.InTheAir, Observe(new ProbeWatch(), 0, 20, "AUTO", Reading(0.6)));
        Assert.Null(new ProbeWatch().AirLevel);
        Assert.Equal(0.005, InTheAir().AirLevel!.Value, 6);
    }

    // A stopped scope shows an old screen: said at every reading of it, whatever it shows. Channel 1 off tells nothing.
    [Fact]
    public void A_stopped_scope_and_one_with_no_reading_tell_nothing_of_the_probe()
    {
        var watch = new ProbeWatch();

        Assert.All(Observe(watch, 0, 5, "STOP", Reading(0)), sign => Assert.Equal(ProbeSign.ScopeStopped, sign));
        Assert.All(Observe(watch, 1, 10, "AUTO", null), sign => Assert.Equal(ProbeSign.None, sign));
        Assert.False(watch.IsReady);
    }
}
