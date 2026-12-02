using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// What an automatic run's probe does, told from one live reading after the other (ProbeWatch; the deep capture plan, phase 4):
// in the air first, then held on a pin, then in the air again.
public sealed class ProbeWatchTests
{
    private static TraceMeasurements Level(double average) => new(average + 0.05, average - 0.05, average, average + 0.04, average - 0.04, null, null);

    private static readonly TraceMeasurements Pulsing = new(3.3, 0, 1.6, 3.2, 0.1, 1_000_000, 0.5);

    // Readings a tenth of a second apart, from `from`: what each told.
    private static List<ProbeSign> Observe(ProbeWatch watch, double from, int readings, string status, TraceMeasurements? level) =>
        [.. Enumerable.Range(0, readings).Select(i => watch.Observe(TimeSpan.FromSeconds(from + (i * 0.1)), status, level))];

    // In the air for three tenths of a second: told once. Then a pin at 5 V, held as long: told once - and not again while it is
    // held.
    [Fact]
    public void The_air_then_a_pin_held_are_told_once_each()
    {
        var watch = new ProbeWatch();

        Assert.Equal([ProbeSign.None, ProbeSign.None, ProbeSign.None, ProbeSign.InTheAir, ProbeSign.None], Observe(watch, 0, 5, "AUTO", Level(0.02)));

        Assert.Equal([ProbeSign.None, ProbeSign.None, ProbeSign.None, ProbeSign.Touched, ProbeSign.None], Observe(watch, 1, 5, "AUTO", Level(5)));
        Assert.DoesNotContain(ProbeSign.Touched, Observe(watch, 2, 20, "TD", Pulsing));

        // Lifted: the air again, and the next touch counts.
        Assert.Contains(ProbeSign.InTheAir, Observe(watch, 5, 6, "AUTO", Level(0)));
        Assert.Contains(ProbeSign.Touched, Observe(watch, 6, 6, "TD", Pulsing));
    }

    // On a pin from the start, or still on the pin captured last: no touch until it was in the air.
    [Fact]
    public void A_probe_on_a_pin_already_is_no_touch()
    {
        var watch = new ProbeWatch();

        Assert.All(Observe(watch, 0, 30, "TD", Pulsing), sign => Assert.Equal(ProbeSign.None, sign));
        Assert.All(Observe(watch, 3, 30, "AUTO", Level(5)), sign => Assert.Equal(ProbeSign.None, sign));
        Assert.Contains(ProbeSign.InTheAir, Observe(watch, 6, 6, "AUTO", Level(0)));
    }

    // Another pin shown while the probe is in the air: it has to be seen there again.
    [Fact]
    public void Another_pin_shown_wants_the_air_seen_again()
    {
        var watch = new ProbeWatch();
        Observe(watch, 0, 6, "AUTO", Level(0));

        watch.SeeAirFirst();

        Assert.DoesNotContain(ProbeSign.Touched, Observe(watch, 1, 6, "AUTO", Level(5)));
        Assert.Contains(ProbeSign.InTheAir, Observe(watch, 2, 6, "AUTO", Level(0)));
    }

    // Brushing past a pin is no touch; a signal that triggers only now and then is one, though some readings look like the air.
    [Fact]
    public void Brushed_past_is_no_touch_and_a_signal_seen_now_and_then_is()
    {
        var watch = new ProbeWatch();
        Observe(watch, 0, 6, "AUTO", Level(0));

        Observe(watch, 1, 2, "AUTO", Level(5));
        Assert.DoesNotContain(ProbeSign.Touched, Observe(watch, 1.2, 10, "AUTO", Level(0)));
        Assert.DoesNotContain(ProbeSign.Touched, Observe(watch, 2.2, 3, "TD", Pulsing));

        // Every other reading of it.
        var signs = new List<ProbeSign>();
        for (int i = 0; i < 4; i++)
        {
            signs.Add(watch.Observe(TimeSpan.FromSeconds(3 + (i * 0.2)), "TD", Pulsing));
            signs.Add(watch.Observe(TimeSpan.FromSeconds(3.1 + (i * 0.2)), "AUTO", Level(0)));
        }

        Assert.Contains(ProbeSign.Touched, signs);
    }

    // The air's own noise: drifting with the probe in the air, it is followed - and triggering on it is no touch.
    [Fact]
    public void The_airs_drift_and_noise_are_no_touch()
    {
        var watch = new ProbeWatch();
        var signs = new List<ProbeSign>();

        for (int i = 0; i < 100; i++)
        {
            signs.Add(watch.Observe(TimeSpan.FromSeconds(i * 0.1), i % 3 == 0 ? "TD" : "AUTO", Level(i * 0.01)));
        }

        Assert.DoesNotContain(ProbeSign.Touched, signs);
        Assert.Single(signs, ProbeSign.InTheAir);
        Assert.Contains(ProbeSign.Touched, Observe(watch, 10, 6, "AUTO", Level(2)));
    }

    // A stopped scope shows an old screen: said at every reading of it, whatever it shows. Channel 1 off tells nothing.
    [Fact]
    public void A_stopped_scope_and_one_with_no_reading_tell_nothing_of_the_probe()
    {
        var watch = new ProbeWatch();

        Assert.All(Observe(watch, 0, 5, "STOP", Level(0)), sign => Assert.Equal(ProbeSign.ScopeStopped, sign));
        Assert.All(Observe(watch, 1, 10, "AUTO", null), sign => Assert.Equal(ProbeSign.None, sign));
    }
}
