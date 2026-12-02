using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// Whether the probe has touched something (ProbeTouch) - what an automatic run waits for
// (owner request, 2026-11-30: "await capturing until I put my probe on something - maybe this can be detected with the
// trigger level?").
public sealed class ProbeTouchTests
{
    private static TraceMeasurements Level(double average) => new(average + 0.05, average - 0.05, average, average + 0.04, average - 0.04, null, null);

    // In the air the DS2202A runs on its own ("AUTO"); on a signal crossing the trigger level it is triggered ("TD").
    [Theory]
    [InlineData("TD", true)]
    [InlineData(" td ", true)]
    [InlineData("AUTO", false)]
    [InlineData("WAIT", false)]
    [InlineData("STOP", false)]
    public void The_oscilloscope_triggering_is_a_touch(string status, bool touched)
    {
        var swinging = new TraceMeasurements(0.4, -0.4, 0, 0.35, -0.35, 1000, 0.5);

        Assert.Equal(touched, ProbeTouch.HasTouched(status, ProbeTouchTests.Level(0), swinging));
    }

    // A trigger level near 0 V triggers on the noise in the air: nothing that swings no more than that is a touch.
    [Fact]
    public void Triggering_on_the_airs_own_noise_is_no_touch()
    {
        Assert.False(ProbeTouch.HasTouched("TD", ProbeTouchTests.Level(0), ProbeTouchTests.Level(0.1)));
    }

    // A pin at a steady level never triggers: its level moving away from the air reading is the touch.
    [Theory]
    [InlineData(0.0, 5.0, true)]
    [InlineData(0.0, -0.5, true)]
    [InlineData(0.1, 0.55, false)]
    [InlineData(0.0, 0.2, false)]
    public void A_level_moved_from_the_air_reading_is_a_touch(double inTheAir, double now, bool touched)
    {
        Assert.Equal(touched, ProbeTouch.HasTouched("AUTO", ProbeTouchTests.Level(inTheAir), ProbeTouchTests.Level(now)));
    }

    // No reading to compare - channel 1 off, or before the air was read: only the trigger tells.
    [Fact]
    public void Without_a_reading_only_the_trigger_tells()
    {
        Assert.False(ProbeTouch.HasTouched("AUTO", null, ProbeTouchTests.Level(5)));
        Assert.False(ProbeTouch.HasTouched("AUTO", ProbeTouchTests.Level(0), null));
        Assert.True(ProbeTouch.HasTouched("TD", null, null));
    }
}
