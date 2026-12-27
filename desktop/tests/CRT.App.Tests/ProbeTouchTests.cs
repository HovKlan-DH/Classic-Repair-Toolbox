using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// Whether the oscilloscope's trigger says the probe touches something (ProbeTouch) - what an automatic run waits for
// (owner request, 2026-11-30: "await capturing until I put my probe on something - maybe this can be detected with the
// trigger level?"). A moved level is ProbeWatch's.
public sealed class ProbeTouchTests
{
    private static readonly TraceMeasurements Swinging = new(0.4, -0.4, 0, 0.35, -0.35, 1000, 0.5);

    // In the air the DS2202A runs on its own ("AUTO"); on a signal crossing the trigger level it is triggered ("TD").
    [Theory]
    [InlineData("TD", true)]
    [InlineData(" td ", true)]
    [InlineData("AUTO", false)]
    [InlineData("WAIT", false)]
    [InlineData("STOP", false)]
    public void The_oscilloscope_triggering_is_a_touch(string status, bool touched) =>
        Assert.Equal(touched, ProbeTouch.HasTriggered(status, Swinging));

    // A trigger level near 0 V triggers on the noise in the air: nothing that swings no more than that is a touch.
    [Fact]
    public void Triggering_on_the_airs_own_noise_is_no_touch() =>
        Assert.False(ProbeTouch.HasTriggered("TD", new TraceMeasurements(0.15, 0.05, 0.1, 0.14, 0.06, null, null)));
}
