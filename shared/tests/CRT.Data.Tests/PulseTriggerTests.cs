using Handlers.DataHandling;

namespace ClassicRepairToolbox.Tests;

// A trigger on a pulse's width (PulseTrigger; owner request, 2026-12-03): which pulses it takes, its width turned, and as text and back.
public sealed class PulseTriggerTests
{
    [Fact]
    public void It_takes_the_pulses_shorter_or_longer_than_its_width()
    {
        var shorter = new PulseTrigger(true, false, 5e-7);
        Assert.True(shorter.Takes(4.9e-7));
        Assert.False(shorter.Takes(5e-7));
        Assert.False(shorter.Takes(6e-7));

        var longer = shorter with { Longer = true };
        Assert.False(longer.Takes(4.9e-7));
        Assert.False(longer.Takes(5e-7));
        Assert.True(longer.Takes(6e-7));
    }

    [Theory]
    [InlineData(5e-7, 1, 6e-7)]
    [InlineData(5e-7, -1, 4e-7)]
    [InlineData(8e-7, 1, 1e-6)]
    [InlineData(1e-6, -1, 8e-7)]
    [InlineData(1e-6, 3, 2e-6)]
    [InlineData(1e-6, 0, 1e-6)]
    // One that is none of the steps - read from a view somebody typed - goes to the next one.
    [InlineData(5.5e-7, 1, 6e-7)]
    [InlineData(5.5e-7, -1, 5e-7)]
    // The last ones stay.
    [InlineData(1e-9, -5, 1e-9)]
    [InlineData(0.8, 40, 1)]
    public void Its_width_is_turned_a_step_at_a_time(double from, int steps, double to) =>
        Assert.Equal(to, new PulseTrigger(false, true, from).Stepped(steps).Seconds, to * 1e-9);

    // The step over the shortest pulse there is takes that pulse.
    [Theory]
    [InlineData(2e-7, 2.5e-7)]
    [InlineData(2.04e-7, 2.5e-7)]
    [InlineData(1e-12, 1e-9)]
    [InlineData(5, 1)]
    public void The_step_over_a_width(double width, double over) => Assert.Equal(over, PulseTrigger.Over(width), over * 1e-9);

    [Fact]
    public void It_is_read_back_as_it_was_written()
    {
        foreach (PulseTrigger pulse in new[] { new PulseTrigger(true, false, 5e-7), new PulseTrigger(false, true, 1.2e-6), new PulseTrigger(true, true, 1) })
        {
            Assert.Equal(pulse, PulseTrigger.TryRead(pulse.ToText()));
        }

        Assert.Equal("high<5E-07", new PulseTrigger(true, false, 5e-7).ToText());
        Assert.Equal("low>1.2E-06", new PulseTrigger(false, true, 1.2e-6).ToText());
        Assert.Equal(new PulseTrigger(true, false, 5e-7), PulseTrigger.TryRead(" HIGH < 5E-07 "));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("high")]
    [InlineData("high<")]
    [InlineData("high<wide")]
    [InlineData("high<NaN")]
    [InlineData("high<-1E-06")]
    [InlineData("high<0")]
    [InlineData("high<1E-30")]
    [InlineData("high<1000")]
    [InlineData("sideways<1E-06")]
    [InlineData("<1E-06")]
    public void What_is_no_pulse_is_none(string? text) => Assert.Null(PulseTrigger.TryRead(text));
}
