using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// The settings an oscilloscope can be set to, one after the other (ScopeSteps; owner request, 2026-12-03: "it should only be possible to set
// it to something that can be set on scope").
public sealed class ScopeStepsTests
{
    private static readonly OscilloscopeEntry Model = new() { TimeDivList = "1mS,2mS,5mS", VoltsDivList = "200mV,500mV,1V,2V" };

    // The model's own list, from wherever the value lies - one set fine between two goes on to the next.
    [Theory]
    [InlineData(2e-3, true, 5e-3)]
    [InlineData(2e-3, false, 1e-3)]
    [InlineData(3e-3, true, 5e-3)]
    [InlineData(3e-3, false, 2e-3)]
    [InlineData(9e-3, false, 5e-3)]
    public void The_next_is_the_models(double from, bool longer, double next) => Assert.Equal(next, ScopeSteps.NextTimeDiv(Model, from, longer)!.Value, 12);

    [Theory]
    [InlineData(5e-3, true)]
    [InlineData(9e-3, true)]
    [InlineData(1e-3, false)]
    public void There_is_none_past_the_lists_ends(double from, bool longer) => Assert.Null(ScopeSteps.NextTimeDiv(Model, from, longer));

    [Fact]
    public void Volts_go_by_their_own_list()
    {
        Assert.Equal(2, ScopeSteps.NextVoltsDiv(Model, 1, more: true));
        Assert.Equal(0.5, ScopeSteps.NextVoltsDiv(Model, 1, more: false)!.Value, 12);
        Assert.Equal(2, ScopeSteps.NextVoltsDiv(Model, 1.02, more: true));
        Assert.Null(ScopeSteps.NextVoltsDiv(Model, 2, more: true));
    }

    // A value as an oscilloscope answers it, a hair off the list's, is that value - not a step of its own.
    [Fact]
    public void A_hair_off_is_the_same_value() => Assert.Equal(5e-3, ScopeSteps.NextTimeDiv(Model, 1.9999999e-3, longer: true)!.Value, 12);

    // With no model, or none of its own: 1-2-5, as every oscilloscope has.
    [Theory]
    [InlineData(1e-6, true, 2e-6)]
    [InlineData(2e-6, true, 5e-6)]
    [InlineData(5e-6, true, 1e-5)]
    [InlineData(7.49e-7, true, 1e-6)]
    [InlineData(7.49e-7, false, 5e-7)]
    [InlineData(1e-9, true, 2e-9)]
    public void Without_a_list_the_steps_are_1_2_5(double from, bool longer, double next)
    {
        Assert.Equal(next, ScopeSteps.NextTimeDiv(null, from, longer)!.Value, 15);
        Assert.Equal(next, ScopeSteps.NextTimeDiv(new OscilloscopeEntry(), from, longer)!.Value, 15);
    }

    // The step nearest in proportion, as the steps go (AutomaticView).
    [Theory]
    [InlineData(1.015e-6, 1e-6)]
    [InlineData(63e-6, 5e-5)]
    [InlineData(80e-6, 1e-4)]
    [InlineData(507.5e-6, 5e-4)]
    public void The_nearest_step_is_nearest_in_proportion(double seconds, double step) =>
        Assert.Equal(step, ScopeSteps.NearestTimeDiv(null, seconds, 1e-9, 1)!.Value, 15);

    [Fact]
    public void The_nearest_step_stays_within_what_a_screen_can_show()
    {
        // Closer than the points allow: the first step there is - further than the recording: the first that shows it whole.
        Assert.Equal(1e-6, ScopeSteps.NearestTimeDiv(null, 1e-9, 0.9e-6, 1)!.Value, 15);
        Assert.Equal(1e-4, ScopeSteps.NearestTimeDiv(null, 1, 1e-9, 71e-6)!.Value, 15);

        // The model's own.
        Assert.Equal(2e-3, ScopeSteps.NearestTimeDiv(Model, 3e-3, 1e-9, 1)!.Value, 12);
        Assert.Equal(2e-3, ScopeSteps.NearestTimeDiv(Model, 1e-6, 1.5e-3, 1)!.Value, 12);

        // None close enough, or nothing to be near.
        Assert.Null(ScopeSteps.NearestTimeDiv(Model, 1e-3, 6e-3, 1));
        Assert.Null(ScopeSteps.NearestTimeDiv(null, 0, 1e-9, 1));
    }

    [Fact]
    public void The_1_2_5_steps_end_too()
    {
        Assert.Null(ScopeSteps.NextTimeDiv(null, 1e-9, longer: false));
        Assert.Null(ScopeSteps.NextTimeDiv(null, 1000, longer: true));
        Assert.Equal(0.002, ScopeSteps.NextVoltsDiv(null, 0.001, more: true)!.Value, 12);
        Assert.Null(ScopeSteps.NextVoltsDiv(null, 100, more: true));
    }
}
