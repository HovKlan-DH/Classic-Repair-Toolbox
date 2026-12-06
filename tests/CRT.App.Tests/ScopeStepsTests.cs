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

    [Fact]
    public void The_1_2_5_steps_end_too()
    {
        Assert.Null(ScopeSteps.NextTimeDiv(null, 1e-9, longer: false));
        Assert.Null(ScopeSteps.NextTimeDiv(null, 1000, longer: true));
        Assert.Equal(0.002, ScopeSteps.NextVoltsDiv(null, 0.001, more: true)!.Value, 12);
        Assert.Null(ScopeSteps.NextVoltsDiv(null, 100, more: true));
    }
}
