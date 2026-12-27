using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// What the crosshair snaps to, and how finely it reads (ScopeSnap; owner requests, 2026-12-03 and 2026-12-04).
public sealed class ScopeSnapTests
{
    // "I do think I need a more loose movement when hovering, so it should probably not snap so much": the 1-2-5 step at or over a
    // fiftieth of a division - a tenth of a volt from 500 mV to 5 V a division until then.
    [Theory]
    [InlineData(0.5, 0.01)]
    [InlineData(1, 0.02)]
    [InlineData(2, 0.05)]
    [InlineData(5, 0.1)]
    [InlineData(10, 0.2)]
    [InlineData(0.2, 0.005)]
    [InlineData(0.05, 0.001)]
    [InlineData(0.02, 0.0005)]
    public void Volts_snap_to_about_a_fiftieth_of_a_division(double voltsPerDivision, double step) =>
        Assert.Equal(step, ScopeSnap.VoltsStep(voltsPerDivision));

    [Theory]
    [InlineData(2e-6, 5e-8)]
    [InlineData(1e-6, 2e-8)]
    [InlineData(5e-4, 1e-5)]
    [InlineData(1e-9, 2e-11)]
    public void The_pointer_snaps_to_about_a_fiftieth_of_a_division_in_time(double secondsPerDivision, double step) =>
        Assert.Equal(step, ScopeSnap.PointerSecondsStep(secondsPerDivision));

    // A view's place - where a zoom or a drag leaves the trigger - stays on a tenth of a division.
    [Fact]
    public void A_view_stands_on_a_tenth_of_a_division() => Assert.Equal(2e-7, ScopeSnap.SecondsStep(2e-6), 15);

    [Theory]
    [InlineData(0)]
    [InlineData(-1)]
    [InlineData(double.NaN)]
    [InlineData(double.PositiveInfinity)]
    public void Nothing_to_snap_by_is_no_step(double perDivision) => Assert.Equal(0, ScopeSnap.Fine(perDivision));

    [Theory]
    [InlineData(3.13, 0.1, 3.1)]
    [InlineData(3.16, 0.1, 3.2)]
    [InlineData(-0.26, 0.1, -0.3)]
    [InlineData(7, 0, 7)]
    public void A_value_snaps_to_the_nearest(double value, double step, double snapped) => Assert.Equal(snapped, ScopeSnap.To(value, step), 9);

    // As many decimals as the step has - and no "-0.00V".
    [Theory]
    [InlineData(3.137, 1, "3.14V")]
    [InlineData(3, 2, "3.00V")]
    [InlineData(-0.93, 0.5, "-0.93V")]
    [InlineData(-0.004, 1, "0.00V")]
    [InlineData(4.43, 5, "4.4V")]
    [InlineData(12.66, 10, "12.6V")]
    [InlineData(0.1234, 0.1, "124mV")]
    [InlineData(-0.004, 0.02, "-4.0mV")]
    [InlineData(-0.0002, 0.02, "0.0mV")]
    public void Volts_are_said_as_finely_as_they_snap(double volts, double voltsPerDivision, string text) =>
        Assert.Equal(text, ScopeSnap.VoltsText(volts, voltsPerDivision));

    [Theory]
    [InlineData(0.02, 2)]
    [InlineData(0.5, 1)]
    [InlineData(5, 0)]
    [InlineData(20, 0)]
    [InlineData(0, 0)]
    public void A_step_is_said_with_its_own_digits(double step, int digits) => Assert.Equal(digits, ScopeSnap.DigitsOf(step));
}
