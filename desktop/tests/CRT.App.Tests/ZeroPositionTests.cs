using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// Where 0 V stands, moved step by step (ZeroPosition; owner requests, 2026-12-02: "should actually step 1V at a time", and 2026-12-04: "I would
// like to control this in intervals of 0.5V instead of 1V").
public sealed class ZeroPositionTests
{
    [Fact]
    public void The_step_is_half_a_volt() => Assert.Equal(0.5, ZeroPosition.StepVolts);

    [Theory]
    [InlineData(-3, 1, 1, -2.5)]
    [InlineData(-3, 1, -2, -4)]
    [InlineData(0, 5, 1, 0.5)]
    [InlineData(0, 2, 3, 1.5)]
    // From between two, the next one that way.
    [InlineData(-2.98, 1, 1, -2.5)]
    [InlineData(-2.98, 1, -1, -3)]
    [InlineData(-2.75, 1, 2, -2)]
    // A hair of rounding is no place between.
    [InlineData(-2.9999999, 1, 1, -2.5)]
    public void It_goes_to_the_next_half_volt(double offset, double voltsPerDivision, int steps, double moved) =>
        Assert.Equal(moved, ZeroPosition.Moved(offset, voltsPerDivision, steps), 9);

    // At 50 mV a division half a volt is ten of them: a division is the step.
    [Theory]
    [InlineData(0, 0.5, 3, 1.5)]
    [InlineData(0, 0.05, 1, 0.05)]
    [InlineData(0, 0.2, -2, -0.4)]
    public void Where_a_volt_is_more_than_a_division_a_division_is_the_step(double offset, double voltsPerDivision, int steps, double moved) =>
        Assert.Equal(moved, ZeroPosition.Moved(offset, voltsPerDivision, steps), 9);

    [Fact]
    public void It_goes_no_further_than_its_most_and_nowhere_without_a_scale()
    {
        Assert.Equal(32, ZeroPosition.Moved(0, 2, 500), 9);
        Assert.Equal(-32, ZeroPosition.Moved(0, 2, -500), 9);
        Assert.Equal(-3, ZeroPosition.Moved(-3, 0, 1));
        Assert.Equal(-3, ZeroPosition.Moved(-3, 1, 0));
    }

    // Set as a run starts (owner request, 2026-12-04: "if no number for that, then it should be -3V as default"): never past its most, and
    // nothing without a scale.
    [Fact]
    public void A_position_set_goes_no_further_than_its_most()
    {
        Assert.Equal(-3, ZeroPosition.RunDefaultVolts);
        Assert.Equal(-3.0, ZeroPosition.Within(-3, 1));
        Assert.Equal(-32.0, ZeroPosition.Within(-100, 2));
        Assert.Equal(1.6, ZeroPosition.Within(4, 0.1)!.Value, 9);
        Assert.Null(ZeroPosition.Within(-3, 0));
        Assert.Null(ZeroPosition.Within(double.NaN, 1));
    }

    // The previous measurement's (owner request, 2026-12-04: "the 0V position should default to whatever the previous measurement was"):
    // where its picture puts 0 V - as captured, or by the view set as its thumbnail.
    [Fact]
    public void A_recordings_0V_position_is_where_its_picture_puts_it()
    {
        var header = new OscilloscopeRecordingHeader { VoltsPerDivision = 1, ChannelOffset = -2 };

        Assert.Equal(-2, ZeroPosition.OfRecording(header, null));
        Assert.Equal(-2, ZeroPosition.OfRecording(header, string.Empty));
        Assert.Equal(-3, ZeroPosition.OfRecording(header, new RecordingView(1e-6, 2, 1.5, 0, 0.5).ToText()), 9);
    }
}
