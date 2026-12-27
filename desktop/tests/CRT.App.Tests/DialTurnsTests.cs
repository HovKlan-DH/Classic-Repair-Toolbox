using Handlers.Geometry;

namespace ClassicRepairToolbox.Tests;

// How far an oscilloscope screen's dials turn (DialTurns): whole steps, what is left over carried to the next move.
public sealed class DialTurnsTests
{
    [Fact]
    public void A_wheel_notch_is_a_step_either_way()
    {
        double carried = 0;

        Assert.Equal(1, DialTurns.Take(ref carried, 1, DialTurns.WheelPerStep));
        Assert.Equal(-1, DialTurns.Take(ref carried, -1, DialTurns.WheelPerStep));
        Assert.Equal(0, carried);
    }

    // A touchpad sends a notch in small pieces: they add up to the step.
    [Fact]
    public void Small_wheel_deltas_add_up_to_a_step()
    {
        double carried = 0;

        Assert.Equal(0, DialTurns.Take(ref carried, 0.4, DialTurns.WheelPerStep));
        Assert.Equal(0, DialTurns.Take(ref carried, 0.4, DialTurns.WheelPerStep));
        Assert.Equal(1, DialTurns.Take(ref carried, 0.4, DialTurns.WheelPerStep));
        Assert.Equal(0.2, carried, 9);
    }

    [Fact]
    public void A_drag_is_a_step_every_so_many_pixels_the_rest_carried()
    {
        double carried = 0;

        Assert.Equal(2, DialTurns.Take(ref carried, 30, DialTurns.DragPixelsPerStep));
        Assert.Equal(2, carried, 9);
        Assert.Equal(1, DialTurns.Take(ref carried, 12, DialTurns.DragPixelsPerStep));
        Assert.Equal(0, carried, 9);
    }

    // A turn back first cancels what was carried, then steps the other way.
    [Fact]
    public void Turning_back_cancels_what_was_carried_before_stepping_back()
    {
        double carried = 0;
        DialTurns.Take(ref carried, 10, DialTurns.DragPixelsPerStep);

        Assert.Equal(0, DialTurns.Take(ref carried, -10, DialTurns.DragPixelsPerStep));
        Assert.Equal(-1, DialTurns.Take(ref carried, -14, DialTurns.DragPixelsPerStep));
    }

    [Theory]
    [InlineData(5, 0)]
    [InlineData(double.NaN, 14)]
    [InlineData(double.PositiveInfinity, 14)]
    public void Nothing_is_taken_from_no_step_size_or_a_move_that_is_no_number(double amount, double perStep)
    {
        double carried = 0;

        Assert.Equal(0, DialTurns.Take(ref carried, amount, perStep));
        Assert.Equal(0, carried);
    }
}
