using Avalonia;
using CRT.Mobile.Logic;

namespace CRT.Mobile.Tests.Logic;

public sealed class SwipeRuleTests
{
    [Theory]
    [InlineData(-80, 10, 1)]
    [InlineData(80, -10, -1)]
    [InlineData(-49, 0, 0)]
    [InlineData(-50, 0, 1)]
    [InlineData(-80, 41, 0)]
    [InlineData(-80, 40, 1)]
    [InlineData(0, 120, 0)]
    public void Only_a_finger_moved_well_sideways_swipes_and_leftwards_is_the_next(double x, double y, int step)
    {
        Assert.Equal(step, SwipeRule.StepOf(new Vector(x, y)));
    }
}
