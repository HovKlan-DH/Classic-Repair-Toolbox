using CRT.Mobile.Logic;

namespace CRT.Mobile.Tests.Logic;

public sealed class WideScreenTests
{
    // As many schematics a row as fit at 320 points or more: one on every iPhone upright, two on
    // an iPad mini upright, three on a 13" iPad upright and four sideways - and one where the width
    // is not known yet.
    [Theory]
    [InlineData(320, 1)]
    [InlineData(440, 1)]
    [InlineData(639.9, 1)]
    [InlineData(640, 2)]
    [InlineData(744, 2)]
    [InlineData(1032, 3)]
    [InlineData(1376, 4)]
    [InlineData(100, 1)]
    [InlineData(0, 1)]
    [InlineData(double.PositiveInfinity, 1)]
    [InlineData(double.NaN, 1)]
    public void A_row_holds_as_many_tiles_as_fit_at_320_points_each(double width, int columns)
    {
        Assert.Equal(columns, WideScreen.TileColumns(width));
    }
}
