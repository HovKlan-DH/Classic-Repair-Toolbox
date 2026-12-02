using Avalonia;
using Handlers.Geometry;

namespace ClassicRepairToolbox.Tests;

// Where a trace's points stand on CRT's oscilloscope screen (VirtualScopeGeometry) - on the same divisions
// as on the oscilloscope's own screen.
public sealed class VirtualScopeGeometryTests
{
    [Theory]
    [InlineData(1400, 2e-6, 2e-4, 14)]
    [InlineData(1000, 1e-6, 1e-4, 10)]
    [InlineData(1200, 5e-9, 5e-7, 12)]
    [InlineData(0, 2e-6, 2e-4, 10)]
    [InlineData(1400, 0, 2e-4, 10)]
    [InlineData(1400, 2e-6, 0, 10)]
    public void The_grid_is_as_many_divisions_across_as_the_screens_points_span(int points, double secondsPerPoint, double secondsPerDivision, int divisions)
    {
        Assert.Equal(divisions, VirtualScopeGeometry.HorizontalDivisions(points, secondsPerPoint, secondsPerDivision));
    }

    // 14 by 8 square divisions in 1000 by 500: the height decides, 62.5 a division, the grid in the middle.
    [Fact]
    public void The_grid_is_the_largest_of_square_divisions_in_the_middle_of_the_room()
    {
        Rect grid = VirtualScopeGeometry.GridIn(new Rect(0, 0, 1000, 500), 14);

        Assert.Equal(new Rect(62.5, 0, 875, 500), grid);
    }

    [Fact]
    public void No_room_is_no_grid()
    {
        Rect grid = VirtualScopeGeometry.GridIn(new Rect(10, 10, 0, 300), 14);

        Assert.Equal(0, grid.Width);
        Assert.Equal(0, grid.Height);
    }

    // The middle across is the time offset; a division later is a division right.
    [Fact]
    public void A_moment_stands_where_the_time_offset_puts_it()
    {
        var grid = new Rect(0, 0, 1400, 800);

        Assert.Equal(700, VirtualScopeGeometry.XOf(0, 0, 2e-4, grid, 14), 9);
        Assert.Equal(800, VirtualScopeGeometry.XOf(2e-4, 0, 2e-4, grid, 14), 9);
        Assert.Equal(700, VirtualScopeGeometry.XOf(1e-3, 1e-3, 2e-4, grid, 14), 9);
        Assert.Equal(0, VirtualScopeGeometry.XOf(-1.4e-3, 0, 2e-4, grid, 14), 9);
    }

    // The channel's 0 V less its offset is the middle down; up is more volts. A DS2202A at 2 V/div with -6 V offset shows
    // 0 V three divisions below the middle.
    [Fact]
    public void A_voltage_stands_where_the_channels_offset_puts_it()
    {
        var grid = new Rect(0, 0, 1400, 800);

        Assert.Equal(400, VirtualScopeGeometry.YOf(0, 0, 2, grid), 9);
        Assert.Equal(300, VirtualScopeGeometry.YOf(2, 0, 2, grid), 9);
        Assert.Equal(700, VirtualScopeGeometry.YOf(0, -6, 2, grid), 9);
    }
}
