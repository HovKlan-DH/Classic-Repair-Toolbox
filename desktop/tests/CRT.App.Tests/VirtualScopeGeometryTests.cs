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

    // 14 by 8 divisions: square where the width decides, wider than high where the room is wide - by so much and no more - and in the middle.
    [Theory]
    [InlineData(700, 900, 50, 50)]
    [InlineData(1000, 500, 1000 / 14.0, 62.5)]
    [InlineData(3000, 400, 67.5, 50)]
    public void The_grid_is_the_largest_in_the_middle_of_the_room(double width, double height, double wide, double high)
    {
        var room = new Rect(10, 20, width, height);
        Rect grid = VirtualScopeGeometry.GridIn(room, 14);

        Assert.Equal(wide * 14, grid.Width, 9);
        Assert.Equal(high * 8, grid.Height, 9);
        Assert.Equal(room.Center.X, grid.Center.X, 9);
        Assert.Equal(room.Center.Y, grid.Center.Y, 9);
    }

    // The grid is lines (owner request, 2026-12-04: "darker solid lines instead of the lighter dots"): one between every two divisions, down
    // and across, none on the frame.
    [Fact]
    public void The_grid_is_a_line_between_every_two_divisions()
    {
        (double[] across, double[] down) = VirtualScopeGeometry.GridLines(new Rect(10, 20, 1400, 400), 14, 8);

        Assert.Equal(Enumerable.Range(1, 13).Select(i => 10 + i * 100.0), across);
        Assert.Equal(Enumerable.Range(1, 7).Select(j => 20 + j * 50.0), down);
    }

    // No room, or no divisions: no lines.
    [Theory]
    [InlineData(0, 0, 14, 8)]
    [InlineData(700, 400, 0, 8)]
    [InlineData(700, 400, 14, 0)]
    public void An_empty_grid_has_no_lines(double width, double height, int across, int down)
    {
        (double[] xs, double[] ys) = VirtualScopeGeometry.GridLines(new Rect(0, 0, width, height), across, down);

        Assert.Empty(xs);
        Assert.Empty(ys);
    }

    // Which way it triggers (owner request, 2026-12-02): a rising edge goes up, a falling one down - half as large on half as large a picture.
    [Fact]
    public void Which_way_it_triggers_is_drawn_as_an_edge()
    {
        Point[] rising = VirtualScopeGeometry.TriggerSlope("POS", new Point(100, 50));
        Assert.Equal(new Point(100, 60), rising[0]);
        Assert.Equal(new Point(114, 50), rising[^1]);

        Point[] falling = VirtualScopeGeometry.TriggerSlope("NEG", new Point(100, 50), 0.5);
        Assert.Equal(new Point(100, 50), falling[0]);
        Assert.Equal(new Point(107, 55), falling[^1]);

        // Up and down again for either; nothing known, nothing drawn.
        Point[] either = VirtualScopeGeometry.TriggerSlope("RFAL", new Point(0, 0));
        Assert.Equal(either[0].Y, either[^1].Y);
        Assert.Contains(either, point => point.Y < either[0].Y);
        Assert.Empty(VirtualScopeGeometry.TriggerSlope("", new Point(0, 0)));
    }

    // On a large screen the markings are larger, so far and no further - on a smaller one no smaller, or nobody could read them.
    [Theory]
    [InlineData(300, 1)]
    [InlineData(850, 1)]
    [InlineData(1020, 1.2)]
    [InlineData(3000, 1.5)]
    public void The_markings_are_as_large_as_the_screen(double width, double unit) => Assert.Equal(unit, VirtualScopeGeometry.MarkingsUnit(width), 9);

    // The level is taken hold of right of the grid, and - live - anywhere along its line.
    [Fact]
    public void The_trigger_level_is_taken_hold_of_at_its_marker_and_along_its_line()
    {
        var grid = new Rect(40, 20, 700, 400);

        Assert.True(VirtualScopeGeometry.LevelMarker(200, grid).Contains(new Point(760, 195)));
        Assert.False(VirtualScopeGeometry.LevelMarker(200, grid).Contains(new Point(730, 195)));
        Assert.True(VirtualScopeGeometry.LevelLine(200, grid).Contains(new Point(60, 205)));
        Assert.False(VirtualScopeGeometry.LevelLine(200, grid).Contains(new Point(60, 210)));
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

    // ###########################################################################################
    // The trigger's marker points down at it over the grid - and, zoomed so that the trigger is off the screen (owner request, 2026-12-04:
    // "it is okay to move the horizontal trigger outside of view"), stands at the edge it is past pointing out to it, over the grid.
    // ###########################################################################################
    [Fact]
    public void The_trigger_marker_points_to_the_trigger_wherever_it_is()
    {
        var grid = new Rect(100, 50, 1400, 800);

        Point[] on = VirtualScopeGeometry.TriggerMoment(400, grid);
        Assert.Equal(new Point(400, 47), on.MaxBy(point => point.Y));
        Assert.All(on, point => Assert.InRange(point.X, 393, 407));

        Point[] left = VirtualScopeGeometry.TriggerMoment(20, grid);
        Assert.Equal(new Point(100, 42), left.MinBy(point => point.X));
        Assert.All(left, point => Assert.InRange(point.X, 100, 111));

        Point[] right = VirtualScopeGeometry.TriggerMoment(9000, grid, 2);
        Assert.Equal(new Point(1500, 34), right.MaxBy(point => point.X));
        Assert.All(right, point => Assert.InRange(point.X, 1478, 1500));
        Assert.All([.. on, .. left, .. right], point => Assert.True(point.Y < grid.Top));
    }

    // The line's data stands right of it, at the top - left of it where there is no room, and never outside the grid.
    [Fact]
    public void The_lines_data_stands_beside_it_inside_the_grid()
    {
        var grid = new Rect(100, 50, 400, 300);
        var label = new Size(90, 40);

        Assert.Equal(new Point(208, 56), VirtualScopeGeometry.LabelBeside(200, label, grid));
        Assert.Equal(new Point(382, 56), VirtualScopeGeometry.LabelBeside(480, label, grid));
        Assert.Equal(100, VirtualScopeGeometry.LabelBeside(480, new Size(900, 40), grid).X);
    }

    // The volts of a height, as a voltage's height is worked out.
    [Theory]
    [InlineData(0, 2, -6)]
    [InlineData(3.3, 0.5, 1)]
    public void A_height_is_the_volts_that_stand_there(double volts, double voltsPerDivision, double offset)
    {
        var grid = new Rect(50, 20, 1400, 800);

        Assert.Equal(volts, VirtualScopeGeometry.VoltsAt(VirtualScopeGeometry.YOf(volts, offset, voltsPerDivision, grid), offset, voltsPerDivision, grid), 9);
    }

    // One pixel and no more, whatever the screen's scaling: a line's middle in a pixel's middle.
    [Theory]
    [InlineData(10.2, 1, 10.5)]
    [InlineData(10.9, 1, 10.5)]
    [InlineData(10.2, 1.25, 10)]
    [InlineData(10.2, 2, 10.25)]
    public void A_line_stands_on_a_pixel(double at, double scaling, double on) =>
        Assert.Equal(on, VirtualScopeGeometry.OnPixel(at, scaling), 9);

    // The 0 V marker is taken hold of where it is drawn: left of the grid, at 0 V - all of its flag, and nothing of the grid.
    [Fact]
    public void The_zero_marker_is_left_of_the_grid_at_its_0_V()
    {
        var grid = new Rect(100, 50, 400, 300);
        Rect marker = VirtualScopeGeometry.ZeroMarker(200, grid, 10);

        Assert.Equal((grid.Left, 200.0), (marker.Right, marker.Center.Y));
        Assert.False(marker.Contains(new Point(101, 200)));
        Assert.False(marker.Contains(new Point(90, 215)));
        Assert.All(VirtualScopeGeometry.ZeroFlag(200, grid.Left, 10).SelectMany(shape => shape), corner => Assert.True(marker.Contains(corner)));
    }

    // ###########################################################################################
    // THE 0 V MARKER IS A FLAG SAYING "0V", THE VOLT LABELS' SIZE (owner request, 2026-12-09: "the "0V" font should have same size as the
    // other volts"): its point on the grid's edge at 0 V, its back 3.2 times the labels' size from it, 1.6 of them high - so at twice the
    // size, twice as large - and its words between its back and its point.
    // ###########################################################################################
    [Fact]
    public void The_zero_flag_points_at_0_V_its_size_the_volt_labels()
    {
        Point[] flag = Assert.Single(VirtualScopeGeometry.ZeroFlag(200, 100, 10));

        Assert.Contains(new Point(99, 200), flag);
        Assert.Equal((68.0, 192.0, 208.0), (flag.Min(corner => corner.X), flag.Min(corner => corner.Y), flag.Max(corner => corner.Y)));
        Assert.Equal(36.0, Assert.Single(VirtualScopeGeometry.ZeroFlag(200, 100, 20)).Min(corner => corner.X), 9);

        Rect words = VirtualScopeGeometry.ZeroFlagLabel(200, 100, 10);
        Assert.Equal(68, words.Left, 9);
        Assert.Equal(91, words.Right, 9);
        Assert.Equal(200, words.Center.Y, 9);
    }

    // With 0 V off the screen the flag stands at the edge it is past, its point an arrow up or down to it - a flag pointing at the top line
    // would say that line is 0 V. Its body is where the flag's is.
    [Fact]
    public void Off_the_screen_the_zero_flag_points_up_or_down_to_0_V()
    {
        var grid = new Rect(100, 50, 400, 300);

        Assert.Equal((1, -1, 0), (VirtualScopeGeometry.OffScreen(20, grid), VirtualScopeGeometry.OffScreen(400, grid), VirtualScopeGeometry.OffScreen(350, grid)));

        Point[][] above = VirtualScopeGeometry.ZeroFlag(50, grid.Left, 10, offScreen: 1);
        Point[][] below = VirtualScopeGeometry.ZeroFlag(350, grid.Left, 10, offScreen: -1);

        Assert.Equal(2, above.Length);
        Assert.Equal(68, above[0].Min(corner => corner.X));
        Assert.True(above[1].Min(corner => corner.Y) < 50 && above[1].Count(corner => corner.Y > 50) == 2, "The arrow does not point up.");
        Assert.True(below[1].Max(corner => corner.Y) > 350 && below[1].Count(corner => corner.Y < 350) == 2, "The arrow does not point down.");
        Assert.All(above[1], corner => Assert.InRange(corner.X, 91, 99));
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
