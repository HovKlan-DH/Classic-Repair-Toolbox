using Avalonia;
using CRT.Mobile.KiCad;

namespace CRT.Mobile.Tests.KiCad;

// A board's arcs - a curved track, an arc in a footprint's outline - are drawn and tapped as points
// along them: the circle through the arc's three points, from its start the way round that passes
// its middle, to its end.
public sealed class WorldGeometryTests
{
    // The arc's circle (centre and radius), where it starts and how far it goes round, in degrees -
    // positive anticlockwise in the maths' axes, as Atan2 counts. Circles well away from (0, 0)
    // too, where the middle point's angle must be measured from the centre to pick the way round.
    [Theory]
    [InlineData(0, 0, 1, 0, 90)]
    [InlineData(0, 0, 1, 90, -90)]
    [InlineData(0, 0, 1, 0, 270)]
    [InlineData(0, 0, 1, 0, -270)]
    [InlineData(3, -2, 5, 200, 140)]
    [InlineData(3, -2, 5, -30, -200)]
    [InlineData(10, 10, 1, 0, -90)]
    [InlineData(10, 10, 1, 180, -90)]
    public void An_arc_is_drawn_round_its_circle_from_its_start_past_its_middle_to_its_end(double x, double y, double radius, double from, double turn)
    {
        var centre = new Point(x, y);
        Point At(double degrees) => centre + new Vector(radius * Math.Cos(degrees * Math.PI / 180), radius * Math.Sin(degrees * Math.PI / 180));

        List<Point> points = WorldGeometry.ArcPoints(At(from), At(from + (turn / 2)), At(from + turn), steps: 8);

        Assert.Equal(9, points.Count);

        for (int i = 0; i <= 8; i++)
        {
            Point expected = At(from + (turn * i / 8));
            Assert.Equal(expected.X, points[i].X, precision: 9);
            Assert.Equal(expected.Y, points[i].Y, precision: 9);
        }
    }

    // Three points on one line are no circle: the arc is the straight line from start to end.
    [Fact]
    public void An_arc_whose_three_points_lie_on_one_line_is_its_straight_line()
    {
        Assert.Equal([new Point(1, 1), new Point(5, 3)], WorldGeometry.ArcPoints(new Point(1, 1), new Point(3, 2), new Point(5, 3), steps: 8));
    }
}
