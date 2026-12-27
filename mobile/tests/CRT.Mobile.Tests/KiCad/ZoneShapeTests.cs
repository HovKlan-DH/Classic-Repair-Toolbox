using Avalonia;
using CRT.Mobile.KiCad;

namespace CRT.Mobile.Tests.KiCad;

// The pour's grid must answer as testing every edge does - the desktop CRT's PolygonGeometry,
// copied below as it stood before the grid - or a component's traces would stop elsewhere than
// the desktop's.
public sealed class ZoneShapeTests
{
    // An island with a keyhole cut into it (as KiCad 6 writes a pour round a pad), a second
    // island, a two-point sliver and a lone point.
    private static readonly IReadOnlyList<IReadOnlyList<Point>> Pour =
    [
        [new(0, 0), new(20, 0), new(20, 10), new(12, 10), new(12, 4), new(8, 4), new(8, 10), new(0, 10)],
        ZoneShapeTests.Circle(new Point(35, 5), 4, 200),
        [new(0, 20), new(30, 22)],
        [new(50, 50)],
    ];

    [Fact]
    public void A_point_is_in_or_near_the_pour_exactly_as_testing_every_edge_says()
    {
        var shape = new ZoneShape(ZoneShapeTests.Pour);
        var random = new Random(7);
        int inOrNear = 0;

        for (int i = 0; i < 20000; i++)
        {
            var point = new Point((random.NextDouble() * 60) - 5, (random.NextDouble() * 60) - 5);
            double tolerance = random.NextDouble() * 1.5;
            bool expected = ZoneShapeTests.IsInOrNear(point, ZoneShapeTests.Pour, tolerance);

            Assert.True(expected == shape.IsInOrNear(point, tolerance), $"{point} within {tolerance}: expected {expected}.");

            if (expected)
                inOrNear++;
        }

        // About a tenth of the square: enough of both answers to tell.
        Assert.InRange(inOrNear, 1000, 10000);
    }

    [Fact]
    public void A_track_or_arc_touches_the_pour_exactly_as_testing_every_edge_says()
    {
        var shape = new ZoneShape(ZoneShapeTests.Pour);
        var random = new Random(11);

        Point Any() => new((random.NextDouble() * 60) - 5, (random.NextDouble() * 40) - 5);

        for (int i = 0; i < 3000; i++)
        {
            Point start = Any();
            Point end = new(start.X + ((random.NextDouble() - 0.5) * 8), start.Y + ((random.NextDouble() - 0.5) * 8));
            Point mid = new(((start.X + end.X) / 2) + random.NextDouble(), ((start.Y + end.Y) / 2) - random.NextDouble());
            double radius = 0.05 + (random.NextDouble() * 0.4);

            Assert.Equal(ZoneShapeTests.SegmentTouches(start, end, radius, ZoneShapeTests.Pour), shape.Touches(start, end, radius));
            Assert.Equal(ZoneShapeTests.ArcTouches(start, mid, end, radius, ZoneShapeTests.Pour), shape.Touches(start, mid, end, radius));
        }

        // Long and wide ones too, up to 40 mm and 0.65 mm: how many points along them are tested
        // depends on both.
        for (int i = 0; i < 3000; i++)
        {
            Point start = Any();
            Point end = new(start.X + ((random.NextDouble() - 0.5) * 40), start.Y + ((random.NextDouble() - 0.5) * 40));
            Point mid = new(((start.X + end.X) / 2) + ((random.NextDouble() - 0.5) * 10), ((start.Y + end.Y) / 2) + ((random.NextDouble() - 0.5) * 10));
            double radius = 0.05 + (random.NextDouble() * 0.6);

            Assert.Equal(ZoneShapeTests.SegmentTouches(start, end, radius, ZoneShapeTests.Pour), shape.Touches(start, end, radius));
            Assert.Equal(ZoneShapeTests.ArcTouches(start, mid, end, radius, ZoneShapeTests.Pour), shape.Touches(start, mid, end, radius));
        }
    }

    [Fact]
    public void The_keyhole_is_outside_and_a_pour_of_nothing_touches_nothing()
    {
        var shape = new ZoneShape(ZoneShapeTests.Pour);

        Assert.True(shape.IsInOrNear(new Point(4, 5), 0));
        Assert.False(shape.IsInOrNear(new Point(10, 8), 0.5));
        Assert.True(shape.IsInOrNear(new Point(10, 8), 2.1));
        Assert.False(new ZoneShape([]).IsInOrNear(new Point(0, 0), 100));
        Assert.False(new ZoneShape([[new(1, 1)]]).Touches(new Point(0, 0), new Point(2, 2), 1));
        Assert.False(new ZoneShape([]).Touches(new Point(0, 0), new Point(1, 1), new Point(2, 0), 100));
    }

    // Three points are the least a pour can be in.
    [Fact]
    public void A_triangle_has_an_inside()
    {
        var triangle = new ZoneShape([[new(0, 0), new(10, 0), new(0, 10)]]);

        Assert.True(triangle.IsInOrNear(new Point(2, 2), 0));
        Assert.False(triangle.IsInOrNear(new Point(8, 8), 0));
    }

    private static List<Point> Circle(Point center, double radius, int points) =>
        Enumerable.Range(0, points)
            .Select(i => new Point(center.X + (radius * Math.Cos(2 * Math.PI * i / points)), center.Y + (radius * Math.Sin(2 * Math.PI * i / points))))
            .ToList();

    // ---- Every edge, as the desktop CRT's PolygonGeometry tests them ----

    private static bool IsInPolygon(IReadOnlyList<Point> polygon, Point point)
    {
        if (polygon.Count < 3)
            return false;

        bool inside = false;
        int previous = polygon.Count - 1;

        for (int current = 0; current < polygon.Count; current++)
        {
            Point a = polygon[current];
            Point b = polygon[previous];

            if (((a.Y > point.Y) != (b.Y > point.Y)) &&
                (point.X < (((b.X - a.X) * (point.Y - a.Y)) / ((b.Y - a.Y) + 1e-12)) + a.X))
            {
                inside = !inside;
            }

            previous = current;
        }

        return inside;
    }

    private static bool IsInOrNear(Point point, IReadOnlyList<IReadOnlyList<Point>> polygons, double tolerance)
    {
        double nearest = double.MaxValue;

        foreach (IReadOnlyList<Point> polygon in polygons)
        {
            if (ZoneShapeTests.IsInPolygon(polygon, point))
                return true;

            if (polygon.Count < 2)
                continue;

            for (int i = 0; i < polygon.Count; i++)
                nearest = Math.Min(nearest, WorldGeometry.DistanceToSegment(point, polygon[i], polygon[(i + 1) % polygon.Count]));
        }

        return nearest <= tolerance;
    }

    private static bool SegmentTouches(Point start, Point end, double radius, IReadOnlyList<IReadOnlyList<Point>> polygons)
    {
        if (ZoneShapeTests.IsInOrNear(start, polygons, radius) || ZoneShapeTests.IsInOrNear(end, polygons, radius))
            return true;

        double dx = end.X - start.X;
        double dy = end.Y - start.Y;
        int samples = Math.Clamp((int)Math.Ceiling(Math.Sqrt((dx * dx) + (dy * dy)) / Math.Max(0.75, radius * 3.0)), 4, 12);

        for (int i = 1; i < samples; i++)
        {
            double t = (double)i / samples;

            if (ZoneShapeTests.IsInOrNear(new Point(start.X + (dx * t), start.Y + (dy * t)), polygons, radius))
                return true;
        }

        return false;
    }

    private static bool ArcTouches(Point start, Point mid, Point end, double radius, IReadOnlyList<IReadOnlyList<Point>> polygons)
    {
        if (ZoneShapeTests.IsInOrNear(start, polygons, radius) ||
            ZoneShapeTests.IsInOrNear(mid, polygons, radius) ||
            ZoneShapeTests.IsInOrNear(end, polygons, radius))
        {
            return true;
        }

        double length = WorldGeometry.Distance(start, mid) + WorldGeometry.Distance(mid, end);
        int samples = Math.Clamp((int)Math.Ceiling(length / Math.Max(1.0, radius * 3.5)), 6, 16);

        for (int i = 1; i < samples; i++)
        {
            double t = (double)i / samples;
            double mt = 1.0 - t;
            var sample = new Point(
                (mt * mt * start.X) + (2.0 * mt * t * mid.X) + (t * t * end.X),
                (mt * mt * start.Y) + (2.0 * mt * t * mid.Y) + (t * t * end.Y));

            if (ZoneShapeTests.IsInOrNear(sample, polygons, radius))
                return true;
        }

        return false;
    }
}
