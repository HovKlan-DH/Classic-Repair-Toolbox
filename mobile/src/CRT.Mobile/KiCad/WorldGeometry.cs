using Avalonia;

namespace CRT.Mobile.KiCad;

// ###########################################################################################
// DISTANCES IN KiCad's WORLD (millimetres) - the desktop CRT's PolygonGeometry, which its net
// graph (KiCadNetGraphBuilder) joins copper by, so a component's traces stop and go where the
// desktop's do. A pour's own tests are ZoneShape's.
// ###########################################################################################
internal static class WorldGeometry
{
    public static double DistanceToSegment(Point p, Point v, Point w)
    {
        double l2 = ((w.X - v.X) * (w.X - v.X)) + ((w.Y - v.Y) * (w.Y - v.Y));

        if (l2 == 0.0)
            return WorldGeometry.Distance(p, v);

        double t = Math.Max(0, Math.Min(1, (((p.X - v.X) * (w.X - v.X)) + ((p.Y - v.Y) * (w.Y - v.Y))) / l2));
        return WorldGeometry.Distance(p, new Point(v.X + (t * (w.X - v.X)), v.Y + (t * (w.Y - v.Y))));
    }

    public static double Distance(Point a, Point b) => Math.Sqrt(((a.X - b.X) * (a.X - b.X)) + ((a.Y - b.Y) * (a.Y - b.Y)));

    public static Rect BoundsOf(IEnumerable<Point> points)
    {
        var box = new WorldBox();

        foreach (Point point in points)
            box.Include(point);

        return box.Rect;
    }

    // Points along the circle through an arc's three points, start to end - for drawing it; a
    // straight line when the three lie on one.
    public static List<Point> ArcPoints(Point start, Point mid, Point end, int steps)
    {
        double d = 2 * ((start.X * (mid.Y - end.Y)) + (mid.X * (end.Y - start.Y)) + (end.X * (start.Y - mid.Y)));

        if (Math.Abs(d) < 1e-12)
            return [start, end];

        double s2 = (start.X * start.X) + (start.Y * start.Y);
        double m2 = (mid.X * mid.X) + (mid.Y * mid.Y);
        double e2 = (end.X * end.X) + (end.Y * end.Y);
        var center = new Point(
            ((s2 * (mid.Y - end.Y)) + (m2 * (end.Y - start.Y)) + (e2 * (start.Y - mid.Y))) / d,
            ((s2 * (end.X - mid.X)) + (m2 * (start.X - end.X)) + (e2 * (mid.X - start.X))) / d);

        double radius = WorldGeometry.Distance(center, start);
        double a0 = Math.Atan2(start.Y - center.Y, start.X - center.X);
        double am = Math.Atan2(mid.Y - center.Y, mid.X - center.X);
        double a1 = Math.Atan2(end.Y - center.Y, end.X - center.X);

        // The way round from start to end that passes the middle point.
        double sweep = WorldGeometry.Wrap(a1 - a0);
        if (WorldGeometry.Wrap(am - a0) > sweep)
            sweep -= 2 * Math.PI;

        var points = new List<Point>(steps + 1);

        for (int i = 0; i <= steps; i++)
        {
            double angle = a0 + (sweep * i / steps);
            points.Add(new Point(center.X + (radius * Math.Cos(angle)), center.Y + (radius * Math.Sin(angle))));
        }

        return points;
    }

    // An angle into [0, 2 pi).
    private static double Wrap(double angle)
    {
        double wrapped = angle % (2 * Math.PI);
        return wrapped < 0 ? wrapped + (2 * Math.PI) : wrapped;
    }
}
