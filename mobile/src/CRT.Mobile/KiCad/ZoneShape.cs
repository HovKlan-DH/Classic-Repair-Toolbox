using Avalonia;

namespace CRT.Mobile.KiCad;

// ###########################################################################################
// A POUR'S POLYGONS, AND WHAT LIES IN THEM OR NEAR THEIR EDGES - the desktop CRT's
// PolygonGeometry tests (point in polygon, point near an edge, a track or arc sampled along its
// length), which its net graph joins copper to a pour by.
//
// A ground pour's outline runs to thousands of points, and every pad, track and via of its net
// is asked about it - on the Open128 board, 1.5 s on a Mac for the first component drawn. So the
// edges are kept in a grid over the pour, and in bands across it: a point asks only the edges
// in the cells around it, and counts crossings only of the edges in its band. The answers are
// the same as asking every edge - each edge is filed under every cell and band its box touches,
// and the same sums are worked on it.
// ###########################################################################################
internal sealed class ZoneShape
{
    private const int MostCells = 256;

    // `From`, `To`: an edge as the even-odd rule walks it - from a point back to the one before.
    private readonly record struct Edge(Point From, Point To, int Polygon, bool Crosses);

    private readonly Edge[] edges;
    private readonly List<int>[] cells;
    private readonly int columns;
    private readonly int rows;
    private readonly double cellWidth;
    private readonly double cellHeight;
    private readonly HashSet<int> odd = [];

    public ZoneShape(IReadOnlyList<IReadOnlyList<Point>> polygons)
    {
        var edges = new List<Edge>();

        for (int polygon = 0; polygon < polygons.Count; polygon++)
        {
            IReadOnlyList<Point> points = polygons[polygon];

            // Two points make an edge to be near but no inside to be in.
            if (points.Count < 2)
                continue;

            for (int current = 0; current < points.Count; current++)
                edges.Add(new Edge(points[current], points[(current + points.Count - 1) % points.Count], polygon, points.Count >= 3));
        }

        this.edges = [.. edges];
        this.Bounds = WorldGeometry.BoundsOf(polygons.Where(p => p.Count >= 2).SelectMany(p => p));

        int side = Math.Clamp((int)Math.Ceiling(Math.Sqrt(this.edges.Length)), 1, ZoneShape.MostCells);
        this.columns = this.Bounds.Width > 0 ? side : 1;
        this.rows = this.Bounds.Height > 0 ? side : 1;
        this.cellWidth = this.Bounds.Width > 0 ? this.Bounds.Width / this.columns : 1;
        this.cellHeight = this.Bounds.Height > 0 ? this.Bounds.Height / this.rows : 1;
        this.cells = new List<int>[this.columns * this.rows];

        for (int i = 0; i < this.edges.Length; i++)
        {
            Edge edge = this.edges[i];

            for (int row = this.RowOf(Math.Min(edge.From.Y, edge.To.Y)); row <= this.RowOf(Math.Max(edge.From.Y, edge.To.Y)); row++)
            {
                for (int column = this.ColumnOf(Math.Min(edge.From.X, edge.To.X)); column <= this.ColumnOf(Math.Max(edge.From.X, edge.To.X)); column++)
                    (this.cells[(row * this.columns) + column] ??= []).Add(i);
            }
        }
    }

    public bool IsEmpty => this.edges.Length == 0;

    public Rect Bounds { get; }

    // In a polygon of the pour, or within `tolerance` of an edge of one.
    public bool IsInOrNear(Point point, double tolerance) => this.IsIn(point) || this.IsNear(point, tolerance);

    // A track: its ends, then points along it - 4 to 12, one each 0.75 mm or three widths.
    public bool Touches(Point start, Point end, double radius)
    {
        if (this.IsEmpty)
            return false;

        if (this.IsInOrNear(start, radius) || this.IsInOrNear(end, radius))
            return true;

        double dx = end.X - start.X;
        double dy = end.Y - start.Y;
        int samples = Math.Clamp((int)Math.Ceiling(Math.Sqrt((dx * dx) + (dy * dy)) / Math.Max(0.75, radius * 3.0)), 4, 12);

        for (int i = 1; i < samples; i++)
        {
            double t = (double)i / samples;

            if (this.IsInOrNear(new Point(start.X + (dx * t), start.Y + (dy * t)), radius))
                return true;
        }

        return false;
    }

    // An arc sampled as the desktop samples it: a quadratic curve through its middle point's place.
    public bool Touches(Point start, Point mid, Point end, double radius)
    {
        if (this.IsEmpty)
            return false;

        if (this.IsInOrNear(start, radius) || this.IsInOrNear(mid, radius) || this.IsInOrNear(end, radius))
            return true;

        double length = WorldGeometry.Distance(start, mid) + WorldGeometry.Distance(mid, end);
        int samples = Math.Clamp((int)Math.Ceiling(length / Math.Max(1.0, radius * 3.5)), 6, 16);

        for (int i = 1; i < samples; i++)
        {
            double t = (double)i / samples;
            double mt = 1.0 - t;
            var sample = new Point(
                (mt * mt * start.X) + (2.0 * mt * t * mid.X) + (t * t * end.X),
                (mt * mt * start.Y) + (2.0 * mt * t * mid.Y) + (t * t * end.Y));

            if (this.IsInOrNear(sample, radius))
                return true;
        }

        return false;
    }

    // The even-odd rule, each polygon on its own: a ray to the right crosses an odd number of a
    // polygon's edges. Only edges spanning the point's height can cross it, and they are all in
    // its row of cells.
    private bool IsIn(Point point)
    {
        if (this.IsEmpty || point.Y < this.Bounds.Top || point.Y > this.Bounds.Bottom)
            return false;

        this.odd.Clear();
        int row = this.RowOf(point.Y);

        for (int column = 0; column < this.columns; column++)
        {
            if (this.cells[(row * this.columns) + column] is not { } here)
                continue;

            foreach (int i in here)
            {
                Edge edge = this.edges[i];
                Point a = edge.From;
                Point b = edge.To;

                // Filed under every cell its box touches: counted once, in the first of this row.
                if (!edge.Crosses || this.ColumnOf(Math.Min(a.X, b.X)) != column)
                    continue;

                if (((a.Y > point.Y) != (b.Y > point.Y)) &&
                    (point.X < (((b.X - a.X) * (point.Y - a.Y)) / ((b.Y - a.Y) + 1e-12)) + a.X))
                {
                    if (!this.odd.Remove(edge.Polygon))
                        this.odd.Add(edge.Polygon);
                }
            }
        }

        return this.odd.Count > 0;
    }

    private bool IsNear(Point point, double tolerance)
    {
        if (this.IsEmpty)
            return false;

        int lastRow = this.RowOf(point.Y + tolerance);
        int lastColumn = this.ColumnOf(point.X + tolerance);

        for (int row = this.RowOf(point.Y - tolerance); row <= lastRow; row++)
        {
            for (int column = this.ColumnOf(point.X - tolerance); column <= lastColumn; column++)
            {
                if (this.cells[(row * this.columns) + column] is not { } here)
                    continue;

                foreach (int i in here)
                {
                    if (WorldGeometry.DistanceToSegment(point, this.edges[i].To, this.edges[i].From) <= tolerance)
                        return true;
                }
            }
        }

        return false;
    }

    private int ColumnOf(double x) => Math.Clamp((int)Math.Floor((x - this.Bounds.X) / this.cellWidth), 0, this.columns - 1);

    private int RowOf(double y) => Math.Clamp((int)Math.Floor((y - this.Bounds.Y) / this.cellHeight), 0, this.rows - 1);
}
