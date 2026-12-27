using Avalonia;
using Avalonia.Media;
using Avalonia.Media.Immutable;

namespace CRT.Mobile.KiCad;

// ###########################################################################################
// A PICTURE'S TRACES AS DRAWN, in the picture's own pixels - ZoomImage draws it over the
// picture, under the same zoom. Made on any thread (PictureTraces.Draw) from points and
// immutable brushes; the shapes Avalonia draws are made on the first drawing, on the UI thread.
//
// What is in picture pixels grows with the zoom; what must stay visible at any zoom - a hair
// line, the smallest pad - has a least size in screen points.
// ###########################################################################################
public sealed class TraceDrawing
{
    public static readonly TraceDrawing Empty = new([]);

    private readonly IReadOnlyList<TraceMark> marks;

    internal TraceDrawing(IReadOnlyList<TraceMark> marks) => this.marks = marks;

    public bool IsEmpty => this.marks.Count == 0;

    internal IReadOnlyList<TraceMark> Marks => this.marks;

    // `scale`: screen points per picture pixel.
    public void Draw(DrawingContext context, double scale)
    {
        double onePoint = 1 / Math.Max(1e-9, scale);

        foreach (TraceMark mark in this.marks)
            mark.Draw(context, onePoint);
    }
}

internal abstract class TraceMark
{
    public abstract void Draw(DrawingContext context, double onePoint);

    protected static StreamGeometry GeometryOf(IReadOnlyList<IReadOnlyList<Point>> figures, bool closed)
    {
        var geometry = new StreamGeometry();

        using (StreamGeometryContext context = geometry.Open())
        {
            foreach (IReadOnlyList<Point> figure in figures.Where(f => f.Count >= 2))
            {
                context.BeginFigure(figure[0], isFilled: closed);

                for (int i = 1; i < figure.Count; i++)
                    context.LineTo(figure[i]);

                context.EndFigure(closed);
            }
        }

        return geometry;
    }
}

// A copper pour: filled, and outlined a screen point wide.
internal sealed class AreaMark(IReadOnlyList<IReadOnlyList<Point>> polygons, IImmutableBrush fill, IImmutableBrush outline) : TraceMark
{
    private StreamGeometry? geometry;

    public IReadOnlyList<IReadOnlyList<Point>> Polygons => polygons;

    public override void Draw(DrawingContext context, double onePoint) =>
        context.DrawGeometry(fill, new Pen(outline, onePoint), this.geometry ??= TraceMark.GeometryOf(polygons, closed: true));
}

// Tracks or wires of one width, as one shape, so where they overlap is not drawn twice darker.
// `width` in picture pixels, at least `least` screen points.
internal sealed class LinesMark(IReadOnlyList<IReadOnlyList<Point>> lines, double width, double least, IImmutableBrush brush) : TraceMark
{
    private StreamGeometry? geometry;

    public IReadOnlyList<IReadOnlyList<Point>> Lines => lines;

    public IImmutableBrush Brush => brush;

    public override void Draw(DrawingContext context, double onePoint) =>
        context.DrawGeometry(
            null,
            new Pen(brush, Math.Max(width, least * onePoint), lineCap: PenLineCap.Round, lineJoin: PenLineJoin.Round),
            this.geometry ??= TraceMark.GeometryOf(lines, closed: false));
}

// A pad or a via: a rectangle or an ellipse, turned about its centre, at least two screen points
// across, outlined in its own colour as the desktop's (1.2 wide). Pin 1 is framed in black just
// outside that.
internal sealed class PadMark(Point center, double width, double height, double degrees, bool isRectangle, IImmutableBrush brush, bool framed) : TraceMark
{
    private const double Outline = 1.2;

    public Point Center => center;

    public IImmutableBrush Brush => brush;

    public bool Framed => framed;

    public override void Draw(DrawingContext context, double onePoint)
    {
        double w = Math.Max(width, 2 * onePoint);
        double h = Math.Max(height, 2 * onePoint);
        var rect = new Rect(center.X - (w / 2), center.Y - (h / 2), w, h);

        using DrawingContext.PushedState turned = context.PushTransform(
            Matrix.CreateTranslation(-center.X, -center.Y) * Matrix.CreateRotation(degrees * Math.PI / 180.0) * Matrix.CreateTranslation(center.X, center.Y));

        var pen = new Pen(brush, PadMark.Outline * onePoint);

        if (isRectangle)
            context.DrawRectangle(brush, pen, rect);
        else
            context.DrawEllipse(brush, pen, rect);

        if (!framed)
            return;

        Rect frame = rect.Inflate(((PadMark.Outline / 2) + 0.5) * onePoint);
        var black = new Pen(Brushes.Black, onePoint);

        if (isRectangle)
            context.DrawRectangle(null, black, frame);
        else
            context.DrawEllipse(null, black, frame);
    }
}
