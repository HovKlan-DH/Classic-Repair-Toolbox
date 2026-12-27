using Avalonia;
using Avalonia.Controls;
using Avalonia.Media;
using Avalonia.Media.Imaging;
using Avalonia.Media.Immutable;
using CRT.Mobile.Controls;
using CRT.Mobile.Data;
using CRT.Mobile.KiCad;
using CRT.Mobile.Tests.Shared;

namespace CRT.Mobile.Tests.KiCad;

// ###########################################################################################
// WHAT THE SCHEMATIC PAGE'S PICTURE DRAWS OF A BOARD'S KICAD TRACES (TraceDrawing): the picture
// control in the pages, as the phone shows it, zoomed in by a double tap. The traces are in the
// picture's own pixels, under its zoom, so copper grows as the picture is zoomed in; what must
// stay visible at any zoom - a sheet's wires, an outline, the smallest track and pad - keeps its
// least size on the screen.
//
// The headless platform draws nothing to look at, so each test hands the picture a DrawingGroup
// to draw into, as the renderer hands it a DrawingContext, and reads back what was drawn. The
// fixture's board picture is 413 x 113 pixels, 10 a millimetre: world (x, y) is pixel
// ((x - 9.2) * 10, (y - 9.2) * 10).
// ###########################################################################################
public sealed class TraceDrawingTests : IDisposable
{
    private readonly TempFolder folder = new();
    private readonly KiCadProject project;

    public TraceDrawingTests() => this.project = KiCadFixtures.LoadProject(this.folder.Path);

    public void Dispose() => this.folder.Dispose();

    // U1 chosen and GND traced, on the top: over the picture, the bottom's GND pour first, then
    // the top's 0.25 mm tracks in the picture's highlight colour, and U1's pin 1 last - orange,
    // framed in black. Zoomed in, the copper grows with the picture; the outlines do not.
    [Fact]
    public void A_components_traces_are_drawn_over_the_picture_and_grow_with_its_zoom_but_their_outlines_do_not()
    {
        UiTest.Run(() =>
        {
            using var bitmap = new StandIn(413, 113);
            PictureTraces top = this.Picture("Top (replica)", bitmap, highlightColor: "Red");
            (Window window, ZoomImage picture) = TraceDrawingTests.Show(bitmap, top.Draw(TraceDrawingTests.Set("U1"), TraceDrawingTests.Set("GND")));

            try
            {
                List<Drawn> whole = TraceDrawingTests.TracesOf(picture);
                List<Drawn> zoomed = TraceDrawingTests.TracesOf(picture, zoomIn: window);
                Assert.True(zoomed[0].Scale > whole[0].Scale * 1.4, $"A double tap zoomed from {whole[0].Scale} to {zoomed[0].Scale}.");

                foreach (List<Drawn> traces in new[] { whole, zoomed })
                {
                    // The pour, filled and outlined a point wide.
                    Drawn pour = traces[0];
                    Assert.NotNull(pour.Shape.Brush);
                    Assert.Equal(1, pour.OnScreen(pour.Shape.Pen!.Thickness), precision: 6);

                    // The top's tracks: 0.25 mm, so 2.5 of the picture's pixels at any zoom.
                    Drawn tracks = traces.Single(d => d.Shape is { Brush: null, Pen.Brush: ISolidColorBrush { Color: var colour } } && colour == Colors.Red);
                    Assert.Equal(2.5, tracks.Shape.Pen!.Thickness, precision: 6);

                    // U1's pin 1, 1.6 mm square at (10, 10): 16 pixels at any zoom, outlined 1.2
                    // points wide, and framed a point wide just outside that outline.
                    (Drawn pin, Drawn frame) = (traces[^2], traces[^1]);
                    var pad = new Rect(0, 0, 16, 16);
                    Assert.Equal(Colors.Orange, ((ISolidColorBrush)pin.Shape.Brush!).Color);
                    Assert.Equal(pad, pin.Shape.Geometry!.Bounds, TraceDrawingTests.Near);
                    Assert.Equal(1.2, pin.OnScreen(pin.Shape.Pen!.Thickness), precision: 6);
                    Assert.Null(frame.Shape.Brush);
                    Assert.Equal(Colors.Black, ((ISolidColorBrush)frame.Shape.Pen!.Brush!).Color);
                    Assert.Equal(1, frame.OnScreen(frame.Shape.Pen.Thickness), precision: 6);
                    Assert.Equal(pad.Inflate(1.1 / frame.Scale), frame.Shape.Geometry!.Bounds, TraceDrawingTests.Near);
                }

                // On the screen, the tracks grew with the zoom.
                Drawn wholeTracks = whole.Single(d => d.Shape.Brush is null && d.Shape.Pen!.Thickness == 2.5);
                Drawn zoomedTracks = zoomed.Single(d => d.Shape.Brush is null && d.Shape.Pen!.Thickness == 2.5);
                Assert.Equal(2.5 * zoomed[0].Scale, zoomedTracks.OnScreen(2.5), precision: 6);
                Assert.True(zoomedTracks.OnScreen(2.5) > wholeTracks.OnScreen(2.5) * 1.4);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // R1 is turned 90 degrees on the board: its 1 x 1.2 mm pads are drawn 1.2 mm across and 1 mm
    // high on the screen, each where it is on the board.
    [Fact]
    public void A_pad_turned_on_the_board_is_drawn_turned_about_its_centre()
    {
        UiTest.Run(() =>
        {
            using var bitmap = new StandIn(413, 113);
            PictureTraces top = this.Picture("Top (replica)", bitmap);
            (Window window, ZoomImage picture) = TraceDrawingTests.Show(bitmap, top.Draw(TraceDrawingTests.Set("R1"), TraceDrawingTests.Set()));

            try
            {
                List<Drawn> traces = TraceDrawingTests.TracesOf(picture);
                List<Drawn> pads = traces.Where(d => d.Shape.Brush is not null && d.Shape.Geometry!.Bounds.Size == new Size(10, 12)).ToList();

                // Pin 1 twice - as copper, and again orange over it - and pin 2.
                Assert.Equal(3, pads.Count);

                foreach (Drawn pad in pads)
                {
                    Rect bounds = pad.Shape.Geometry!.Bounds;
                    Rect onScreen = bounds.TransformToAABB(pad.Transform);

                    Assert.Equal(12 * pad.Scale, onScreen.Width, precision: 6);
                    Assert.Equal(10 * pad.Scale, onScreen.Height, precision: 6);
                    Assert.Equal(bounds.Center.Transform(traces[0].Transform), onScreen.Center, TraceDrawingTests.NearPoint);
                }
            }
            finally
            {
                window.Close();
            }
        });
    }

    // A sheet's wires have no width of their own: 2.5 points on the screen at any zoom, not a
    // band that grows with the picture.
    [Fact]
    public void A_sheets_wires_stay_as_wide_on_the_screen_at_any_zoom()
    {
        UiTest.Run(() =>
        {
            using var bitmap = new StandIn(900, 950);
            PictureTraces sheet = this.Picture("main", bitmap);
            (Window window, ZoomImage picture) = TraceDrawingTests.Show(bitmap, sheet.Draw(TraceDrawingTests.Set(), TraceDrawingTests.Set("A0")));

            try
            {
                Drawn whole = Assert.Single(TraceDrawingTests.TracesOf(picture));
                Drawn zoomed = Assert.Single(TraceDrawingTests.TracesOf(picture, zoomIn: window));

                Assert.True(zoomed.Scale > whole.Scale * 1.4, $"A double tap zoomed from {whole.Scale} to {zoomed.Scale}.");
                Assert.Null(whole.Shape.Brush);
                Assert.Equal(Colors.Orange, ((ISolidColorBrush)whole.Shape.Pen!.Brush!).Color);
                Assert.Equal(2.5, whole.OnScreen(whole.Shape.Pen.Thickness), precision: 6);
                Assert.Equal(2.5, zoomed.OnScreen(zoomed.Shape.Pen!.Thickness), precision: 6);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // A big board shown whole, its picture 4000 pixels wide in 400 points: a 4-pixel track and an
    // 8-pixel via are 0.4 and 0.8 of a point on the screen. They are drawn a point wide and two
    // points across, until zoomed in far enough to be bigger than that - a double tap's four
    // times.
    [Fact]
    public void Copper_smaller_than_its_least_on_the_screen_is_drawn_at_its_least_until_zoomed_in()
    {
        UiTest.Run(() =>
        {
            using var bitmap = new StandIn(4000, 1000);
            var copper = new ImmutableSolidColorBrush(Colors.Red);
            var via = new Point(2000, 500);
            var drawing = new TraceDrawing(
            [
                new LinesMark([[new Point(100, 100), new Point(3900, 100)]], width: 4, least: 1, copper),
                new PadMark(via, width: 8, height: 8, degrees: 0, isRectangle: false, copper, framed: false),
            ]);
            (Window window, ZoomImage picture) = TraceDrawingTests.Show(bitmap, drawing);

            try
            {
                List<Drawn> whole = TraceDrawingTests.TracesOf(picture);
                Assert.True(8 * whole[0].Scale < 2, $"Shown whole, the via is {8 * whole[0].Scale} points across.");
                Assert.Equal(1, whole[0].OnScreen(whole[0].Shape.Pen!.Thickness), precision: 6);
                Assert.Equal(via, whole[1].Shape.Geometry!.Bounds.Center, TraceDrawingTests.NearPoint);
                Assert.Equal(2, whole[1].OnScreen(whole[1].Shape.Geometry!.Bounds.Width), precision: 6);
                Assert.Equal(2, whole[1].OnScreen(whole[1].Shape.Geometry!.Bounds.Height), precision: 6);

                List<Drawn> zoomed = TraceDrawingTests.TracesOf(picture, zoomIn: window);
                Assert.True(4 * zoomed[0].Scale > 1, $"Zoomed in, the track is {4 * zoomed[0].Scale} points wide.");
                Assert.Equal(4, zoomed[0].Shape.Pen!.Thickness, precision: 6);
                Assert.Equal(new Rect(1996, 496, 8, 8), zoomed[1].Shape.Geometry!.Bounds, TraceDrawingTests.Near);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // A round first pin is framed in black too, just outside its outline (1.1 points all round).
    [Fact]
    public void A_round_first_pin_is_framed_just_outside_its_outline()
    {
        var pin = new PadMark(new Point(20, 20), 10, 6, 0, isRectangle: false, new ImmutableSolidColorBrush(Colors.Orange), framed: true);

        List<Shape> drawn = TraceDrawingTests.DrawnBy(pin, onePoint: 1);

        Assert.Equal(2, drawn.Count);
        Assert.Equal(new Rect(15, 17, 10, 6), drawn[0].Bounds, TraceDrawingTests.Near);
        Assert.Equal(new Rect(13.9, 15.9, 12.2, 8.2), drawn[1].Bounds, TraceDrawingTests.Near);
        Assert.False(drawn[1].Filled);
        Assert.Equal(Colors.Black, drawn[1].Outline);
    }

    // A pour or a line is every figure of two points or more, each whole; a lone point is none.
    [Fact]
    public void A_pour_or_a_line_is_every_figure_of_two_points_or_more()
    {
        IReadOnlyList<IReadOnlyList<Point>> figures =
            [[new Point(0, 0), new Point(10, 0)], [new Point(50, 50)], [new Point(20, 20), new Point(30, 30), new Point(20, 35)]];
        var brush = new ImmutableSolidColorBrush(Colors.Orange);

        Rect pour = Assert.Single(TraceDrawingTests.DrawnBy(new AreaMark(figures, brush, brush), onePoint: 1)).Bounds;
        Rect line = Assert.Single(TraceDrawingTests.DrawnBy(new LinesMark(figures, 1, 1, brush), onePoint: 1)).Bounds;

        Assert.Equal(new Rect(0, 0, 30, 35), pour, TraceDrawingTests.Near);
        Assert.Equal(new Rect(0, 0, 30, 35), line, TraceDrawingTests.Near);
    }

    // ---- Helpers ----

    // What one mark draws, shape by shape - read on the UI thread, whose the shapes are.
    private static List<Shape> DrawnBy(TraceMark mark, double onePoint)
    {
        var shapes = new List<Shape>();

        UiTest.Run(() =>
        {
            var group = new DrawingGroup();

            using (DrawingContext context = group.Open())
                mark.Draw(context, onePoint);

            var drawn = new List<Drawn>();
            TraceDrawingTests.Flatten(group, Matrix.Identity, drawn);

            shapes.AddRange(drawn.Select(d => new Shape(
                d.Shape.Geometry!.Bounds,
                d.Shape.Brush is not null,
                (d.Shape.Pen?.Brush as ISolidColorBrush)?.Color)));
        });

        return shapes;
    }

    // One shape one mark draws, untransformed: where, whether filled, and its outline's colour.
    private sealed record Shape(Rect Bounds, bool Filled, Color? Outline);

    // One shape as drawn, with the transform it was drawn under: the picture's zoom, and a pad's
    // own turn.
    private sealed record Drawn(Drawing Drawing, Matrix Transform)
    {
        public GeometryDrawing Shape => Assert.IsType<GeometryDrawing>(this.Drawing);

        // Screen points per picture pixel.
        public double Scale => Math.Sqrt((this.Transform.M11 * this.Transform.M11) + (this.Transform.M12 * this.Transform.M12));

        // A length in the picture's pixels, in screen points.
        public double OnScreen(double length) => length * this.Scale;
    }

    private static readonly IEqualityComparer<Rect> Near = EqualityComparer<Rect>.Create(
        (a, b) => Math.Abs(a.X - b.X) < 1e-6 && Math.Abs(a.Y - b.Y) < 1e-6 && Math.Abs(a.Width - b.Width) < 1e-6 && Math.Abs(a.Height - b.Height) < 1e-6,
        _ => 0);

    private static readonly IEqualityComparer<Point> NearPoint = EqualityComparer<Point>.Create(
        (a, b) => Math.Abs(a.X - b.X) < 1e-6 && Math.Abs(a.Y - b.Y) < 1e-6,
        _ => 0);

    private static HashSet<string> Set(params string[] names) => new(names, StringComparer.OrdinalIgnoreCase);

    // One of the fixture board's pictures, the size of `bitmap`.
    private PictureTraces Picture(string name, Bitmap bitmap, string highlightColor = "")
    {
        var board = new BoardFile();
        var row = new SchematicRow { Name = name, HighlightColor = highlightColor };
        board.Schematics.Add(row);

        return PictureTraces.For(this.project, board, row, new Size(bitmap.PixelSize.Width, bitmap.PixelSize.Height))!;
    }

    // The picture with its traces in the pages, as the schematic page shows it.
    private static (Window Window, ZoomImage Picture) Show(StandIn bitmap, TraceDrawing traces)
    {
        var picture = new ZoomImage { Source = bitmap, Traces = traces, GlideTime = TimeSpan.Zero };
        Window window = UiTest.ShowInPages(new ContentPage { Content = picture });
        return (window, picture);
    }

    // A picture that draws itself as a magenta rectangle its size, which a DrawingGroup can
    // record: a real one draws through the platform, which a DrawingGroup cannot (Avalonia
    // 12.2.1 throws NotImplementedException), and Avalonia's DrawingContext cannot be subclassed
    // outside Avalonia.
    private sealed class StandIn(int width, int height) : WriteableBitmap(new PixelSize(width, height), new Vector(96, 96)), IImage
    {
        void IImage.Draw(DrawingContext context, Rect sourceRect, Rect destRect) => context.DrawRectangle(Brushes.Magenta, null, destRect);
    }

    // What the picture draws over itself - first zoomed in by a double tap in its middle, when
    // `zoomIn` is its window: the shapes after the picture, each in the picture's pixels.
    private static List<Drawn> TracesOf(ZoomImage picture, Window? zoomIn = null)
    {
        if (zoomIn is not null)
        {
            var touch = new Touch(zoomIn);
            var middle = new Point(picture.Bounds.Width / 2, picture.Bounds.Height / 2);

            for (int tap = 0; tap < 2; tap++)
                touch.Release(picture, touch.Press(picture, middle), middle);
        }

        var group = new DrawingGroup();

        using (DrawingContext context = group.Open())
            picture.Render(context);

        var drawn = new List<Drawn>();
        TraceDrawingTests.Flatten(group, Matrix.Identity, drawn);

        int image = drawn.FindIndex(d => d.Drawing is GeometryDrawing { Brush: ISolidColorBrush { Color: var colour } } && colour == Colors.Magenta);
        Assert.True(image >= 0, "The picture was not drawn.");
        PixelSize pixels = picture.Source!.PixelSize;
        Assert.Equal(new Rect(0, 0, pixels.Width, pixels.Height), drawn[image].Shape.Geometry!.Bounds);

        return drawn[(image + 1)..];
    }

    private static void Flatten(Drawing drawing, Matrix outer, List<Drawn> into)
    {
        if (drawing is not DrawingGroup group)
        {
            into.Add(new Drawn(drawing, outer));
            return;
        }

        Matrix inner = (group.Transform?.Value ?? Matrix.Identity) * outer;

        foreach (Drawing child in group.Children)
            TraceDrawingTests.Flatten(child, inner, into);
    }
}
