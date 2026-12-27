using Avalonia;

namespace CRT.Mobile.Logic;

// ###########################################################################################
// THE ZOOM ARITHMETIC OF A PICTURE IN A VIEWPORT - ZoomImage's, kept apart so it can be tested.
//
// Scale is screen points per picture pixel, and Offset is where the picture's top-left corner
// is in the viewport. The picture can be zoomed out until it fits whole, and in to MaxScale;
// it never leaves a gap at an edge it could cover, and a side narrower than the viewport is
// centred.
//
// *** AS FAR IN AS THE DESKTOP CRT (owner report, 2026-12-18: "I cannot zoom in to the same
// level as on my desktop version"). *** MostTimesWhole times the whole picture, whatever its
// pixels. The limit was MostZoom alone, which goes by the picture's pixels: the CPC 664's
// "PCB Top", 1600 x 595, stopped at 6 times on an iPhone 13 mini, and at 2 on a 13" iPad.
//
// Fitted, a picture is shown whole - or, with FillsWidth (the schematic turned sideways; owner
// report, 2026-12-13: "in landscape mode it does not utilize the full width"), across the whole
// width, the middle of its height in view, unless that leaves less than two thirds of its height
// in view: a board 1.8 times as wide as high on a screen 2.2 times as wide showed a fifth of the
// screen blank. Zoomed out further, it is still shown whole.
// ###########################################################################################
internal sealed class ZoomView
{
    // The closest a picture is zoomed: this many times the whole picture - the desktop CRT's
    // AppConfig.SchematicsMaxZoom.
    public const double MostTimesWhole = 20;

    // Or this many screen points per picture pixel, where that is closer: a picture of 6000
    // pixels across on an iPhone held upright.
    public const double MostZoom = 1.5;

    // How much of its height a picture filling the width keeps in view, at the least.
    private const double LeastHeightInView = 2.0 / 3;

    private bool fillsWidth;

    public Size Image { get; private set; }

    public Size Viewport { get; private set; }

    public double Scale { get; private set; } = 1;

    public Vector Offset { get; private set; }

    // A fitted picture stays fitted, to the new rule.
    public bool FillsWidth
    {
        get => this.fillsWidth;
        set
        {
            bool fitted = this.IsFitted;
            this.fillsWidth = value;

            if (fitted)
                this.Fit();
        }
    }

    // The picture whole in view: the furthest it zooms out.
    public double WholeScale =>
        this.HasSizes ? Math.Min(this.Viewport.Width / this.Image.Width, this.Viewport.Height / this.Image.Height) : 1;

    // Fitted: whole, or across the width.
    public double FitScale
    {
        get
        {
            if (!this.fillsWidth || !this.HasSizes)
                return this.WholeScale;

            double across = this.Viewport.Width / this.Image.Width;
            return this.Viewport.Height >= this.Image.Height * across * ZoomView.LeastHeightInView ? Math.Max(across, this.WholeScale) : this.WholeScale;
        }
    }

    public double MaxScale => Math.Max(this.WholeScale * ZoomView.MostTimesWhole, ZoomView.MostZoom);

    public bool IsFitted => this.Scale <= this.FitScale * 1.0001;

    public Matrix Transform => Matrix.CreateScale(this.Scale, this.Scale) * Matrix.CreateTranslation(this.Offset);

    // A new picture is shown whole.
    public void SetImage(Size image)
    {
        this.Image = image;
        this.Fit();
    }

    // A new viewport (the phone turned, the status row over the picture come or gone): a fitted
    // picture stays fitted and one pinched out to whole stays whole, at the new size; any other
    // keeps its zoom - one pinched part of the way out from filling the width too, and one closer
    // than a smaller viewport's MaxScale (the panel opened, the phone turned). Either way the
    // picture point in the middle of the screen stays there, as far as the picture's edges let
    // it: a picture filling the width, moved up to its top rows, is not put back in the middle
    // of its height.
    public void SetViewport(Size viewport)
    {
        bool fitted = this.IsAt(this.FitScale);
        bool whole = this.IsAt(this.WholeScale);
        Point middle = this.ToImage(new Point(this.Viewport.Width / 2, this.Viewport.Height / 2));

        this.Viewport = viewport;
        this.Scale = fitted ? this.FitScale : whole ? this.WholeScale : Math.Max(this.Scale, this.WholeScale);
        this.Offset = new Vector((viewport.Width / 2) - (middle.X * this.Scale), (viewport.Height / 2) - (middle.Y * this.Scale));
        this.KeepInView();
    }

    // Fitted, in the middle - of the height, for a picture filling the width.
    public void Fit()
    {
        this.Scale = this.FitScale;
        this.Offset = new Vector(
            (this.Viewport.Width - (this.Image.Width * this.Scale)) / 2,
            (this.Viewport.Height - (this.Image.Height * this.Scale)) / 2);
        this.KeepInView();
    }

    // Zooms by `factor`, keeping the picture point under `viewPoint` where it is - the point
    // between two pinching fingers, or under the mouse. One already closer than MaxScale
    // (SetViewport) comes no closer, and goes out from where it is rather than jumping to it.
    public void ZoomAt(Point viewPoint, double factor)
    {
        Point imagePoint = this.ToImage(viewPoint);

        this.Scale = Math.Clamp(this.Scale * factor, this.WholeScale, Math.Max(this.MaxScale, this.Scale));
        this.Offset = new Vector(viewPoint.X - (imagePoint.X * this.Scale), viewPoint.Y - (imagePoint.Y * this.Scale));
        this.KeepInView();
    }

    public void PanBy(Vector delta)
    {
        this.Offset += delta;
        this.KeepInView();
    }

    public void PanTo(Vector offset)
    {
        this.Offset = offset;
        this.KeepInView();
    }

    // Where the picture goes to put `imagePoint` in the middle of the screen, at the same zoom -
    // as near the middle as the picture's edges let it come.
    public Vector OffsetCentring(Point imagePoint) => this.Kept(new Vector(
        (this.Viewport.Width / 2) - (imagePoint.X * this.Scale),
        (this.Viewport.Height / 2) - (imagePoint.Y * this.Scale)));

    public Point ToImage(Point viewPoint) =>
        new((viewPoint.X - this.Offset.X) / this.Scale, (viewPoint.Y - this.Offset.Y) / this.Scale);

    private bool HasSizes => this.Image.Width > 0 && this.Image.Height > 0 && this.Viewport.Width > 0 && this.Viewport.Height > 0;

    private bool IsAt(double scale) => Math.Abs(this.Scale - scale) <= scale * 0.0001;

    private void KeepInView() => this.Offset = this.Kept(this.Offset);

    private Vector Kept(Vector offset) => new(
        ZoomView.KeepInView(offset.X, this.Image.Width * this.Scale, this.Viewport.Width),
        ZoomView.KeepInView(offset.Y, this.Image.Height * this.Scale, this.Viewport.Height));

    private static double KeepInView(double offset, double content, double viewport) =>
        content <= viewport ? (viewport - content) / 2 : Math.Clamp(offset, viewport - content, 0);
}
