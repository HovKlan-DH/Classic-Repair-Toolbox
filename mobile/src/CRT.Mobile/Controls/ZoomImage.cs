using System.Windows.Input;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Media;
using Avalonia.Media.Imaging;
using Avalonia.Rendering;
using CommunityToolkit.Mvvm.Input;
using CRT.Mobile.KiCad;
using CRT.Mobile.Logic;

namespace CRT.Mobile.Controls;

// A tap on the picture: the picture pixel tapped, and how many picture pixels around it still
// count as the tap (a fingertip's width at the current zoom).
public sealed record ImageTap(Point Point, double Reach);

// A part of the picture to bring to the middle of the screen, in picture pixels - a class, not a
// record, so the same part asked for again is a new focus, and is centred again.
public sealed class PictureFocus(Rect area)
{
    public Rect Area { get; } = area;
}

// ###########################################################################################
// A PICTURE TO PINCH, DRAG AND TAP - a schematic, with the chosen component's rectangles and its
// KiCad traces (TraceDrawing) drawn over it in the picture's own pixels.
//
// One finger (or the mouse) drags; two fingers pinch; the mouse wheel zooms; a double tap zooms
// in on the spot, or back out to the whole picture. A tap that did not drag hands TapCommand an
// ImageTap, and gives the click or vibration Settings chose (PlatformFeedback, set by MainView).
//
// *** A DOUBLE TAP IS TWO TAPS, NOT TWO TOUCHES (2026-12-11). *** Avalonia's touch device counts
// any second touch near the first, soon after it, as a double click - a swipe included - so
// swiping quickly through baselines zoomed in on the second swipe. Here a double tap is two
// quick taps that did not move, the second within DoubleTapTime of the first and near it, as
// iOS has it; it zooms when the second finger lifts.
//
// *** A TAP ACTS AT ONCE (owner's decision, 2026-12-11: "I do not like this delay at all"). ***
// A tap that waited for a possible second one before acting, as iOS's own tap recognisers do,
// was tried at 0.3 s and at 0.1 s, and refused. So a double tap's first tap is a tap - it
// chooses a component, traces a net or closes the panel - and the second zooms in on the spot
// the first was on, brought under the finger: the panel the first tap opened or closed has
// moved the picture by then, and zooming in on whatever was under the finger missed it.
//
// Given NextCommand and PreviousCommand (the image viewer), a finger swiped sideways goes to the
// picture after or before (SwipeRule) - when the whole picture is in view, or, zoomed in, when
// the finger starts beside the picture rather than on it, which the finger then drags (owner
// request, 2026-12-11). The picture follows the finger sideways; when it steps, it slides out the
// way the finger went and the next one slides in from the other side, and when it does not, it
// slides back. A swipe made elsewhere - the image viewer's bar - drives the same (FollowSwipe,
// FinishSwipe).
//
// Given CentreOn (the chosen component), the picture glides to put it in the middle, at the zoom
// it is at (owner request, 2026-12-11: "center this component after showing the panel ... it
// should not change zoom level") - once the control's size has settled, so the middle is the
// middle of what the opened panel left. A finger down stops the glide where it is.
//
// Built on the raw pointer events rather than gesture recognisers, so it behaves the same on
// iOS, Android and the desktop preview. The zoom arithmetic is ZoomView's.
// ###########################################################################################
public sealed class ZoomImage : Control, ICustomHitTest
{
    public static readonly StyledProperty<Bitmap?> SourceProperty =
        AvaloniaProperty.Register<ZoomImage, Bitmap?>(nameof(ZoomImage.Source));

    public static readonly StyledProperty<IReadOnlyList<Rect>?> HighlightsProperty =
        AvaloniaProperty.Register<ZoomImage, IReadOnlyList<Rect>?>(nameof(ZoomImage.Highlights));

    public static readonly StyledProperty<IBrush?> HighlightFillProperty =
        AvaloniaProperty.Register<ZoomImage, IBrush?>(nameof(ZoomImage.HighlightFill));

    public static readonly StyledProperty<IBrush?> HighlightStrokeProperty =
        AvaloniaProperty.Register<ZoomImage, IBrush?>(nameof(ZoomImage.HighlightStroke));

    public static readonly StyledProperty<TraceDrawing?> TracesProperty =
        AvaloniaProperty.Register<ZoomImage, TraceDrawing?>(nameof(ZoomImage.Traces));

    public static readonly StyledProperty<IBrush?> BackgroundProperty =
        AvaloniaProperty.Register<ZoomImage, IBrush?>(nameof(ZoomImage.Background));

    // Under the picture itself, not round it: a picture with a transparent background (a pinout's
    // black lines) on the desktop's colour for it, as its component window shows one - on the dark
    // page round it they could not be seen (owner report, 2026-12-11).
    public static readonly StyledProperty<IBrush?> PictureBackgroundProperty =
        AvaloniaProperty.Register<ZoomImage, IBrush?>(nameof(ZoomImage.PictureBackground));

    public static readonly StyledProperty<ICommand?> TapCommandProperty =
        AvaloniaProperty.Register<ZoomImage, ICommand?>(nameof(ZoomImage.TapCommand));

    public static readonly StyledProperty<ICommand?> NextCommandProperty =
        AvaloniaProperty.Register<ZoomImage, ICommand?>(nameof(ZoomImage.NextCommand));

    public static readonly StyledProperty<ICommand?> PreviousCommandProperty =
        AvaloniaProperty.Register<ZoomImage, ICommand?>(nameof(ZoomImage.PreviousCommand));

    public static readonly StyledProperty<PictureFocus?> CentreOnProperty =
        AvaloniaProperty.Register<ZoomImage, PictureFocus?>(nameof(ZoomImage.CentreOn));

    public static readonly StyledProperty<bool> FillsWidthProperty =
        AvaloniaProperty.Register<ZoomImage, bool>(nameof(ZoomImage.FillsWidth));

    // How far from a rectangle a tap still picks it, and how far a finger may move and still
    // tap - both in screen points.
    private const double TapReach = 14;
    private const double TapSlop = 10;

    // A double tap: each tap down at most this long, the second down this soon after the first
    // lifted, and this near it.
    private const ulong DoubleTapTime = 300;
    private const double DoubleTapSlop = 40;

    // How much a double tap on a whole picture zooms in.
    private const double DoubleTapZoom = 4;

    // A stroke this many screen points wide, at any zoom, so a small component stays visible.
    private const double StrokeWidth = 2;

    // How near the left edge a finger starts Avalonia 12.2's swipe-back: from 20 points in it
    // went back, from 22 it did not (measured 2026-12-14, headless).
    private const double SwipeBackEdge = 20;

    // How long a picture takes to slide out, in, or back.
    private static readonly TimeSpan SlideTime = TimeSpan.FromMilliseconds(180);

    private readonly ZoomView view = new();

    // The fingers (or the pressed mouse) on the picture now, by pointer id, where each last was.
    private readonly Dictionary<int, Point> pointers = [];

    // This finger may still be a tap: where and when it went down, and whether it is the second
    // of a double tap.
    private Point tapStart;
    private ulong tapPressedAt;
    private bool mayTap;
    private bool secondTap;

    // The last quick tap, which a second one may make a double tap - the picture pixel it was on,
    // which the double tap zooms in on, and whether the picture was whole then. Not as the first
    // tap left it: a tap closing the panel gives the picture more room, which a slight zoom
    // becomes whole in, and the double tap meant to go out went in (2026-12-11).
    private bool afterTap;
    private Point lastTap;
    private ulong lastTapAt;
    private Point lastTapPixel;
    private bool lastTapFitted;

    // A one-finger drag that swipes rather than moves the picture: where it began, and how far
    // sideways the picture is drawn after the finger.
    private bool swiping;
    private Point swipeStart;
    private double swipeShift;

    // A step under way: the side the next picture comes in from (1 from the right, -1 from the
    // left), and whether the one shown has slid out - and so is not drawn - while it comes.
    private int comingFrom;
    private bool slidOut;

    // Counts the steps: only the last one's end is waited for.
    private int stepping;

    // The slide being drawn: a later one stops an earlier.
    private int slide;
    private bool sliding;
    private double slideFrom;
    private double slideTo;
    private TimeSpan? slideStarted;
    private Action? afterSlide;

    // A focus waiting for the control's size to settle, and the glide to one: a later glide, a
    // finger or a new size stops an earlier.
    private PictureFocus? pendingFocus;
    private int glide;
    private Vector glideFrom;
    private Vector glideTo;
    private TimeSpan? glideStarted;

    static ZoomImage()
    {
        Visual.AffectsRender<ZoomImage>(
            ZoomImage.SourceProperty,
            ZoomImage.HighlightsProperty,
            ZoomImage.HighlightFillProperty,
            ZoomImage.HighlightStrokeProperty,
            ZoomImage.TracesProperty,
            ZoomImage.BackgroundProperty,
            ZoomImage.PictureBackgroundProperty);
    }

    public ZoomImage()
    {
        this.ClipToBounds = true;
        RenderOptions.SetBitmapInterpolationMode(this, BitmapInterpolationMode.HighQuality);
    }

    public Bitmap? Source
    {
        get => this.GetValue(ZoomImage.SourceProperty);
        set => this.SetValue(ZoomImage.SourceProperty, value);
    }

    // The rectangles to draw, in picture pixels.
    public IReadOnlyList<Rect>? Highlights
    {
        get => this.GetValue(ZoomImage.HighlightsProperty);
        set => this.SetValue(ZoomImage.HighlightsProperty, value);
    }

    public IBrush? HighlightFill
    {
        get => this.GetValue(ZoomImage.HighlightFillProperty);
        set => this.SetValue(ZoomImage.HighlightFillProperty, value);
    }

    public IBrush? HighlightStroke
    {
        get => this.GetValue(ZoomImage.HighlightStrokeProperty);
        set => this.SetValue(ZoomImage.HighlightStrokeProperty, value);
    }

    // The KiCad traces, over the rectangles (PictureTraces).
    public TraceDrawing? Traces
    {
        get => this.GetValue(ZoomImage.TracesProperty);
        set => this.SetValue(ZoomImage.TracesProperty, value);
    }

    public IBrush? Background
    {
        get => this.GetValue(ZoomImage.BackgroundProperty);
        set => this.SetValue(ZoomImage.BackgroundProperty, value);
    }

    public IBrush? PictureBackground
    {
        get => this.GetValue(ZoomImage.PictureBackgroundProperty);
        set => this.SetValue(ZoomImage.PictureBackgroundProperty, value);
    }

    public ICommand? TapCommand
    {
        get => this.GetValue(ZoomImage.TapCommandProperty);
        set => this.SetValue(ZoomImage.TapCommandProperty, value);
    }

    // Run by a swipe to the left.
    public ICommand? NextCommand
    {
        get => this.GetValue(ZoomImage.NextCommandProperty);
        set => this.SetValue(ZoomImage.NextCommandProperty, value);
    }

    // Run by a swipe to the right.
    public ICommand? PreviousCommand
    {
        get => this.GetValue(ZoomImage.PreviousCommandProperty);
        set => this.SetValue(ZoomImage.PreviousCommandProperty, value);
    }

    public PictureFocus? CentreOn
    {
        get => this.GetValue(ZoomImage.CentreOnProperty);
        set => this.SetValue(ZoomImage.CentreOnProperty, value);
    }

    // Fitted, across the whole width rather than whole (ZoomView.FillsWidth) - the schematic
    // turned sideways.
    public bool FillsWidth
    {
        get => this.GetValue(ZoomImage.FillsWidthProperty);
        set => this.SetValue(ZoomImage.FillsWidthProperty, value);
    }

    // A finger put down within SwipeBackEdge of the window's left edge is not kept from the
    // pages' swipe-back - the schematic turned sideways, which has no back arrow
    // (SchematicPage.FitTo). Elsewhere the picture keeps every finger: the back arrow is there.
    public bool LeavesEdgeToSwipeBack { get; set; }

    // How long a glide to a focus takes - none in the tests, whose headless clock does not run
    // as a phone's does.
    internal TimeSpan GlideTime { get; set; } = TimeSpan.FromMilliseconds(250);

    // Where a picture pixel is drawn in the control - a swipe's shift included - for the tests.
    internal Point OnScreen(Point imagePoint) => imagePoint.Transform(this.view.Transform) + new Vector(this.swipeShift, 0);

#if DEBUG
    // The start shortcut's zoom (StartShortcut, CRT_START's "zoom:"): `times` the whole picture's
    // size, the picture pixel `at` in the middle - as near as the picture's edges let it come. At
    // once, no glide, and a glide under way stops: it would pan away from the zoom.
    internal void ZoomForStart(Point at, double times)
    {
        this.StopGliding();
        this.view.Fit();
        this.view.ZoomAt(at.Transform(this.view.Transform), times * this.view.WholeScale / this.view.Scale);
        this.view.PanTo(this.view.OffsetCentring(at));
        this.InvalidateVisual();
    }
#endif

    // Every point of the control takes the fingers, not only where something is drawn.
    public bool HitTest(Point point) => new Rect(this.Bounds.Size).Contains(point);

    // A finger moved `shift` points sideways elsewhere - the picture follows it.
    public void FollowSwipe(double shift)
    {
        if (this.comingFrom != 0)
            return;

        this.StopSliding();
        this.swipeShift = shift;
        this.InvalidateVisual();
    }

    // That finger lifted, `moved` from where it went down: the next picture or the one before,
    // or back where it was.
    public void FinishSwipe(Vector moved)
    {
        int step = SwipeRule.StepOf(moved);
        ICommand? command = step switch
        {
            > 0 => this.NextCommand,
            < 0 => this.PreviousCommand,
            _ => null,
        };

        if (command?.CanExecute(null) != true)
        {
            this.SlideTo(0);
            return;
        }

        // Out the way the finger went; the next comes in from the other side once it is here.
        // Set before the step, which may bring the next picture at once.
        this.comingFrom = step;
        int id = ++this.stepping;
        this.SlideTo(-step * this.Bounds.Width, () => this.slidOut = this.comingFrom != 0);
        command.Execute(null);

        // A step that brought no new picture - it could not be had, and neither could the one
        // before, so the picture stayed none - ends too: the swipes after it would stay dead,
        // and the next picture to come would slide in from this step's side.
        _ = this.EndStepAsync(id);
    }

    // Once no step is under way. Not when this one's is done: a later step by the bar's buttons
    // drops this one's picture for its own, which is still to come - and the picture slid out
    // came back until it did (2026-12-11).
    private async Task EndStepAsync(int id)
    {
        while ((ZoomImage.StepUnderWay(this.NextCommand) ?? ZoomImage.StepUnderWay(this.PreviousCommand)) is { } running)
        {
            try
            {
                await running;
            }
            catch (Exception)
            {
                // The page says what went wrong.
            }
        }

        if (id != this.stepping || this.comingFrom == 0)
            return;

        this.StopSliding();
        (this.comingFrom, this.slidOut, this.swipeShift) = (0, false, 0);
        this.InvalidateVisual();
    }

    private static Task? StepUnderWay(ICommand? command) =>
        command is IAsyncRelayCommand { ExecutionTask: { IsCompleted: false } running } ? running : null;

    public override void Render(DrawingContext context)
    {
        context.FillRectangle(this.Background ?? Brushes.Transparent, new Rect(this.Bounds.Size));

        if (this.Source is not { } bitmap || this.slidOut)
            return;

        using (context.PushTransform(this.view.Transform * Matrix.CreateTranslation(this.swipeShift, 0)))
        {
            var picture = new Rect(0, 0, bitmap.PixelSize.Width, bitmap.PixelSize.Height);

            if (this.PictureBackground is { } under)
                context.FillRectangle(under, picture);

            context.DrawImage(bitmap, new Rect(bitmap.Size), picture);

            if (this.Highlights is { Count: > 0 } rects)
            {
                IPen? pen = this.HighlightStroke is { } stroke ? new Pen(stroke, ZoomImage.StrokeWidth / this.view.Scale) : null;

                foreach (Rect rect in rects)
                    context.DrawRectangle(this.HighlightFill, pen, rect);
            }

            this.Traces?.Draw(context, this.view.Scale);
        }
    }

    protected override void OnPropertyChanged(AvaloniaPropertyChangedEventArgs change)
    {
        base.OnPropertyChanged(change);

        if (change.Property == ZoomImage.CentreOnProperty)
        {
            // Centred in the next layout pass, after the panel that came with it.
            this.pendingFocus = this.CentreOn;

            if (this.pendingFocus is not null)
                this.InvalidateArrange();
        }
        else if (change.Property == ZoomImage.FillsWidthProperty)
        {
            this.StopGliding();
            bool wasFitted = this.view.IsFitted;
            this.view.FillsWidth = this.FillsWidth;

            // Filling the width shows only the middle of the picture's height: a fitted picture,
            // refitted as the phone turns, comes back to the part asked for - the chosen
            // component - once the new size is laid out.
            if (wasFitted && this.CentreOn is not null)
            {
                this.pendingFocus = this.CentreOn;
                this.InvalidateArrange();
            }

            this.InvalidateVisual();
        }
        else if (change.Property == ZoomImage.SourceProperty)
        {
            this.StopGliding();
            this.view.SetImage(this.Source is { } bitmap ? new Size(bitmap.PixelSize.Width, bitmap.PixelSize.Height) : default);

            // A focus asked for before the picture came.
            if (this.pendingFocus is not null)
                this.InvalidateArrange();

            // The picture a step asked for: in from the side the finger came from.
            if (this.comingFrom != 0)
            {
                this.swipeShift = this.comingFrom * this.Bounds.Width;
                this.comingFrom = 0;
                this.slidOut = false;
                this.SlideTo(0);
            }

            this.InvalidateVisual();
        }
    }

    // The new size first (the phone turned, the panel opened or was dragged), then a focus that
    // waited for it.
    protected override Size ArrangeOverride(Size finalSize)
    {
        if (finalSize != this.view.Viewport)
        {
            this.StopGliding();
            this.view.SetViewport(finalSize);
            this.InvalidateVisual();
        }

        if (this.pendingFocus is { } focus && this.Source is not null && finalSize.Width > 0 && finalSize.Height > 0)
        {
            this.pendingFocus = null;
            this.GlideTo(this.view.OffsetCentring(focus.Area.Center));
        }

        return finalSize;
    }

    protected override void OnPointerPressed(PointerPressedEventArgs e)
    {
        base.OnPointerPressed(e);

        Point at = e.GetPosition(this);
        this.pointers[e.Pointer.Id] = at;

        // *** THE PAGES' BACK-SWIPE MUST NOT TAKE THE FINGER (2026-12-11). ***
        // NavigationPage watches every touch for its swipe-back, and its SwipeGestureRecognizer
        // captures a finger as soon as it moves a few points sideways - which nearly every pinch
        // does. The picture then lost that finger (OnPointerCaptureLost), so on the iPhone a pinch
        // zoomed a fraction and stopped, and pinching out barely worked. Skipping the gesture
        // recognisers for this finger, until it lifts, keeps it here; the Back button stays.
        //
        // Left to the swipe-back (LeavesEdgeToSwipeBack), a first finger at the window's left
        // edge is not kept from it: drawn sideways, the swipe-back takes it and goes back, and
        // the picture hears that as its capture lost; otherwise it taps and moves the picture.
        bool leftToSwipeBack = this.LeavesEdgeToSwipeBack && this.pointers.Count == 1 &&
                               e.GetPosition(TopLevel.GetTopLevel(this)).X <= ZoomImage.SwipeBackEdge;

        if (!leftToSwipeBack)
        {
            e.PreventGestureRecognition();
            e.Pointer.Capture(this);
        }

        e.Handled = true;

        // A finger down ends a slide where it was going, and a glide where it is.
        this.StopSliding();
        this.StopGliding();

        if (this.pointers.Count == 1)
        {
            this.mayTap = true;
            this.secondTap = this.afterTap &&
                             e.Timestamp - this.lastTapAt <= ZoomImage.DoubleTapTime &&
                             ZoomImage.Distance(at, this.lastTap) <= ZoomImage.DoubleTapSlop;
            this.tapStart = at;
            this.tapPressedAt = e.Timestamp;
        }
        else
        {
            // A second finger makes it a pinch.
            this.mayTap = false;
            this.afterTap = false;
        }

        if (this.pointers.Count == 1 && this.SwipesFrom(at))
        {
            this.swiping = true;
            this.swipeStart = at;
        }
        else
        {
            this.EndSwipe();
        }
    }

    protected override void OnPointerMoved(PointerEventArgs e)
    {
        base.OnPointerMoved(e);

        if (!this.pointers.TryGetValue(e.Pointer.Id, out Point last))
            return;

        Point at = e.GetPosition(this);

        // A pinch is the picture's, its finger at the left edge too (code review, 2026-12-15):
        // left to the swipe-back as it went down (OnPointerPressed), pinching in moved it right,
        // and the swipe-back took it a few points later.
        if (this.pointers.Count > 1)
        {
            e.PreventGestureRecognition();

            if (e.Pointer.Captured != this)
                e.Pointer.Capture(this);
        }

        if (this.pointers.Count == 1)
        {
            if (this.swiping)
                this.FollowSwipe(at.X - this.swipeStart.X);
            else
                this.view.PanBy(at - last);

            if (ZoomImage.Distance(at, this.tapStart) > ZoomImage.TapSlop)
                this.mayTap = false;
        }
        else
        {
            // Two fingers: the picture follows the point between them, and scales with their spread.
            Point other = this.pointers.First(p => p.Key != e.Pointer.Id).Value;
            Point oldMiddle = ZoomImage.Middle(last, other);
            Point newMiddle = ZoomImage.Middle(at, other);
            double oldSpread = ZoomImage.Distance(last, other);
            double newSpread = ZoomImage.Distance(at, other);

            this.view.PanBy(newMiddle - oldMiddle);

            if (oldSpread > 1)
                this.view.ZoomAt(newMiddle, newSpread / oldSpread);
        }

        this.pointers[e.Pointer.Id] = at;
        this.InvalidateVisual();
        e.Handled = true;
    }

    protected override void OnPointerReleased(PointerReleasedEventArgs e)
    {
        base.OnPointerReleased(e);

        if (!this.pointers.Remove(e.Pointer.Id))
            return;

        Point at = e.GetPosition(this);
        bool wasTap = this.mayTap && this.pointers.Count == 0;
        bool quick = e.Timestamp - this.tapPressedAt <= ZoomImage.DoubleTapTime;

        if (wasTap && this.secondTap && quick)
        {
            this.afterTap = false;
            this.EndSwipe();
            this.DoubleTap(at);
        }
        else if (wasTap)
        {
            (this.afterTap, this.lastTap, this.lastTapAt, this.lastTapPixel, this.lastTapFitted) =
                (quick, at, e.Timestamp, this.view.ToImage(at), this.view.IsFitted);
            this.EndSwipe();
            this.Tap(at);
        }
        else
        {
            this.afterTap = false;

            if (this.swiping && this.pointers.Count == 0)
            {
                this.swiping = false;
                this.FinishSwipe(at - this.swipeStart);
            }
        }

        this.mayTap = false;
        this.secondTap = false;
        e.Pointer.Capture(null);
        e.Handled = true;
    }

    protected override void OnPointerCaptureLost(PointerCaptureLostEventArgs e)
    {
        base.OnPointerCaptureLost(e);
        this.pointers.Remove(e.Pointer.Id);

        if (this.pointers.Count == 0)
            this.EndSwipe();
    }

    protected override void OnPointerWheelChanged(PointerWheelEventArgs e)
    {
        base.OnPointerWheelChanged(e);
        this.StopGliding();
        this.view.ZoomAt(e.GetPosition(this), Math.Pow(1.25, e.Delta.Y));
        this.InvalidateVisual();
        e.Handled = true;
    }

    private void Tap(Point at)
    {
        if (this.Source is null || this.TapCommand is not { } command)
            return;

        var tap = new ImageTap(this.view.ToImage(at), ZoomImage.TapReach / this.view.Scale);

        if (!command.CanExecute(tap))
            return;

        TapFeedback.Give(this);
        command.Execute(tap);
    }

    // No picture (it could not be had), whole in view, or zoomed in with the finger beside the
    // picture: a sideways finger swipes.
    private bool SwipesFrom(Point at) =>
        (this.NextCommand is not null || this.PreviousCommand is not null) &&
        (this.Source is null || this.view.IsFitted || !new Rect(this.view.Image).TransformToAABB(this.view.Transform).Contains(at));

    // A swipe that came to nothing: the picture back where it belongs.
    private void EndSwipe()
    {
        if (!this.swiping)
            return;

        this.swiping = false;
        this.SlideTo(0);
    }

    // In on the spot the first tap was on, brought under the finger - or back out to the whole
    // picture, as it was before the first tap.
    private void DoubleTap(Point at)
    {
        if (this.lastTapFitted)
        {
            this.view.ZoomAt(at, ZoomImage.DoubleTapZoom);
            this.view.PanBy(at - this.lastTapPixel.Transform(this.view.Transform));
        }
        else
        {
            this.view.Fit();
        }

        this.InvalidateVisual();
    }

    // ---- Sliding sideways, a frame at a time ----

    private void SlideTo(double to, Action? then = null)
    {
        int id = ++this.slide;
        (this.slideFrom, this.slideTo, this.slideStarted, this.afterSlide) = (this.swipeShift, to, null, then);

        if (TopLevel.GetTopLevel(this) is not { } top || this.swipeShift == to)
        {
            this.EndSlide();
            return;
        }

        this.sliding = true;
        top.RequestAnimationFrame(now => this.OnSlideFrame(id, now));
    }

    private void OnSlideFrame(int id, TimeSpan now)
    {
        if (id != this.slide)
            return;

        this.slideStarted ??= now;
        double done = Math.Clamp((now - this.slideStarted.Value) / ZoomImage.SlideTime, 0, 1);

        if (done >= 1 || TopLevel.GetTopLevel(this) is not { } top)
        {
            this.EndSlide();
            return;
        }

        // Fast at first, slowing into place.
        double eased = 1 - Math.Pow(1 - done, 3);
        this.swipeShift = this.slideFrom + ((this.slideTo - this.slideFrom) * eased);
        this.InvalidateVisual();
        top.RequestAnimationFrame(next => this.OnSlideFrame(id, next));
    }

    // The slide at its end at once - and what was to follow it.
    private void StopSliding()
    {
        if (this.sliding)
            this.EndSlide();
    }

    private void EndSlide()
    {
        this.slide++;
        this.sliding = false;
        this.swipeShift = this.slideTo;
        Action? then = this.afterSlide;
        this.afterSlide = null;
        then?.Invoke();
        this.InvalidateVisual();
    }

    // ---- Gliding to a focus, a frame at a time ----

    private void GlideTo(Vector to)
    {
        int id = ++this.glide;
        (this.glideFrom, this.glideTo, this.glideStarted) = (this.view.Offset, to, null);

        if (this.GlideTime <= TimeSpan.Zero || TopLevel.GetTopLevel(this) is not { } top || this.view.Offset == to)
        {
            this.view.PanTo(to);
            this.InvalidateVisual();
            return;
        }

        top.RequestAnimationFrame(now => this.OnGlideFrame(id, now));
    }

    private void OnGlideFrame(int id, TimeSpan now)
    {
        if (id != this.glide)
            return;

        // On no screen any more, no frame follows this one: at its end at once, as a slide is.
        TopLevel? top = TopLevel.GetTopLevel(this);
        this.glideStarted ??= now;
        double done = top is null ? 1 : Math.Clamp((now - this.glideStarted.Value) / this.GlideTime, 0, 1);

        // Fast at first, slowing into place.
        double eased = 1 - Math.Pow(1 - done, 3);
        this.view.PanTo(this.glideFrom + ((this.glideTo - this.glideFrom) * eased));
        this.InvalidateVisual();

        if (done < 1)
            top?.RequestAnimationFrame(next => this.OnGlideFrame(id, next));
    }

    // The glide stops where it is.
    private void StopGliding() => this.glide++;

    private static Point Middle(Point a, Point b) => new((a.X + b.X) / 2, (a.Y + b.Y) / 2);

    private static double Distance(Point a, Point b) => Math.Sqrt(((a.X - b.X) * (a.X - b.X)) + ((a.Y - b.Y) * (a.Y - b.Y)));
}
