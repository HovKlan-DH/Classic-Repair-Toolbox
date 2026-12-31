using System.Diagnostics;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Media;
using CRT.Mobile.Logic;

namespace CRT.Mobile.Controls;

// ###########################################################################################
// A LIST PULLED DOWN TO BE ASKED FOR AGAIN, AS AN IPHONE'S OWN LISTS ARE (owner report,
// 2026-12-13, of Avalonia's RefreshContainer: "really not that fluent and it is not a good user
// experience"). Its child is the list's ScrollViewer.
//
// - With the list at its top, a finger moving down anywhere on it pulls the list down with it,
//   harder the further it goes (iOS's rubber band), and a spinner fills in, spoke by spoke, in
//   the gap above.
// - Pulled far enough, the phone ticks (the vibration of a tap, as Settings has it - MainView)
//   and the refresh starts at once, as an iPhone's does; let go, the list glides to rest under
//   the spinning spinner until the refresh is done, and then back up.
// - Let go before that, the list glides back up and nothing is asked.
// - A finger on a list not at its top scrolls it, and one moving sideways first is
//   NavigationPage's swipe-back, as before; a finger lifted where it went down taps the row.
//
// The finger is taken as the image viewer's bar takes a swipe (ImageViewerPage): watched on its
// way in (the tunnel), and once it pulls, kept from the gesture recognisers and captured - so a
// touch the system takes away (a call, Notification Center) is heard too, and the row under it
// is not tapped. The list moves by its render transform, a frame at a time, as ZoomImage slides.
// ###########################################################################################
public sealed class PullToRefresh : Decorator
{
    // Where the list rests while the refresh runs, and how far it is pulled to start one.
    internal const double RestAt = 56;
    internal const double RefreshAt = 72;

    // How far a finger moves down before it pulls: less than the list's scrolling waits for, so
    // the pull is decided first.
    private const double PullAfter = 6;

    // The rubber band's give: iOS's own constant.
    private const double Give = 0.55;

    private const int Spokes = 8;
    private const double SpokeFrom = 5.5;
    private const double SpokeTo = 11;
    private static readonly TimeSpan SpokeTime = TimeSpan.FromSeconds(1.0 / 12);

    private readonly TranslateTransform shift = new();

    // The finger last put down on the list at its top, and where.
    private int finger = -1;
    private Point start;

    // The finger pulling: from where its pull is measured, and whether it set a refresh off.
    private bool pulling;
    private double pullFrom;
    private bool refreshedThisPull;

    private bool refreshing;
    private double offset;

    private int slide;
    private double slideFrom;
    private double slideTo;
    private TimeSpan? slideStarted;

    private int spin;
    private TimeSpan spinNow;

    public PullToRefresh()
    {
        this.ClipToBounds = true;
        this.AddHandler(InputElement.PointerPressedEvent, this.OnPressed, RoutingStrategies.Tunnel);
        this.AddHandler(InputElement.PointerMovedEvent, this.OnMoved, RoutingStrategies.Tunnel);
        this.AddHandler(InputElement.PointerReleasedEvent, this.OnReleased, RoutingStrategies.Tunnel);
        this.PointerCaptureLost += this.OnCaptureLost;
    }

    // What a pull sets off; the spinner turns until it is done.
    public Func<Task>? Refresh { get; set; }

    // How long the list takes to glide to rest or back up, and the least time the spinner turns
    // - a refresh the server answers at once would otherwise only blink it. Zero in tests.
    public TimeSpan GlideTime { get; set; } = TimeSpan.FromMilliseconds(350);

    public TimeSpan ShortestSpin { get; set; } = TimeSpan.FromMilliseconds(600);

    // How far down the list is now.
    internal double Offset => this.offset;

    internal bool IsRefreshing => this.refreshing;

    // The moment the spinner was last turned to: it goes on for as long as the spinner turns.
    internal TimeSpan TurnedTo => this.spinNow;

    // How far down a finger `pulled` points pulls the list: as far at first, less and less after.
    internal double Stretched(double pulled) => this.Reach * (1 - (1 / ((pulled * PullToRefresh.Give / this.Reach) + 1)));

    private double Reach => Math.Max(this.Bounds.Height, 200);

    private bool ListAtTop => this.Child is not ScrollViewer list || list.Offset.Y <= 0.5;

    public override void Render(DrawingContext context)
    {
        base.Render(context);

        if (this.offset < 1 || !this.TryFindResource("Text_Muted_Fg", this.ActualThemeVariant, out object? found) || found is not IBrush brush)
            return;

        // In the middle of the gap, up to the rest's; pulled further, the gap grows below it.
        var middle = new Point(this.Bounds.Width / 2, Math.Min(this.offset, PullToRefresh.RestAt) / 2);
        double shown = Math.Clamp(this.offset / PullToRefresh.RestAt, 0, 1);
        int spokes = this.refreshing ? PullToRefresh.Spokes : (int)Math.Clamp(Math.Ceiling(this.offset / PullToRefresh.RefreshAt * PullToRefresh.Spokes), 0, PullToRefresh.Spokes);
        int head = (int)(this.spinNow / PullToRefresh.SpokeTime) % PullToRefresh.Spokes;
        var pen = new Pen(brush, 2.5, lineCap: PenLineCap.Round);

        for (int spoke = 0; spoke < spokes; spoke++)
        {
            // Clockwise from the top; turning, the head brightest and those behind it fading.
            double angle = (spoke * 2 * Math.PI / PullToRefresh.Spokes) - (Math.PI / 2);
            var direction = new Vector(Math.Cos(angle), Math.Sin(angle));
            double opacity = this.refreshing ? 1 - (((head - spoke + PullToRefresh.Spokes) % PullToRefresh.Spokes) * 0.7 / PullToRefresh.Spokes) : 1;

            using (context.PushOpacity(opacity * shown))
                context.DrawLine(pen, middle + (direction * PullToRefresh.SpokeFrom), middle + (direction * PullToRefresh.SpokeTo));
        }
    }

    protected override void OnPropertyChanged(AvaloniaPropertyChangedEventArgs change)
    {
        base.OnPropertyChanged(change);

        if (change.Property == Decorator.ChildProperty)
        {
            if (change.OldValue is Control old)
                old.RenderTransform = null;

            if (change.NewValue is Control list)
                list.RenderTransform = this.shift;
        }
    }

    // ###########################################################################################
    // TAKEN OFF THE SCREEN AND PUT ON IT AGAIN, as a page with another over it is, and as the whole app
    // is on an Android phone (App.ScreensOf). *** THE SPINNER STOOD STILL THEN, AND A LIST LEFT AS IT
    // GLID BACK UP STAYED PART WAY DOWN (code review, 2026-12-29) ***: both go on a frame at a time, and
    // a frame drawn while the page is on no screen asked for no other. So a glide is at its end as the
    // page goes, and the spinner turns again as it is back. A pull ends by itself: Avalonia takes the
    // finger from a control that leaves the screen (OnCaptureLost).
    // ###########################################################################################
    protected override void OnDetachedFromVisualTree(VisualTreeAttachmentEventArgs e)
    {
        base.OnDetachedFromVisualTree(e);
        this.slide++;
        this.SetOffset(this.RestingAt);
    }

    protected override void OnAttachedToVisualTree(VisualTreeAttachmentEventArgs e)
    {
        base.OnAttachedToVisualTree(e);

        if (this.refreshing)
            this.Spin();
    }

    // Where the list goes with no finger on it.
    private double RestingAt => this.refreshing ? PullToRefresh.RestAt : 0;

    private void OnPressed(object? sender, PointerPressedEventArgs e)
    {
        // A second finger mid-pull neither takes it over nor taps what is under it.
        if (this.pulling)
        {
            e.Handled = true;
            return;
        }

        // A list scrolled down is scrolled, by this finger.
        this.finger = this.ListAtTop ? e.Pointer.Id : -1;
        this.start = e.GetPosition(this);
    }

    private void OnMoved(object? sender, PointerEventArgs e)
    {
        if (e.Pointer.Id != this.finger)
            return;

        Point at = e.GetPosition(this);

        if (!this.pulling)
        {
            // More down than sideways: sideways, NavigationPage's swipe-back takes the finger.
            Vector moved = at - this.start;

            if (!this.ListAtTop || moved.Y < PullToRefresh.PullAfter || moved.Y < Math.Abs(moved.X))
                return;

            this.pulling = true;
            this.slide++;
            this.pullFrom = at.Y - this.Unstretched(this.offset);
            e.PreventGestureRecognition();
            e.Pointer.Capture(this);
        }

        e.Handled = true;
        this.SetOffset(this.Stretched(Math.Max(0, at.Y - this.pullFrom)));

        // One pull, one refresh at most: a pull past the mark while an earlier refresh still runs
        // starts none - not when that one ends either, the finger still down.
        if (!this.refreshedThisPull && this.offset >= PullToRefresh.RefreshAt)
        {
            this.refreshedThisPull = true;

            if (!this.refreshing)
            {
                TapFeedback.Give(this);
                _ = this.RefreshNowAsync();
            }
        }
    }

    private void OnReleased(object? sender, PointerReleasedEventArgs e)
    {
        if (e.Pointer.Id != this.finger)
            return;

        this.finger = -1;

        if (!this.pulling)
            return;

        e.Handled = true;
        this.EndPull();
        e.Pointer.Capture(null);
    }

    // A pull the system took the finger from ends as if it lifted.
    private void OnCaptureLost(object? sender, PointerCaptureLostEventArgs e)
    {
        if (!this.pulling || e.Pointer.Id != this.finger)
            return;

        this.finger = -1;
        this.EndPull();
    }

    private void EndPull()
    {
        this.pulling = false;
        this.refreshedThisPull = false;
        this.GlideTo(this.RestingAt);
    }

    private async Task RefreshNowAsync()
    {
        this.refreshing = true;
        long started = Stopwatch.GetTimestamp();
        this.Spin();

        try
        {
            if (this.Refresh is { } refresh)
                await refresh();
        }
        finally
        {
            TimeSpan left = this.ShortestSpin - Stopwatch.GetElapsedTime(started);

            if (left > TimeSpan.Zero)
                await Task.Delay(left);

            this.refreshing = false;
            this.spin++;

            if (!this.pulling)
                this.GlideTo(0);

            this.InvalidateVisual();
        }
    }

    // The finger's pull that has the list this far down - the rubber band undone.
    private double Unstretched(double down) =>
        down <= 0 ? 0 : this.Reach / PullToRefresh.Give * ((1 / (1 - Math.Min(down / this.Reach, 0.99))) - 1);

    private void SetOffset(double down)
    {
        this.offset = down;
        this.shift.Y = down;
        this.InvalidateVisual();
    }

    // ---- Gliding to rest or back up, a frame at a time ----

    private void GlideTo(double to)
    {
        int id = ++this.slide;
        (this.slideFrom, this.slideTo, this.slideStarted) = (this.offset, to, null);

        if (this.GlideTime <= TimeSpan.Zero || TopLevel.GetTopLevel(this) is not { } top || this.offset == to)
        {
            this.SetOffset(to);
            return;
        }

        top.RequestAnimationFrame(now => this.OnGlideFrame(id, now));
    }

    private void OnGlideFrame(int id, TimeSpan now)
    {
        if (id != this.slide)
            return;

        this.slideStarted ??= now;
        double done = Math.Clamp((now - this.slideStarted.Value) / this.GlideTime, 0, 1);

        // Fast at first, slowing into place.
        double eased = 1 - Math.Pow(1 - done, 3);
        this.SetOffset(this.slideFrom + ((this.slideTo - this.slideFrom) * eased));

        if (done < 1 && TopLevel.GetTopLevel(this) is { } top)
            top.RequestAnimationFrame(next => this.OnGlideFrame(id, next));
    }

    // ---- The spinner turning, a frame at a time, while the refresh runs ----

    private void Spin()
    {
        int id = ++this.spin;

        if (TopLevel.GetTopLevel(this) is { } top)
            top.RequestAnimationFrame(now => this.OnSpinFrame(id, now));
    }

    private void OnSpinFrame(int id, TimeSpan now)
    {
        if (id != this.spin)
            return;

        this.spinNow = now;
        this.InvalidateVisual();

        if (TopLevel.GetTopLevel(this) is { } top)
            top.RequestAnimationFrame(next => this.OnSpinFrame(id, next));
    }
}
