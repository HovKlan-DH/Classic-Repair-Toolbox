using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Interactivity;

namespace CRT.Mobile.Views;

// ###########################################################################################
// A picture full screen, with what it shows under it. A finger swiped sideways across the bar
// under the picture goes to the picture after or before, as one swiped across the picture does -
// the picture follows the finger and slides on (ZoomImage.FollowSwipe, FinishSwipe) - so the
// Previous and Next buttons are there, but not needed (owner request, 2026-12-11). MainView
// turns the pages' own swipe-back off while this page is shown, or it would take the finger.
//
// Caught on their way down to what the finger is on (tunnelling), before the buttons, the
// notes' scrolling and their text selection see them. A finger is a swipe once it has gone
// further sideways than up or down - from then on nothing under it hears it, and a swipe that
// ends on the button it began on does not click it.
// ###########################################################################################
public partial class ImageViewerPage : ContentPage
{
    // How far a finger goes sideways before it swipes, in points.
    private const double SwipeAfter = 10;

    // The finger last put down on the bar, where, and whether it is swiping.
    private int finger = -1;
    private Point start;
    private bool swiping;

    public ImageViewerPage()
    {
        this.InitializeComponent();

        this.InfoBar.AddHandler(InputElement.PointerPressedEvent, this.OnBarPressed, RoutingStrategies.Tunnel);
        this.InfoBar.AddHandler(InputElement.PointerMovedEvent, this.OnBarMoved, RoutingStrategies.Tunnel);
        this.InfoBar.AddHandler(InputElement.PointerReleasedEvent, this.OnBarReleased, RoutingStrategies.Tunnel);
        this.InfoBar.PointerCaptureLost += this.OnBarCaptureLost;
    }

    private void OnBarPressed(object? sender, PointerPressedEventArgs e)
    {
        // A second finger put down mid-swipe neither takes the swipe over - the first finger's
        // lift would be ignored, and the picture left pushed aside - nor presses what is under it.
        // Only a swiping finger keeps it: it holds the bar's capture, so losing it is heard here.
        if (this.swiping)
        {
            e.Handled = true;
            return;
        }

        this.finger = e.Pointer.Id;
        this.start = e.GetPosition(this);
        this.swiping = false;
    }

    private void OnBarMoved(object? sender, PointerEventArgs e)
    {
        if (e.Pointer.Id != this.finger)
            return;

        Vector moved = e.GetPosition(this) - this.start;

        if (!this.swiping && Math.Abs(moved.X) > ImageViewerPage.SwipeAfter && Math.Abs(moved.X) > Math.Abs(moved.Y))
        {
            this.swiping = true;
            e.PreventGestureRecognition();

            // The bar's from now on, so a touch the system cancels (Notification Center, a call)
            // is said here, as its capture lost - which is said only to the control holding it.
            e.Pointer.Capture(this.InfoBar);
        }

        if (!this.swiping)
            return;

        e.Handled = true;
        this.Picture.FollowSwipe(moved.X);
    }

    private void OnBarReleased(object? sender, PointerReleasedEventArgs e)
    {
        if (e.Pointer.Id != this.finger)
            return;

        this.finger = -1;

        if (!this.swiping)
            return;

        this.swiping = false;
        e.Handled = true;
        this.Picture.FinishSwipe(e.GetPosition(this) - this.start);
    }

    // A swipe the system took the finger from: the picture slides back, rather than staying
    // pushed aside. A finger lifting has ended its swipe already.
    private void OnBarCaptureLost(object? sender, PointerCaptureLostEventArgs e)
    {
        if (e.Pointer.Id != this.finger || !this.swiping)
            return;

        this.finger = -1;
        this.swiping = false;
        this.Picture.FinishSwipe(default);
    }
}
