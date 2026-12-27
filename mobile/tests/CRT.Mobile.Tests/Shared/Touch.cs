using Avalonia;
using Avalonia.Controls;
using Avalonia.Headless;
using Avalonia.Threading;

namespace CRT.Mobile.Tests.Shared;

// ###########################################################################################
// Fingers on a window, as the phone reports them - through Avalonia's own touch device, so a
// test meets what the phone does: the finger goes to whatever is under it, the touch device
// counts a second touch close by in time and place as a double click, and a gesture recogniser
// that takes the finger (NavigationPage's swipe-back among them) gets the rest of it - its lift
// included, which nothing else then hears.
//
// *** RAISED ON THE CONTROL ITSELF, AS THIS ONCE DID, A SWIPE ON THE IMAGE VIEWER'S BAR PASSED
// HERE AND FAILED ON THE IPHONE (2026-12-11). *** The swipe-back took the finger, and the bar
// never heard it lift.
//
// Points are in the given control's own coordinates as it lay when the finger went down - a
// panel dragged up by its handle moves under the finger, and the finger does not move with it.
// ###########################################################################################
internal sealed class Touch(Window window)
{
    private readonly Dictionary<IHeadlessTouchPointer, Vector> origins = new(ReferenceEqualityComparer.Instance);

    // A finger put down. A frame is drawn first: the touch device finds what is under the finger
    // in the last frame drawn, and the headless platform draws none until asked.
    public IHeadlessTouchPointer Press(Control on, Point at)
    {
        for (int frame = 0; frame < 2; frame++)
        {
            AvaloniaHeadlessPlatform.ForceRenderTimerTick();
            Dispatcher.UIThread.RunJobs();
        }

        Vector origin = (on.TranslatePoint(default, window) ?? throw new InvalidOperationException($"The {on.GetType().Name} is not in the window.")) - default(Point);
        IHeadlessTouchPointer finger = window.TouchBegin(at + origin);
        this.origins[finger] = origin;
        return finger;
    }

    public void Move(Control on, IHeadlessTouchPointer finger, Point at) => window.TouchMove(finger, at + this.origins[finger]);

    public void Release(Control on, IHeadlessTouchPointer finger, Point at)
    {
        window.TouchEnd(finger, at + this.origins[finger]);
        this.origins.Remove(finger);
        Dispatcher.UIThread.RunJobs();
    }

    // A finger down and up in the middle of the control, and what it set off run.
    public void Tap(Control on)
    {
        var middle = new Point(on.Bounds.Width / 2, on.Bounds.Height / 2);
        this.Release(on, this.Press(on, middle), middle);
    }
}
