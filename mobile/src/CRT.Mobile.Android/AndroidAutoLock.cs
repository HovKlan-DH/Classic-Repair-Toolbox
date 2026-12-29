using Android.Views;

namespace CRT.Mobile.Android;

// ###########################################################################################
// THE PHONE KEPT FROM TURNING ITS SCREEN OFF (AutoLock, MainView's "Keep screen on"): a flag on
// the app's window, which Android heeds only while the window is on the screen. The window goes
// with its activity, so what was asked last is said again to a new one.
// ###########################################################################################
internal static class AndroidAutoLock
{
    private static bool paused;
    private static Activity? screen;

    public static Activity? Screen
    {
        get => AndroidAutoLock.screen;
        set
        {
            AndroidAutoLock.screen = value;
            AndroidAutoLock.Tell();
        }
    }

    public static void Pause(bool paused)
    {
        AndroidAutoLock.paused = paused;
        AndroidAutoLock.Tell();
    }

    private static void Tell()
    {
        if (AndroidAutoLock.paused)
            AndroidAutoLock.screen?.Window?.AddFlags(WindowManagerFlags.KeepScreenOn);
        else
            AndroidAutoLock.screen?.Window?.ClearFlags(WindowManagerFlags.KeepScreenOn);
    }
}
