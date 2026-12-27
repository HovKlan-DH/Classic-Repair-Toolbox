using UIKit;

namespace CRT.Mobile.iOS;

// ###########################################################################################
// THE PHONE'S AUTO-LOCK PAUSED (AutoLock, MainView's "Keep screen on"): UIKit's idle timer, off
// while the app asks. What was asked last is kept, to be said again once one of iOS's own screens
// over the app has closed (IosOpener's Quick Look) - AVKit's player, which shows a video there,
// sets the idle timer back as it closes (code review, 2026-12-15).
// ###########################################################################################
internal static class IosAutoLock
{
    private static bool paused;

    public static void Pause(bool paused)
    {
        IosAutoLock.paused = paused;
        UIApplication.SharedApplication.IdleTimerDisabled = paused;
    }

    public static void Again() => UIApplication.SharedApplication.IdleTimerDisabled = IosAutoLock.paused;
}
