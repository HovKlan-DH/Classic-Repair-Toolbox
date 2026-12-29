namespace CRT.Mobile.Views;

// ###########################################################################################
// THE PHONE'S AUTO-LOCK, PAUSED while a schematic is open with "Keep screen on" (MainView). The
// iOS app sets Pause to UIKit's idle timer (IosAutoLock, UIApplication.IdleTimerDisabled), which
// iOS heeds only while the app is on the screen - the app sent to the background, the phone
// locks as it always does. The Android app sets it to a flag on its window (AndroidAutoLock), with
// the same rule. Everywhere else - the desktop preview, the tests - it does nothing.
// ###########################################################################################
public static class AutoLock
{
    public static Action<bool> Pause { get; set; } = _ => { };
}
