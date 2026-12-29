using Android.Content;
using Android.Content.Res;

namespace CRT.Mobile.Android;

// ###########################################################################################
// WHETHER THE PHONE IS IN DARK MODE (PhoneTheme), told of each turn by MainActivity.
//
// *** AVALONIA KNEW ONLY THE APP'S OWN MODE (code review, 2026-12-29). *** With Light or Dark
// chosen in Settings the app has that mode of its own (AndroidLaunchScreen), and Avalonia 12.2.1
// reads it at the start as the phone's, and again only when the phone itself turns. "System"
// chosen then gives the mode back to the phone, and Android tells the app's screen so
// (OnConfigurationChanged) - but not Avalonia: the app stayed dark on a light phone until it was
// started again.
//
// Read from the app, never from its screen: AppCompat, which Avalonia's screen is made of, keeps
// the screen's own answer as it was when the screen was made (seen on Android 16, 2026-12-29).
// ###########################################################################################
internal sealed class AndroidTheme(Context app)
{
    public bool? IsDark() => app.Resources?.Configuration is { } now
        ? (now.UiMode & UiMode.NightMask) == UiMode.NightYes
        : null;
}
