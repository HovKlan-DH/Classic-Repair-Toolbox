namespace CRT.Mobile.Views;

// ###########################################################################################
// THE SCREEN THE PHONE SHOWS WHILE THE APP STARTS, made to follow the app's own theme rather than the
// phone's light or dark mode (owner request, 2026-12-17; Data/LaunchPictures has how). Told the
// theme when it is put on the app (MainView.ApplySettings: at the start and after every change
// in Settings) and when the app goes to the background, which is when iOS may have drawn its
// pictures anew. The iOS app sets Follow (IosLaunchScreen), and the Android app
// (AndroidLaunchScreen: Android 12 and later keep the theme once told); everywhere else - the desktop
// preview, the tests - it does nothing.
// ###########################################################################################
public static class LaunchScreen
{
    public static Action<string> Follow { get; set; } = _ => { };
}
