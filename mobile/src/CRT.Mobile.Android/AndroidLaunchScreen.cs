using Android.Content;
using CRT.Mobile.Logic;

namespace CRT.Mobile.Android;

// ###########################################################################################
// THE START SCREEN IN THE APP'S OWN THEME (Views/LaunchScreen). From Android 12 an app can tell
// the phone its own light or dark mode, which Android keeps and draws the start screen in -
// Resources/values and values-night have its two colors. Before that the start screen follows the
// phone's mode.
// ###########################################################################################
internal sealed class AndroidLaunchScreen(Context context)
{
    public void Follow(string theme)
    {
        if (!OperatingSystem.IsAndroidVersionAtLeast(31) || context.GetSystemService(Context.UiModeService) is not UiModeManager modes)
            return;

        // For an app, "auto" is the phone's own mode.
        modes.SetApplicationNightMode((int)(AppTheme.Normalize(theme) switch
        {
            AppTheme.Light => UiNightMode.No,
            AppTheme.Dark => UiNightMode.Yes,
            _ => UiNightMode.Auto,
        }));
    }
}
