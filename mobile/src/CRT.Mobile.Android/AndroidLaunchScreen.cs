using Android.Content;
using Android.Content.Res;
using CRT.Mobile.Logic;

namespace CRT.Mobile.Android;

// ###########################################################################################
// THE START SCREEN IN THE APP'S OWN THEME (Views/LaunchScreen). From Android 12 an app can tell
// the phone its own light or dark mode, which Android keeps and draws the start screen in -
// Resources/values and values-night have its two colors.
//
// Android 10 and 11 keep none for an app, so the theme is kept here, and the app's own start screen
// (AndroidStartScreen) is drawn in it. What comes before that, from the tap until the app runs, is
// Android's to draw, and is in the phone's mode there.
// ###########################################################################################
internal sealed class AndroidLaunchScreen(Context context)
{
    private const string ThemeKey = "theme";

    public void Follow(string theme)
    {
        string own = AppTheme.Normalize(theme);

        if (!OperatingSystem.IsAndroidVersionAtLeast(31))
        {
            AndroidLaunchScreen.KeptBy(context)?.Edit()?.PutString(AndroidLaunchScreen.ThemeKey, own)?.Apply();
            return;
        }

        if (context.GetSystemService(Context.UiModeService) is not UiModeManager modes)
            return;

        // For an app, "auto" is the phone's own mode.
        modes.SetApplicationNightMode((int)(own switch
        {
            AppTheme.Light => UiNightMode.No,
            AppTheme.Dark => UiNightMode.Yes,
            _ => UiNightMode.Auto,
        }));
    }

    // The app, in the light or dark mode its start screen is to be drawn in.
    public static Context InTheme(Context app)
    {
        if (OperatingSystem.IsAndroidVersionAtLeast(31) || app.Resources?.Configuration is not { } phones)
            return app;

        UiMode? mode = AndroidLaunchScreen.KeptBy(app)?.GetString(AndroidLaunchScreen.ThemeKey, null) switch
        {
            AppTheme.Light => UiMode.NightNo,
            AppTheme.Dark => UiMode.NightYes,
            _ => null,
        };

        if (mode is not { } night)
            return app;

        var own = new Configuration(phones);
        own.UiMode = (own.UiMode & ~UiMode.NightMask) | night;
        return app.CreateConfigurationContext(own) ?? app;
    }

    // Not the app's own settings.json: it is read with the app, which the start screen comes before.
    private static ISharedPreferences? KeptBy(Context app) => app.GetSharedPreferences("start_screen", FileCreationMode.Private);
}
