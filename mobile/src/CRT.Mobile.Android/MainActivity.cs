using Android.Content.PM;
using Android.Content.Res;
using Avalonia.Android;
using CRT.Mobile.Views;

namespace CRT.Mobile.Android;

// ###########################################################################################
// THE APP'S ONE SCREEN, which Avalonia draws the app in.
//
// Its Name is what a home screen's shortcut and "adb shell am start" know it by, so it never
// changes. SingleTask: the app opened again from its icon comes back as it was left, never a
// second copy of it. ConfigurationChanges: the phone turned, a tablet's window resized, light or
// dark mode, the text size, the language - Android would otherwise throw the screen away and make
// a new one at each, where Avalonia lays the app out again - all but for the text size, which
// neither Avalonia 12.2.1 nor the app reads: its text keeps its own sizes, as on the iPhone.
// ###########################################################################################
[Activity(
    Name = "dk.classic_repair_toolbox.crt.MainActivity",
    Theme = "@style/Crt",
    MainLauncher = true,
    LaunchMode = LaunchMode.SingleTask,
    ConfigurationChanges = ConfigChanges.Orientation | ConfigChanges.ScreenSize | ConfigChanges.SmallestScreenSize
        | ConfigChanges.ScreenLayout | ConfigChanges.Density | ConfigChanges.UiMode | ConfigChanges.FontScale
        | ConfigChanges.Locale | ConfigChanges.LayoutDirection
        | ConfigChanges.Keyboard | ConfigChanges.KeyboardHidden | ConfigChanges.Navigation)]
public class MainActivity : AvaloniaMainActivity
{
    protected override void OnCreate(Bundle? savedInstanceState)
    {
#if DEBUG
        // Views/StartShortcut's CRT_START, which on Android comes with the start itself, as nothing
        // can set an environment variable for an app there:
        //
        //   adb shell am start -S -n dk.classic_repair_toolbox.crt/.MainActivity --es CRT_START "'About'"
        if (this.Intent?.GetStringExtra("CRT_START") is { Length: > 0 } start)
            Environment.SetEnvironmentVariable("CRT_START", start);
#endif
        base.OnCreate(savedInstanceState);
        AndroidAutoLock.Screen = this;
        AndroidWindow.Screen = this;
    }

    protected override void OnResume()
    {
        base.OnResume();
        AndroidWindow.Paint();
        AndroidOpener.CameToScreen();
    }

    protected override void OnStop()
    {
        AndroidOpener.LeftScreen();
        base.OnStop();
    }

    // The phone turned light or dark, or gave its own mode back to the app (AndroidTheme).
    public override void OnConfigurationChanged(Configuration newConfig)
    {
        base.OnConfigurationChanged(newConfig);
        PhoneTheme.Turn();
    }

    protected override void OnDestroy()
    {
        if (AndroidAutoLock.Screen == this)
            AndroidAutoLock.Screen = null;

        if (AndroidWindow.Screen == this)
            AndroidWindow.Screen = null;

        base.OnDestroy();
    }
}
