using Android.Content.PM;
using Android.Content.Res;
using AndroidX.Activity;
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
    private AndroidStartScreen? startScreen;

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
        // The start screen first, and then the app: what follows takes 1 to 2 seconds of this thread.
        this.startScreen = AndroidStartScreen.Show(this);
        ((MainApplication)this.Application!).MakeReady();
        base.OnCreate(savedInstanceState);
        this.OnBackPressedDispatcher.AddCallback(new PutAside(this));
        AndroidAutoLock.Screen = this;
        AndroidWindow.Screen = this;
    }

    protected override void OnStart()
    {
        base.OnStart();
        this.startScreen?.HideWhenDrawn();
    }

    protected override void OnResume()
    {
        base.OnResume();
        AndroidWindow.Paint();
        AndroidOpener.CameToScreen();
    }

    protected override void OnStop()
    {
        this.startScreen?.StopLooking();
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
        this.startScreen?.Close();

        if (AndroidAutoLock.Screen == this)
            AndroidAutoLock.Screen = null;

        if (AndroidWindow.Screen == this)
            AndroidWindow.Screen = null;

        base.OnDestroy();
    }

    // ###########################################################################################
    // BACK ON THE FIRST PAGE puts the app aside, as the home button does, and it comes back as it was.
    // Left to Android the screen is thrown away, and the app starts anew (seen on Android 10 and 16 and
    // on One UI 8.5, 2026-12-30). Asked last, as it was added before Avalonia's own: only what no page
    // took for itself gets here.
    // ###########################################################################################
    private sealed class PutAside(Activity screen) : OnBackPressedCallback(true)
    {
        public override void HandleOnBackPressed() => screen.MoveTaskToBack(true);
    }
}
