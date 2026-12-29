using System.Runtime.Versioning;
using Android.Graphics.Drawables;
using Android.Views;
using AndroidColor = Android.Graphics.Color;
using Insets = Android.Graphics.Insets;

namespace CRT.Mobile.Android;

// ###########################################################################################
// THE PHONE'S OWN BARS IN THE APP'S THEME (Views/WindowGround). The app is drawn behind them, the
// status bar clear over it, and the bar with the three buttons a veil of the app's ground, so the
// buttons can be told from a schematic behind them - what Android 15 and later make of the window's
// background when asked (NavigationBarContrastEnforced), and what is set by hand for those before.
// A phone gone back on with a swipe has no buttons, only a thin line, and gets no veil: it lay over
// the foot of a schematic turned sideways (code review, 2026-12-29).
//
// *** SAID AGAIN EACH TIME THE THEME TURNS (2026-12-29). *** Android reads the window's colors as
// it makes the screen, never again, and Avalonia 12.2.1 leaves them: a phone turned from light to
// dark with the app open - by itself, in the evening - kept a white bar with white buttons on it
// (seen on Android 10 and, with three buttons, on Android 15).
//
// The window goes with its activity, so what was told last is said again to a new one - and each time
// the app comes back to the screen, as the phone may have been given buttons meanwhile. Posted, as
// Avalonia sets the bars its own way while it puts the app on the screen.
// ###########################################################################################
internal static class AndroidWindow
{
    // How much of the veil's color covers what is behind the buttons: Android 15's own share, 80%.
    private const int VeilAlpha = 204;

    private static AndroidColor? ground;
    private static Activity? screen;

    public static Activity? Screen
    {
        get => AndroidWindow.screen;
        set
        {
            AndroidWindow.screen = value;

            if (OperatingSystem.IsAndroidVersionAtLeast(35) && value?.Window is { } window)
                window.DecorView.ViewTreeObserver?.AddOnPreDrawListener(new VeilKept(window));

            AndroidWindow.Paint();
        }
    }

    public static void Follow(Avalonia.Media.Color ground)
    {
        AndroidWindow.ground = AndroidColor.Rgb(ground.R, ground.G, ground.B);
        AndroidWindow.Paint();
    }

    // The vibration of a tap (TapFeedback.Vibrate), the one Avalonia itself gives a click.
    public static void Vibrate() => AndroidWindow.screen?.Window?.DecorView.PerformHapticFeedback(FeedbackConstants.ContextClick);

    public static void Paint()
    {
        if (AndroidWindow.ground is not { } color || AndroidWindow.screen?.Window is not { } window)
            return;

        window.DecorView.Post(() =>
        {
            window.SetBackgroundDrawable(new ColorDrawable(color));

            if (OperatingSystem.IsAndroidVersionAtLeast(35))
                return;

            window.ClearFlags(WindowManagerFlags.TranslucentStatus | WindowManagerFlags.TranslucentNavigation);
            window.AddFlags(WindowManagerFlags.DrawsSystemBarBackgrounds);
            window.SetStatusBarColor(AndroidColor.Transparent);
            window.SetNavigationBarColor(AndroidWindow.HasButtons(window)
                ? AndroidColor.Argb(AndroidWindow.VeilAlpha, color.R, color.G, color.B)
                : AndroidColor.Transparent);
        });
    }

    // Whether the phone's own bar - at the foot, or at a side when it is turned - takes taps: three
    // buttons do, the swipes' thin line does not.
    private static bool HasButtons(Window window)
    {
        if (window.DecorView.RootWindowInsets is not { } insets)
            return false;

        Insets tapped = OperatingSystem.IsAndroidVersionAtLeast(30)
            ? insets.GetInsets(WindowInsets.Type.TappableElement())
            : insets.TappableElementInsets;

        return tapped.Bottom > 0 || tapped.Left > 0 || tapped.Right > 0;
    }

    // ###########################################################################################
    // *** THE BUTTONS WERE WHITE ON A WHITE SCHEMATIC ON ANDROID 16 (code review, 2026-12-29). ***
    // Avalonia 12.2.1 turns the veil off there each time its surface comes to the screen - after
    // the app was made, and again after it was away - and says nothing as it does. So it is looked
    // at before Android draws the window anew, which turning it off makes it do. Drawing the app
    // itself does not come this way, and with no buttons Android draws no veil.
    // ###########################################################################################
    [SupportedOSPlatform("android35.0")]
    private sealed class VeilKept(Window window) : Java.Lang.Object, ViewTreeObserver.IOnPreDrawListener
    {
        public bool OnPreDraw()
        {
            if (!window.NavigationBarContrastEnforced)
                window.NavigationBarContrastEnforced = true;

            return true;
        }
    }
}
