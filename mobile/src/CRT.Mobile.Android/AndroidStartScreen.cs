using Android.Content.Res;
using Android.Graphics;
using Android.OS;
using Android.Views;
using CRT.Mobile.Logic;

namespace CRT.Mobile.Android;

// ###########################################################################################
// THE START SCREEN, the iPhone's (Resources/layout/start_screen.xml): the app's icon, "Classic Repair
// Toolbox" and the version, until the first page is there (owner request, 2026-12-30: "launching the
// app does not show the "Classic Repair Toolbox" and version number, like it does on iPhone").
//
// iOS draws such a screen by itself, from a file, before the app runs. Android does not - from Android
// 12 it takes one picture and no text - and the app's own window comes too late for it: *** AVALONIA
// AND THE FIRST PAGE ARE MADE BEFORE THAT WINDOW'S FIRST FRAME *** - 2 to 3 seconds on a Galaxy A17.
// So it is a window of its own over the app's, made and drawn by a thread of its own, while the app is
// made on the phone's main one - each time Android makes the app's screen, from its icon or by itself:
// a screen of its own for it, opened by the icon first, was tried and left out, as Android goes
// straight to the app where it ended it in the background, and all was white for those seconds.
//
// *** IT STAYS UNTIL THE APP HAS DRAWN, or the screen is black for 0.2 seconds as the app opens, in the
// light theme too (filmed on a Galaxy A17, 2026-12-30). *** Avalonia draws on a surface of its own,
// behind a hole in the app's window, which Android shows as soon as it is there.
//
// *** AND IT IS TWO WINDOWS, one under the app's and one over it (2026-12-30). *** Android 12 and later
// lay a window of their own over an app that starts, and Samsung's (One UI 8.5) takes it away only for a
// window of the kind the app's own is, BaseApplication: with the one over the app alone, all was white
// until the app's own came. The app's comes later, so it lies over the first of the two.
// ###########################################################################################
internal sealed class AndroidStartScreen : Java.Lang.Object, PixelCopy.IOnPixelCopyFinishedListener
{
    // How long it takes to fade into the first page: iOS's own, filmed (2026-12-30).
    private const long FadeMilliseconds = 250;

    // Longer than the app takes to draw once it has its surface, on any phone: should a phone never
    // say that it has, the start screen still goes.
    private const long MostMilliseconds = 3000;

    private const int FrameMilliseconds = 16;

    // What the time between two looks counts for at the most, the main thread being busy (LookingTime).
    private const long BetweenLooksMilliseconds = 100;

    // The longest the app's screen waits, as it goes, for the start screen to be gone: a few
    // milliseconds, unless the start screen is only just being made.
    private const long CloseMilliseconds = 500;

    private readonly Activity activity;
    private readonly HandlerThread thread = new("CRT start screen");
    private readonly Handler own;

    // The own thread's alone: the one under the app's window, then the one over it.
    private readonly List<View> screens = [];

    // The main thread's alone.
    private readonly Bitmap pixel = Bitmap.CreateBitmap(1, 1, Bitmap.Config.Argb8888!)!;
    private readonly Handler main = new(Looper.MainLooper!);
    private readonly Java.Lang.Runnable look;
    private bool looks;
    private bool left;
    private readonly LookingTime looking = new(AndroidStartScreen.MostMilliseconds, AndroidStartScreen.BetweenLooksMilliseconds);

    private AndroidStartScreen(Activity activity)
    {
        this.activity = activity;
        this.look = new Java.Lang.Runnable(this.Look);
        this.thread.Start();
        this.own = new Handler(this.thread.Looper!);
        this.own.Post(this.Draw);
    }

    public static AndroidStartScreen Show(Activity activity) => new(activity);

    // Away once the app has drawn its first frame - told by the main thread, with the app's window made,
    // each time the app comes to the screen.
    public void HideWhenDrawn()
    {
        this.looks = !this.left;
        this.LookIn(0);
    }

    // The app has left the screen, where it draws nothing: looked for on, it woke the phone 60 times a
    // second for as long as it was away. The time it was away does not count (Look).
    public void StopLooking()
    {
        this.looks = false;
        this.looking.StartOver();
        this.main.RemoveCallbacks(this.look);
    }

    // Away at once: the app's screen goes. Waited for, as Android takes what windows are left the moment
    // the app's screen is gone, on this thread, and they are the other's.
    public void Close()
    {
        this.StopLooking();
        this.left = true;

        if (this.thread.IsAlive && this.own.Post(this.Remove))
            this.thread.Join(AndroidStartScreen.CloseMilliseconds);
    }

    private void Draw()
    {
        if (this.activity.IsFinishing || this.activity.WindowManager is not { } windows)
            return;

        // Not the activity's own inflater, which the main thread is setting up meanwhile.
        var themed = new ContextThemeWrapper(AndroidLaunchScreen.InTheme(this.activity.ApplicationContext!), Resource.Style.Crt);
        string? version = themed.PackageManager?.GetPackageInfo(themed.PackageName!, 0)?.VersionName;
        bool light = themed.Resources!.GetBoolean(Resource.Boolean.start_is_light);

        try
        {
            foreach (WindowManagerTypes kind in new[] { WindowManagerTypes.BaseApplication, WindowManagerTypes.Application })
            {
                View screen = LayoutInflater.From(themed)!.Inflate(Resource.Layout.start_screen, null)!;
                screen.FindViewById<TextView>(Resource.Id.start_version_number)!.Text = version;
                windows.AddView(screen, AndroidStartScreen.WholeScreen(kind));
                AndroidStartScreen.PaintSigns(screen, light);
                this.screens.Add(screen);
            }
        }
        catch (WindowManagerBadTokenException)
        {
            // The app's screen went meanwhile, on the main thread: nothing to lie over.
        }
    }

    // Over the whole screen, the phone's own bars too, and nothing to a finger or a key.
    private static WindowManagerLayoutParams WholeScreen(WindowManagerTypes kind)
    {
        var place = new WindowManagerLayoutParams(
            ViewGroup.LayoutParams.MatchParent,
            ViewGroup.LayoutParams.MatchParent,
            kind,
            WindowManagerFlags.NotFocusable | WindowManagerFlags.NotTouchable | WindowManagerFlags.LayoutInScreen
                | WindowManagerFlags.LayoutInsetDecor | WindowManagerFlags.DrawsSystemBarBackgrounds | WindowManagerFlags.HardwareAccelerated,
            Format.Translucent)
        {
            Title = "CRT start screen",
            LayoutInDisplayCutoutMode = OperatingSystem.IsAndroidVersionAtLeast(30) ? LayoutInDisplayCutoutMode.Always : LayoutInDisplayCutoutMode.ShortEdges,
        };

        if (OperatingSystem.IsAndroidVersionAtLeast(30))
            place.FitInsetsTypes = 0;

        return place;
    }

    // The clock, the battery and the three buttons, dark on a light ground.
    private static void PaintSigns(View screen, bool light)
    {
        if (OperatingSystem.IsAndroidVersionAtLeast(30))
        {
            const int Signs = (int)(WindowInsetsControllerAppearance.LightStatusBars | WindowInsetsControllerAppearance.LightNavigationBars);
            screen.WindowInsetsController?.SetSystemBarsAppearance(light ? Signs : 0, Signs);
            return;
        }

        screen.SystemUiFlags = SystemUiFlags.LayoutStable | SystemUiFlags.LayoutFullscreen | SystemUiFlags.LayoutHideNavigation
            | (light ? SystemUiFlags.LightStatusBar | SystemUiFlags.LightNavigationBar : 0);
    }

    // ###########################################################################################
    // Asks Android for one pixel of the app's surface, frame after frame: it has none to give until the
    // app has drawn there. The time counts from when there is a surface, so a phone put away while the
    // app starts finds the start screen, not a black one, as it is taken up again.
    // ###########################################################################################
    private void Look()
    {
        if (this.activity.Window?.DecorView is not { } window)
            return;

        if (AndroidStartScreen.SurfaceIn(window) is not { Holder.Surface.IsValid: true } surface)
        {
            this.looking.StartOver();
            this.LookIn(AndroidStartScreen.FrameMilliseconds);
            return;
        }

        if (this.looking.IsOver(System.Environment.TickCount64))
            this.Leave();
        else
            PixelCopy.Request(surface, this.pixel, this, this.main);
    }

    // One look waits at a time: the answer to one asked for before the app left the screen may come after
    // it is back, with the next already waiting.
    private void LookIn(int milliseconds)
    {
        this.main.RemoveCallbacks(this.look);

        if (this.looks)
            this.main.PostDelayed(this.look, milliseconds);
    }

    public void OnPixelCopyFinished(int copyResult)
    {
        if (copyResult == (int)PixelCopyResult.Success)
            this.Leave();
        else
            this.LookIn(AndroidStartScreen.FrameMilliseconds);
    }

    // Android is told too, which takes the start screen for the app's first frame ("Displayed" in its
    // log): "Fully drawn" is how long a start takes, there and in Google Play's own numbers.
    private void Leave()
    {
        if (this.left)
            return;

        this.left = true;
        this.StopLooking();
        this.activity.ReportFullyDrawn();
        this.own.Post(this.Fade);
    }

    private void Fade()
    {
        if (this.screens.Count == 0)
            this.Remove();
        else
            this.screens[^1].Animate()!.Alpha(0)!.SetDuration(AndroidStartScreen.FadeMilliseconds)!.WithEndAction(new Java.Lang.Runnable(this.Remove));
    }

    private void Remove()
    {
        foreach (View screen in this.screens)
            this.activity.WindowManager?.RemoveViewImmediate(screen);

        this.screens.Clear();
        this.thread.QuitSafely();
    }

    private static SurfaceView? SurfaceIn(View view)
    {
        if (view is SurfaceView surface)
            return surface;

        if (view is ViewGroup group)
        {
            for (int i = 0; i < group.ChildCount; i++)
            {
                if (group.GetChildAt(i) is { } child && AndroidStartScreen.SurfaceIn(child) is { } found)
                    return found;
            }
        }

        return null;
    }
}
