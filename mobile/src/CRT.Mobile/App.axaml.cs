using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.ApplicationLifetimes;
using Avalonia.Input;
using Avalonia.Markup.Xaml;
using Avalonia.Platform;
using CRT.Mobile.Data;
using CRT.Mobile.ViewModels;
using CRT.Mobile.Views;

namespace CRT.Mobile;

public partial class App : Application
{
    public override void Initialize()
    {
        AvaloniaXamlLoader.Load(this);
#if DEBUG
        // The developer tools (F12) - in the desktop preview only: on a phone they have no
        // window to open, and keep trying to reach one.
        if (OperatingSystem.IsMacOS() || OperatingSystem.IsWindows() || OperatingSystem.IsLinux())
            this.AttachDeveloperTools();
#endif
    }

    public override void OnFrameworkInitializationCompleted()
    {
        HttpClient http = App.CreateHttpClient();
        PhoneSettings settings = PhoneSettings.Load(Path.Combine(App.AppFolder(), "settings.json"));
        var data = new DataClient(http, DataTree.LiveRoot, App.CacheFolder())
        {
            UpdatesWait = () => settings.UpdatesOnWifiOnly && MobileData.InUse(),
        };
        string version = AboutViewModel.VersionOf(typeof(App).Assembly);
        var feedback = new FeedbackSender(http, FeedbackSender.LiveAddress, FeedbackSender.VersionLine(version), ThisDevice.Hardware, ThisDevice.Os);
        var usage = new UsageReporter(http, App.UsageServer(), Path.Combine(App.AppFolder(), "board-views.json"), settings, UsageMachine.Of(version));
        var main = new MainView(data, settings, feedback, usage);

        // What no saved board names any more goes, once the start's own work is done (CacheCleanup).
        _ = data.CleanUpSoon();

        // Back on the screen after the phone kept the app in the background: the list asked for
        // again (MainView.ReturnedToScreenAsync). On the Mac, the preview shown again after it was
        // hidden is the same.
        if (this.TryGetFeature(typeof(IActivatableLifetime)) is IActivatableLifetime lifetime)
        {
            lifetime.Activated += (_, e) =>
            {
                if (e.Kind == ActivationKind.Background)
                    _ = main.ReturnedToScreenAsync();
            };

            lifetime.Deactivated += (_, e) =>
            {
                if (e.Kind == ActivationKind.Background)
                    main.LeftScreen();
            };
        }

        switch (this.ApplicationLifetime)
        {
            // The desktop preview: a phone-sized window, for trying a change without the simulator.
            case IClassicDesktopStyleApplicationLifetime desktop:
                var window = new Window
                {
                    Title = "Classic Repair Toolbox - phone preview",
                    Width = 420,
                    Height = 860,
                    Icon = new WindowIcon(AssetLoader.Open(new Uri("avares://CRT.Mobile/Assets/CRT-icon-512.png"))),
                    Content = main,
                };
                App.GoBackOnEscape(window, main);
                desktop.MainWindow = window;
                break;

            // Android, which asks for the app again each time it makes a new screen for it.
            case IActivityApplicationLifetime activity:
                activity.MainViewFactory = App.ScreensOf(main);
                break;

            // iOS.
            case ISingleViewApplicationLifetime singleView:
                singleView.MainView = new PageNavigationHost { Page = main };
                break;
        }

        base.OnFrameworkInitializationCompleted();
    }

    // ###########################################################################################
    // THE APP PUT ON A NEW SCREEN, AS IT WAS LEFT. Android may throw an app's screen (its activity)
    // away to make room while the app itself runs on, and makes a new one as the app is opened again.
    // (The back button did it too, until it was made to put the app aside: MainActivity.PutAside,
    // 2026-12-30 - which stops nothing of Android's own doing.) The same MainView goes on it, on the
    // page it was on, in a frame of its own: *** AVALONIA'S FRAME, USED AGAIN, CAME BACK EMPTY ***
    // (12.2.1's PageNavigationHost, taken off one screen and put on the next, no longer shows its
    // page; seen in the emulator, 2026-12-29).
    //
    // It is also back on the screen, which nothing else says then: Avalonia starts to listen to a
    // new activity only after it has come to the screen, so Activated is not raised for it, and the
    // hardware list stayed as it was left, a day old or more (code review, 2026-12-29).
    // ###########################################################################################
    internal static Func<Control> ScreensOf(MainView main)
    {
        PageNavigationHost? last = null;

        return () =>
        {
            if (last is null)
                return last = new PageNavigationHost { Page = main };

            last.Page = null;
            _ = main.ReturnedToScreenAsync();
            return last = new PageNavigationHost { Page = main };
        };
    }

    // ###########################################################################################
    // ESCAPE GOES BACK in the desktop preview (code review, 2026-12-15): a window made wider than
    // high turns the schematic sideways, without its bar and back arrow (SchematicPage.FitTo),
    // and the way back left there - a finger's swipe from the left edge - is one Avalonia's
    // swipe-back takes from a touch only, never from a mouse. A question open (AlertPopup) is
    // answered Cancel instead, as a desktop's dialog is, and in a text box (the feedback) Escape
    // leaves nothing.
    // ###########################################################################################
    internal static void GoBackOnEscape(Window window, MainView main) =>
        window.KeyDown += (_, e) =>
        {
            if (e.Key != Key.Escape)
                return;

            if (main.OpenQuestion is { } question)
            {
                e.Handled = true;
                question.Cancel();
                return;
            }

            if (e.Source is TextBox || !main.CanGoBack)
                return;

            e.Handled = true;
            _ = main.PopAsync();
        };

    private static HttpClient CreateHttpClient()
    {
        HttpClient http = PlatformHttp.Handler is { } handler ? new HttpClient(handler()) : new HttpClient();
        http.Timeout = TimeSpan.FromSeconds(60);
        http.DefaultRequestHeaders.UserAgent.ParseAdd("CRT-Mobile");
        return http;
    }

    // The phone's cache folder (iOS: Library/Caches; Android: the app's own, PlatformFolders;
    // macOS: ~/Library/Caches). Everything in it can be downloaded again, so the system may empty
    // it when the phone runs out of space.
    // Where the system names no cache folder (Linux), a folder of its own inside the app's -
    // never the app's folder itself, which "Delete downloaded data" would then empty of the
    // settings and the board views waiting to be sent.
    private static string CacheFolder()
    {
        string? cache = PlatformFolders.Cache ?? Environment.GetFolderPath(Environment.SpecialFolder.InternetCache);

        return string.IsNullOrEmpty(cache)
            ? Path.Combine(App.AppFolder(), "Cache")
            : Path.Combine(cache, "CRT-Mobile");
    }

    // Usage statistics are sent from a phone's Release build only: the desktop preview and the
    // simulator's Debug builds are the developer trying things, and would be counted as use. The
    // developer's own Release build on the iPhone (bundle id ".dev") sends like any other, on
    // purpose (owner decision, 2026-12-12: "Dev build should send for me to test/check this").
    private static Uri? UsageServer()
    {
#if DEBUG
        return null;
#else
        return OperatingSystem.IsIOS() || OperatingSystem.IsAndroid() ? UsageContract.LiveServer : null;
#endif
    }

    // What the phone remembers (PhoneSettings) and the board views waiting to be sent
    // (UsageReporter) - in the app's own folder, which the system never empties: Library/
    // Application Support on iOS, ~/Library/Application Support on the Mac. .NET names no folder
    // for it on iOS - its LocalApplicationData there is Documents, which Apple keeps for what the
    // person using the app makes - so it is found from Library ("Resources").
    private static string AppFolder()
    {
        string root = OperatingSystem.IsIOS()
            ? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Resources), "Application Support")
            : Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);

        if (string.IsNullOrEmpty(root))
            root = Path.GetTempPath();

        return Path.Combine(root, "CRT-Mobile");
    }
}
