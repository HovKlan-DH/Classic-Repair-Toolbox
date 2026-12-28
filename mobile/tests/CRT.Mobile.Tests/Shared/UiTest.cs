using Avalonia;
using Avalonia.Controls;
using Avalonia.Headless;
using Avalonia.Markup.Xaml.Styling;
using Avalonia.Threading;

[assembly: AvaloniaTestApplication(typeof(CRT.Mobile.Tests.Shared.UiTest))]

// One Application for the whole assembly. Avalonia's default rebuilds it, and its dispatcher,
// before every test, which the desktop CRT found to fail at random (its TestAppBuilder.cs).
[assembly: AvaloniaTestIsolation(AvaloniaTestIsolationLevel.PerAssembly)]

namespace CRT.Mobile.Tests.Shared;

// ###########################################################################################
// Runs a test body on Avalonia's UI thread, on its headless platform - as the desktop CRT's
// UI tests do, through the session itself rather than Avalonia's xunit adapter.
//
// The app here is a bare one with the real app's colours and styles (src/CRT.Mobile/Themes/),
// not CRT.Mobile.App: that one starts the developer tools in Debug builds, and its start-up
// reaches the live server. The colours are not only looks: with a page's DynamicResource
// colours missing, a tap on the image viewer's bar landed on the page behind it instead
// (found 2026-12-11).
// ###########################################################################################
public static class UiTest
{
    private static readonly HeadlessUnitTestSession Session =
        HeadlessUnitTestSession.GetOrStartForAssembly(typeof(UiTest).Assembly);

    public static void Run(Action body)
    {
        UiTest.Session.Dispatch(body, CancellationToken.None).GetAwaiter().GetResult();
    }

    // For a test off the UI thread that still needs Avalonia's platform, such as a view model
    // decoding a picture into a Bitmap. The platform starts with the first UI test, so without
    // this such a test passed only when a UI test had run before it (found 2026-12-14).
    public static void StartPlatform()
    {
        UiTest.Run(static () => { });
    }

    // Until it holds, with the dispatcher running - what the (fake) server sends comes back to
    // the UI thread through it.
    public static void WaitFor(Func<bool> condition)
    {
        var clock = System.Diagnostics.Stopwatch.StartNew();

        while (!condition())
        {
            Assert.True(clock.Elapsed < TimeSpan.FromSeconds(10), "Waited 10 seconds.");
            Thread.Sleep(10);
            Dispatcher.UIThread.RunJobs();
        }
    }

    // Time passing as on the phone: the screen drawn at about 60 frames a second, which a glide,
    // a fade or a scroll's coasting needs to go on. Counted from a frame, as a glide counts, to one
    // drawn once the time is up: a slow machine draws few, and with the last of them before the end
    // a slide was still on its way after twice its time (2026-12-28).
    public static void Pass(TimeSpan time)
    {
        UiTest.Frame();
        UiTest.Frame();
        var clock = System.Diagnostics.Stopwatch.StartNew();
        bool isUp;

        do
        {
            Thread.Sleep(16);
            isUp = clock.Elapsed >= time;
            UiTest.Frame();
        }
        while (!isUp);
    }

    // Frames drawn one after another until it holds: a glide or a fade met on its way, however slow
    // the machine - looked at a set time after its start, it had not begun there, or was over.
    public static void DrawUntil(Func<bool> condition)
    {
        var clock = System.Diagnostics.Stopwatch.StartNew();

        while (!condition())
        {
            Assert.True(clock.Elapsed < TimeSpan.FromSeconds(10), "Drew for 10 seconds.");
            UiTest.Frame();
        }
    }

    // A frame drawn, and what it set off run.
    private static void Frame()
    {
        AvaloniaHeadlessPlatform.ForceRenderTimerTick();
        Dispatcher.UIThread.RunJobs();
    }

    // A page shown as the app shows it: pushed on a NavigationPage (with its swipe-back), in a
    // phone-sized window, laid out. Close the window when done.
    public static Window ShowInPages(Page page)
    {
        var pages = new NavigationPage();
        var window = new Window { Width = 400, Height = 800, Content = pages };
        window.Show();
        _ = pages.PushAsync(page, transition: null);
        Dispatcher.UIThread.RunJobs();
        return window;
    }

    // Found by AvaloniaTestApplication, by name.
    public static AppBuilder BuildAvaloniaApp()
    {
        // The debug start shortcut (StartShortcut) is the developer's, for the preview: exported
        // for it, it sent every MainView a test starts off to another page.
        Environment.SetEnvironmentVariable("CRT_START", null);

        return AppBuilder.Configure<TestApp>()
            .UseHeadless(new AvaloniaHeadlessPlatformOptions { UseHeadlessDrawing = true });
    }

    private sealed class TestApp : Application
    {
        private static readonly Uri Themes = new("avares://CRT.Mobile/Themes/");

        public override void Initialize()
        {
            this.Resources.MergedDictionaries.Add(new ResourceInclude(TestApp.Themes) { Source = new Uri(TestApp.Themes, "Resources.axaml") });
            this.Styles.Add(new StyleInclude(TestApp.Themes) { Source = new Uri(TestApp.Themes, "Styles.axaml") });
        }
    }
}
