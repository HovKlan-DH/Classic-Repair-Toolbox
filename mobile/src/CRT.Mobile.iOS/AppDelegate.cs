using Avalonia;
using Avalonia.iOS;
using CRT.Mobile.Data;
using CRT.Mobile.Views;
using Foundation;
using UIKit;
#if DEBUG
using Avalonia.Threading;
#endif

namespace CRT.Mobile.iOS;

// iOS starts the app through its application delegate; Avalonia's starts CRT.Mobile's App.
[Register("AppDelegate")]
#pragma warning disable CA1711 // "Delegate" is the name iOS gives it.
public partial class AppDelegate : AvaloniaAppDelegate<App>
#pragma warning restore CA1711
{
    protected override AppBuilder CustomizeAppBuilder(AppBuilder builder)
    {
        PlatformOpener.Current = new IosOpener();
        WindowControls.Width = IosWindowControls.Width;
        StatusBar.KeepBelow = IosStatusBar.KeepBelow;
        IosNetwork.Start();
        PlatformHttp.Handler = IosHttp.Create;
        AutoLock.Pause = IosAutoLock.Pause;
        IosDevice.Tell();
        LaunchScreen.Follow = IosLaunchScreen.Follow;
        builder = base.CustomizeAppBuilder(builder).WithInterFont();
#if DEBUG
        builder = builder.AfterSetup(_ => AppDelegate.TurnToLandscapeIfAsked());
#endif
        return builder;
    }

#if DEBUG
    // ###########################################################################################
    // CRT_LANDSCAPE set (Debug builds only) turns the app to landscape a second after it starts -
    // the simulator has no command to turn the phone, and Xcode 27 no Simulator.app with a menu
    // for it. iOS turns the app itself, safe areas and all, as when the phone is turned. Set to a
    // number of seconds, it turns the app upright again that long after the start, to see a page
    // come back (the schematic's bars, 2026-12-13).
    // ###########################################################################################
    private static void TurnToLandscapeIfAsked()
    {
        string? asked = Environment.GetEnvironmentVariable("CRT_LANDSCAPE");

        if (string.IsNullOrEmpty(asked))
            return;

        DispatcherTimer.RunOnce(() => AppDelegate.Turn(UIInterfaceOrientationMask.LandscapeRight), TimeSpan.FromSeconds(1));

        if (int.TryParse(asked, out int upright) && upright > 1)
            DispatcherTimer.RunOnce(() => AppDelegate.Turn(UIInterfaceOrientationMask.Portrait), TimeSpan.FromSeconds(upright));
    }

    private static void Turn(UIInterfaceOrientationMask orientation)
    {
        foreach (UIWindowScene scene in UIApplication.SharedApplication.ConnectedScenes.ToArray().OfType<UIWindowScene>())
        {
            scene.RequestGeometryUpdate(
                new UIWindowSceneGeometryPreferencesIOS(orientation),
                error => Console.WriteLine($"CRT_LANDSCAPE: {error.LocalizedDescription}"));
        }
    }
#endif
}
