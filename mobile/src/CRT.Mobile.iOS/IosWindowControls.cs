using UIKit;

namespace CRT.Mobile.iOS;

// ###########################################################################################
// How far the iPad's window controls reach in from the window's left edge beyond its safe area,
// in points (CRT.Mobile's Views/WindowControls.cs): UIKit's safe area adapted to the window's
// corners, less the plain safe area. iPadOS 26 and later; 0 before, and on an iPhone, which has
// no window controls. Asked on the UI thread, which on iOS is UIKit's main thread.
//
// *** AN IPAD ONLY (2026-12-14). *** An iPhone's rounded screen corners adapt the safe area too:
// upright, an iPhone 17 Pro Max's was 18 pt in at the left, which pushed every bar's title and back
// arrow 18 pt right. The model names the device itself: up to version 1.0.0 the app was for the
// iPhone alone (Info.plist's UIDeviceFamily), and on an iPad the interface idiom said "phone" too.
// An iPad's own rounded corners adapt it a little as well - 9.5 pt upright on a 13" iPad Pro, 66 with
// its window controls sideways (measured 2026-12-16) - which moves the bars' rows no more than
// UIKit moves its own.
// ###########################################################################################
internal static class IosWindowControls
{
    public static double Width()
    {
        if (!OperatingSystem.IsIOSVersionAtLeast(26) || !IosWindowControls.OnAnIPad() || IosWindowControls.AppView() is not { } view)
            return 0;

        UIEdgeInsets adapted = view.GetEdgeInsets(UIViewLayoutRegion.CreateSafeAreaLayoutRegion(UIViewLayoutRegionAdaptivityAxis.Horizontal));
        return Math.Max(0, (double)(adapted.Left - view.SafeAreaInsets.Left));
    }

    private static bool OnAnIPad() => UIDevice.CurrentDevice.Model.StartsWith("iPad", StringComparison.Ordinal);

    // The view Avalonia draws the app in: its window's root view.
    private static UIView? AppView()
    {
        UIWindow? window = IosWindowControls.AppWindow();
        return window?.RootViewController?.View ?? window;
    }

    // The app's window (IosStatusBar's too): the scene in front first, and only windows at the
    // normal level - a keyboard's window sits above the app's, with insets that are not the app's
    // (code review, 2026-12-13) - the key one when there is one.
    internal static UIWindow? AppWindow()
    {
        UIWindow[] windows = UIApplication.SharedApplication.ConnectedScenes.ToArray()
            .OfType<UIWindowScene>()
            .OrderBy(scene => scene.ActivationState == UISceneActivationState.ForegroundActive ? 0 : 1)
            .SelectMany(scene => scene.Windows)
            .Where(window => !window.Hidden && window.WindowLevel == UIWindowLevel.Normal)
            .ToArray();
        return windows.FirstOrDefault(w => w.IsKeyWindow) ?? windows.FirstOrDefault();
    }
}
