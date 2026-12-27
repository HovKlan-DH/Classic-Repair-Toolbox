using CoreFoundation;
using UIKit;

namespace CRT.Mobile.iOS;

// ###########################################################################################
// THE STATUS BAR OVER THE TOP BAR (found 2026-12-16 in the 13" iPad Pro simulator, iPadOS 27.3,
// the app turned sideways): UIKit said the status bar was 32 points high and shown, and the safe
// area at the top 10. Avalonia draws the top bar under the safe area, so the board's line over
// every page's title was under the status bar's date. The app's view controller gets the difference
// as safe area of its own at the top (UIKit's additional safe area insets), which Avalonia reads
// with the rest: the top bar, the first page's card and every other page then keep below the
// status bar (CRT.Mobile's Views/StatusBar.cs; MainView asks whenever the safe area or the window
// changes). Nothing is added where the two agree - an iPhone, an iPad upright - or where no status
// bar is shown, and what was added goes again when they agree once more.
// ###########################################################################################
internal static class IosStatusBar
{
    // How long after a turn or a change of size the status bar is asked about again: one hidden
    // or still fading in while the window turned is in place by then, and nothing else tells the
    // app (code review, 2026-12-17) - the safe area need not change with it.
    private static readonly TimeSpan Settled = TimeSpan.FromSeconds(1);

    public static void KeepBelow()
    {
        IosStatusBar.Fit();
        DispatchQueue.MainQueue.DispatchAfter(new DispatchTime(DispatchTime.Now, IosStatusBar.Settled), IosStatusBar.Fit);
    }

    private static void Fit()
    {
        if (IosWindowControls.AppWindow() is not { RootViewController: { View: { } view } controller } window
            || window.WindowScene?.StatusBarManager is not { } statusBar)
            return;

        UIEdgeInsets added = controller.AdditionalSafeAreaInsets;
        double own = view.SafeAreaInsets.Top - added.Top;
        double reaches = statusBar.StatusBarHidden ? 0 : statusBar.StatusBarFrame.Bottom;
        double needed = Math.Max(0, reaches - own);

        if (Math.Abs(needed - added.Top) >= 0.5)
            controller.AdditionalSafeAreaInsets = new UIEdgeInsets((nfloat)needed, added.Left, added.Bottom, added.Right);
    }
}
