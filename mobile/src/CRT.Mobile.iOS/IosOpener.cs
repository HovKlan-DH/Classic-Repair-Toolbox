using CRT.Mobile.Views;
using Foundation;
using QuickLook;
using UIKit;

namespace CRT.Mobile.iOS;

// ###########################################################################################
// FILES IN QUICK LOOK, LINKS IN SAFARI - what iOS opens for the app (PlatformOpener has why).
// Quick Look shows a PDF, a picture or a text file over the app, zoomable, with Done to return
// and a button to share or save it.
// ###########################################################################################
internal sealed class IosOpener : IPlatformOpener
{
    // The preview's data source and delegate, held here: iOS keeps only weak references to them.
    private readonly Closing closing = new();
    private OneFile? showing;

    public Task<bool> OpenFileAsync(string path, string title)
    {
        if (IosOpener.TopViewController() is not { } top)
            return Task.FromResult(false);

        this.showing = new OneFile(new PreviewItem(path, title));
        top.PresentViewController(new QLPreviewController { DataSource = this.showing, Delegate = this.closing }, animated: true, completionHandler: null);
        return Task.FromResult(true);
    }

    public Task<bool> OpenLinkAsync(Uri link) =>
        UIApplication.SharedApplication.OpenUrlAsync(new NSUrl(link.AbsoluteUri), new UIApplicationOpenUrlOptions());

    // The screen on top: the key window's, or what it presents (a preview already open).
    private static UIViewController? TopViewController()
    {
        UIViewController? top = null;

        foreach (UIScene scene in UIApplication.SharedApplication.ConnectedScenes)
        {
            if (scene is UIWindowScene windows && windows.Windows.FirstOrDefault(window => window.IsKeyWindow) is { } key)
            {
                top = key.RootViewController;
                break;
            }
        }

        while (top?.PresentedViewController is { } presented)
            top = presented;

        return top;
    }

    private sealed class PreviewItem(string path, string title) : QLPreviewItem
    {
        public override NSUrl PreviewItemUrl => NSUrl.FromFilename(path);

        public override string PreviewItemTitle => title;
    }

    // Closed: "Keep screen on" said again - a video shown in it sets the Auto-Lock back (IosAutoLock).
    private sealed class Closing : QLPreviewControllerDelegate
    {
        public override void DidDismiss(QLPreviewController controller) => IosAutoLock.Again();
    }

    private sealed class OneFile(PreviewItem item) : QLPreviewControllerDataSource
    {
        public override nint PreviewItemCount(QLPreviewController controller) => 1;

        public override IQLPreviewItem GetPreviewItem(QLPreviewController controller, nint index) => item;
    }
}
