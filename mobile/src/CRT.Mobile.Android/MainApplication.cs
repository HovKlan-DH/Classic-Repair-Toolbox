using Android.Runtime;
using Avalonia;
using Avalonia.Android;
using CRT.Mobile.Data;
using CRT.Mobile.Logic;
using CRT.Mobile.Views;

namespace CRT.Mobile.Android;

// Android makes this first, before any screen: Avalonia's application, which starts CRT.Mobile's
// App. What the shared app asks a phone for is handed to it here (the iPhone app's AppDelegate).
//
// *** IT STARTS NOTHING BY ITSELF (2026-12-30). *** Avalonia's own starts the app as Android makes it,
// which is before any screen can be drawn; so that waits for MakeReady, which MainActivity calls once
// the start screen is on its way (AndroidStartScreen).
[Application]
public class MainApplication : AvaloniaAndroidApplication<App>
{
    // *** ROOM FOR A WHOLE SCHEMATIC ON THE GRAPHICS CHIP, or it is sent there anew for every frame
    // (2026-12-29). *** The largest, 6000 x 4611, is 106 MB, some 140 with the smaller copies it is
    // drawn from when zoomed out; Avalonia 12.2.1's own room is 28 MB, and dragging it about gave 10
    // frames a second in the emulator on a fast Mac, a processor core busy all the while. The desktop
    // CRT's room (AppConfig.GpuPictureBytes) - the most it may take, not what it takes.
    private const long GraphicsBytes = 256L * 1024 * 1024;

    protected MainApplication(nint javaReference, JniHandleOwnership transfer)
        : base(javaReference, transfer)
    {
    }

    private bool isReady;

    public override void OnCreate()
    {
    }

    public void MakeReady()
    {
        if (this.isReady)
            return;

        this.isReady = true;
        base.OnCreate();
    }

    protected override AppBuilder CustomizeAppBuilder(AppBuilder builder)
    {
        PlatformFolders.Cache = this.CacheDir?.AbsolutePath;
        PlatformHttp.Handler = () => PlatformHttp.DotNet(new AndroidProxy());
        PlatformOpener.Current = new AndroidOpener(this);
        MobileData.InUse = new AndroidNetwork(this).IsMobileData;
        AutoLock.Pause = AndroidAutoLock.Pause;
        AndroidDevice.Tell();
        TapFeedback.ByHand = new AndroidTapFeedback(this).Give;
        PhoneTheme.IsDark = new AndroidTheme(this).IsDark;
        LaunchScreen.Follow = new AndroidLaunchScreen(this).Follow;
        WindowGround.Follow = AndroidWindow.Follow;
        return base.CustomizeAppBuilder(builder)
            .With(new SkiaOptions { MaxGpuResourceSizeBytes = MainApplication.GraphicsBytes })
            .WithInterFont();
    }
}
