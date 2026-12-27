using System.Runtime.InteropServices;
using CRT.Mobile.Data;
using Foundation;

namespace CRT.Mobile.iOS;

// ###########################################################################################
// THE START SCREEN IN THE APP'S OWN THEME (Views/LaunchScreen; Data/LaunchPictures has how):
// iOS's pictures of it are in the app's own Library/SplashBoard/Snapshots/<bundle id> - {DEFAULT
// GROUP}, and the kept copies beside the settings, in Application Support/CRT-Mobile/
// launch-screen. The work is done away from the screen, one call after another in the order
// asked; and it can never stop the app - Apple documents none of it, so whatever goes wrong
// leaves the start screen to follow the phone's mode, as iOS made it.
// ###########################################################################################
internal static class IosLaunchScreen
{
    // libcompression's COMPRESSION_LZFSE.
    private const int Lzfse = 0x801;

    private static readonly Lock Queue = new();
    private static Task last = Task.CompletedTask;
    private static LaunchPictures? pictures;

    public static void Follow(string theme)
    {
        lock (IosLaunchScreen.Queue)
            IosLaunchScreen.last = IosLaunchScreen.last.ContinueWith(_ => IosLaunchScreen.FollowNow(theme), TaskScheduler.Default);
    }

    private static void FollowNow(string theme)
    {
        try
        {
            (IosLaunchScreen.pictures ??= IosLaunchScreen.Find())?.Follow(theme);
        }
        catch (Exception e)
        {
            Console.WriteLine($"Launch screen not changed: {e.GetType().Name}: {e.Message}");
        }
    }

    private static LaunchPictures? Find()
    {
        string? library = NSSearchPath.GetDirectories(NSSearchPathDirectory.LibraryDirectory, NSSearchPathDomain.User).FirstOrDefault();

        if (string.IsNullOrEmpty(library) || NSBundle.MainBundle.BundleIdentifier is not { Length: > 0 } bundle)
            return null;

        return new LaunchPictures(
            Path.Combine(library, "SplashBoard", "Snapshots", $"{bundle} - {{DEFAULT GROUP}}"),
            Path.Combine(library, "Application Support", "CRT-Mobile", "launch-screen"),
            IosLaunchScreen.Unpack);
    }

    // The first count bytes: libcompression writes as much as fits, and says how much.
    private static byte[]? Unpack(byte[] packed, int count)
    {
        var unpacked = new byte[count];
        nuint written = IosLaunchScreen.DecodeBuffer(unpacked, (nuint)count, packed, (nuint)packed.Length, IntPtr.Zero, IosLaunchScreen.Lzfse);

        return written == (nuint)count ? unpacked : null;
    }

    // DllImport, not LibraryImport: that needs unsafe code allowed in the whole project.
    [DllImport("/usr/lib/libcompression.dylib", EntryPoint = "compression_decode_buffer")]
    private static extern nuint DecodeBuffer(byte[] destination, nuint destinationSize, byte[] source, nuint sourceSize, IntPtr scratch, int algorithm);
}
