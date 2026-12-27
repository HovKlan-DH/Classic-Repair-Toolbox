namespace CRT.Mobile.Views;

// ###########################################################################################
// WHAT THE PLATFORM OPENS ITSELF, where Avalonia's launcher falls short. On iOS it shows a file
// through a preview that asks for a delegate it never sets, so nothing opens (Avalonia 12.2.1,
// IOSLauncher.LaunchFileAsync). The iOS app sets Current before the app starts; elsewhere it
// stays null, and Avalonia's launcher opens files and links (MainView).
// ###########################################################################################
public interface IPlatformOpener
{
    // A file on the phone, shown under `title` - false when it could not be shown.
    Task<bool> OpenFileAsync(string path, string title);

    Task<bool> OpenLinkAsync(Uri link);
}

public static class PlatformOpener
{
    public static IPlatformOpener? Current { get; set; }
}
