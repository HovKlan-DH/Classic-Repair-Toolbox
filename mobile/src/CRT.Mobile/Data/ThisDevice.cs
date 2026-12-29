using CRT.Mobile.Logic;

namespace CRT.Mobile.Data;

// ###########################################################################################
// THE DEVICE THE APP RUNS ON, as the feedback mail names it at its top (FeedbackSender;
// owner request, 2026-12-17): "Hardware: iPhone 13 mini" and "OS: 26.6.2". The iPhone app sets
// both at its start (IosDevice): the model code iOS gives, named by AppleDevices, and iOS's own
// version as Settings > General > About shows it. The Android app too (AndroidDevice): "Samsung
// SM-A176B" and "Android 16". Everywhere else - the desktop preview, the tests - it says it is
// the preview, on the computer's own version.
// ###########################################################################################
public static class ThisDevice
{
    // "iPhone14,4", "Samsung SM-A176B" - null where the app is not on a phone or tablet.
    public static string? ModelCode { get; set; }

    // "26.6.2", "Android 16" - null where the app is not on a phone or tablet.
    public static string? OsVersion { get; set; }

    public static string Hardware => ThisDevice.ModelCode is { Length: > 0 } code ? AppleDevices.NameOf(code) : "phone preview";

    public static string Os => ThisDevice.OsVersion is { Length: > 0 } version ? version : Environment.OSVersion.Version.ToString();
}
