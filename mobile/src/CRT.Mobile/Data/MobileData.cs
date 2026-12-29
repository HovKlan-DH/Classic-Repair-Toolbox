namespace CRT.Mobile.Data;

// ###########################################################################################
// WHETHER THE PHONE IS ON MOBILE DATA NOW - for Settings' "Download over Wi-Fi only"
// (DataClient.UpdatesWait). The iPhone app sets it from iOS's own answer (IosNetwork: the
// network path is "expensive" on mobile data, and on a Wi-Fi that is another phone's hotspot -
// mobile data too), the Android app from Android's (AndroidNetwork). Everywhere else - the desktop
// preview, the tests - it says no.
// ###########################################################################################
public static class MobileData
{
    public static Func<bool> InUse { get; set; } = () => false;

    // ###########################################################################################
    // ANDROID'S ANSWERS READ (AndroidNetwork): mobile data itself, and a Wi-Fi that costs by what is
    // used - another phone's hotspot.
    //
    // *** WITH A VPN ON, HOME WI-FI READ AS MOBILE DATA (code review, seen on Android 16, 2026-12-29)
    // *** - and with "Download over Wi-Fi only" no board was updated for as long as it was on. Android
    // says of a VPN that it costs, unless the VPN's own app says otherwise; what it runs over, Android
    // does say, so with one on only that is asked. A hotspot under a VPN is then any other Wi-Fi.
    // ###########################################################################################
    public static bool OnAndroid(bool cellular, bool vpn, bool costs) => cellular || (costs && !vpn);
}
