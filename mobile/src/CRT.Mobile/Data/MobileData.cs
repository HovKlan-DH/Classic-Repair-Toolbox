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
}
