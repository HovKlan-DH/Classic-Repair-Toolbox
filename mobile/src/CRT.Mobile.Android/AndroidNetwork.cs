using Android.Content;
using Android.Net;
using CRT.Mobile.Data;

namespace CRT.Mobile.Android;

// ###########################################################################################
// WHETHER THE PHONE IS ON MOBILE DATA (MobileData.InUse), for Settings' "Download over Wi-Fi
// only": on the mobile network, or on a network Android calls metered - a Wi-Fi that is another
// phone's hotspot, or one the phone's owner marked so. Asked each time, as Android answers at
// once; without a connection, no. Android 11 is known to refuse the question now and then, while the
// network changes, with a SecurityException - no as well, rather than a page that does not open.
// ###########################################################################################
internal sealed class AndroidNetwork(Context context)
{
    private readonly ConnectivityManager? connectivity = context.GetSystemService(Context.ConnectivityService) as ConnectivityManager;

    public bool IsMobileData()
    {
        try
        {
            return this.connectivity?.GetNetworkCapabilities(this.connectivity.ActiveNetwork) is { } network
                && MobileData.OnAndroid(
                    cellular: network.HasTransport(TransportType.Cellular),
                    vpn: network.HasTransport(TransportType.Vpn),
                    costs: !network.HasCapability(NetCapability.NotMetered));
        }
        catch (Java.Lang.SecurityException)
        {
            return false;
        }
    }
}
