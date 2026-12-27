using CoreFoundation;
using CRT.Mobile.Data;
using Network;

namespace CRT.Mobile.iOS;

// ###########################################################################################
// WHETHER THE IPHONE IS ON MOBILE DATA (MobileData.InUse), for Settings' "Download updates over
// Wi-Fi only": iOS's Network framework calls the path "expensive" on mobile data, and on a Wi-Fi
// that is another phone's hotspot - mobile data too. The monitor runs as long as the app does and
// keeps its last answer; before its first, which comes at once, the phone counts as on Wi-Fi.
// ###########################################################################################
internal static class IosNetwork
{
    private static NWPathMonitor? monitor;
    private static volatile bool expensive;

    public static void Start()
    {
        IosNetwork.monitor = new NWPathMonitor();
        IosNetwork.monitor.SnapshotHandler = path => IosNetwork.expensive = path.IsExpensive;
        IosNetwork.monitor.SetQueue(DispatchQueue.DefaultGlobalQueue);
        IosNetwork.monitor.Start();
        MobileData.InUse = () => IosNetwork.expensive;
    }
}
