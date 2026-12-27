using Foundation;

namespace CRT.Mobile.iOS;

// ###########################################################################################
// iOS'S OWN HANDLER FOR THE APP'S REQUESTS, WITHOUT iOS'S HTTP CACHE (PlatformHttp.Handler).
//
// *** iOS ANSWERED THE APP'S CHECKS FROM ITS OWN CACHE (found 2026-12-13). *** The handler an
// HttpClient gets on iOS keeps every answer in iOS's shared cache, and the server sends no
// caching rules, so iOS guesses how long a copy stays fresh - and until then hands it out
// without asking the server: the simulator was shown the hardware list as iOS had kept it the
// day before, and pulling the list down or coming back to the app asked nobody. The app keeps
// its own copy and asks with its ETag (DataClient), so iOS's cache was only a second copy.
// ###########################################################################################
internal static class IosHttp
{
    public static HttpMessageHandler Create()
    {
        NSUrlSessionConfiguration configuration = NSUrlSessionConfiguration.DefaultSessionConfiguration;
        configuration.URLCache = null;
        configuration.RequestCachePolicy = NSUrlRequestCachePolicy.ReloadIgnoringLocalCacheData;
        return new NSUrlSessionHandler(configuration);
    }
}
