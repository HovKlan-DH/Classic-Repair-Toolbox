namespace CRT.Mobile.Data;

// ###########################################################################################
// WHAT THE APP'S REQUESTS GO THROUGH (App.CreateHttpClient). The iPhone app sets iOS's own
// handler without iOS's HTTP cache (IosHttp): with it, iOS answered the app's checks for a
// changed hardware list or board from a copy it had kept itself, without asking the server.
// Everywhere else - the desktop preview, the tests - .NET's own handler, which keeps no cache.
// ###########################################################################################
public static class PlatformHttp
{
    public static Func<HttpMessageHandler>? Handler { get; set; }
}
