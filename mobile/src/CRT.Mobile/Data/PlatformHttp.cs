using System.Net;

namespace CRT.Mobile.Data;

// ###########################################################################################
// WHAT THE APP'S REQUESTS GO THROUGH (App.CreateHttpClient). The iPhone app sets iOS's own
// handler without iOS's HTTP cache (IosHttp): with it, iOS answered the app's checks for a
// changed hardware list or board from a copy it had kept itself, without asking the server. The
// Android app sets .NET's own (DotNet, below), which the desktop preview has by itself.
// ###########################################################################################
public static class PlatformHttp
{
    public static Func<HttpMessageHandler>? Handler { get; set; }

    // ###########################################################################################
    // .NET'S OWN HANDLER, WHICH KEEPS NO CACHE - named by the Android app, as an HttpClient there is
    // otherwise given Android's.
    //
    // *** ANDROID'S HANDLER FAILS IN A WAY NOTHING HERE CATCHES, AND WAITS FOR EVER (code review, tried
    // on Android 16, 2026-12-29). *** A request cancelled, or its connection lost, after it was sent
    // came out of it as a WebException - uncaught, it ends the app, as the feedback page left while
    // it was sending would have done. And a download that stopped coming was never given up
    // (DataClient.StallAfter): its body does not hear a cancel while it waits for more. This one
    // answers as every other place the app runs, and was as fast (14 MB in 0.6 s, either way).
    //
    // It asks for compressed answers, as Android's and iOS's do by themselves: a board's file is
    // some 750 KB, and a seventh of that on the way.
    //
    // `proxy`: the way out the phone's network settings name, which this handler does not ask Android
    // for by itself (AndroidProxy). None: what .NET finds.
    // ###########################################################################################
    public static HttpMessageHandler DotNet(IWebProxy? proxy = null) =>
        new SocketsHttpHandler { AutomaticDecompression = DecompressionMethods.All, Proxy = proxy };
}
