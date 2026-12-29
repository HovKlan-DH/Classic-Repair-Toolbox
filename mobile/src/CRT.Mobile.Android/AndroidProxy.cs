using System.Net;
using Java.Net;

namespace CRT.Mobile.Android;

// ###########################################################################################
// THE PROXY THE PHONE'S NETWORK SETTINGS NAME, for the app's requests (PlatformHttp.DotNet) - a
// school's or a company's Wi-Fi may let nothing out but through one. *** .NET'S HANDLER ASKS ANDROID
// FOR NONE (tried on Android 16, 2026-12-29) ***: with one set, every request still went straight out,
// where the phone's browser went through it.
//
// Asked for each request, as Android answers for the network the phone is on then - an automatic
// configuration (PAC) and the addresses left out of the proxy included. One that asks for a name and
// password is not signed in to.
// ###########################################################################################
internal sealed class AndroidProxy : IWebProxy
{
    public ICredentials? Credentials { get; set; }

    // Null for an address reached without one.
    public System.Uri? GetProxy(System.Uri destination)
    {
        try
        {
            Proxy? first = ProxySelector.Default?.Select(new URI(destination.AbsoluteUri))?.FirstOrDefault();

            return first is not null && first.InvokeType() == Proxy.Type.Http && first.Address() is InetSocketAddress { HostString: { Length: > 0 } host } at
                ? new UriBuilder(System.Uri.UriSchemeHttp, host, at.Port).Uri
                : null;
        }
        catch (Exception e) when (e is Java.Lang.Exception or UriFormatException)
        {
            return null;
        }
    }

    public bool IsBypassed(System.Uri host) => this.GetProxy(host) is null;
}
