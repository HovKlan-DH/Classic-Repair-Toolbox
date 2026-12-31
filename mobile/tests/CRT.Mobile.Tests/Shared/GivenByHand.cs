using CRT.Mobile.Logic;

namespace CRT.Mobile.Tests.Shared;

// A phone whose app gives a tap's click and vibration by hand (TapFeedback.ByHand), as the Android app
// does: what each tap gave, in turn. Made before the page it is for, as the app sets it before any.
internal sealed class GivenByHand : IDisposable
{
    public GivenByHand() => TapFeedback.ByHand = (sound, vibration) =>
        this.Taps.Add((sound, vibration) switch
        {
            (true, true) => "click and vibration",
            (true, false) => "click",
            (false, true) => "vibration",
            _ => "nothing",
        });

    public List<string> Taps { get; } = [];

    public void Dispose() => TapFeedback.ByHand = null;
}
