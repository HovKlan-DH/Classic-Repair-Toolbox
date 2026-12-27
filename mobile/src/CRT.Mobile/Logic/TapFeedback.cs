using Avalonia.Controls;

namespace CRT.Mobile.Logic;

// ###########################################################################################
// WHAT A TAP GIVES, FROM THE SETTINGS PAGE'S TWO SWITCHES (owner request, 2026-12-11: "the user
// can decide if he wants e.g. the sound when clicking something").
//
// The click and the vibration are Avalonia's own (PlatformFeedback): on iOS a Button clicks and
// vibrates by default - the keyboard's click and a light tap - whatever the switches said, which
// is how both came with them off (found on the owner's iPhone, 2026-12-11). MainView puts the
// type below on every button and on the schematic, Auto being both.
// ###########################################################################################
public static class TapFeedback
{
    public static FeedbackType TypeOf(bool sound, bool vibration) => (sound, vibration) switch
    {
        (true, true) => FeedbackType.Auto,
        (true, false) => FeedbackType.Sound,
        (false, true) => FeedbackType.Haptic,
        _ => FeedbackType.None,
    };
}
