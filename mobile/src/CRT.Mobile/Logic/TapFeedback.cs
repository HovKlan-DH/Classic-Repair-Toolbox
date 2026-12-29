using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Interactivity;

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

    // ###########################################################################################
    // *** WITH BOTH ON, AN ANDROID PHONE ONLY CLICKED (code review, 2026-12-29). *** Avalonia 12.2.1
    // answers Auto there with the click alone, so the Android app sets Vibrate, which gives the
    // vibration beside it. Null everywhere else: iOS gives both for Auto.
    // ###########################################################################################
    public static Action? Vibrate { get; set; }

    // A tap on a control that is no Button: what Settings chose for it.
    public static void Give(InputElement tapped)
    {
        tapped.PerformFeedback(FeedbackAction.Click);
        TapFeedback.AfterClick(tapped);
    }

    // The buttons in it give their click themselves; this gives what is missing beside it.
    public static void FollowButtonsIn(InputElement root) =>
        root.AddHandler(Button.ClickEvent, (_, e) => TapFeedback.AfterClick(e.Source as InputElement), RoutingStrategies.Bubble, handledEventsToo: true);

    private static void AfterClick(InputElement? tapped)
    {
        if (tapped is not null && PlatformFeedback.GetFeedbackType(tapped) == FeedbackType.Auto)
            TapFeedback.Vibrate?.Invoke();
    }
}
