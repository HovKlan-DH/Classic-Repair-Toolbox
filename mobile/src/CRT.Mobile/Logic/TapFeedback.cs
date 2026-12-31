using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Markup.Xaml.MarkupExtensions;
using Avalonia.Styling;

namespace CRT.Mobile.Logic;

// ###########################################################################################
// WHAT A TAP GIVES, FROM THE SETTINGS PAGE'S TWO SWITCHES (owner request, 2026-12-11: "the user
// can decide if he wants e.g. the sound when clicking something").
//
// On the iPhone the click and the vibration are Avalonia's own (PlatformFeedback): a Button clicks
// and vibrates there by default - the keyboard's click and a light tap - whatever the switches said,
// which is how both came with them off (found on the owner's iPhone, 2026-12-11). MainView puts the
// type below on every button and on the schematic, Auto being both.
//
// *** ON THE OWNER'S GALAXY A17 NEITHER SWITCH DID ANYTHING (2026-12-31). *** Avalonia 12.2.1 asks
// Android for a click that is silent while the phone's own touch sounds are off, as Samsung's are when
// new, and for a vibration that phone does not have; and with both on it asks for the click alone. So
// the Android app gives both itself (ByHand), and Avalonia is told to give none - or a phone that does
// have them would click and vibrate twice.
// ###########################################################################################
public static class TapFeedback
{
    // What Settings chose for a control, where it is given by hand: Avalonia's own type says None there.
    public static readonly AttachedProperty<FeedbackType> ChosenProperty =
        AvaloniaProperty.RegisterAttached<InputElement, FeedbackType>("Chosen", typeof(TapFeedback));

    // Gives a tap's click, its vibration, or both. Set by the Android app as it starts, before there is
    // any page; null everywhere else, where Avalonia gives them.
    public static Action<bool, bool>? ByHand { get; set; }

    public static FeedbackType TypeOf(bool sound, bool vibration) => (sound, vibration) switch
    {
        (true, true) => FeedbackType.Auto,
        (true, false) => FeedbackType.Sound,
        (false, true) => FeedbackType.Haptic,
        _ => FeedbackType.None,
    };

    public static void Put(InputElement control, FeedbackType type)
    {
        PlatformFeedback.SetFeedbackType(control, TapFeedback.ByHand is null ? type : FeedbackType.None);
        control.SetValue(TapFeedback.ChosenProperty, type);
    }

    // ###########################################################################################
    // The same for every control the selector names, the type being the resource of that name - which
    // a control has at once when it changes.
    //
    // *** WITH A NEW STYLE AT EACH CHANGE, THE TAP THAT TURNED A SWITCH GAVE THE WRONG THING (2026-12-31).
    // *** The old style went at once and the new one came with the next layout, after the tap had asked:
    // nothing by hand, and from Avalonia a button's own default, both.
    // ###########################################################################################
    public static Style StyleOf(Func<Selector?, Selector> controls, string resource) => new(controls)
    {
        Setters =
        {
            new Setter(PlatformFeedback.FeedbackTypeProperty, TapFeedback.ByHand is null ? new DynamicResourceExtension(resource) : FeedbackType.None),
            new Setter(TapFeedback.ChosenProperty, new DynamicResourceExtension(resource)),
        },
    };

    // A tap on a control that is no Button: what Settings chose for it.
    public static void Give(InputElement tapped)
    {
        tapped.PerformFeedback(FeedbackAction.Click);
        TapFeedback.GiveByHand(tapped);
    }

    // ###########################################################################################
    // Whether an Android phone's motor makes the short, sharp "click" (AndroidTapFeedback), or gets a
    // longer plain vibration instead: what the phone says itself - or, where it does not know, and on
    // Android 10, which cannot be asked, whether its motor has more strengths than on and off. The motors
    // too slow for a click, as the Galaxy A17's, have not: a good one was given the long one at every tap
    // (code review, 2026-12-31).
    // ###########################################################################################
    public static bool MakesClick(bool? says, bool hasStrengths) => says ?? hasStrengths;

    // The buttons in it get Avalonia's by themselves; this gives them what is given by hand.
    public static void FollowButtonsIn(InputElement root) =>
        root.AddHandler(Button.ClickEvent, (_, e) => TapFeedback.GiveByHand(e.Source as InputElement), RoutingStrategies.Bubble, handledEventsToo: true);

    private static void GiveByHand(InputElement? tapped)
    {
        FeedbackType chosen = tapped?.GetValue(TapFeedback.ChosenProperty) ?? FeedbackType.None;

        if (chosen != FeedbackType.None)
            TapFeedback.ByHand?.Invoke(chosen != FeedbackType.Haptic, chosen != FeedbackType.Sound);
    }
}
