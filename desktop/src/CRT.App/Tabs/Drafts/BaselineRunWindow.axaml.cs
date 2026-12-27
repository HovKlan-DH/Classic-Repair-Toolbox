using System;
using System.Collections.Generic;
using System.Linq;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Interactivity;
using Avalonia.Reactive;
using Handlers.DataHandling;
using Handlers.Oscilloscope;
using Handlers.Theming;

namespace CRT
{
    // ###########################################################################################
    // THE VIRTUAL OSCILLOSCOPE (owner requests, 2026-12-02: "I want the red dashed part to popout to its own window, so I better can see
    // this", and 2026-12-05: "I do not want this page to be able to control the oscilloscope - instead the controlling should only happen
    // in the "virtual oscilloscope" window, so do move the visible UI controls to this window"): opened by "Capture from oscilloscope
    // pin-by-pin" as "Capture baseline" (or Enter) starts going round the pins there, and as a recording's picture is clicked there
    // (BaselineCaptureWindow.AutomaticRun.cs) - over it and by itself to be moved and sized, on another screen, say. EVERY CAPTURE IS TAKEN
    // HERE (owner request, 2026-12-06: "Remove "Previous pin" and "Accept and continue to next pin", as this now will be handled in the
    // capture part"), and waits on the screen until "Set view as baseline" makes it the pin's baseline in the draft (owner request,
    // 2026-12-10; BaselineCaptureWindow.Waiting.cs); its keys along the foot; the screen shows an image capture's picture
    // where it shows no trace, and says over it whether it is the oscilloscope live or a baseline as captured. IT STAYS AS A ROUND ENDS
    // (owner request, 2026-12-02: "Do not auto-close the window, as I cannot finish processing the image before it closes"), the last
    // capture replayed in it, to be looked through pin by pin, each view set as its baseline; closed by hand, it stops a round.
    //
    // Beside the screen, ONE picture: the pin's current and active baseline, as the draft has it now - drawn anew by "Set view as baseline"
    // (owner request, 2026-12-04: "I always only want to see ONE previous baseline"); pointed at, its recording replays in it
    // (RecordingHoverReplay), clicked, on the screen - that window's press.
    //
    // "CAPTURE AS" IS CHOSEN HERE, "Image capture" | "Deep capture" (owner request, 2026-12-06: "it can manage to capture both a static
    // image, but also a deep capture, so it needs to be selectable inside the virtual oscilloscope window"): the live screen before
    // either, an image capture's picture shown once taken, a deep capture replayed on the screen.
    //
    // AND IT CAPTURES INTO A COLLECTION TOO (owner request, the same day: "Clicking "Capture into collection" should call the "virtual
    // oscilloscope""): opened by the component info window's "Capture into collection" on the image shown there - its one pin, each
    // capture ADDED to the collection, NO baseline beside the screen ("this is not relevant here"), no pin before or after, and "Set view
    // as thumbnail" in place of "Set view as baseline" (CollectionCaptureHost); "Capture from oscilloscope pin-by-pin" is never shown then.
    //
    // It knows nothing of pins, captures or the oscilloscope: what it says is what that window's own controls say (Follow), the live
    // frames and the replay are handed to its screen, and what is turned in that is told to that window. Its keys are that window's too,
    // "Learn more" on them opening the Wiki's "Controlling-oscilloscope-with-keyboard". Its size and place are kept, one for every
    // capturing (UserSettings.BaselineRunWindowPlace, through the pane or Main).
    // ###########################################################################################
    public partial class BaselineRunWindow : Window
    {
        private readonly List<IDisposable> thisFollowed = [];
        private readonly KeptWindowPlace thisPlace;

        public BaselineRunWindow()
        {
            this.InitializeComponent();

            this.IdleText.Text = VirtualScopeWording.RunIdle;
            this.NoScreenText.Text = VirtualScopeWording.NoLiveScreen;
            this.CaptureAsText.Text = ComponentPaneWording.CaptureAs;
            this.ImageModeButton.Content = ComponentPaneWording.ImageCaptureMode;
            this.DeepModeButton.Content = ComponentPaneWording.DeepCaptureMode;
            this.ShowKeys(imageCapture: true);
            this.thisPlace = new KeptWindowPlace(this);
            this.Closed += (_, _) =>
            {
                foreach (IDisposable followed in this.thisFollowed)
                {
                    followed.Dispose();
                }

                this.thisFollowed.Clear();
            };
        }

        // Where it opens, before it is shown - fitted to the screen of the window it opens over the first time - and where it is left.
        internal void UsePlace(WindowPlace? place, (PixelRect WorkingArea, double Scaling)? ownerScreen)
        {
            if (place is not null)
            {
                this.thisPlace.Use(place, ownerScreen);
            }
            else if (ownerScreen is { } screen)
            {
                this.thisPlace.FitTo(screen);
            }
        }

        internal WindowPlace CurrentPlace() => this.thisPlace.Current();

        // The keys along the foot - the numpad's ".", "*" and "/" only for an image capture, which they are of (owner request, 2026-12-06:
        // "Only show "Numpad *" and "Numpad /" and "Numpad ." when this is "Image" capture") - and no pin before or after for a collection's one.
        internal void ShowKeys(bool imageCapture, bool pins = true) =>
            this.KeysList.ItemsSource = ComponentPaneWording.RunKeys(imageCapture, pins).Select(key => new BaselineCaptureKey(key.Keys, key.What)).ToList();

        // The Wiki's page of these keys - in the user's web browser.
        private void OnKeysHelpClick(object? sender, RoutedEventArgs e) =>
            ExternalTargetLauncher.OpenOrSay(AppConfig.WikiPageUrl(AppConfig.WikiPageScopeKeyboard));

        internal IReadOnlyList<string> KeysShownForTests() =>
            this.KeysList.ItemsSource is IEnumerable<BaselineCaptureKey> keys ? keys.Select(key => key.Keys).ToList() : [];

        // ---- what it says -------------------------------------------------------------------------

        // `block` says what `source` says, now and whenever that changes - a sentence with bold pieces (BoldRuns.SetMarkedText) too.
        internal void Follow(TextBlock block, TextBlock source)
        {
            this.FollowValue(block, BoldRuns.MarkedTextProperty, source, BoldRuns.MarkedTextProperty);
            this.FollowValue(block, IsVisibleProperty, source, IsVisibleProperty);
        }

        // `button` as `source` is: its label, whether it is shown, and whether it can be pressed.
        internal void Follow(Button button, Button source)
        {
            this.FollowValue(button, ContentProperty, source, ContentProperty);
            this.FollowValue(button, IsVisibleProperty, source, IsVisibleProperty);
            this.FollowValue(button, IsEnabledProperty, source, IsEnabledProperty);
        }

        internal void FollowValue<T>(
            AvaloniaObject target, AvaloniaProperty<T> property, AvaloniaObject source, AvaloniaProperty<T> from, Func<T, T>? turned = null) =>
            this.thisFollowed.Add(source.GetObservable(from).Subscribe(
                new AnonymousObserver<T>(value => target.SetValue(property, turned is null ? value : turned(value)))));
    }
}
