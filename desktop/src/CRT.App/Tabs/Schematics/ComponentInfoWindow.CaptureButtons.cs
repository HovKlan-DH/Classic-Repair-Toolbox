using System;
using System.Collections.Generic;
using System.Linq;
using Avalonia.Controls;
using Avalonia.Interactivity;
using Handlers.DataHandling;
using Handlers.Theming;

namespace CRT
{
    // ###########################################################################################
    // THE TWO WAYS TO CAPTURE FROM THE COMPONENT INFO WINDOW, EACH A BUTTON (owner request, 2026-12-06: "I do want the possibility to
    // capture both a new baseline and I want to be able to capture also a baseline into the web collection ... There must be a button
    // for it, so it is possible to know what to do") - AND EACH IN THE VIRTUAL OSCILLOSCOPE (owner requests, the same day: "only the
    // "virtual osciloscope" should be able to control the scope", "Clicking "Capture into collection" should call the "virtual
    // oscilloscope""). This window captures nothing itself any more.
    //
    //   - "CAPTURE NEW BASELINE FOR PIN [15]", beside "Edit component" and offered with it - the board shown, never on the Contribute
    //     tab's own preview - while the "Oscilloscope" tab is turned on, and pressable while it has a session and a baseline is shown here.
    //     THIS WINDOW STAYS (owner request, 2026-12-08: "you should rather see the "virtual oscilloscope" as its own individual window, that
    //     can be called from multiple places ... when I close the virtual oscilloscope, then it returns to the same places as from where it
    //     was called"): Main opens the virtual oscilloscope ALONE over it, on the baseline shown (ComponentPane.OpenVirtualScopeOn - the
    //     component opened in the "Contribute" tab's pane behind, that tab not shown), its current and active baseline beside the screen,
    //     each capture into the draft at once; closed, this window shows the component again as the draft now has it, on the same image
    //     of the pin (Main.ShowCapturedInPopupAsync, ShowImagePlaceNext). It goes with this window.
    //   - "CAPTURE INTO COLLECTION", at the end of the "Collect captures into" line, pressable with a collection picked, an image shown
    //     and the oscilloscope connected: the virtual oscilloscope ALONE on the image shown (BaselineCaptureWindow, never shown, with a
    //     CollectionCaptureHost) - "Image capture" or "Deep capture" chosen there, the live screen before either, each capture added to
    //     the collection as it is taken, and NO baseline beside the screen (owner request: "it should not show the current and active
    //     baseline at the right-side, as this is not relevant here"). Asked for again on the same image and collection, the open one comes
    //     to the front; on another, the open one goes and one for it opens. It goes with this window, and as another component is shown
    //     here - another label, or the same label on another board (code review, 2026-12-07) - as it captures for this one's image.
    //
    // AND THE ROWS THOSE BUTTONS STAND IN: "Capture new baseline" and "Edit component" beside the title, or under it where beside they
    // would squeeze it (owner report, 2026-12-10) - "Collect captures into"'s buttons the same, both by Handlers.Theming.BesideOrUnder.
    // ###########################################################################################
    public partial class ComponentInfoWindow
    {
        internal const string CaptureBaselineOnPinTip =
            "Opens the virtual oscilloscope on this baseline's pin - each capture there replaces the baseline in your draft at once, and " +
            "closing it brings you back here";

        internal const string CaptureNeedsScopeTip = "Connect your oscilloscope on the \"Oscilloscope\" tab first";

        internal const string CaptureIntoCollectionTip =
            "Opens the virtual oscilloscope on the image shown - an image or a deep capture, each going into the collection picked";

        internal const string CaptureNeedsCollectionTip = "Select the collection to capture into first";

        // Neither button, nor "Collect captures into", while the image shown is of no pin (owner request, 2026-12-08).
        internal const string CaptureNeedsPinTip = "Select a baseline of one of the component's pins to capture it";

        // What "Capture new baseline" does - the component's label, the baseline shown and this window - null on a popup that does not
        // offer it (the Contribute tab's preview).
        private Action<string, ComponentImageEntry, ComponentInfoWindow>? thisCaptureBaseline;

        // The virtual oscilloscope capturing into a collection, and what it captures for - null with none open.
        private BaselineCaptureWindow? thisCollectionCapture;
        private CollectionCaptureHost? thisCollectionCaptureHost;

        internal void OfferBaselineCapture(Action<string, ComponentImageEntry, ComponentInfoWindow>? capture)
        {
            this.thisCaptureBaseline = capture;
            this.ShowCaptureButtons();
        }

        // The baseline the popup shows - null where the image shown is no baseline, or none is.
        private ComponentImageEntry? BaselineShown =>
            this.ThumbnailList.SelectedItem is ComponentImageItem { SourceEntry: { } entry } && ComponentImageKinds.IsScopeBaseline(entry)
                ? entry
                : null;

        // The image shown - a baseline or a picture - null with none.
        private ComponentImageEntry? ImageShown =>
            this.ThumbnailList.SelectedItem is ComponentImageItem { SourceEntry: { } entry } ? entry : null;

        // The pin of the image shown, trimmed - null for an image of no pin, or none shown.
        private string? PinShown => this.ImageShown?.Pin?.Trim() is { Length: > 0 } pin ? pin : null;

        internal BaselineCaptureWindow? CollectionCaptureForTests => this.thisCollectionCapture;

        internal CollectionCaptureHost? CollectionCaptureHostForTests => this.thisCollectionCaptureHost;

        // ###########################################################################################
        // Both buttons as things are now - whenever the board shown, the oscilloscope, the image shown or the collection picked changes.
        // ###########################################################################################
        internal void ShowCaptureButtons()
        {
            bool tabOn = UserSettings.EnableNetworkConnectedOscilloscopeTab;
            bool session = tabOn && this._hasActiveOscilloscopeSessionTitleState;
            string? pin = this.PinShown;

            // "Capture new baseline for pin [15]" - the pin of the baseline shown, greyed out with none (owner request, 2026-12-08).
            BoldRuns.SetMarkedText(this.CaptureBaselineText, ComponentPaneWording.CaptureNewBaselineFor(pin));
            this.CaptureBaselineButton.IsVisible = this.thisCaptureBaseline is not null && this.EditComponentButton.IsVisible && tabOn;
            this.CaptureBaselineButton.IsEnabled = session && this.BaselineShown is not null;
            ToolTip.SetTip(
                this.CaptureBaselineButton,
                !session ? ComponentInfoWindow.CaptureNeedsScopeTip
                : this.BaselineShown is null ? ComponentInfoWindow.CaptureNeedsPinTip
                : ComponentInfoWindow.CaptureBaselineOnPinTip);

            bool picked = this.PickedCollection is not null;
            bool onPin = pin is not null;

            // "Collect captures into" with its drop-down and buttons, greyed out off a pin (owner request, 2026-12-08).
            this.CollectionRowGrid.IsEnabled = onPin;
            this.CaptureIntoCollectionButton.IsEnabled = session && picked && onPin;
            ToolTip.SetTip(
                this.CaptureIntoCollectionButton,
                !session ? ComponentInfoWindow.CaptureNeedsScopeTip
                : !onPin ? ComponentInfoWindow.CaptureNeedsPinTip
                : !picked ? ComponentInfoWindow.CaptureNeedsCollectionTip
                : ComponentInfoWindow.CaptureIntoCollectionTip);

            // The oscilloscope there or gone, for the virtual oscilloscope too.
            this.thisCollectionCapture?.ShowScopeConnected(session);
        }

        // This window stays - the virtual oscilloscope opens over it, and closed comes back to it (above).
        private void OnCaptureBaselineClick(object? sender, RoutedEventArgs e)
        {
            if (this.CaptureBaselineButton.IsEnabled && this.thisCaptureBaseline is { } capture && this.BaselineShown is { } shown)
            {
                capture(this._boardLabel, shown, this);
            }
        }

        // ###########################################################################################
        // THE IMAGE SHOWN AS A PLACE: its pin and which of that pin's images it is - the n-th, counted from 0 - so the same image is shown
        // again once the component is set anew from a board read again (a capture replaces a baseline where it stands). Null with no
        // image of a pin shown.
        // ###########################################################################################
        internal (string Pin, int Ordinal)? ImagePlaceShown
        {
            get
            {
                if (this.ThumbnailList.SelectedItem is not ComponentImageItem { Pin: { Length: > 0 } pin } selected ||
                    this.ThumbnailList.ItemsSource is not IEnumerable<ComponentImageItem> items)
                {
                    return null;
                }

                int ordinal = items
                    .TakeWhile(item => !ReferenceEquals(item, selected))
                    .Count(item => string.Equals(item.Pin, pin, StringComparison.OrdinalIgnoreCase));

                return (pin, ordinal);
            }
        }

        // The image to show when the component is next set - taken by that load, else the first image as ever.
        internal void ShowImagePlaceNext((string Pin, int Ordinal)? place) => this.thisImagePlaceToShow = place;

        private (string Pin, int Ordinal)? thisImagePlaceToShow;

        // This window still shows `label` of `boardIdentity` - the component a capture was opened for.
        internal bool ShowsComponent(string label, string boardIdentity) =>
            string.Equals(this._boardLabel, label, StringComparison.OrdinalIgnoreCase) &&
            string.Equals(this._boardIdentity, boardIdentity, StringComparison.OrdinalIgnoreCase);

        // What the title says of the component shown - handed back to SetComponent when it is set anew.
        internal string DisplayTextShown => this._displayTextFallback;

        private void OnCaptureIntoCollectionClick(object? sender, RoutedEventArgs e)
        {
            if (this.CaptureIntoCollectionButton.IsEnabled)
            {
                this.OpenCollectionCapture();
            }
        }

        // ###########################################################################################
        // "CAPTURE NEW BASELINE" AND "EDIT COMPONENT" BESIDE THE TITLE - OR UNDER IT WHERE BESIDE THEY WOULD LEAVE IT LESS THAN
        // TitleKeepsAtLeast (owner report, 2026-12-10, CRT's first launch on a Mac: "U28 | Bilateral switch | 4066" stood one letter a
        // line). The title's column was what the buttons left, and at the popup's first size - 680 wide, halved - the two left it some
        // 15 px; on Windows a popup made wider had hidden it. Under the title they wrap to a line each where the row is narrower than
        // both. "Collect captures into" moves its two buttons the same way (ComponentInfoWindow.Collections.cs) - both by
        // Handlers.Theming.BesideOrUnder, as the "Contribute" tab's top line moves its buttons (TabDrafts.PlaceTopButtons).
        // ###########################################################################################

        // The least the title keeps beside the buttons - a component's label and friendly name on a line at the title's size, and
        // what "Edit component" alone leaves it at the popup's first size, so a popup without the "Oscilloscope" tab looks as before.
        internal const double TitleKeepsAtLeast = 160;

        // Wired by the constructor: the row's width and the buttons' (one shown or hidden, its pin named) decide it, never where the
        // buttons stand, so it settles at once.
        private void WireTitleRow()
        {
            this.TitleRowGrid.SizeChanged += (_, _) => this.PlaceTitleButtons();
            this.TitleButtons.SizeChanged += (_, _) => this.PlaceTitleButtons();
        }

        // Under, the title takes the whole row and the buttons the gap's width below it.
        private void PlaceTitleButtons() =>
            BesideOrUnder.Place(
                this.TitleRowGrid,
                this.TitleText,
                this.TitleButtons,
                ComponentInfoWindow.TitleKeepsAtLeast,
                gapUnder: this.TitleRowGrid.ColumnDefinitions[1].Width.Value);

        // ###########################################################################################
        // The virtual oscilloscope on the image shown, capturing into the collection picked - what that window showed of the component,
        // its drawn pinout and the oscilloscope connected taken NOW, as the page of a collection shows them.
        // ###########################################################################################
        internal void OpenCollectionCapture()
        {
            if (this.thisCollections is not { } context || this.PickedCollection is not { } collection || this.ImageShown is not { } shown)
            {
                return;
            }

            if (this.thisCollectionCapture is { } open && this.thisCollectionCaptureHost is { } openHost &&
                ReferenceEquals(openHost.Shown, shown) && openHost.LocalId == collection.LocalId)
            {
                open.BringRunWindowToFront();
                return;
            }

            // An update downloading: nothing opens - what was captured, the restart threw away (code review loop, 2026-12-11).
            if (context.RefusesVirtualScope?.Invoke() == true)
            {
                return;
            }

            this.CloseCollectionCapture();

            string title = string.IsNullOrWhiteSpace(this.TitleText.Text) ? this._boardLabel : this.TitleText.Text;
            var host = new CollectionCaptureHost(context, collection, shown, title, this.ShownForCollectionNow(context), this)
            {
                CaptureWindowScreenForTests = this.CollectionCaptureScreenForTests,
            };
            var window = new BaselineCaptureWindow();

            host.RowChanged += window.FollowRows;
            window.Ended += () =>
            {
                if (ReferenceEquals(this.thisCollectionCapture, window))
                {
                    this.thisCollectionCapture = null;
                    this.thisCollectionCaptureHost = null;
                }
            };

            this.thisCollectionCapture = window;
            this.thisCollectionCaptureHost = host;

            bool connected = UserSettings.EnableNetworkConnectedOscilloscopeTab && this._hasActiveOscilloscopeSessionTitleState;

            window.Begin(host, host.RunPins(), connected, null, null);
            window.OpenRunWindow();
        }

        // The virtual oscilloscope capturing into a collection closed - with this window, or another component shown here.
        internal void CloseCollectionCapture()
        {
            if (this.thisCollectionCapture is not { } window)
            {
                return;
            }

            this.thisCollectionCapture = null;
            this.thisCollectionCaptureHost = null;
            window.EndForCollection();
        }

        // For a test: the screen the virtual oscilloscope is fitted to, in place of the headless platform's one large screen.
        internal (Avalonia.PixelRect WorkingArea, double Scaling)? CollectionCaptureScreenForTests { get; set; }
    }
}
