using System;
using Avalonia.Controls;
using Avalonia.Interactivity;
using Handlers.DataHandling;

namespace CRT
{
    // ###########################################################################################
    // THE TWO WAYS TO CAPTURE FROM THE COMPONENT INFO WINDOW, EACH A BUTTON (owner request, 2026-12-06: "I do want the possibility to
    // capture both a new baseline and I want to be able to capture also a baseline into the web collection ... There must be a button
    // for it, so it is possible to know what to do") - AND EACH IN THE VIRTUAL OSCILLOSCOPE (owner requests, the same day: "only the
    // "virtual osciloscope" should be able to control the scope", "Clicking "Capture into collection" should call the "virtual
    // oscilloscope""). This window captures nothing itself any more.
    //
    //   - "CAPTURE NEW BASELINE", beside "Edit component" and offered with it - the board shown, never on the Contribute tab's own preview -
    //     while the "Oscilloscope" tab is turned on, and pressable while it has a session. The popup goes, as for "Edit component", and Main
    //     opens the component's "Oscilloscope baseline" page and "Capture from oscilloscope pin-by-pin" on it: with a baseline shown here, on
    //     that baseline's pin, captured there at once as its "Capture again" does - else the window alone, to pick the pins in. Its
    //     virtual oscilloscope shows the pin's current and active baseline beside the screen.
    //   - "CAPTURE INTO COLLECTION", at the end of the "Collect captures into" line, pressable with a collection picked, an image shown
    //     and the oscilloscope connected: the virtual oscilloscope ALONE on the image shown (BaselineCaptureWindow, never shown, with a
    //     CollectionCaptureHost) - "Image capture" or "Deep capture" chosen there, the live screen before either, each capture added to
    //     the collection as it is taken, and NO baseline beside the screen (owner request: "it should not show the current and active
    //     baseline at the right-side, as this is not relevant here"). Asked for again on the same image and collection, the open one comes
    //     to the front; on another, the open one goes and one for it opens. It goes with this window, and as another component is shown
    //     here - it captures for this one's image - and while it is open this window does not close as it leaves the front.
    // ###########################################################################################
    public partial class ComponentInfoWindow
    {
        internal const string CaptureBaselineOnPinTip =
            "Opens \"Capture from oscilloscope pin-by-pin\" on the \"Contribute\" tab on this baseline's pin, and captures it - the new " +
            "baseline is in your draft at once";

        internal const string CaptureBaselineTip =
            "Opens \"Capture from oscilloscope pin-by-pin\" on the \"Contribute\" tab, to capture the component's baselines into your draft";

        internal const string CaptureNeedsScopeTip = "Connect your oscilloscope on the \"Oscilloscope\" tab first";

        internal const string CaptureIntoCollectionTip =
            "Opens the virtual oscilloscope on the image shown - an image or a deep capture, each going into the collection picked";

        internal const string CaptureNeedsCollectionTip = "Select the collection to capture into first";

        internal const string CaptureNeedsImageTip = "Select an image of the component to capture it for";

        // What "Capture new baseline" does - the component's label and the baseline shown, null for none - null on a popup that does not
        // offer it (the Contribute tab's preview).
        private Action<string, ComponentImageEntry?>? thisCaptureBaseline;

        // The virtual oscilloscope capturing into a collection, and what it captures for - null with none open.
        private BaselineCaptureWindow? thisCollectionCapture;
        private CollectionCaptureHost? thisCollectionCaptureHost;

        internal void OfferBaselineCapture(Action<string, ComponentImageEntry?>? capture)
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

        // A virtual oscilloscope capturing into a collection for this window is open.
        internal bool HasCollectionCapture => this.thisCollectionCapture is not null;

        internal BaselineCaptureWindow? CollectionCaptureForTests => this.thisCollectionCapture;

        internal CollectionCaptureHost? CollectionCaptureHostForTests => this.thisCollectionCaptureHost;

        // ###########################################################################################
        // Both buttons as things are now - whenever the board shown, the oscilloscope, the image shown or the collection picked changes.
        // ###########################################################################################
        internal void ShowCaptureButtons()
        {
            bool tabOn = UserSettings.EnableNetworkConnectedOscilloscopeTab;
            bool session = tabOn && this._hasActiveOscilloscopeSessionTitleState;

            this.CaptureBaselineButton.IsVisible = this.thisCaptureBaseline is not null && this.EditComponentButton.IsVisible && tabOn;
            this.CaptureBaselineButton.IsEnabled = session;
            ToolTip.SetTip(
                this.CaptureBaselineButton,
                !session ? ComponentInfoWindow.CaptureNeedsScopeTip
                : this.BaselineShown is not null ? ComponentInfoWindow.CaptureBaselineOnPinTip
                : ComponentInfoWindow.CaptureBaselineTip);

            bool picked = this.PickedCollection is not null;
            bool imageShown = this.ImageShown is not null;

            this.CaptureIntoCollectionButton.IsEnabled = session && picked && imageShown;
            ToolTip.SetTip(
                this.CaptureIntoCollectionButton,
                !session ? ComponentInfoWindow.CaptureNeedsScopeTip
                : !picked ? ComponentInfoWindow.CaptureNeedsCollectionTip
                : !imageShown ? ComponentInfoWindow.CaptureNeedsImageTip
                : ComponentInfoWindow.CaptureIntoCollectionTip);

            // The oscilloscope there or gone, for the virtual oscilloscope too.
            this.thisCollectionCapture?.ShowScopeConnected(session);
        }

        // The popup goes first, as for "Edit component": it stands over CRT's window, and would hide the window opened.
        private void OnCaptureBaselineClick(object? sender, RoutedEventArgs e)
        {
            Action<string, ComponentImageEntry?>? capture = this.thisCaptureBaseline;
            string label = this._boardLabel;
            ComponentImageEntry? shown = this.BaselineShown;

            this.Close();
            capture?.Invoke(label, shown);
        }

        private void OnCaptureIntoCollectionClick(object? sender, RoutedEventArgs e)
        {
            if (this.CaptureIntoCollectionButton.IsEnabled)
            {
                this.OpenCollectionCapture();
            }
        }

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
