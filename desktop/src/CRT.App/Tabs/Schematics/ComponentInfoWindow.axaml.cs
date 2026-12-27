using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Media;
using Avalonia.Media.Imaging;
using Avalonia.Threading;
using Handlers.DataHandling;
using Handlers.Geometry;
using Handlers.IcTesting;
using Handlers.Oscilloscope;
using Handlers.Theming;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;


namespace CRT
{
    // ###########################################################################################
    // View model for a single component image entry shown in the thumbnail gallery.
    // ###########################################################################################
    public sealed class ComponentImageItem
    {
        public Bitmap? ImageSource { get; set; }
        public string Label { get; set; } = string.Empty;
        public string Pin { get; set; } = string.Empty;
        public string Name { get; set; } = string.Empty;
        public string ExpectedOscilloscopeReading { get; set; } = string.Empty;
        public string TimeDiv { get; set; } = string.Empty;
        public string VoltsDiv { get; set; } = string.Empty;
        public string TriggerLevelVolts { get; set; } = string.Empty;
        public string Note { get; set; } = string.Empty;
        public ComponentImageEntry? SourceEntry { get; set; }

        // Where the image was read from - its checksum names a baseline in a shared collection (ComponentInfoWindow.Collections.cs).
        public string? FullPath { get; set; }

        // The recording its picture was drawn from, on this computer - replayed in its place (ComponentInfoWindow.Replay.cs); null
        // for an image, and for a deep capture whose recording is not here.
        public string? RecordingPath { get; set; }

        // The board's deep capture screens it was drawn from where its recording is not here (RecordingScreen) - its screen there shown,
        // locked, in its place; null for anything else.
        public string? ScreenPath { get; set; }
        public bool LabelVisible => !string.IsNullOrEmpty(this.Label);
    }

    // ###########################################################################################
    // View model for a single local file entry shown in the local files list.
    // ###########################################################################################
    public sealed class ComponentLocalFileItem
    {
        public string Name { get; set; } = string.Empty;
        public string FullPath { get; set; } = string.Empty;

        // Which root FullPath was actually resolved against - DataManager.DataRoot for an officially
        // published file, or the board's draft folder for one attached only in a local draft (see
        // DraftFileResolver). OnLocalFileButtonClick passes this back to ExternalTargetLauncher as
        // the containment root, since a drafted file's absolute path is never under DataRoot itself.
        public string SourceRoot { get; set; } = string.Empty;
    }

    // ###########################################################################################
    // View model for a single link entry shown in the links list.
    // ###########################################################################################
    public sealed class ComponentLinkItem
    {
        public string Name { get; set; } = string.Empty;
        public string Url { get; set; } = string.Empty;
    }

    // ###########################################################################################
    // Popup window that displays detailed component information in a split-panel layout.
    //
    // File map:
    //   ComponentInfoWindow.axaml.cs   - everything but what follows
    //   ComponentInfoWindow.Pinout.cs  - the pinout in a window of its own, "Show pinout in its own window when the
    //                                    component info window would scroll" (owner requests, 2026-11-07 and 2026-11-09)
    //   ComponentInfoWindow.PinList.cs - the pinout's list of pins: its rows, the pin shown and the pin pointed at lit,
    //                                    beside or under the drawing, each column as wide as its longest text
    //   ComponentInfoWindow.Regions.cs - the region buttons in the footer, one per region of the board, and the region
    //                                    label over the picture
    //   ComponentInfoWindow.Collections.cs - "Collect captures into": the board's oscilloscope collection picked, which
    //                                    "Capture into collection" captures into, to be shared for a forum's help (2026-11-26)
    //   ComponentInfoWindow.CaptureButtons.cs - "Capture new baseline" and "Capture into collection", the two ways to capture
    //                                    from here, each in the virtual oscilloscope (2026-12-06)
    //                                    - and the rows they stand in, their buttons beside what the row says or under it (2026-12-10)
    //   ComponentInfoWindow.Replay.cs  - whether the baseline shown is a "Deep capture" or an "Image", and a deep capture replayed
    //                                    in the image's place, the oscilloscope set as it is turned (2026-12-08)
    //
    // *** THIS WINDOW NEVER SETS THE OSCILLOSCOPE BY A KEY AND CAPTURES NOTHING ITSELF (owner request, 2026-12-06: "I do no longer
    // want this window to control the oscilloscope with the keyboard - only the "virtual osciloscope" should be able to control the
    // scope. Note that the "Synchronize oscilloscope" should still work as-is"). *** "Numpad controls oscilloscope", its keys, the
    // screen saved to the image folder and shown here with "Attach image to worklog", and "Capture as" went that day; a capture is
    // the virtual oscilloscope's (BaselineCaptureWindow), whichever button opens it. The digits pick a pin, numpad or not.
    // ###########################################################################################
    public partial class ComponentInfoWindow : Window
    {
        private readonly List<Bitmap> _loadedBitmaps = new List<Bitmap>();
        private CancellationTokenSource? _loadCts;

        // How wide a baseline's recording is drawn - a DS2202A's own screen is 800 (LoadImagesAsync).
        private const int RecordingDrawnWidth = 1200;

        // How many of a component's images are decoded at once (LoadImagesAsync) - as SchematicThumbnailSet.DecodedAtOnce.
        internal static int ImagesDecodedAtOnce => Math.Clamp(Environment.ProcessorCount, 1, 4);
        private string _pinBuffer = string.Empty;
        private CancellationTokenSource? _pinBufferCts;
        private CancellationTokenSource? _pinFlashCts;
        private string _localRegion = "PAL";

        // The region this window shows - its own region buttons switch it without CRT's (ShowRegionPicked), so what is captured from
        // it, and the component shown again after, is of this region (Main.CaptureBaselineAsync, ShowCapturedInPopupAsync).
        internal string RegionShown => this._localRegion;

        private string _displayTextFallback = string.Empty;
        private List<ComponentEntry> _allComponentEntries = new List<ComponentEntry>();
        private List<ComponentImageEntry> _allComponentImages = new List<ComponentImageEntry>();
        private string _boardLabel = string.Empty;
        private string _dataRoot = string.Empty;
        private string _draftBoardFolder = string.Empty;

        // The board whose published file lists the names the rows cite (DraftFileResolver).
        private string _boardIdentity = string.Empty;

        // The board's pins and replacement parts (CRT 4.0) - the component's, of the region shown, are
        // listed (ComponentPopupContent).
        private IReadOnlyList<ComponentPinEntry> _allPins = [];
        private IReadOnlyList<ComponentReplacementEntry> _allReplacements = [];

        // The component's files and links of every region, each as a row of its section.
        private IReadOnlyList<ComponentLocalFileEntry> _allLocalFiles = [];
        private IReadOnlyList<ComponentLinkEntry> _allLinks = [];

        // Each pin's net on this board by its number, from the board's KiCad data - empty without.
        private IReadOnlyDictionary<string, string> _pinNets = new Dictionary<string, string>();

        // The board's "Scope measurements" files, found, with the region of each - and those of the
        // region shown, linked under a scope baseline.
        private IReadOnlyList<(string Region, ComponentLocalFileItem Note)> _allMeasuringNotes = [];
        private IReadOnlyList<ComponentLocalFileItem> _measuringNotes = [];

        // The component's files of the region shown, as their buttons open them (RefreshFilesAndLinks) - what a capture into a
        // collection tells of them, found once, not again at every capture (code review, 2026-11-29: each capture read the
        // published board file again on the UI thread).
        private IReadOnlyList<(string Name, string File, string FullPath)> _filesShown = [];
        private bool _suppressThumbnailSelection = false;
        private double _normalWidth = 680.0;
        private double _normalHeight = 420.0;
        private int _normalX;
        private int _normalY;
        private bool _hasExplicitRegionComponents = false;

        // Image matrix for zoom and pan capabilities
        private Matrix _imageMatrix = Matrix.Identity;
        private bool _isPanningImage = false;
        private Point _panStartPoint;
        private Matrix _panStartMatrix;

        private bool _hasSeenOscilloscopeSessionTitleState;
        private bool _hasActiveOscilloscopeSessionTitleState;

        // What "Edit component" does - null on a popup that does not offer it (the Contribute tab's preview).
        private Action<string>? _editComponent;

        // ###########################################################################################
        // "Edit component" offered - with the board shown in CRT, which is the one it opens the component
        // on. A popup stays open as another board is shown, and that board may have the same label.
        // ###########################################################################################
        internal void OfferEdit(Action<string>? edit, string boardShown)
        {
            this._editComponent = edit;
            this.FollowBoardShown(boardShown);
        }

        internal void FollowBoardShown(string boardShown)
        {
            this.EditComponentButton.IsVisible =
                this._editComponent is not null &&
                string.Equals(this._boardIdentity, boardShown, StringComparison.OrdinalIgnoreCase);

            // "Capture new baseline" goes with it (ComponentInfoWindow.CaptureButtons.cs).
            this.ShowCaptureButtons();
        }

        // The popup goes first: it stands over CRT's window, and would hide the page opened.
        private void OnEditComponentClick(object? sender, RoutedEventArgs e)
        {
            Action<string>? edit = this._editComponent;
            string label = this._boardLabel;

            this.Close();
            edit?.Invoke(label);
        }

        public ComponentInfoWindow()
        {
            this.InitializeComponent();

            this.InfoPinsItemsControl.ItemsSource = this._pinRows;
            this.FitPinColumns(0);
            this.EditComponentButton.Content = PictureToolWording.EditComponent;
            ToolTip.SetTip(this.EditComponentButton, PictureToolWording.EditComponentTip);

            // Aggressively steal focus from the Main window's TextBox when interacting with this window - but never from a
            // control IN it, which a press may be on (RestoreKeyboardFocusToPopup says why).
            this.PointerPressed += (_, _) => this.Focus();
            this.PointerEntered += (_, _) =>
            {
                if (!this.IsKeyboardFocusWithin)
                {
                    this.Focus();
                }
            };

            this.Opened += (_, _) => this.RestoreKeyboardFocusToPopup();
            this.Activated += (_, _) => this.RestoreKeyboardFocusToPopup();

            // Seed the normal-size tracker and restore saved window size, splitters and state
            this._normalWidth = UserSettings.HasComponentInfoWindowLayout
                ? UserSettings.ComponentInfoWindowWidth
                : 680.0;

            this._normalHeight = UserSettings.HasComponentInfoWindowLayout
                ? UserSettings.ComponentInfoWindowHeight
                : 420.0;

            this._normalX = UserSettings.HasComponentInfoWindowLayout ? UserSettings.ComponentInfoWindowX : 0;
            this._normalY = UserSettings.HasComponentInfoWindowLayout ? UserSettings.ComponentInfoWindowY : 0;

            if (UserSettings.HasComponentInfoWindowLayout)
            {
                this.Width = UserSettings.ComponentInfoWindowWidth;
                this.Height = UserSettings.ComponentInfoWindowHeight;

                double ratio = Math.Clamp(UserSettings.ComponentInfoWindowLeftColumnRatio, 0.1, 0.9);
                this.RootGrid.ColumnDefinitions[0].Width = new GridLength(ratio, GridUnitType.Star);
                this.RootGrid.ColumnDefinitions[2].Width = new GridLength(1.0 - ratio, GridUnitType.Star);

                double thumbHeight = Math.Max(40.0, UserSettings.ComponentInfoWindowThumbnailRowHeight);
                this.LeftPanelGrid.RowDefinitions[2].Height = new GridLength(thumbHeight, GridUnitType.Pixel);

                if (string.Equals(UserSettings.ComponentInfoWindowState, "Maximized", StringComparison.OrdinalIgnoreCase))
                    this.WindowState = WindowState.Maximized;
            }

            // Restore switch states from persisted settings
            this.MousewheelZoomCheckBox.IsChecked =
                string.Equals(UserSettings.ComponentInfoScrollAction, "Image zoom", StringComparison.OrdinalIgnoreCase);

            this.SyncOscilloscopeCheckBox.IsChecked = UserSettings.ComponentInfoOscilloscopeSyncEnabled;

            this.UpdateOscilloscopeControlsAvailability();

            // Replace Checked/Unchecked with IsCheckedChanged
            this.MousewheelZoomCheckBox.IsCheckedChanged += this.OnMousewheelZoomSwitchChanged;
            this.SyncOscilloscopeCheckBox.IsCheckedChanged += this.OnSyncOscilloscopeCheckBoxChanged;

            this.ThumbnailList.SelectionChanged += this.OnThumbnailSelectionChanged;

            this.IcTestPanel.CloseRequested += this.OnIcTestPanelCloseRequested;

            // Map the interactions to the expanded top-panel boundaries area instead of the local box
            this.MainImageClickArea.PointerPressed += this.OnMainImageClickAreaPointerPressed;
            this.MainImageClickArea.PointerMoved += this.OnMainImageClickAreaPointerMoved;
            this.MainImageClickArea.PointerReleased += this.OnMainImageClickAreaPointerReleased;

            // Tunnel phase: intercepts key events before any child control (e.g. TextBox) sees them,
            // so arrow key navigation always works regardless of which control has focus.
            this.AddHandler(
                KeyDownEvent,
                this.OnWindowKeyDown,
                RoutingStrategies.Tunnel);

            // Tunnel phase: intercepts scroll wheel events on the left panel so scrolling
            // navigates thumbnails while allowing the right panel's ScrollViewer to work normally.
            this.LeftPanelGrid.AddHandler(
                PointerWheelChangedEvent,
                this.OnLeftPanelPointerWheelChanged,
                RoutingStrategies.Tunnel);

            // Keep _normalWidth/_normalHeight up to date so they always reflect the last
            // non-maximized dimensions regardless of how the window is closed.
            this.SizeChanged += (_, _) =>
            {
                if (this.WindowState == WindowState.Normal)
                {
                    this._normalWidth = this.Width;
                    this._normalHeight = this.Height;
                }
            };

            // Keep _normalX/_normalY up to date so a reopened single-instance popup can restore
            // the last on-screen position instead of re-cascading from the main window.
            this.PositionChanged += (_, _) =>
            {
                if (this.WindowState == WindowState.Normal)
                {
                    this._normalX = this.Position.X;
                    this._normalY = this.Position.Y;
                }
            };

            this.Closing += (_, _) =>
            {
                string state = this.WindowState == WindowState.Maximized ? "Maximized" : "Normal";

                // Always use _normalWidth/_normalHeight so maximized dimensions never overwrite
                // the restored size that will be used when the window opens in Normal state.
                double leftWidth = this.LeftPanelGrid.Bounds.Width;
                double splitterThickness = 4.0;
                double rightWidth = this.RootGrid.Bounds.Width - leftWidth - splitterThickness;
                double leftRatio = (leftWidth + rightWidth) > 0.0
                    ? leftWidth / (leftWidth + rightWidth)
                    : 0.5;

                double thumbHeight = this.ThumbnailList.Bounds.Height;
                if (thumbHeight <= 0.0)
                    thumbHeight = UserSettings.ComponentInfoWindowThumbnailRowHeight;

                UserSettings.SaveComponentInfoWindowLayout(state, this._normalWidth, this._normalHeight, leftRatio, thumbHeight, this._normalX, this._normalY);
            };

            this.WirePinoutWindow();
            this.WireReplay();
            this.WireTitleRow();
            this.WireCollectionRow();

            this.Closed += (_, _) =>
            {
                this.LetGoOfPinoutWindow();

                // A deep capture replayed stops, and nothing more of it is sent to the oscilloscope (ComponentInfoWindow.Replay.cs).
                this.LetGoOfReplay();

                // Its virtual oscilloscope goes with it - it captures for the image shown here (ComponentInfoWindow.CaptureButtons.cs).
                this.CloseCollectionCapture();

                // An IC test still running goes with it (IcTestPanel.Stop; code review, 2026-12-07).
                this.IcTestPanel.Stop();
                this._loadCts?.Cancel();
                this._pinBufferCts?.Cancel();
                this._pinFlashCts?.Cancel();
                foreach (var bmp in this._loadedBitmaps)
                    bmp.Dispose();
                this._loadedBitmaps.Clear();
            };
        }

        // ###########################################################################################
        // Restores a keyboard focus target inside the popup whenever it opens or becomes active.
        // This keeps Escape and other keyboard shortcuts working after clicking the native window frame.
        //
        // *** NEVER WHEN THE FOCUS IS IN THE POPUP ALREADY (owner report, 2026-11-08: "Edit component" needed a second
        // click). *** A press on a button in the popup while CRT's window is in front activates the popup with that very
        // press, and this runs AFTER it - posted - once the press has put the focus on the button: moved away, the button
        // let go of its press (Avalonia's Button.OnLostFocus) and the release clicked nothing. The keys reach the popup
        // whatever in it has the focus (OnWindowKeyDown, on the tunnel route).
        // ###########################################################################################
        private void RestoreKeyboardFocusToPopup()
        {
            Dispatcher.UIThread.Post(() =>
            {
                if (!this.IsVisible || this.IsKeyboardFocusWithin)
                    return;

                this.Focus();
                this.RootGrid.Focus();
            }, DispatcherPriority.Input);
        }

        // ###########################################################################################
        // Intercepts key events at the tunnel phase so Escape, Left, Right and Enter always work
        // regardless of which child control currently has focus.
        // ###########################################################################################
        private void OnWindowKeyDown(object? sender, KeyEventArgs e)
        {
            if (e.Key == Key.Escape)
            {
                this.Close();
                e.Handled = true;
                return;
            }

            // A deep capture replayed in the image's place: Up and Down its trigger level, numpad + and - its time (ComponentInfoWindow.Replay.cs).
            if (this.TakeReplayKey(e))
            {
                e.Handled = true;
                return;
            }

            if (e.Key == Key.Left)
            {
                this.NavigateThumbnails(-1);
                e.Handled = true;
                return;
            }

            if (e.Key == Key.Right)
            {
                this.NavigateThumbnails(1);
                e.Handled = true;
                return;
            }

            if (e.Key == Key.Space || e.Key == Key.Enter)
            {
                this.ThumbnailList.SelectedIndex = 0;
                this.ThumbnailList.ScrollIntoView(this.ThumbnailList.SelectedItem!);
                e.Handled = true;
                return;
            }

            // Digit keys, the top row's and the numpad's alike, pick a pin - the numpad set the oscilloscope here until 2026-12-06.
            int digitValue = -1;
            if (e.Key >= Key.D0 && e.Key <= Key.D9)
                digitValue = (int)e.Key - (int)Key.D0;
            else if (e.Key >= Key.NumPad0 && e.Key <= Key.NumPad9)
                digitValue = (int)e.Key - (int)Key.NumPad0;

            if (digitValue >= 0)
            {
                this.HandlePinDigit((char)('0' + digitValue));
                e.Handled = true;
            }
        }

        // ###########################################################################################
        // Appends the typed digit to the pin buffer, immediately navigates to the first image whose
        // Pin matches the buffer, shows a flash overlay, and clears the buffer after a debounce pause.
        // ###########################################################################################
        private async void HandlePinDigit(char digit)
        {
            // Guarded as a whole (code review, 2026-10-13): an "async void" handler has no caller,
            // so an exception after an await reached App's handler and ended CRT. Logged, and CRT goes on.
            try
            {
                this._pinBuffer += digit;

                // Reset the debounce timer so the buffer is only cleared after typing pauses
                this._pinBufferCts?.Cancel();
                this._pinBufferCts = new CancellationTokenSource();
                var bufferCts = this._pinBufferCts;

                var items = this.ThumbnailList.ItemsSource as List<ComponentImageItem>;
                if (items != null && items.Count > 0)
                {
                    // By the rule a click on the pin goes by (GoToPin): "2 [64K]" is pin 2.
                    int matchIndex = ComponentPopupContent.FirstImageOfPin(items.Select(item => item.Pin).ToList(), this._pinBuffer);

                    if (matchIndex >= 0)
                    {
                        this.ThumbnailList.SelectedIndex = matchIndex;
                        this.ThumbnailList.ScrollIntoView(this.ThumbnailList.SelectedItem!);
                        this.ShowPinFlashAsync($"{this._pinBuffer}");
                    }
                    else
                    {
                        this.ShowPinFlashAsync("Not found");
                    }
                }

                try
                {
                    await Task.Delay(600, bufferCts.Token);
                    this._pinBuffer = string.Empty;
                }
                catch (OperationCanceledException) { }
            }
            catch (Exception ex)
            {
                Logger.Critical($"HandlePinDigit failed - [{ex}]");
            }
        }

        // ###########################################################################################
        // Displays a large centered "Pin X" label over the main image for 1.2 seconds.
        // Cancels and replaces any currently running flash.
        // ###########################################################################################
        private async void ShowPinFlashAsync(string text)
        {
            // Guarded as a whole (code review, 2026-10-13): an "async void" handler has no caller,
            // so an exception after an await reached App's handler and ended CRT. Logged, and CRT goes on.
            try
            {
                this._pinFlashCts?.Cancel();
                this._pinFlashCts = new CancellationTokenSource();
                var cts = this._pinFlashCts;

                this.PinFlashText.Text = text;
                this.PinFlashBorder.IsVisible = true;

                try
                {
                    await Task.Delay(800, cts.Token);
                    this.PinFlashBorder.IsVisible = false;
                }
                catch (OperationCanceledException) { }
            }
            catch (Exception ex)
            {
                Logger.Critical($"ShowPinFlashAsync failed - [{ex}]");
            }
        }

        // ###########################################################################################
        // Intercepts scroll wheel events at the tunnel phase on the left panel and maps them to
        // thumbnail navigation. Scroll up → next (right), scroll down → previous (left).
        //
        // ANYWHERE IN THE LEFT PANEL BUT ON THE IMAGE ITSELF OR A DEEP CAPTURE'S SCREEN (owner request, 2026-12-08: "make the
        // mousewheel scroll thumbnails, whenever the mouse cursor is not hovering the exact image or deep scan (only in the left-side
        // panel)"): "Mousewheel will zoom image" zooms only with the pointer on the image as it is drawn - zoomed and moved too - and a
        // deep capture's screen zooms its replay; the room round them, the replay's buttons and line, the thumbnails all go to the
        // image before or after. Anywhere in the image's area until then, and the replay's whole panel.
        // ###########################################################################################
        private void OnLeftPanelPointerWheelChanged(object? sender, PointerWheelEventArgs e)
        {
            // Over a deep capture's screen, the wheel is the replay's - it zooms where the pointer is (ComponentInfoWindow.Replay.cs).
            if (this.IsPointerOnReplayScreen(e))
            {
                return;
            }

            if (string.Equals(UserSettings.ComponentInfoScrollAction, "Image zoom", StringComparison.OrdinalIgnoreCase) && this.IsPointerOnImage(e))
            {
                // A sideways scroll has no zoom in it (ViewportMath.ComputeWheelZoomFactor) - nor did its factor of 1 reset the zoom.
                if (e.Delta.Y == 0)
                {
                    e.Handled = true;
                    return;
                }

                // We base our scaling layout transforms natively on the inner image dimensions accurately.
                var pos = e.GetPosition(this.MainImageContainer);
                double delta = ViewportMath.ComputeWheelZoomFactor(e.Delta.Y, 1.2);

                double newScale = this._imageMatrix.M11 * delta;

                // Stop zooming out past the original 100% boundary limit. Snaps back precisely to exact initial layout matrix limits.
                if (newScale <= 1.0)
                {
                    this.ResetImageZoom();
                    e.Handled = true;
                    return;
                }

                if (newScale > 10.0)
                    return;

                var zoomMatrix = Matrix.CreateTranslation(-pos.X, -pos.Y)
                               * Matrix.CreateScale(delta, delta)
                               * Matrix.CreateTranslation(pos.X, pos.Y);

                this._imageMatrix = zoomMatrix * this._imageMatrix;

                if (this.MainImageContainer.RenderTransform is MatrixTransform mt)
                    mt.Matrix = this._imageMatrix;
                else
                    this.MainImageContainer.RenderTransform = new MatrixTransform(this._imageMatrix);

                e.Handled = true;
            }
            else
            {
                // Original navigation mode or pointer is located securely over the thumbnail panel
                if (e.Delta.Y > 0)
                    this.NavigateThumbnails(1);
                else if (e.Delta.Y < 0)
                    this.NavigateThumbnails(-1);

                e.Handled = true;
            }
        }

        // ###########################################################################################
        // Whether the pointer is on the image as it is drawn: inside its frame, which fits the picture (Stretch Uniform, centred) - in
        // the frame's own coordinates, so through its zoom and move - and inside the area showing it, which clips what is zoomed past it.
        // ###########################################################################################
        private bool IsPointerOnImage(PointerEventArgs e)
        {
            if (!this.MainImageContainer.IsVisible || this.MainComponentImage.Source is null)
            {
                return false;
            }

            Point inArea = e.GetPosition(this.MainImageClickArea);
            Point inImage = e.GetPosition(this.MainImageContainer);

            return inArea.X >= 0 && inArea.Y >= 0 && inArea.X <= this.MainImageClickArea.Bounds.Width && inArea.Y <= this.MainImageClickArea.Bounds.Height &&
                   inImage.X >= 0 && inImage.Y >= 0 && inImage.X <= this.MainImageContainer.Bounds.Width && inImage.Y <= this.MainImageContainer.Bounds.Height;
        }

        // ###########################################################################################
        // Handles panning setup with the right or the middle button - the Schematics tab's way, CRT's one way (owner
        // request, 2026-11-06: "the same pan functionality as present in the 'Schematics' tab"; PanGesture - the right
        // button alone until then). Left clicks clear zoom and jump to first thumbnail.
        // ###########################################################################################
        private void OnMainImageClickAreaPointerPressed(object? sender, PointerPressedEventArgs e)
        {
            // A press on a deep capture replayed is the replay's (ComponentInfoWindow.Replay.cs).
            if (this.IsOnReplay(e.Source))
            {
                return;
            }

            var pointer = e.GetCurrentPoint(this.MainImageClickArea);

            if (PanGesture.IsPanPress(pointer.Properties))
            {
                this._isPanningImage = true;
                this._panStartPoint = e.GetPosition(this.MainImageClickArea);
                this._panStartMatrix = this._imageMatrix;
                this.MainImageClickArea.Cursor = new Cursor(StandardCursorType.SizeAll);
                e.Pointer.Capture(this.MainImageClickArea);
                e.Handled = true;
            }
            else if (pointer.Properties.IsLeftButtonPressed)
            {
                this.ThumbnailList.SelectedIndex = 0;
                this.ThumbnailList.ScrollIntoView(this.ThumbnailList.SelectedItem!);
                e.Handled = true;
            }
        }

        // ###########################################################################################
        // Performs matrix transforms while capturing mouse to visually drag the zoomed image location.
        // ###########################################################################################
        private void OnMainImageClickAreaPointerMoved(object? sender, PointerEventArgs e)
        {
            if (this._isPanningImage)
            {
                var point = e.GetPosition(this.MainImageClickArea);
                var delta = point - this._panStartPoint;
                this._imageMatrix = this._panStartMatrix * Matrix.CreateTranslation(delta.X, delta.Y);
                if (this.MainImageContainer.RenderTransform is MatrixTransform mt)
                    mt.Matrix = this._imageMatrix;
                e.Handled = true;
            }
        }

        // ###########################################################################################
        // Securely resets zoom matrices entirely to fit exactly and perfectly bounds back inside margins.
        // ###########################################################################################
        private void ResetImageZoom()
        {
            this._imageMatrix = Matrix.Identity;
            if (this.MainImageContainer.RenderTransform is MatrixTransform mt)
            {
                mt.Matrix = this._imageMatrix;
            }
            else
            {
                this.MainImageContainer.RenderTransform = new MatrixTransform(this._imageMatrix);
            }
        }

        // ###########################################################################################
        // Finalizes drag status and releases cursor holds natively back to system expectations.
        // ###########################################################################################
        private void OnMainImageClickAreaPointerReleased(object? sender, PointerReleasedEventArgs e)
        {
            if (this._isPanningImage)
            {
                this._isPanningImage = false;
                this.MainImageClickArea.Cursor = Cursor.Default;
                e.Pointer.Capture(null);
                e.Handled = true;
            }
        }

        // ###########################################################################################
        // Saves the mousewheel zoom switch state to the persisted component info settings.
        // ###########################################################################################
        private void OnMousewheelZoomSwitchChanged(object? sender, RoutedEventArgs e)
        {
            UserSettings.ComponentInfoScrollAction =
                this.MousewheelZoomCheckBox.IsChecked == true
                    ? "Image zoom"
                    : "Image change";
        }

        // ###########################################################################################
        // Updates popup content with the currently targeted component and loads matching images.
        // ###########################################################################################
        public void SetComponent(
            string boardLabel,
            string displayText,
            List<ComponentEntry> componentEntries,
            List<ComponentImageEntry> componentImages,
            List<ComponentLocalFileEntry> localFiles,
            List<ComponentLinkEntry> links,
            string region,
            string dataRoot,

            // The board's regions (BoardRegions.Of; 2026-11-09: names of its own since) - none for a board without them. Its
            // only say in the matter since 2026-11-09 (code review: a flag beside it, "has regions", was written and then
            // overwritten from these, its own reading used by no caller).
            IReadOnlyList<string> regions,
            string draftBoardFolder = "",
            string boardIdentity = "",
            IReadOnlyList<ComponentPinEntry>? pins = null,
            IReadOnlyList<ComponentReplacementEntry>? replacements = null,

            // The board's own files - its "Scope measurements" ones say how the baselines were measured
            // (ScopeMeasurementFiles, 2026-10-26), linked under a scope baseline.
            IReadOnlyList<BoardLocalFileEntry>? boardFiles = null,

            // Each pin's net on this board, by its number - from the board's KiCad data, as the
            // Schematics tab has it loaded (KiCadComponentPins.NetsByPin); null without.
            IReadOnlyDictionary<string, string>? pinNets = null)
        {
            ArgumentNullException.ThrowIfNull(regions);

            // Another component shown: the virtual oscilloscope capturing for this one's image goes (ComponentInfoWindow.CaptureButtons.cs).
            // ### The same label on another board is another component (code review, 2026-12-07): the popup is kept as another
            // board is shown, and the virtual oscilloscope stayed, capturing into the first board's collection.
            if (!string.Equals(boardLabel, this._boardLabel, StringComparison.OrdinalIgnoreCase) ||
                !string.Equals(boardIdentity, this._boardIdentity, StringComparison.OrdinalIgnoreCase))
                this.CloseCollectionCapture();

            this._allPins = pins ?? [];
            this._allReplacements = replacements ?? [];
            this._pinNets = pinNets ?? new Dictionary<string, string>();

            // Found as the component's own files are - see below - each with the root it came from.
            var listings = new BoardFileListings();

            this._allMeasuringNotes = ScopeMeasurementFiles.Among(boardFiles)
                .Select(note => (note.Region, ComponentInfoWindow.FoundFile(note.Name, note.File, dataRoot, draftBoardFolder, boardIdentity, listings)))
                .ToList();

            // Reset pin navigation state whenever a new component is loaded
            this._pinBufferCts?.Cancel();
            this._pinBuffer = string.Empty;
            this._pinFlashCts?.Cancel();
            this.PinFlashBorder.IsVisible = false;

            this._allLocalFiles = localFiles;
            this._allLinks = links;

            // Store state for region toggling; reset local region to the global value on each load
            this._boardLabel = boardLabel;
            this._displayTextFallback = displayText;
            this._allComponentEntries = componentEntries;
            this._allComponentImages = componentImages;
            this._dataRoot = dataRoot;
            this._draftBoardFolder = draftBoardFolder;
            this._boardIdentity = boardIdentity;
            this._localRegion = region;
            this._regions = regions;
            this._hasExplicitRegionComponents = this._regions.Count > 0;
            this.UpdateRegionButtonsState();

            // Reset selection on initial load so a lingering pin from a previous component
            // is never accidentally matched against this component's image list
            this.RefreshImages(resetSelection: true);
        }

        // ###########################################################################################
        // THE COMPONENT'S FILES AND LINKS OF THE REGION SHOWN (owner request, 2026-11-02: each can be of
        // one region) - after the component is loaded and whenever the region is switched.
        //
        // Local files are resolved through the same draft-first rule every other BoardData File value
        // uses - see DraftFileResolver. SourceRoot records which root the path actually came from, so
        // OnLocalFileButtonClick can hand ExternalTargetLauncher the matching containment root rather than
        // always DataRoot.
        //
        // *** THE ROOT COMES FROM THE RESOLVER, NEVER FROM A SECOND GUESS HERE. *** This used to derive it
        // as "drafted only when the official copy is missing" - the old official-first order. Once the
        // order flipped, a file present in BOTH trees (every file a seeded draft copies) resolved to the
        // draft path but was tagged with the data root, and the launcher's containment check refused it:
        // the button silently did nothing on every drafted board.
        //
        // Asked at every PAL/NTSC click, on the UI thread, so ONE lookup's memory of the board file serves
        // them all (Main.ResourceFilesOf has why; code review, 2026-11-02).
        // ###########################################################################################
        private void RefreshFilesAndLinks()
        {
            this._measuringNotes = this._allMeasuringNotes
                .Where(entry => ComponentPaneEdits.InRegion(entry.Region, this._localRegion))
                .Select(entry => entry.Note)
                .ToList();

            var listings = new BoardFileListings();

            List<ComponentLocalFileEntry> files = ComponentPopupContent.FilesOf(this._allLocalFiles, this._boardLabel, this._localRegion);
            List<ComponentLocalFileItem> found = files
                .Select(f => ComponentInfoWindow.FoundFile(f.Name, f.File, this._dataRoot, this._draftBoardFolder, this._boardIdentity, listings))
                .ToList();

            this._filesShown = files.Zip(found, (file, item) => (file.Name, file.File, item.FullPath)).ToList();
            this.LocalFilesSection.IsVisible = files.Count > 0;
            this.LocalFilesItemsControl.ItemsSource = files.Count > 0 ? found : null;

            List<ComponentLinkEntry> links = ComponentPopupContent.LinksOf(this._allLinks, this._boardLabel, this._localRegion);
            this.LinksSection.IsVisible = links.Count > 0;
            this.LinksItemsControl.ItemsSource = links.Count > 0
                ? links.Select(l => new ComponentLinkItem { Name = l.Name, Url = l.Url }).ToList()
                : null;
        }

        // A file of the board found, with the root it was found under - a file found nowhere still names
        // where the data root would have it.
        internal static ComponentLocalFileItem FoundFile(
            string name,
            string file,
            string dataRoot,
            string draftBoardFolder,
            string boardIdentity,
            BoardFileListings listings)
        {
            DraftFileResolution? resolved = DraftFileResolver.ResolveWithSource(dataRoot, draftBoardFolder, file, boardIdentity, listings);

            return new ComponentLocalFileItem
            {
                Name = name,
                FullPath = resolved?.FullPath ?? DraftFileResolver.PathUnderDataRoot(dataRoot, file),
                SourceRoot = resolved?.Root ?? dataRoot,
            };
        }

        // ###########################################################################################
        // Updates the main image, NoImageText, info overlay, counter and note when selection changes.
        // Also schedules a debounced oscilloscope auto-sync when the selected image contains scope data.
        // ###########################################################################################
        private void OnThumbnailSelectionChanged(object? sender, SelectionChangedEventArgs e)
        {
            if (this._suppressThumbnailSelection)
                return;

            this.ResetImageZoom();

            var selected = this.ThumbnailList.SelectedItem as ComponentImageItem;
            this.MainComponentImage.Source = selected?.ImageSource;
            this.NoImageText.IsVisible = selected?.ImageSource == null;
            this.UpdateInfoOverlay();
            this.UpdateImageCounter();
            this.UpdateImageNote(selected);
            this.ShowViewedPin(selected);
            this.ScheduleSelectedOscilloscopeImageSync(selected);
            this.ShowCaptureButtons();
            this.ShowKindAndReplay(selected);
        }

        // ###########################################################################################
        // Opens the clicked component local file in the OS default application.
        // ###########################################################################################
        private void OnLocalFileButtonClick(object? sender, RoutedEventArgs e)
        {
            if (sender is not Button { Tag: ComponentLocalFileItem item })
                return;

            // item.FullPath may resolve under the board's draft folder rather than DataRoot (a file
            // attached only in a local draft) - item.SourceRoot names whichever root it actually came
            // from, so ExternalTargetLauncher's containment check is applied against the right one.
            ExternalTargetLauncher.OpenOrSay(item.FullPath, item.SourceRoot);
        }

        // ###########################################################################################
        // Opens the clicked component link in the OS default browser.
        // ###########################################################################################
        private void OnLinkButtonClick(object? sender, RoutedEventArgs e)
        {
            if (sender is not Button { Tag: ComponentLinkItem item })
                return;

            this.OpenExternalTarget(item.Url);
        }

        // ###########################################################################################
        // Opens a file path or URL using the operating system's default handler only after strict
        // validation. URLs are limited to HTTP/HTTPS and local files must remain inside data-root.
        // ###########################################################################################
        private void OpenExternalTarget(string target)
        {
            ExternalTargetLauncher.OpenOrSay(target, this._dataRoot);
        }

        // ###########################################################################################
        // Opens the help page describing MiniPro programmer usage.
        // ###########################################################################################
        private void OnMiniProHelpClick(object? sender, RoutedEventArgs e)
        {
            this.OpenExternalTarget(AppConfig.WikiPageUrl(AppConfig.WikiPageMiniPro));
        }

        // ###########################################################################################
        // Opens the help page describing oscilloscope synchronization.
        // ###########################################################################################
        private void OnSyncOscilloscopeHelpClick(object? sender, RoutedEventArgs e)
        {
            this.OpenExternalTarget(AppConfig.WikiPageUrl(AppConfig.WikiPageScopeSync));
        }

        // ###########################################################################################
        // Refreshes the image info overlays from the currently selected thumbnail item.
        // ###########################################################################################
        private void UpdateInfoOverlay()
        {
            var selected = this.ThumbnailList.SelectedItem as ComponentImageItem;

            string? pin = selected?.Label;
            string? name = selected?.Name;

            // Suppress the pin/name label when it is identical to the name label
            bool pinSameAsName = !string.IsNullOrWhiteSpace(pin) &&
                                 string.Equals(pin, name, StringComparison.OrdinalIgnoreCase);

            SetInfoLabel(this.InfoPinBorder, this.InfoPinText, pinSameAsName ? null : pin);
            SetInfoLabel(this.InfoNameBorder, this.InfoNameText, name);
            SetInfoLabel(this.InfoOscBorder, this.InfoOscText, selected?.ExpectedOscilloscopeReading);

            // A deep capture replayed says its settings on its screen, as it is turned - none of the badges (ComponentInfoWindow.Replay.cs).
            bool replayed = this.InfoReplay.IsVisible;

            SetInfoLabelPair(
                this.InfoScopeTimeDivBorder,
                this.InfoScopeTimeDivPrefixText,
                this.InfoScopeTimeDivValueText,
                "T/DIV:",
                replayed ? null : Handlers.DataHandling.MicroSign.Shown(selected?.TimeDiv));

            SetInfoLabelPair(
                this.InfoScopeVoltsDivBorder,
                this.InfoScopeVoltsDivPrefixText,
                this.InfoScopeVoltsDivValueText,
                "V/DIV:",
                replayed ? null : selected?.VoltsDiv);

            SetInfoLabelPair(
                this.InfoScopeTriggerBorder,
                this.InfoScopeTriggerPrefixText,
                this.InfoScopeTriggerValueText,
                "T:",
                replayed ? null : selected?.TriggerLevelVolts);
        }

        // ###########################################################################################
        // Shows or hides the "Image note" section based on the selected thumbnail's note text.
        // ###########################################################################################
        private void UpdateImageNote(ComponentImageItem? item)
        {
            string? note = item?.Note;
            bool show = !string.IsNullOrWhiteSpace(note);
            this.ImageNoteSection.IsVisible = show;

            // Formatted as it was typed - bold, italic, bullets (RichNote, 2026-11-07) - in a box only read, so it can be
            // selected and copied as before.
            if (show)
                this.InfoNote.Markup = RichNote.TrimMarkup(note);

            // What a scope baseline was measured under (CRT 4.0) - beside its note - and, for any
            // baseline, how the board's were measured: its "Scope measurements" files (2026-10-26).
            string? conditions = ComponentPopupContent.BaselineConditions(item?.SourceEntry);
            bool notes = item?.SourceEntry is { } image && ComponentImageKinds.IsScopeBaseline(image) && this._measuringNotes.Count > 0;

            this.BaselineConditionsSection.IsVisible = conditions is not null || notes;
            this.InfoBaselineConditions.IsVisible = conditions is not null;
            this.InfoBaselineConditions.Text = conditions ?? string.Empty;
            this.InfoMeasuringNotesLabel.IsVisible = notes;
            this.InfoMeasuringNotesItemsControl.IsVisible = notes;
            this.InfoMeasuringNotesItemsControl.ItemsSource = notes ? this._measuringNotes : null;
        }

        // ###########################################################################################
        // Shows or hides a single info label border depending on whether value is non-empty.
        // ###########################################################################################
        private static void SetInfoLabel(Border border, TextBlock textBlock, string? value)
        {
            bool show = !string.IsNullOrWhiteSpace(value);
            border.IsVisible = show;
            if (show)
                textBlock.Text = value;
        }

        // ###########################################################################################
        // Shows or hides a compact two-part info label where the prefix stays normal and the value
        // is rendered bold. Hidden when the value is empty.
        // ###########################################################################################
        private static void SetInfoLabelPair(Border border, TextBlock prefixTextBlock, TextBlock valueTextBlock, string prefix, string? value)
        {
            string trimmed = ScopeFormatting.NormalizeScopeOverlayValue(value);
            bool show = !string.IsNullOrWhiteSpace(trimmed);

            border.IsVisible = show;
            if (!show)
            {
                prefixTextBlock.Text = string.Empty;
                valueTextBlock.Text = string.Empty;
                return;
            }

            prefixTextBlock.Text = prefix;
            valueTextBlock.Text = trimmed;
        }

        // ###########################################################################################
        // Refreshes the "Image X of Y" counter; hidden when fewer than 2 images are loaded.
        // ###########################################################################################
        private void UpdateImageCounter()
        {
            var items = this.ThumbnailList.ItemsSource as List<ComponentImageItem>;
            int total = items?.Count ?? 0;
            int index = this.ThumbnailList.SelectedIndex;

            bool show = total > 1 && index >= 0;
            this.ImageCounterBorder.IsVisible = show;

            if (show)
                this.ImageCounterText.Text = $"Image {index + 1} of {total}";
        }

        // ###########################################################################################
        // Moves the thumbnail selection left or right by the given delta and scrolls it into view.
        // Wraps around: going left from the first item lands on the last, and vice versa.
        // ###########################################################################################
        private void NavigateThumbnails(int delta)
        {
            var items = this.ThumbnailList.ItemsSource as List<ComponentImageItem>;
            if (items == null || items.Count == 0)
                return;

            int newIndex = (this.ThumbnailList.SelectedIndex + delta + items.Count) % items.Count;
            if (newIndex == this.ThumbnailList.SelectedIndex)
                return;

            this.ThumbnailList.SelectedIndex = newIndex;
            this.ThumbnailList.ScrollIntoView(this.ThumbnailList.SelectedItem!);
        }

        // ###########################################################################################
        // Loads component images on a background thread, then populates the gallery and main image.
        // Entries with neither a File nor a recording are excluded so no empty thumbnail placeholders are shown; a baseline
        // with a recording on this computer is drawn from it (RecordingPicture).
        // ###########################################################################################
        private async Task LoadImagesAsync(List<ComponentImageEntry> entries, string dataRoot, string? preservePin = null, int pinOrdinal = 0)
        {
            // Guarded as a whole (code review, 2026-10-13): nobody but a test awaits it (an "async void" until 2026-12-09), so an
            // exception after an await reached App's handler and ended CRT. Logged, and CRT goes on.
            try
            {
                this._loadCts?.Cancel();
                this._loadCts = new CancellationTokenSource();
                var cts = this._loadCts;
                string draftBoardFolder = this._draftBoardFolder;
                string boardIdentity = this._boardIdentity;

                var displayableEntries = entries
                    .Where(ComponentImageQueries.HasDisplayableImageFile)
                    .ToList();

                if (displayableEntries.Count == 0)
                {
                    this.DisposeLoadedBitmaps();
                    this.ScheduleSelectedOscilloscopeImageSync(null);
                    return;
                }

                // *** SEVERAL AT ONCE (2026-11-16, performance walkthrough). *** One after another, a component with many
                // images - U19's 81 baselines - waited for every decode in turn before any image showed. In order still:
                // each image has its place, and a load overtaken stops starting new decodes.
                var loaded = await Task.Run(() =>
                {
                    var bitmaps = new Bitmap?[displayableEntries.Count];
                    var paths = new string?[displayableEntries.Count];
                    var recordings = new string?[displayableEntries.Count];
                    var screens = new string?[displayableEntries.Count];

                    try
                    {
                        Parallel.For(
                            0,
                            displayableEntries.Count,
                            new ParallelOptions { MaxDegreeOfParallelism = ComponentInfoWindow.ImagesDecodedAtOnce, CancellationToken = cts.Token },
                            at =>
                            {
                                var entry = displayableEntries[at];

                                try
                                {
                                    // An image attached only in a local draft (not yet synced under Data/) is
                                    // resolved via the same official-first/draft-fallback rule every other
                                    // BoardData File value now uses - see DraftFileResolver.
                                    var fullPath = RecordingPicture.PathOf(entry, name => DraftFileResolver.Resolve(dataRoot, draftBoardFolder, name, boardIdentity)) ??
                                        DraftFileResolver.PathUnderDataRoot(dataRoot, entry.File);
                                    if (RecordingPicture.IsDrawn(fullPath))
                                    {
                                        // Whether its recording is here is not whether it could be drawn (code review loop, 2026-12-09: a
                                        // damaged recording on this computer read "Deep capture - not downloaded") - one that cannot be read is
                                        // a deep capture whose replay says so in the log, its place showing no image.
                                        recordings[at] = OscilloscopeRecording.IsRecording(fullPath) ? fullPath : null;
                                        bitmaps[at] = RecordingPicture.OfFile(fullPath!, ComponentInfoWindow.RecordingDrawnWidth, entry.ThumbnailView, entry.Recording);
                                        screens[at] = bitmaps[at] is null || !RecordingScreen.IsScreensFilePath(fullPath) ? null : fullPath;
                                    }
                                    else if (File.Exists(fullPath))
                                    {
                                        bitmaps[at] = new Bitmap(fullPath);
                                        paths[at] = fullPath;
                                    }
                                }
                                catch
                                {
                                    // A malformed File value (e.g. from hand-edited or contributed board data)
                                    // should skip this one image, not crash the whole load - this method has
                                    // no caller-side exception handling since it is async void.
                                }
                            });
                    }
                    catch (OperationCanceledException)
                    {
                        // Overtaken: what was decoded is let go of below, as an overtaken load's always was.
                    }

                    return displayableEntries.Select((entry, at) => (Entry: entry, Bitmap: bitmaps[at], Path: paths[at], Recording: recordings[at], Screen: screens[at])).ToList();
                });

                if (cts.Token.IsCancellationRequested)
                {
                    foreach (var (_, bmp, _, _, _) in loaded)
                        bmp?.Dispose();
                    return;
                }

                // Stage new bitmaps before touching the UI so old images stay visible until the swap
                var oldBitmaps = new List<Bitmap>(this._loadedBitmaps);
                this._loadedBitmaps.Clear();

                foreach (var (_, bmp, _, _, _) in loaded)
                {
                    if (bmp != null)
                        this._loadedBitmaps.Add(bmp);
                }

                var items = loaded
                    .Select(x => new ComponentImageItem
                    {
                        ImageSource = x.Bitmap,
                        Label = ComponentImageQueries.BuildImageLabel(x.Entry),
                        Pin = x.Entry.Pin.Trim(),
                        Name = x.Entry.Name,
                        ExpectedOscilloscopeReading = x.Entry.ExpectedOscilloscopeReading,
                        TimeDiv = x.Entry.TimeDiv,
                        VoltsDiv = x.Entry.VoltsDiv,
                        TriggerLevelVolts = x.Entry.TriggerLevelVolts,
                        Note = x.Entry.Note,
                        SourceEntry = x.Entry,
                        FullPath = x.Path,
                        RecordingPath = x.Recording,
                        ScreenPath = x.Screen
                    })
                    .ToList();

                // Resolve target index: restore same pin if found in the new set - its `pinOrdinal`-th image where it has that many,
                // else its first - otherwise first item
                int targetIndex = 0;
                if (!string.IsNullOrEmpty(preservePin))
                {
                    List<int> pinIndexes = items
                        .Select((item, index) => (item, index))
                        .Where(x => string.Equals(x.item.Pin, preservePin, StringComparison.OrdinalIgnoreCase))
                        .Select(x => x.index)
                        .ToList();
                    if (pinIndexes.Count > 0)
                        targetIndex = pinIndexes[Math.Clamp(pinOrdinal, 0, pinIndexes.Count - 1)];
                }

                // Suppress selection events during the atomic ItemsSource + SelectedIndex swap.
                // Without this, the transient null-selection state would blank the main image (blink).
                this._suppressThumbnailSelection = true;
                this.ThumbnailList.ItemsSource = items;
                if (items.Count > 0)
                {
                    this.ThumbnailList.SelectedIndex = targetIndex;
                    this.ThumbnailList.ScrollIntoView(this.ThumbnailList.SelectedItem!);
                }
                this._suppressThumbnailSelection = false;

                // Manually apply what OnThumbnailSelectionChanged would have done
                var selected = this.ThumbnailList.SelectedItem as ComponentImageItem;
                this.MainComponentImage.Source = selected?.ImageSource;
                this.NoImageText.IsVisible = selected?.ImageSource == null;
                this.UpdateInfoOverlay();
                this.UpdateImageCounter();
                this.UpdateImageNote(selected);
                this.ShowViewedPin(selected);
                this.ScheduleSelectedOscilloscopeImageSync(selected);
                this.ShowCaptureButtons();
                this.ShowKindAndReplay(selected);

                // Dispose the previous bitmaps only after the UI has fully transitioned to the new set
                foreach (var bmp in oldBitmaps)
                    bmp.Dispose();
            }
            catch (Exception ex)
            {
                Logger.Critical($"LoadImagesAsync failed - [{ex}]");
            }
        }

        // ###########################################################################################
        // Clears UI image references, resets the image note section, and disposes loaded bitmaps.
        // ###########################################################################################
        private void DisposeLoadedBitmaps()
        {
            this.MainComponentImage.Source = null;
            this.ThumbnailList.ItemsSource = null;
            this.ImageNoteSection.IsVisible = false;

            // No image: no kind to say, nothing replayed.
            this.ShowKindAndReplay(null);

            foreach (var bmp in this._loadedBitmaps)
                bmp.Dispose();

            this._loadedBitmaps.Clear();
        }

        // ###########################################################################################
        // Re-filters the stored image list for the current local region and triggers an async reload.
        // Entries without a File value are excluded from the thumbnail gallery.
        // ###########################################################################################
        private void RefreshImages(bool resetSelection = false)
        {
            // Update text fields immediately so they reflect the new region before images finish loading
            this.RefreshComponentText();
            this.RefreshFilesAndLinks();

            // Capture the current pin so the same gallery position can be restored after the reload,
            // unless this is a full component reset where selection should always start at index 0 - or at the image asked for
            // (ShowImagePlaceNext - the same image again once a capture went in, Main.ShowCapturedInPopupAsync).
            var currentPin = resetSelection ? this.thisImagePlaceToShow?.Pin : (this.ThumbnailList.SelectedItem as ComponentImageItem)?.Pin;
            int pinOrdinal = resetSelection ? this.thisImagePlaceToShow?.Ordinal ?? 0 : 0;

            this.thisImagePlaceToShow = null;

            List<ComponentImageEntry> matchingEntries = this.ImageEntriesShown();

            // Where the pinout stands, decided with every section of this component in - its files and links too - and the
            // notes of the images it is about to show, once what Main does after this is done (ComponentInfoWindow.Pinout.cs).
            this.FollowPinoutDetachmentSoon();

            this.ImagesLoadedForTests = this.LoadImagesAsync(matchingEntries, this._dataRoot, currentPin, pinOrdinal);
        }

        // The latest load of the images, to its end - shown, or overtaken by a newer one. A test waits for it: under a full suite's load
        // the drawing of a deep capture's thumbnail outlasted a wait of a few seconds (2026-12-09).
        internal Task ImagesLoadedForTests { get; private set; } = Task.CompletedTask;

        // The images of the component shown, in the region shown, that have a picture to show.
        private List<ComponentImageEntry> ImageEntriesShown() => this._allComponentImages
            .Where(img =>
                string.Equals(img.BoardLabel, this._boardLabel, StringComparison.OrdinalIgnoreCase) &&
                ComponentImageQueries.HasDisplayableImageFile(img) &&
                ComponentImageQueries.IsImageVisibleInRegion(img, this._localRegion))
            .ToList();

        // ###########################################################################################
        // Updates all region-sensitive text fields (title, category/part-number, description)
        // to reflect the current local region without affecting the global setting.
        // ###########################################################################################
        private void RefreshComponentText()
        {
            var entry = ComponentImageQueries.PickComponentEntry(this._allComponentEntries, this._localRegion);

            // Title: BoardLabel | FriendlyName | TechnicalNameOrValue (non-empty parts joined)
            string titleText = ComponentPopupContent.TitleOf(this._boardLabel, entry);

            this.TitleText.Text = titleText.Length > 0 ? titleText : this._displayTextFallback;
            this.ApplyOscilloscopeSessionTitleState();

            // Category | Part-number | Package (CRT 4.0)
            string categoryLine = ComponentPopupContent.CategoryLine(entry);
            bool hasCatPart = categoryLine.Length > 0;
            this.InfoCategoryPartNumber.IsVisible = hasCatPart;
            if (hasCatPart)
                this.InfoCategoryPartNumber.Text = categoryLine;

            // One-liner description
            string description = entry?.Description ?? string.Empty;
            bool hasDescription = !string.IsNullOrWhiteSpace(description);
            this.OneLinerSection.IsVisible = hasDescription;
            this.InfoDescription.Text = hasDescription ? description.Trim() : string.Empty;

            // What it is there for, formatted as typed (2026-11-09).
            string purpose = RichNote.TrimMarkup(entry?.Purpose);
            this.PurposeSection.IsVisible = purpose.Length > 0;
            this.InfoPurpose.Markup = purpose;

            this.RefreshCrt4Data(entry);
            this.UpdateTestAffordance(entry);
        }

        // ###########################################################################################
        // CRT 4.0's new component data, of the region shown (step 2, slice 3c): the pinout - the case
        // drawn when CRT can draw it, and every pin listed beside it with its signal name and direction -
        // and the replacement parts. A section with nothing in it is hidden, as every other one is.
        //
        // A LEADED PART IS DRAWN AS IT LOOKS (owner request, 2026-11-09; PartPicture decides, PartPictureDrawing paints):
        // in the place of its case drawn as a box - a TO-92, a TO-220, a resistor pack - and for a part with no pins
        // listed too, its leads numbered as the case numbers them.
        //
        // A LOGIC CHIP CRT KNOWS IS DRAWN WITH ITS INSIDES (owner request, 2026-11-16; LogicChips decides), each pin in the
        // color of its direction as the pin list says it, else as the datasheet does (owner request, 2026-11-17) - with no
        // pins listed too, as the datasheet numbers them.
        // ###########################################################################################
        private void RefreshCrt4Data(ComponentEntry? entry)
        {
            List<ComponentPinEntry> pins = ComponentPopupContent.PinEntriesOf(this._allPins, this._boardLabel, this._localRegion);
            PartPicture.Picture? part = entry is null ? null : PartPicture.Of(entry, pins, this._pinNets);
            LogicChip? chip = entry is null ? null : LogicChips.For(entry, pins);

            // Drawn again, the drawings point at no pin until the pointer moves - and neither does the list.
            this._pinPointedAtInDrawing = null;
            this.InfoPinoutDrawing.Show(entry?.Package, pins, chip);
            this.InfoPartDrawing.Show(part);

            // A single resistor, or an axial ceramic capacitor, is its color bands, in the same place (owner requests, 2026-11-09;
            // ResistorPicture).
            bool resistor = this.InfoResistorPicture.Show(part is null ? entry : null);

            if (part is not null || resistor)
            {
                this.InfoPinoutDrawing.IsVisible = false;
            }

            this.ShowViewedPin(this.ThumbnailList.SelectedItem as ComponentImageItem);
            this.PinoutSection.IsVisible = this._pinRows.Count > 0 || part is not null || resistor || (chip is not null && this.InfoPinoutDrawing.IsVisible);
            this.InfoPinsPanel.IsVisible = this._pinRows.Count > 0;
            this.MeasurePinColumns();
            this.PlacePinList(this.PinoutGrid.Bounds.Width);

            List<ComponentPopupReplacement> replacements = ComponentPopupContent.ReplacementsOf(this._allReplacements, this._boardLabel, this._localRegion);
            this.ReplacementsSection.IsVisible = replacements.Count > 0;
            this.InfoReplacementsItemsControl.ItemsSource = replacements;
        }

        // ###########################################################################################
        // THE PINS GO TO THEIR IMAGES (owner request, 2026-11-01: "have the pins clickable with mouse (and
        // highlighted when hovering) so the user quickly can go to that pin and see what images are
        // available for that pin"): from the drawing and from the list, by the same way typing a pin
        // number goes there - the first image of the pin selected and scrolled to, the pin flashed over
        // it, or the flash saying it has none.
        // ###########################################################################################
        private void OnPinPickedInDrawing(object? sender, PinPickedEventArgs e) =>
            this.GoToPin(e.Pin.ToString(CultureInfo.InvariantCulture));

        private void OnPinRowPressed(object? sender, PointerPressedEventArgs e)
        {
            if (sender is Control { Tag: ComponentPopupPin pin } control && e.GetCurrentPoint(control).Properties.IsLeftButtonPressed)
            {
                this.GoToPin(pin.Pin);
                e.Handled = true;
            }
        }

        internal void GoToPin(string? pin)
        {
            List<ComponentImageItem> items = this.ThumbnailList.ItemsSource as List<ComponentImageItem> ?? [];
            int index = ComponentPopupContent.FirstImageOfPin(items.Select(item => item.Pin).ToList(), pin);

            if (index < 0)
            {
                this.ShowPinFlashAsync(ComponentPopupContent.NoImageOfPin(pin));
                return;
            }

            this.ThumbnailList.SelectedIndex = index;
            this.ThumbnailList.ScrollIntoView(this.ThumbnailList.SelectedItem!);
            this.ShowPinFlashAsync(pin?.Trim() ?? string.Empty);
        }

        private IcTestEntry? _activeTestEntry;

// ###########################################################################################
// Shows the "Test this IC" affordance only for IC components that have a test-catalogue
// entry (matched on Technical name/value, not the unreliable Part-number). Functional-only
// parts show a disabled button with an honest label.
// ###########################################################################################
private void UpdateTestAffordance(ComponentEntry? entry)
{
    // The overlay shows a snapshot for whichever IC was active when opened — if the
    // displayed component changes underneath it (e.g. clicking another chip on the
    // schematic), it would otherwise keep showing stale test content.
    this.OnIcTestPanelCloseRequested();

    this._activeTestEntry = null;
    if (!UserSettings.EnableMiniproExperimentalMode)
    {
        this.TestSection.IsVisible = false;
        return;
    }
    bool isIc = string.Equals(entry?.Category?.Trim(), "IC", StringComparison.OrdinalIgnoreCase);
    var cat = isIc ? IcTestCatalogue.Lookup(entry!.TechnicalNameOrValue) : null;
    if (cat is null)
    {
        this.TestSection.IsVisible = false;
        return;
    }
    this._activeTestEntry = cat;
    Logger.Info($"IC test affordance shown for [{this._boardLabel}] [{entry!.TechnicalNameOrValue}] (kind={cat.Kind}, support={cat.Support})");
    this.TestSection.IsVisible = true;
    this.TestButton.IsEnabled = true;   // always openable — the panel disables Run itself for non-testable parts
    this.TestButton.Content = cat.IsTestable
        ? "Test IC with MiniPro programmer"
        : cat.IsFunctionalOnly
            ? "View test info (functional-only)"
            : "View test info (not supported)";
}

private void OnTestClick(object? sender, RoutedEventArgs e)
{
    if (this._activeTestEntry is null) return;
    Logger.Info($"Opening IC test panel for [{this._boardLabel}] [{this._activeTestEntry.Id}]");
    this.IcTestPanel.Load(this._activeTestEntry, this._boardLabel);
    this.IcTestPanel.IsVisible = true;
}

// Hidden - its own "Close", another component shown - a test still running is called off (IcTestPanel.Stop).
private void OnIcTestPanelCloseRequested()
{
    this.IcTestPanel.Stop();
    this.IcTestPanel.IsVisible = false;
}

        // ###########################################################################################
        // Queues oscilloscope auto-sync for the currently selected image.
        // The oscilloscope tab handles debounce and latest-wins processing.
        // ###########################################################################################
        private void ScheduleSelectedOscilloscopeImageSync(ComponentImageItem? selectedItem)
        {
            if (this.Owner is not Main mainOwner)
            {
                return;
            }

            if (!this.CanSendOscilloscopeCommands() ||
                !ComponentImageQueries.IsOscilloscopeImage(selectedItem?.SourceEntry))
            {
                mainOwner.TabOscilloscopeControl.QueueComponentImageOscilloscopeSync(null);
                return;
            }

            mainOwner.TabOscilloscopeControl.QueueComponentImageOscilloscopeSync(selectedItem!.SourceEntry);
        }

        // ###########################################################################################
        // Updates the popup window title with the oscilloscope session suffix when the oscilloscope
        // has been connected at least once for the current app session.
        // ###########################################################################################
        public void UpdateOscilloscopeSessionTitleState(bool hasSeenOscilloscopeSession, bool hasActiveOscilloscopeSession)
        {
            // From another thread: queued to the UI thread, never waited for (code review,
            // 2026-10-13 - it blocked a pool thread on the dispatcher).
            if (!Dispatcher.UIThread.CheckAccess())
            {
                Dispatcher.UIThread.Post(
                    () => this.UpdateOscilloscopeSessionTitleState(hasSeenOscilloscopeSession, hasActiveOscilloscopeSession),
                    DispatcherPriority.Background);
                return;
            }

            this._hasSeenOscilloscopeSessionTitleState = hasSeenOscilloscopeSession;
            this._hasActiveOscilloscopeSessionTitleState = hasActiveOscilloscopeSession;

            this.UpdateOscilloscopeControlsAvailability();
            this.ApplyOscilloscopeSessionTitleState();

            // "Collect captures into" shows once there is an oscilloscope to capture from (ComponentInfoWindow.Collections.cs).
            this.ShowCollectionChoices();
        }

        // ###########################################################################################
        // Applies the oscilloscope session suffix to the popup title while preserving the current
        // component-specific base title text.
        // ###########################################################################################
        private void ApplyOscilloscopeSessionTitleState()
        {
            string baseTitle = !string.IsNullOrWhiteSpace(this.TitleText.Text)
                ? this.TitleText.Text
                : ScopeFormatting.GetMainWindowTitleBase(this.Title ?? string.Empty);

            // Unlike the main window this popup does not report a pending auto-connect - it only has
            // something to say once a session has actually existed. A session can also still be live
            // from before the oscilloscope tab was switched off, and the builder drops the suffix for
            // that case: the popup must say nothing about an oscilloscope the user has turned off.
            this.Title = ScopeFormatting.BuildOscilloscopeWindowTitle(
                baseTitle,
                UserSettings.EnableNetworkConnectedOscilloscopeTab,
                this._hasSeenOscilloscopeSessionTitleState,
                this._hasActiveOscilloscopeSessionTitleState);
        }

        // ###########################################################################################
        // Hides the popup's oscilloscope row entirely when the user has turned off the network
        // connected oscilloscope tab, and otherwise enables it only while an active oscilloscope
        // session exists. The checked state is preserved so behavior resumes automatically after
        // reconnect - or after the oscilloscope tab is switched back on.
        //
        // Clearing IsEnabled is what actually disables the feature: CanSendOscilloscopeCommands
        // gates on it, so nothing can reach the oscilloscope from a popup whose row is hidden.
        // ###########################################################################################
        private void UpdateOscilloscopeControlsAvailability()
        {
            // From another thread: queued, never waited for (see UpdateOscilloscopeSessionTitleState).
            if (!Dispatcher.UIThread.CheckAccess())
            {
                Dispatcher.UIThread.Post(this.UpdateOscilloscopeControlsAvailability, DispatcherPriority.Background);
                return;
            }

            bool isOscilloscopeTabEnabled = UserSettings.EnableNetworkConnectedOscilloscopeTab;
            bool isOscilloscopeAvailable = isOscilloscopeTabEnabled && this._hasActiveOscilloscopeSessionTitleState;

            this.SyncOscilloscopeRow.IsVisible = isOscilloscopeTabEnabled;
            this.SyncOscilloscopeCheckBox.IsEnabled = isOscilloscopeAvailable;
            this.ShowCaptureButtons();

            // Drop any sync this popup still has queued, the same way OnSyncOscilloscopeCheckBoxChanged
            // does when sync is switched off - otherwise a debounced request from just before the tab
            // was disabled could still reach the oscilloscope.
            if (!isOscilloscopeTabEnabled && this.Owner is Main mainOwner)
            {
                mainOwner.TabOscilloscopeControl.QueueComponentImageOscilloscopeSync(null);
            }
        }

        // ###########################################################################################
        // Returns true when popup-driven oscilloscope commands are allowed for the current session.
        // ###########################################################################################
        private bool CanSendOscilloscopeCommands()
        {
            return this.SyncOscilloscopeCheckBox.IsEnabled &&
                   this.SyncOscilloscopeCheckBox.IsChecked == true;
        }

        // ###########################################################################################
        // Saves the oscilloscope sync switch state and refreshes the current popup-driven sync request.
        // ###########################################################################################
        private void OnSyncOscilloscopeCheckBoxChanged(object? sender, RoutedEventArgs e)
        {
            bool isEnabled = this.SyncOscilloscopeCheckBox.IsChecked == true;
            UserSettings.ComponentInfoOscilloscopeSyncEnabled = isEnabled;

            if (this.Owner is not Main mainOwner)
            {
                return;
            }

            if (!this.CanSendOscilloscopeCommands())
            {
                mainOwner.TabOscilloscopeControl.QueueComponentImageOscilloscopeSync(null);
                return;
            }

            this.ScheduleSelectedOscilloscopeImageSync(this.ThumbnailList.SelectedItem as ComponentImageItem);
        }

    }
}