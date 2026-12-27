using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Threading;
using Handlers.DataHandling;
using Handlers.Geometry;
using Handlers.Oscilloscope;
using Handlers.Theming;
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace CRT
{
    // ###########################################################################################
    // "CAPTURE FROM OSCILLOSCOPE PIN-BY-PIN" (owner requests, 2026-11-18 - "how I easily can take an entire oscilloscope baseline in one
    // go" - and 2026-11-20: "open this in a new window (remember size and position), where it will display everything related with
    // capturing the image"). Opened by the component pane for the component it shows (ComponentPane.BaselineRun.cs) - from its button,
    // or from a baseline's "Capture again" on that baseline's pin - and working through it: the pins, the baselines, the oscilloscope and
    // every capture into the draft are the pane's (its host, IBaselineCaptureHost); every rule of pins and steps is CRT.Data's
    // BaselineRunPins.
    //
    //   - A SELECTOR OF PINS; THE OSCILLOSCOPE IS THE VIRTUAL OSCILLOSCOPE'S (owner request, 2026-12-05: "this page will serve as a
    //     selector for which pins to query and the mode the capture should be done in", "I do not want this page to be able to control
    //     the oscilloscope"): "ENTER to start each capture" and the button that captures them, framed over the pins; the screen, every
    //     capture, "Capture as" - "Image capture" or "Deep capture", in that order (owner requests, 2026-12-06: "show "Image capture"
    //     first", and "it needs to be selectable inside the virtual oscilloscope window" - asked, "Only in the virtual oscilloscope"), the
    //     controls and the keys that set the oscilloscope are BaselineRunWindow's, opened by that button, by Enter and by a recording's
    //     picture clicked (OpenRunWindow).
    //   - INTO A COLLECTION, NEVER SHOWN (owner request, 2026-12-06: "Clicking "Capture into collection" should call the "virtual
    //     oscilloscope""; CollectionCaptureHost): the component info window's image shown is its one line, captured as often as wanted,
    //     each capture added to the collection - the virtual oscilloscope opened over that window alone, with no current and active
    //     baseline beside its screen and no pins to go round (IsForCollection).
    //   - "CAPTURE BASELINE FOR PIN [4]" / "CAPTURE BASELINE FOR [12] PINS" (owner request, 2026-12-06: "If more than one pin is selected,
    //     then have the button name as "Capture baseline for [12] pins" ... If no pin is selected then disable this capture button"): the
    //     pins CHECKED, else the line selected (a line or its thumbnail clicked), named as it will capture them; greyed out with neither.
    //     NOTHING IS SELECTED AS IT OPENS, so that rule can hold; "Capture again" selects its baseline's line.
    //   - A CAPTURE WAITS TO BE SET AS THE PIN'S BASELINE (owner request, 2026-12-10: "do not set a new baseline image until the user
    //     click this "Set as baseline" ... Until this is clicked then I want to see the old baseline image as-is"; asked, "Waits, not in
    //     the draft"; Waiting.cs): the draft keeps the baseline it had until "Set view as baseline" puts the capture in, one step "Undo"
    //     takes back, the line green and checked then; closing by hand with captures waiting asks about them. (From 2026-11-20 a capture
    //     waited "not yet accepted" with "Accept and continue to next pin"; from 2026-12-06 every capture went into the draft at once.)
    //     Into a collection, each capture is added at once. A new pin needs its signal name before it is captured (RunNeedsName).
    //   - GOING ROUND THE PINS (AutomaticRun.cs): the button opens the virtual oscilloscope on them, each captured in turn - by the probe
    //     felt where the live screen is offered, else by Enter or "Capture" on each - and the round ends on the last pin captured, its
    //     capture on the screen.
    //   - THE PIN SHOWN: its ONE picture as tall as the window allows, the strip over it saying whether it is a "Baseline image" or a
    //     "Baseline capture" (owner request, 2026-12-06) - green once captured here; POINTED AT, a recording replays in it as its view is
    //     set (owner request, the same day: "when hovering that larger image ... do replay it, as seen with the baseline data values");
    //     clicked, in the virtual oscilloscope, any other picture large (WorklogPhotoViewerWindow, which a click outside closes).
    //   - ITS FIELDS ARE CHANGED HERE (owner request, 2026-12-06: "I need to be able to overwrite all values manually - or at least these
    //     fields: Signal name, Expected reading, Machine state, Note, T/DIV (only if capture is "image") ... Applies to (which should be
    //     renamed to "Region")"): the pane's own baseline row, bound, into the draft as a box is left or Enter pressed in one
    //     (ComponentPane.CommitBaselineEdits) - a deep capture's settings its view's, shown and not typed.
    //   - "Click to see it larger" FOLLOWS THE POINTER over a picture - drawn in the window, never a tooltip (PointerHintGeometry).
    //   - THE KEYS: here Enter is the capture button, Left and Right the pin before and after, Escape stops a round or closes; the rest
    //     are the virtual oscilloscope's (Keys.cs).
    //   - THE OSCILLOSCOPE GONE, the window stays and says so, nothing captured.
    //   - ITS SIZE AND PLACE ARE KEPT (UserSettings.BaselineCaptureWindowPlace, handed in through the pane - a test's window keeps none),
    //     made to fit the screen it opens on (DialogPlacement.KeptPlaceOn).
    //   - ITS LINES FOLLOW THE DRAFT (code review, 2026-11-21): the pane's baselines read again or changed, every line finds its
    //     baseline by CRT.Data's BaselineRunPins.Follow - an "Undo" of a capture takes its line back, a baseline added in the pane gets
    //     one - and a capture goes only into a baseline the pane still has.
    //
    // The file map:
    //   - BaselineCaptureWindow.axaml.cs - opening, the lines following the draft, closing, picking, the pin shown, its fields, the
    //     oscilloscope and capturing.
    //   - BaselineCaptureWindow.Pictures.cs - the pictures, the buttons, and every picture seen large.
    //   - BaselineCaptureWindow.DeepCapture.cs - the virtual oscilloscope's screen: live, deep captures and their replay, image captures.
    //   - BaselineCaptureWindow.AutomaticRun.cs - the virtual oscilloscope's window (BaselineRunWindow), and the pins gone round in it.
    //   - BaselineCaptureWindow.Scouting.cs - in a round by the probe alone, a pin looked at before its capture: its time per division
    //     decided by its live screens (LiveScout), and the volts raised for a screen cut off (ScreenClipping).
    //   - BaselineCaptureWindow.Keys.cs - the keys.
    //   - BaselineCaptureWindow.Waiting.cs - the captures waiting to be set as baselines, and closing with some (CapturesWaitingWindow).
    //   - BaselineCaptureTarget.cs - a line of the list (BaselineCaptureTarget) and a key along the foot (BaselineCaptureKey).
    // ###########################################################################################
    public partial class BaselineCaptureWindow : Window
    {
        // What it captures for: the component pane's draft, or a collection (IBaselineCaptureHost).
        private IBaselineCaptureHost? thisHost;
        private readonly ObservableCollection<BaselineCaptureTarget> thisTargets = new();
        private int thisCurrentIndex = -1;
        private bool thisConnected;
        private bool thisWorking;
        private bool thisShowingSelection;
        private string thisRunRegion = string.Empty;

        // Closed: a capture that comes in after it goes at once (code review, 2026-11-21: one ending after Escape stayed in the
        // user's folder for good).
        private bool thisClosed;

        // A capture going into the draft: the pane's baselines change under it, and the lines follow once it is in, its own
        // captured with them (FollowRows) - followed before, its new baseline was taken for one added in the pane.
        private bool thisPutting;
        private bool thisFollowWanted;

        // The baseline row shown in the fields being set - its region box's selection then is no pick.
        private bool thisShowingEdits;

        // The oscilloscope being set for the pin shown - a capture waits for it.
        private Task thisScopeSet = Task.CompletedTask;

        // The baselines seen large or replayed, being read off the UI thread.
        private readonly List<Task> thisPictureReads = new();

        // The fields' value blocks, by the field's name - their labels beside them (ShowFacts), said by the virtual oscilloscope.
        private readonly Dictionary<string, (TextBlock Label, TextBlock Value)> thisFactCells = new(StringComparer.Ordinal);

        // Where each field stands: the pin's down the left, how the oscilloscope was set down the right.
        private static readonly (string Name, int Row, int Column)[] FactPlaces =
        [
            (ComponentPaneWording.FactPin, 0, 0),
            (ComponentPaneWording.FactSignalName, 1, 0),
            (ComponentPaneWording.FactExpectedReading, 2, 0),
            (ComponentPaneWording.FactMachineState, 3, 0),
            (ComponentPaneWording.FactNote, 4, 0),
            (ComponentPaneWording.FactTimeDiv, 0, 4),
            (ComponentPaneWording.FactVoltsDiv, 1, 4),
            (ComponentPaneWording.FactTriggerLevel, 2, 4),
            (ComponentPaneWording.FactRegion, 3, 4),
        ];

        // The window's place (UserSettings through the pane) - and its Normal size and position, as it is moved and sized
        // (KeptWindowPlace, the collection window's too since 2026-11-28).
        private Action<WindowPlace>? thisRememberPlace;
        private readonly KeptWindowPlace thisPlace;

        public BaselineCaptureWindow()
        {
            this.InitializeComponent();

            this.TargetsList.ItemsSource = this.thisTargets;
            this.TargetsList.SelectionChanged += this.OnTargetSelected;
            this.CasePinout.PinPicked += this.OnCasePinPicked;
            this.IntroText.Text = ComponentPaneWording.CaptureWindowIntro;
            this.NoScopeText.Text = ComponentPaneWording.ScopeNotConnected;
            this.PictureHintText.Text = ComponentPaneWording.PictureHint;
            this.RecordingSettingsText.Text = ComponentPaneWording.RecordingSettingsFromView;
            this.CreateFactCells();
            this.InitializeDeepCapture();

            // The fields into the draft as a box is left - never as the focus goes between a box and its own list - and as a region is picked.
            this.EditGrid.AddHandler(InputElement.LostFocusEvent, this.OnEditLostFocus, RoutingStrategies.Bubble, handledEventsToo: true);
            this.EditRegionBox.SelectionChanged += this.OnEditRegionPicked;
            this.NameBox.LostFocus += (_, _) => this.CommitName();

            this.AddHandler(InputElement.KeyDownEvent, this.OnWindowKeyDown, RoutingStrategies.Tunnel);

            this.thisPlace = new KeptWindowPlace(this);
            this.Closing += this.OnClosing;
            this.Closed += this.OnClosed;
        }

        internal IReadOnlyList<BaselineCaptureTarget> TargetsForTests => this.thisTargets;

        internal int CurrentIndexForTests => this.thisCurrentIndex;

        internal BaselineCaptureTarget? CurrentForTests =>
            this.thisCurrentIndex >= 0 && this.thisCurrentIndex < this.thisTargets.Count ? this.thisTargets[this.thisCurrentIndex] : null;

        // A field of the baseline shown as the virtual oscilloscope says it - null while it is not shown.
        internal string? FactShownForTests(string name) =>
            this.thisFactCells.TryGetValue(name, out (TextBlock Label, TextBlock Value) cell) && cell.Value.IsVisible
                ? BoldRuns.TextOf(cell.Value)
                : null;

        internal TextBlock FactValueBlockForTests(string name) => this.thisFactCells[name].Value;

        // How many times the lines followed the pane's baselines (FollowRows) - a commit that changed nothing follows nothing.
        internal int RowsFollowedForTests { get; private set; }

        // Every big picture being read - a test waits for them before its files go (Windows refuses a file being read).
        internal Task ImagesReadForTests => Task.WhenAll(this.thisImagesBeingRead.Values.Concat(this.thisPictureReads).ToList());

        // Stands in for opening the picture viewer - a test sees the viewer made; null opens it over this window.
        internal Action<WorklogPhotoViewerWindow>? ShowPictureOverrideForTests { get; set; }

        // ---- opening ----------------------------------------------------------------------------

        // ###########################################################################################
        // The window on `host`'s component: its pins as lines, none checked and NONE SELECTED (owner request, 2026-12-06: "If no pin is
        // selected then disable this capture button") - and where it was left, when it was (`place`).
        // ###########################################################################################
        internal void Begin(
            IBaselineCaptureHost host,
            IReadOnlyList<BaselineRunPin> pins,
            bool connected,
            WindowPlace? place,
            Action<WindowPlace>? rememberPlace)
        {
            ArgumentNullException.ThrowIfNull(host);
            ArgumentNullException.ThrowIfNull(pins);

            this.thisHost = host;
            this.thisRememberPlace = rememberPlace;
            this.EnterToCaptureCheckBox.IsChecked = host.EnterToCapture;
            this.SaysPinsCheckBox.IsChecked = host.SaysPins;
            this.thisDeepChosen = host.CaptureDeep;
            this.thisRunRegion = host.ShownRegion;
            this.EditReadingBox.ItemsSource = host.ExpectedReadingChoices;
            this.ShowComponentNames();
            this.MachineStateBox.Text = host.BaselineRows.Select(row => row.MachineState.Trim()).LastOrDefault(state => state.Length > 0) ?? string.Empty;

            // Fitted to its screen whether or not a place is kept (code review, 2026-11-22: the first time, at its 1280 x 860, a
            // laptop's screen had its button bar and keys under the screen's edge) - the screen of CRT's window it opens over, when
            // no place is kept or the place kept is on no screen.
            (PixelRect WorkingArea, double Scaling)? ownerScreen = this.OwnerScreenOf(host);

            if (place is not null)
            {
                this.thisPlace.Use(place, ownerScreen);
            }
            else if (ownerScreen is { } screen)
            {
                this.thisPlace.FitTo(screen);
            }

            IReadOnlyList<ComponentPaneBaselineRow> rows = host.BaselineRows;

            // NO PIN PICKED TO START (owner request, 2026-12-05: "select "No pins" as default").
            foreach (BaselineRunLine line in BaselineRunPins.Lines(pins, rows.Select(row => row.Committed).ToList()))
            {
                // The baseline as the window opened - what a capture of it is compared with.
                ComponentPaneBaselineRow? row = line.Row >= 0 ? rows[line.Row] : null;
                this.thisTargets.Add(new BaselineCaptureTarget(line.Step, this.OnPickedChanged) { BeforeEntry = row?.Committed, Row = row });
            }

            host.ShowCaseOn(this.CasePinout);

            // A collection's: "Set view as thumbnail", as its own replay window says (CollectionReplayWindow) - no baseline is set.
            if (this.IsForCollection)
            {
                this.SetThumbnailButton.Content = ComponentPaneWording.SetViewAsThumbnail;
            }

            this.FollowRows();
            this.ShowScopeConnected(connected);

            // A collection's one line is the line shown from the start - there is nothing to select.
            if (this.IsForCollection && this.thisTargets.Count > 0)
            {
                this.GoTo(0, setScope: false);
            }

            this.ShowCurrent();
        }

        // The region the lines are of - another one shown, the pane closes the window.
        internal string RunRegion => this.thisRunRegion;

        // ###########################################################################################
        // The component's label and names as the pane shows them now - in the title and over the pins - read as it opens, as its lines
        // follow the pane, and as the pane renames it or changes a name (code review, 2026-11-22).
        // ###########################################################################################
        internal void ShowComponentNames()
        {
            if (this.thisHost is not { } host)
            {
                return;
            }

            this.ComponentText.Text = host.ShownTitle;
            this.ShowTitles();
        }

        // ###########################################################################################
        // Both windows' titles, the oscilloscope connected or not said at their end as CRT's other windows say it (owner request,
        // 2026-12-05: "show the oscilloscope connectivity in the window title, as done elsewhere").
        // ###########################################################################################
        private void ShowTitles()
        {
            if (this.thisHost is not { } host)
            {
                return;
            }

            this.Title = ScopeFormatting.BuildOscilloscopeWindowTitle(ComponentPaneWording.CaptureWindowTitle(host.ShownLabel), true, true, this.thisConnected);

            if (this.thisRunWindow is { } window)
            {
                window.Title = ScopeFormatting.BuildOscilloscopeWindowTitle(VirtualScopeWording.RunWindowTitle(host.ShownLabel), true, true, this.thisConnected);
            }
        }

        // ###########################################################################################
        // A capture being taken - from the moment it waits for the oscilloscope to be set for its pin, before any "please wait" is up -
        // or a capture going into the draft: NOTHING MOVES TO ANOTHER PIN MEANWHILE, by key or by mouse (code review, 2026-11-21:
        // "Previous pin" clicked then set the oscilloscope for another pin, and the screen was stored with that pin's settings) - nor while
        // a pin is looked at quickly before its capture (AutomaticRun.cs, LiveScout).
        // ###########################################################################################
        internal bool IsBusy => this.thisWorking || this.thisPutting || this.thisLooking;

        // Capturing into a collection (CollectionCaptureHost): one pin, no page shown, no baseline beside the screen.
        internal bool IsForCollection => this.thisHost?.CollectionName is not null;

        // ###########################################################################################
        // THE VIRTUAL OSCILLOSCOPE ALONE, THIS PAGE NEVER SHOWN - a collection's capturing, and the component info window's "Capture new
        // baseline for pin [15]" (owner request, 2026-12-08: "you should rather see the "virtual oscilloscope" as its own individual
        // window, that can be called from multiple places ... when I close the virtual oscilloscope, then it returns to the same places as
        // from where it was called"): over the window it was asked from (`thisAloneOver`, else the host's), and its capturing over as it
        // closes (LetGo).
        // ###########################################################################################
        internal bool IsVirtualScopeAlone => this.IsForCollection || this.thisAloneOver is not null;

        private Window? thisAloneOver;

        // The virtual oscilloscope to open alone over `over` - set before it opens (OpenRunWindow). Its close asks about the captures
        // waiting when it stands over the virtual oscilloscope and has an owner of its own (Waiting.cs, OnAloneOverClosing).
        internal void OpenAloneOver(Window over)
        {
            ArgumentNullException.ThrowIfNull(over);
            this.thisAloneOver = over;
            over.Closing += this.OnAloneOverClosing;
        }

        // How many captures went in since it opened - a collection's are said over the screen.
        private int thisCapturesPut;

        internal int CapturesPut => this.thisCapturesPut;

        // Where a wait the contributor watches is shown: the virtual oscilloscope while it is open - every capture is taken there - else here.
        private Window WaitHost => (Window?)this.thisRunWindow ?? this;

        // The screen of CRT's window it opens over - its working area and scaling - null when none is known.
        private (PixelRect WorkingArea, double Scaling)? OwnerScreenOf(IBaselineCaptureHost host)
        {
            if (host.CaptureWindowScreenForTests is { } given)
            {
                return given;
            }

            return (this.thisAloneOver ?? host.OwnerWindow) is { } owner && this.Screens.ScreenFromWindow(owner) is { Scaling: > 0 } screen
                ? (screen.WorkingArea, screen.Scaling)
                : null;
        }

        // Where it is left (KeptWindowPlace) - its Normal size and position as they are now, or, maximized, as they were before.
        private void RememberPlace() => this.thisRememberPlace?.Invoke(this.thisPlace.Current());

        // ###########################################################################################
        // The oscilloscope there or gone, from the pane: gone, nothing is captured or sent to it, and the window says so - a round waits,
        // and goes on once the oscilloscope is back.
        // ###########################################################################################
        internal void ShowScopeConnected(bool connected)
        {
            bool cameBack = connected && !this.thisConnected;

            this.thisConnected = connected;
            this.NoScopeNotice.IsVisible = !connected;
            this.ShowTitles();
            this.ShowButtons();

            if (!connected)
            {
                this.PauseRun();
            }

            // Its live screen with it, or gone.
            if (this.CurrentForTests is { } shown)
            {
                this.ShowPictures(shown);
            }

            // Back: set as the pin shown was measured - it was not, while it was gone (code review, 2026-11-21: a pin moved to
            // meanwhile was captured with the oscilloscope as it was set for the pin before).
            if (cameBack)
            {
                this.WantSettings();

                // What a round set while it was gone - a round's end putting its settings back included (AutomaticRun.cs) - FIRST, the pin
                // shown set after it (code review loop, fifth round, 2026-12-11: sent after the pin's, the round's put-back volts were what
                // "Image capture" then captured with).
                this.SetWhatWaitedForTheOscilloscope();

                if (this.CurrentForTests?.Row is { } row)
                {
                    this.SetScopeFor(row);
                }

                // A round going by the probe alone: the time per division and volts it goes by set again (code review, 2026-12-11: a
                // look or a capture longer gone with the session set them back to no session, and every pin after it was captured at
                // 20 ms a division). The pin is felt anew, its look and widening with it.
                if (this.thisRun?.Probe is not null && this.CurrentForTests is { } pin)
                {
                    this.PutRoundSettingsBack();
                    this.PutRoundVoltsBack();
                    this.thisRunScouted = null;

                    // A capture held while the pin was looked at again, longer, is of that look's touch (a third code review, the same
                    // day: kept in place of the pin's next capture).
                    this.thisRunSteady = null;
                    this.SetDetailTimeDiv(pin);
                }

                this.OnRunPinShown();
            }
        }

        // ###########################################################################################
        // THE PANE'S BASELINES READ AGAIN OR CHANGED (an "Undo", another editor's change, a baseline added, deleted or given another pin
        // in the pane, a field changed here): the lines as they stand now - every rule CRT.Data's BaselineRunPins.Follow (code review,
        // 2026-11-21). Each line kept is the very line it was, the pin shown stays shown.
        // ###########################################################################################
        internal void FollowRows()
        {
            if (this.thisHost is not { } host)
            {
                return;
            }

            if (this.thisPutting)
            {
                this.thisFollowWanted = true;
                return;
            }

            this.RowsFollowedForTests++;
            this.CommitName();

            // A collection's one line is of its latest capture - nothing else changes under it.
            if (this.IsForCollection)
            {
                foreach (BaselineCaptureTarget line in this.thisTargets)
                {
                    line.Row = host.BaselineRows.LastOrDefault();
                    line.ShowPictures();
                }

                this.ShowCurrent();
                return;
            }

            IReadOnlyList<ComponentPaneBaselineRow> rows = host.BaselineRows;
            BaselineCaptureTarget? shown = this.CurrentForTests;
            Dictionary<BaselineRunStep, BaselineCaptureTarget> byStep = this.thisTargets.ToDictionary(target => target.Step);
            IReadOnlyList<BaselineRunLine> lines = BaselineRunPins.Follow(this.Steps(), host.RunPins(), rows.Select(row => row.Committed).ToList());
            var targets = new List<BaselineCaptureTarget>(lines.Count);

            foreach (BaselineRunLine line in lines)
            {
                ComponentPaneBaselineRow? row = line.Row >= 0 ? rows[line.Row] : null;
                BaselineCaptureTarget target = byStep.TryGetValue(line.Step, out BaselineCaptureTarget? kept)
                    ? kept
                    : new BaselineCaptureTarget(line.Step, this.OnPickedChanged) { BeforeEntry = row?.Committed };

                target.Row = row;
                target.ShowPictures();
                targets.Add(target);
            }

            // A line gone is captured in no round going - and its capture waiting is let go of.
            this.thisRun?.Left.IntersectWith(targets);
            this.LetGoOfWaitingOf(this.thisTargets.Except(targets).ToList());

            if (!targets.SequenceEqual(this.thisTargets))
            {
                int current = shown is null ? -1 : targets.IndexOf(shown);

                // The line shown gone: another of its pin, else the first - nothing for none shown before.
                if (current < 0 && shown is not null && targets.Count > 0)
                {
                    current = Math.Max(0, targets.FindIndex(target => ComponentVocabulary.IsSamePin(target.Step.Pin.Pin, shown.Step.Pin.Pin)));
                }

                this.thisShowingSelection = true;

                try
                {
                    this.thisTargets.Clear();

                    foreach (BaselineCaptureTarget target in targets)
                    {
                        this.thisTargets.Add(target);
                    }

                    this.thisCurrentIndex = current;
                    this.TargetsList.SelectedIndex = current;
                }
                finally
                {
                    this.thisShowingSelection = false;
                }
            }

            // Each line's label too: a baseline's pin text or signal name changed in the pane is the line's now (BaselineRunPins.Follow).
            foreach (BaselineCaptureTarget target in this.thisTargets)
            {
                target.ShowState(this.IsNextTarget(target));
                target.ShowLabel();
            }

            this.ShowComponentNames();

            // The case drawn as the pane's package and pins now read - a pin added there is one to click (ShowCase frames it again).
            host.ShowCaseOn(this.CasePinout);
            this.ShowCurrent();
            this.ShowProgress();

            // Another line shown in place of one gone - its baseline deleted, or given another pin, in the pane: the oscilloscope set as
            // ITS baseline was measured (code review, 2026-11-22: Enter captured it with the settings of the line before).
            if (this.CurrentForTests is { Row: { } shownRow } nowShown && !ReferenceEquals(nowShown, shown))
            {
                this.SetScopeFor(shownRow);
            }
        }

        // ---- closing ----------------------------------------------------------------------------

        // "Close capturing" (owner request, 2026-11-20) - as Escape. Captures waiting to be set as baselines are asked about (Waiting.cs).
        private void OnCloseCaptureClick(object? sender, RoutedEventArgs e) => this.Close();

        // ###########################################################################################
        // Closed by the pane - another board, component or region shown, or the pane letting go - or, with the virtual oscilloscope alone,
        // as that closes. Nothing is asked: a capture waiting to be set as a baseline is thrown away, named in the log (Waiting.cs). Ended
        // whether or not closing says so: a window never shown is not to be counted on to (OnClosed is its end, once) - the virtual
        // oscilloscope with it (EndDeepCapture).
        // ###########################################################################################
        internal void LetGo()
        {
            this.thisLettingGo = true;
            this.Close();
            this.OnClosed(this, EventArgs.Empty);
        }

        // Closed by hand with captures waiting to be set as baselines: asked first, the window staying meanwhile (Waiting.cs). Else what a
        // field holds into the draft, and where it was left kept.
        private void OnClosing(object? sender, WindowClosingEventArgs e)
        {
            if (this.AsksBeforeClosing(this, e.CloseReason))
            {
                e.Cancel = true;
                return;
            }

            this.CommitEdits();
            this.RememberPlace();
        }

        // Closed: nothing is read or replayed any more, a capture under way is called off, a round ends - the oscilloscope put back as it
        // found it (LeaveRun) - a capture that comes in after goes at once (CaptureCurrentAsync), and so does one still waiting.
        private void OnClosed(object? sender, EventArgs e)
        {
            if (this.thisClosed)
            {
                return;
            }

            this.thisClosed = true;

            if (this.thisAloneOver is { } over)
            {
                over.Closing -= this.OnAloneOverClosing;
            }

            this.ThrowAwayWaiting(forced: true);
            this.EndDeepCapture();
            this.Ended?.Invoke();
        }

        // Its capturing over, once - for whoever opened it: the pane, or the component info window (this page never shown there, so its
        // Closed is not to be counted on).
        internal event Action? Ended;

        // A collection's capturing over - its virtual oscilloscope closed by hand, or the component info window letting go.
        internal void EndForCollection() => this.LetGo();

        // The virtual oscilloscope brought to the front - a collection's, asked for again on the same image.
        internal void BringRunWindowToFront() => this.thisRunWindow?.Activate();

        // Closed, its capturing over - a collection's, as its virtual oscilloscope closed.
        internal bool IsClosedForTests => this.thisClosed;

        // ---- picking ----------------------------------------------------------------------------

        private void OnPickWithBaselineClick(object? sender, RoutedEventArgs e) => this.PickPins(BaselineRunPins.WithBaseline);

        private void OnPickWithoutBaselineClick(object? sender, RoutedEventArgs e) => this.PickPins(BaselineRunPins.WithoutBaseline);

        private void OnPickEveryPinClick(object? sender, RoutedEventArgs e) => this.PickPins(BaselineRunPins.EveryPin);

        private void OnPickNoPinsClick(object? sender, RoutedEventArgs e) => this.PickPins(_ => []);

        // ###########################################################################################
        // A quick pick: exactly the pins it names - and the first of them shown, the oscilloscope set for it (owner request, 2026-11-20:
        // "it should automatically jump to the first entry in that scope"); with none picked, the pin shown stays. Whether a pin has a
        // baseline is asked of its lines as they are NOW (code review, 2026-11-21: a pin given one in this window was still one "without").
        // ###########################################################################################
        internal void PickPins(Func<IEnumerable<BaselineRunPin>, IReadOnlyList<BaselineRunPin>> pick)
        {
            if (this.IsBusy)
            {
                return;
            }

            List<BaselineRunPin> pins = this.thisTargets
                .GroupBy(target => target.Step.Pin.Pin, StringComparer.OrdinalIgnoreCase)
                .Select(lines => lines.First().Step.Pin with { Baselines = lines.Count(target => target.Row is not null) })
                .ToList();
            var picked = pick(pins).Select(pin => pin.Pin).ToHashSet(StringComparer.OrdinalIgnoreCase);

            foreach (BaselineCaptureTarget target in this.thisTargets)
            {
                target.SetPicked(picked.Contains(target.Step.Pin.Pin));
            }

            this.OnPickedChanged();

            int first = this.thisTargets.ToList().FindIndex(target => target.Step.IsPicked);

            if (first >= 0)
            {
                this.GoTo(first, setScope: true);
            }
        }

        private void OnPickedChanged()
        {
            foreach (BaselineCaptureTarget target in this.thisTargets)
            {
                target.ShowState(this.IsNextTarget(target));
            }

            this.ShowCase();
            this.ShowProgress();
            this.ShowNext();
            this.ShowButtons();
        }

        // A pin clicked on the case: shown, and picked.
        private void OnCasePinPicked(object? sender, PinPickedEventArgs e)
        {
            e.Handled = true;

            if (!this.IsBusy)
            {
                this.GoToPin(e.Pin.ToString(System.Globalization.CultureInfo.InvariantCulture), pickIt: true);
            }
        }

        // The pin `typed` names shown - false when no line is of it. Picked (a pin clicked on the case), EVERY line of the pin is
        // picked - a pin measured twice has two (code review, 2026-11-21: the case framed the pin and the second was never visited).
        internal bool GoToPin(string typed, bool pickIt)
        {
            int index = BaselineRunPins.IndexOfPin(this.Steps(), typed);

            if (index < 0)
            {
                return false;
            }

            if (pickIt)
            {
                string pin = this.thisTargets[index].Step.Pin.Pin;
                bool changed = false;

                foreach (BaselineCaptureTarget target in this.thisTargets.Where(target => ComponentVocabulary.IsSamePin(target.Step.Pin.Pin, pin)))
                {
                    changed |= target.SetPicked(true);
                }

                if (changed)
                {
                    this.OnPickedChanged();
                }
            }

            this.GoTo(index, setScope: true);
            return true;
        }

        // ###########################################################################################
        // The line of `row` shown, the oscilloscope set as it was measured - the pane's "Capture again" on it (owner request, 2026-11-20).
        // The lines follow the pane's baselines first, so every baseline it has - one with no image too - has its line (code review,
        // 2026-11-21). Nothing is checked: the pin selected is what is captured with none checked. False when no line is of it.
        // ###########################################################################################
        internal bool GoToBaseline(ComponentPaneBaselineRow row)
        {
            ArgumentNullException.ThrowIfNull(row);

            this.FollowRows();

            int index = this.thisTargets.ToList().FindIndex(target => ReferenceEquals(target.Row, row));

            if (index < 0)
            {
                return false;
            }

            this.GoTo(index, setScope: true);

            // A page never shown is never brought forward - activated, it would show itself.
            if (!this.IsVirtualScopeAlone)
            {
                this.Activate();
            }

            return true;
        }

        // ---- the pin shown ----------------------------------------------------------------------

        private List<BaselineRunStep> Steps() => this.thisTargets.Select(target => target.Step).ToList();

        private void OnTargetSelected(object? sender, SelectionChangedEventArgs e)
        {
            if (this.thisShowingSelection || this.TargetsList.SelectedIndex < 0 || this.TargetsList.SelectedIndex == this.thisCurrentIndex)
            {
                return;
            }

            // Busy: the line shown stays the list's selection.
            if (this.IsBusy)
            {
                this.thisShowingSelection = true;

                try
                {
                    this.TargetsList.SelectedIndex = this.thisCurrentIndex;
                }
                finally
                {
                    this.thisShowingSelection = false;
                }

                return;
            }

            this.GoTo(this.TargetsList.SelectedIndex, setScope: true);
        }

        private void OnPreviousClick(object? sender, RoutedEventArgs e)
        {
            if (!this.IsBusy)
            {
                this.GoBy(-1);
            }
        }

        private void OnNextClick(object? sender, RoutedEventArgs e)
        {
            if (!this.IsBusy)
            {
                this.GoBy(1);
            }
        }

        // The line before (-1) or after (+1) the one shown - among the checked ones while any are, else among them all.
        internal void GoBy(int direction)
        {
            int index = BaselineRunPins.Neighbour(this.Steps(), this.thisCurrentIndex, direction);

            if (index >= 0)
            {
                this.GoTo(index, setScope: true);
            }
        }

        // ###########################################################################################
        // The line at `index` shown - its pin lit on the case, its baseline large with its fields to change, the oscilloscope set as it was
        // measured (`setScope`; a pin with no baseline leaves it as it is). What the fields of the line before hold goes into the draft
        // first - which may move the lines, so the line is found again after it.
        // ###########################################################################################
        internal void GoTo(int index, bool setScope)
        {
            if (index < 0 || index >= this.thisTargets.Count)
            {
                return;
            }

            BaselineCaptureTarget wanted = this.thisTargets[index];

            this.CommitEdits();
            index = this.thisTargets.IndexOf(wanted);

            if (index < 0)
            {
                return;
            }

            this.thisShowLive &= this.thisCurrentIndex == index;
            this.thisShowCapture &= this.thisCurrentIndex == index;
            this.thisBaselineOnScreen = this.thisCurrentIndex == index ? this.thisBaselineOnScreen : null;
            this.thisCurrentIndex = index;
            this.ProblemText.IsVisible = false;

            this.thisShowingSelection = true;

            try
            {
                this.TargetsList.SelectedIndex = index;

                // The lines may have been put in just now (FollowRows) - laid out first, as a list's rows changed since its last layout
                // pass cannot be scrolled to (ListScrolling).
                ListScrolling.ToRow(this.TargetsList, index);
            }
            finally
            {
                this.thisShowingSelection = false;
            }

            this.ShowCurrent();

            if (setScope && this.thisTargets[index].Row is { } row)
            {
                this.SetScopeFor(row);
            }

            this.OnRunPinShown();
        }

        private void ShowCurrent()
        {
            if (this.CurrentForTests is not { } target)
            {
                this.ShowNoLine();
                return;
            }

            BaselineRunStep step = target.Step;
            ComponentPaneBaselineRow? row = target.Row;

            if (this.thisHost?.CollectionName is { } collection)
            {
                BoldRuns.SetMarkedText(this.CurrentText, ComponentPaneWording.CollectionCurrent(step, this.thisHost.ShownLabel));
                this.CurrentDetails.Text = ComponentPaneWording.CollectionDetails(collection, this.thisCapturesPut);
            }
            else
            {
                BoldRuns.SetMarkedText(this.CurrentText, ComponentPaneWording.RunCurrent(step));
                this.CurrentDetails.Text = ComponentPaneWording.RunStepDetails(
                    step, row?.MachineState ?? this.MachineStateBox.Text ?? string.Empty, target.IsWaiting);
            }

            // A pin with no baseline yet: the signal name its baseline is captured with. Written only when the box says another name -
            // a space typed last and the caret stay (code review, 2026-11-21 - CommitName keeps it trimmed).
            this.NamePanel.IsVisible = row is null;

            if (!string.Equals(this.NameBox.Text?.Trim() ?? string.Empty, step.Name.Trim(), StringComparison.Ordinal))
            {
                this.NameBox.Text = step.Name;
            }

            this.ShowEdits(row);
            this.ShowFacts(row?.Committed, target.IsComparable ? target.BeforeEntry : null);
            this.ShowPictures(target);
            this.ShowCase();
            this.ShowNext();
            this.ShowButtons();
        }

        // ###########################################################################################
        // No line shown - as the window opens, or every pin and baseline taken away in the pane (code review, 2026-11-22): nothing of a
        // pin shown but where to select one, and nothing to capture with nothing checked (ShowButtons).
        // ###########################################################################################
        private void ShowNoLine()
        {
            BoldRuns.SetMarkedText(this.CurrentText, string.Empty);
            this.CurrentDetails.Text = this.thisTargets.Count > 0 ? ComponentPaneWording.RunSelectAPin : string.Empty;
            this.NamePanel.IsVisible = false;
            this.ShowEdits(null);
            this.ShowFacts(null, null);
            this.ShowNoScreen();
            this.SingleFrame.IsVisible = false;
            this.ShowImage(this.CurrentImage, null);
            this.ShowImage(this.NowImage, null);
            this.OldImage.Source = null;
            this.UseBaselineHover(null);
            this.ShowCase();
            this.ShowNext();
            this.ShowButtons();
        }

        // ---- the fields, to be changed ----------------------------------------------------------

        // ###########################################################################################
        // The fields of `row` - the pane's own baseline row, bound - or none for a pin with no baseline. A deep capture's T/DIV, V/DIV and
        // trigger level are its view's, shown and not typed (owner request, 2026-12-06: "T/DIV (only if capture is "image")").
        // ###########################################################################################
        private void ShowEdits(ComponentPaneBaselineRow? row)
        {
            this.EditGrid.IsVisible = row is not null;

            if (!ReferenceEquals(this.EditGrid.DataContext, row))
            {
                this.thisShowingEdits = true;

                try
                {
                    this.EditGrid.DataContext = row;

                    // Shown as the row says, whichever of its two bindings reached the box first.
                    this.EditRegionBox.SelectedItem = row?.AppliesTo;
                }
                finally
                {
                    this.thisShowingEdits = false;
                }
            }

            bool recording = row is not null && row.Recording.Trim().Length > 0;

            this.EditTimeDivBox.IsEnabled = !recording;
            this.EditVoltsDivBox.IsEnabled = !recording;
            this.EditTriggerLevelBox.IsEnabled = !recording;
            this.RecordingSettingsText.IsVisible = recording;
        }

        // A box of the fields left - never the focus going between a box and its own list (ComponentPane.IsWithinOneBox).
        private void OnEditLostFocus(object? sender, RoutedEventArgs e)
        {
            if (!ComponentPane.IsWithinOneBox(e))
            {
                this.CommitEdits();
            }
        }

        // A region picked - once the pick has reached the row.
        private void OnEditRegionPicked(object? sender, SelectionChangedEventArgs e)
        {
            if (!this.thisShowingEdits && this.EditGrid.DataContext is ComponentPaneBaselineRow)
            {
                Dispatcher.UIThread.Post(this.CommitEdits, DispatcherPriority.Background);
            }
        }

        // ###########################################################################################
        // What the fields hold into the draft: a new pin's signal name kept with its line, and the baseline shown's fields through the pane,
        // ONE step for what changed (ComponentPane.CommitBaselineEdits) - nothing while a capture goes in, whose own step follows.
        // ###########################################################################################
        internal void CommitEdits()
        {
            this.CommitName();

            if (!this.thisPutting && !this.thisClosed && this.EditGrid.DataContext is ComponentPaneBaselineRow)
            {
                this.thisHost?.CommitBaselineEdits();
            }
        }

        // ---- the fields, lined up for the virtual oscilloscope ----------------------------------

        // Each field's name and value block, placed once - the grid's rows and columns are the markup's, never changed in code.
        private void CreateFactCells()
        {
            foreach ((string name, int row, int column) in FactPlaces)
            {
                var label = new TextBlock { Text = name };
                var value = new TextBlock();

                Grid.SetRow(label, row);
                Grid.SetColumn(label, column);
                Grid.SetRow(value, row);
                Grid.SetColumn(value, column + 2);

                this.FactsGrid.Children.Add(label);
                this.FactsGrid.Children.Add(value);
                this.thisFactCells[name] = (label, value);
            }
        }

        // ###########################################################################################
        // Every field of `baseline` in its place, the value bold (owner request, 2026-11-20: "do "bold" the data and not the headers") and
        // what it was where it changed since `before`; a field the board does not have (the region, with no regions) not shown. No
        // baseline, no fields. Said beside the virtual oscilloscope's screen (BaselineRunWindow.FactsGrid).
        // ###########################################################################################
        private void ShowFacts(ComponentImageEntry? baseline, ComponentImageEntry? before)
        {
            this.FactsGrid.IsVisible = baseline is not null;

            Dictionary<string, string> facts = baseline is null
                ? new(StringComparer.Ordinal)
                : ComponentPaneWording.RunFacts(baseline, this.thisHost?.BoardHasRegions == true, before)
                    .ToDictionary(fact => fact.Name, fact => fact.Value, StringComparer.Ordinal);

            foreach ((string name, (TextBlock label, TextBlock value)) in this.thisFactCells)
            {
                bool shown = facts.TryGetValue(name, out string? marked);

                label.IsVisible = shown;
                value.IsVisible = shown;

                if (shown)
                {
                    BoldRuns.SetMarkedText(value, marked);
                }
            }
        }

        // ---- the oscilloscope -------------------------------------------------------------------

        // ###########################################################################################
        // The oscilloscope set as `row` was measured - a capture waits for it. With "Deep capture" it is left as it is set (owner decision,
        // 2026-12-02: "leave it as I set it, as the new capturing will have it differently"). ONLY WHILE THE VIRTUAL OSCILLOSCOPE IS OPEN
        // (owner request, 2026-12-05: "I do not want this page to be able to control the oscilloscope"): set for the pin shown as it opens.
        // ###########################################################################################
        private void SetScopeFor(ComponentPaneBaselineRow row)
        {
            // A collection's capturing sets nothing: its one line is its latest capture, taken as the oscilloscope is set - and the
            // component info window's "Synchronize oscilloscope" sets it for the image shown there.
            if (this.thisRunWindow is null || this.thisHost?.Scope is not { } scope || !this.thisConnected || this.IsDeepWanted ||
                this.IsForCollection)
            {
                return;
            }

            ComponentImageEntry measured = row.Committed;
            var baseline = new ComponentImageEntry
            {
                BoardLabel = this.thisHost.ShownLabel,
                Region = measured.Region,
                Pin = measured.Pin,
                Name = measured.Name,
                File = measured.File,
                Recording = measured.Recording,
                TimeDiv = measured.TimeDiv,
                VoltsDiv = measured.VoltsDiv,
                TriggerLevelVolts = measured.TriggerLevelVolts,
                ThumbnailView = measured.ThumbnailView,
            };

            // ###########################################################################################
            // *** THE LAST PIN SHOWN, NEVER EVERY PIN PASSED (code review, 2026-11-22). *** Each pin went to the oscilloscope as it was
            // shown - Left held queued five to thirty set-ups, and a capture waited for them all while the oscilloscope stepped through
            // pins nobody looked at. One set-up is sent at a time; what waits is only the latest, and a capture waits for that
            // (thisScopeSet).
            // ###########################################################################################
            this.thisScopeWanted = baseline;

            if (this.thisScopeSet.IsCompleted)
            {
                this.thisScopeSet = this.SendScopeWantedAsync(scope);
            }
        }

        // The settings of the pin shown last, waiting for the set-up under way to end - null with none waiting.
        private ComponentImageEntry? thisScopeWanted;

        // The latest pin's settings sent, one set-up after another until none waits - on the UI thread, so the field needs no lock. A
        // round's own setting under way sends them once it is done (SetTimeDivAfterAsync, SetVoltsAfterAsync; code review loop, fifth
        // round, 2026-12-11): started only when nothing was under way, a pin's set-up asked for behind one was never sent.
        private async Task SendScopeWantedAsync(IBaselineScope scope)
        {
            while (this.thisScopeWanted is { } baseline)
            {
                this.thisScopeWanted = null;

                await BaselineCaptureWindow.SetScopeAsync(scope, baseline);
                this.WantSettings();
            }
        }

        private static async Task SetScopeAsync(IBaselineScope scope, ComponentImageEntry baseline)
        {
            try
            {
                await scope.ApplyAsync(baseline, CancellationToken.None);
            }
            catch (Exception ex)
            {
                // Said in the "Oscilloscope" tab's output as every sync is; a capture goes ahead with the oscilloscope as it is.
                Logger.Warning($"Setting the oscilloscope for pin [{baseline.Pin}] of [{baseline.BoardLabel}] failed - [{ex.Message}]");
            }
        }

        // ---- capturing --------------------------------------------------------------------------

        private async void OnCaptureClick(object? sender, RoutedEventArgs e)
        {
            try
            {
                await this.CaptureAsAskedAsync();
            }
            catch (Exception ex)
            {
                // Nothing may leave an async void handler: App lets such an exception end CRT.
                Logger.Critical($"Capturing a pin's oscilloscope baseline failed - [{ex}]");
            }
        }

        // ###########################################################################################
        // THE PIN SHOWN CAPTURED, WAITING TO BE SET AS ITS BASELINE (owner request, 2026-12-10; Waiting.cs): the oscilloscope's screen and
        // settings - or its memory - kept in the user's folder, in place of any capture of it waiting before, until "Set view as baseline"
        // puts it into its baseline, or a new one (ComponentPane.PutCaptureAsync). Into a collection it is added at once. The virtual
        // oscilloscope then SHOWS THE CAPTURE, never the live screen (owner report, 2026-12-06: "when it finished then it again did show the
        // "Live" view (and not the captured baseline)") - a round goes on to its next pin itself. False when nothing was taken - said why.
        // ###########################################################################################
        internal async Task<bool> CaptureCurrentAsync()
        {
            // Nor while captures waiting are asked about, from either window (Waiting.cs; code review, 2026-12-11: one taken from the window
            // the question was not shown over was thrown away by an answer that never counted it) - nor while one is put in or a pin looked
            // at (a fourth code review, the same day: "Capture again" from the pane, outside this window's wait, replaced the very capture
            // being set as the pin's baseline, its file deleted under the put).
            if (this.IsBusy || this.thisAskingNow || !this.thisConnected || this.thisHost is not { } host || this.CurrentForTests is null)
            {
                return false;
            }

            // EVERY CAPTURE IS THE VIRTUAL OSCILLOSCOPE'S (owner request, 2026-12-05): opened first, setting the oscilloscope for the pin
            // as it opens.
            this.OpenRunWindow();
            this.thisWorking = true;

            try
            {
                this.CommitEdits();
                this.SayProblem(null);

                if (this.CurrentForTests is not { } target)
                {
                    return false;
                }

                BaselineRunStep step = target.Step;

                // A new pin's baseline needs its signal name - asked before anything is taken. A collection's capture is no baseline.
                if (target.Row is null && step.Name.Trim().Length == 0 && !this.IsForCollection)
                {
                    this.SayProblem(ComponentPaneWording.RunNeedsName);
                    return false;
                }

                // The oscilloscope set for this pin first - under the "please wait" of the window it is captured in, as every wait the user
                // watches is (code review, 2026-11-21).
                Task scopeSet = this.thisScopeSet;

                await BusyOverlay.RunLocalAsync(this.WaitHost, CrtWaitWording.SettingOscilloscope, async () => await scopeSet);

                BaselineScopeCapture? capture = this.IsDeepWanted && host.Scope is { } deepScope
                    ? await this.TakeDeepCaptureAsync(host, deepScope, step.Pin)
                    : await host.TakeCaptureAsync(this.WaitHost, this.SayProblem);

                if (capture is null)
                {
                    return false;
                }

                // Closed while it was being taken - the window's own close, which no "please wait" covers.
                if (this.thisHost is null || this.thisClosed)
                {
                    ScopeCaptureFiles.Delete(capture.Path);
                    return false;
                }

                // Its line gone meanwhile - the pane's baselines changed under it (FollowRows). Not kept, and said.
                if (!this.thisTargets.Contains(target))
                {
                    ScopeCaptureFiles.Delete(capture.Path);
                    this.SayProblem(ComponentPaneWording.RunCaptureLost);
                    return false;
                }

                if (this.IsForCollection)
                {
                    if (!await this.PutCaptureAsync(host, target, capture, letGoIfNotPut: true))
                    {
                        return false;
                    }
                }
                else
                {
                    this.Wait(target, capture);

                    // A close answered before - CRT's own then called off by something else - asks again about this one.
                    this.thisWaitingAnswered = false;
                }

                // The capture on the screen.
                this.thisShowLive = false;
                this.thisShowCapture = false;
                this.thisBaselineOnScreen = null;
                this.OnPickedChanged();
                this.ShowCurrent();
                (this.thisRunWindow ?? (Window)this).Activate();
                return true;
            }
            finally
            {
                this.thisWorking = false;
            }
        }

        // ###########################################################################################
        // `capture` into `target`'s baseline - or a new one, named as its signal name says and in the machine state the box says - as
        // ONE step of the draft, saved (or added to a collection). A capture that could not go in is said why - and let go of from the
        // user's folder (`letGoIfNotPut`), or left waiting.
        // ###########################################################################################
        private async Task<bool> PutCaptureAsync(IBaselineCaptureHost host, BaselineCaptureTarget target, BaselineScopeCapture capture, bool letGoIfNotPut)
        {
            // The baselines as they are now - its line gone with them (code review, 2026-12-11: put all the same, its capture already let go of
            // by FollowRows), nothing goes in, and that is said.
            this.FollowRows();

            if (!this.thisTargets.Contains(target))
            {
                if (letGoIfNotPut)
                {
                    ScopeCaptureFiles.Delete(capture.Path);
                }

                this.SayProblem(ComponentPaneWording.RunCaptureLost);
                return false;
            }

            BaselineRunStep step = target.Step;
            ComponentPaneBaselineRow? row = target.Row;
            string? file;

            this.thisPutting = true;
            this.thisPuttingPath = capture.Path;

            try
            {
                file = await host.PutCaptureAsync(
                    this.WaitHost, capture, row, step.PinText, step.Name.Trim(), this.MachineStateBox.Text?.Trim() ?? string.Empty, this.SayProblem);
            }
            finally
            {
                this.thisPutting = false;
                this.thisPuttingPath = null;
            }

            // Not in: let go of where it was not to wait - and where it waits no more, thrown away meanwhile (the window closed by force,
            // which left it to this put - Waiting.cs).
            if (file is null)
            {
                if (letGoIfNotPut || !string.Equals(target.Waiting?.Path, capture.Path, StringComparison.Ordinal))
                {
                    ScopeCaptureFiles.Delete(capture.Path);
                }
            }
            else
            {
                this.thisCapturesPut++;
                target.Captured(file, capture.Trace);
            }

            // What changed meanwhile, and its own baseline, as one: captured, the line holds the baseline it made.
            if (file is not null || this.thisFollowWanted)
            {
                this.thisFollowWanted = false;
                this.FollowRows();
            }

            return file is not null;
        }

        private void SayProblem(string? problem)
        {
            this.ProblemText.Text = problem ?? string.Empty;
            this.ProblemText.IsVisible = !string.IsNullOrEmpty(problem);
        }
    }
}
