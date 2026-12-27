using Avalonia;
using Avalonia.Controls;
using Avalonia.Interactivity;
using Avalonia.Threading;
using Handlers.DataHandling;
using Handlers.Geometry;
using Handlers.Oscilloscope;
using Handlers.Theming;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace CRT
{
    // ###########################################################################################
    // BaselineCaptureWindow's VIRTUAL OSCILLOSCOPE SCREEN - LIVE, DEEP CAPTURES AND THEIR REPLAY, IMAGE CAPTURES (see
    // BaselineCaptureWindow.axaml.cs for the file map; the deep capture plan, phase 3, 2026-12-02 - the "Virtual oscilloscope" try-out
    // of 2026-11-30 moved in here). The screen is BaselineRunWindow's alone, and only while it is open (owner request, 2026-12-05: "I do
    // not want to see that "live view" - I only want to see the thumbnail or baseline"); what it says it says through the controls this
    // window holds unseen (BaselineRunWindow.Follow). Live only where the model has its deep capture values (IBaselineScope.DeepCapture).
    //
    //   - THE PIN SHOWN, NOT CAPTURED YET: the oscilloscope's screen LIVE beside its baseline (or alone), read over the
    //     "Oscilloscope" tab's one session (ReadLiveAsync) with 40 ms between two readings - read flat out, a DS2202A hardly takes
    //     new traces (VirtualScopeReader). A reading with the points of the one before is drawn no more. It pauses while
    //     anything is captured or put in, and while the window is minimized. Where there is no live screen, it says so.
    //   - "CAPTURE AS": "Deep capture" or "Image capture", chosen in the pin-by-pin window (owner request, 2026-12-05) and remembered by
    //     the pane - an image capture is shown on the screen as the picture it took (CaptureScreen.Picture).
    //   - ENTER TAKES THE MEMORY: one deep capture as the oscilloscope is set - waiting for the trigger, its sounds CaptureBeep's
    //     (as it triggers, as the memory is full, and as it is done), its steps in
    //     a notice over the buttons with "Cancel capture" (Escape too) - never under "please wait", which would take the
    //     probe's hand off the keys. Kept as a recording until "Set view as baseline" puts it into the draft (ComponentPane.KeepDeepCaptureAsync,
    //     Waiting.cs): the baseline has that recording and NO image (owner decision, 2026-12-01).
    //   - CAPTURED, IT IS REPLAYED as if it were live (ScopeReplayPlayer) - ON THE SCREEN AS SOON AS IT IS IN (owner report, 2026-12-06:
    //     it showed the live screen again). The controls in the screen and the keys turn the REPLAY then, not the oscilloscope - only to
    //     what one can be set to (owner request, 2026-12-03; ReplayView). "As captured" goes back, "Pause" holds a frame, "Show live" shows
    //     the oscilloscope. POINTED AT, a line across and one down read the trace there (owner requests, 2026-12-02; VirtualScopeView).
    //   - OVER THE SCREEN, LARGE, WHICH OF TWO IT SHOWS (owner request, 2026-12-06: "It must be more clear when I view "Live view from
    //     oscilloscope" and "Captured baseline""): ComponentPaneWording.ScreenLive or ScreenCaptured.
    //   - BESIDE THE SCREEN, ONE PICTURE: THE CURRENT AND ACTIVE BASELINE, the pin's as the draft has it now (owner request, 2026-12-04: "I
    //     always only want to see ONE previous baseline") - "Previous baseline" until then, the old one kept beside the capture. POINTED AT,
    //     its recording replays in it; CLICKED, it is replayed on the screen, to be turned and set as the capture is (ShowBaselineBeside).
    //   - "SET VIEW AS BASELINE" (owner request, 2026-12-02): the baseline's picture is drawn by the view on the screen (RecordingView) and
    //     its settings are that view's - a step of the draft. In a round going by the probe alone a capture comes with a view CRT picked
    //     (AutomaticView; owner request, 2026-12-08), and is replayed from it.
    //   - THE OSCILLOSCOPE IS LEFT AS IT IS SET, whatever pin is shown (owner decision, 2026-12-02: "leave it as I set it, as the new
    //     capturing will have it differently").
    //   - ITS SETTINGS ARE CONTROLS IN THE SCREEN ITSELF, over its readings (owner request, 2026-12-03; VirtualScopeView): the replay's, or -
    //     live - the oscilloscope's own; the 0 V and the trigger level's markers are dragged too. WHAT IS TRIGGERED ON IS ONE OF THEM, "Trigger
    //     type", a pulse's width and which way up under the screen (PulsePicker) - SET ON THE OSCILLOSCOPE LIVE (owner request, 2026-12-04: "the
    //     3 trigger types should be moved to there, and also be something that can be set by the scope"; IBaselineScope.SetTrigger), and a
    //     live pulse's trigger level stepped as the pulse's own.
    //   - THE READINGS are CRT's own (TraceMeasurements), four times a second, under the screen's graph - a clock's frequency the
    //     oscilloscope's own counter's, where that counts (ScopeCounter), in a replay the same on every trace (DeepReplay.Frequency). Said
    //     there alone (owner request, 2026-12-06: "Remove the "Frequency" and "duty" texts next to the "Show capture" button").
    // ###########################################################################################
    public partial class BaselineCaptureWindow
    {
        private static readonly TimeSpan PauseBetweenReadings = TimeSpan.FromMilliseconds(40);
        private static readonly TimeSpan AskedAgainAfter = TimeSpan.FromMilliseconds(500);
        private const int SettingsEveryMilliseconds = 1000;

        // Some 0.2 s of the DS2202A's each, in which nothing is felt.
        private const int SettingsEveryMillisecondsInARun = 4000;
        private const int ReadingsEveryMilliseconds = 250;

        private enum CaptureScreen
        {
            None,
            Live,
            Replay,

            // The pin's current and active baseline replayed, its picture clicked.
            Baseline,

            // An image capture's picture - or, with no capture and no live screen, why there is nothing to see.
            Picture,
        }

        private CaptureScreen thisScreen = CaptureScreen.None;

        // "Show live" pressed on a pin captured already - until another pin is shown or it is captured again.
        private bool thisShowLive;

        // The current and active baseline replayed on the screen, its picture clicked - of which line, by which recording, and the recording
        // read - until another pin is shown, it is captured again, or "Show live" (or "Show capture") is pressed. Null with none.
        private (BaselineCaptureTarget Target, string Recording, DeepTrace Trace)? thisBaselineOnScreen;

        // The baselines' recordings read for a replay, by where they lie - the last few, read off the UI thread.
        private readonly Dictionary<string, Task<DeepTrace?>> thisBaselineTraces = new(StringComparer.Ordinal);
        private readonly Queue<string> thisBaselineTraceOrder = new();
        private const int BaselineTracesKept = 3;

        // What the baseline's picture replays as it is pointed at - by its recording and view, and the recording read - and whether it is
        // on this computer to be.
        private string? thisHoverKey;
        private Func<Task<(DeepTrace Trace, string? View)?>>? thisHoverRecording;
        private bool thisBaselineReplayable;

        // The live screen: the loop reading it, its latest frame, whether its settings are wanted at the next reading, and when
        // its readings were last said.
        private Task thisLiveLoop = Task.CompletedTask;
        private readonly CancellationTokenSource thisLiveCancel = new();
        private CancellationToken thisLiveEnd;
        private VirtualScopeFrame? thisLiveFrame;
        private bool thisLiveSettingsWanted;

        // What the oscilloscope was read to be set to since it was last set - null while that is not known.
        private VirtualScopeSettings? thisKnownSettings;
        private long thisReadingsSaidAt;

        // A key's step reaches the oscilloscope a moment later, in turn: its settings are read once more then. 0 with none on its way.
        private long thisSettingsAgainAt;
        private const int SettingsAgainAfterMilliseconds = 600;

        // A deep capture under way - what "Cancel capture" calls off; null with none.
        private CancellationTokenSource? thisDeepCancel;

        // The capture of the pin shown, replayed.
        private ScopeReplayPlayer? thisReplay;

        internal bool IsLiveForTests => this.thisScreen == CaptureScreen.Live;

        internal bool IsReplayForTests => this.thisScreen == CaptureScreen.Replay;

        internal bool IsBaselineOnScreenForTests => this.thisScreen == CaptureScreen.Baseline;

        internal VirtualScopeFrame? LiveFrameForTests => this.thisLiveFrame;

        internal ReplayView? ReplayViewForTests => this.thisReplay?.View;

        internal double ReplayMomentForTests => this.thisReplay?.Moment ?? 0;

        internal double? ReplayChosenForTests => this.thisReplay?.Chosen;

        internal void NextReplayFrameForTests() => this.thisReplay?.ShowNextFrameForTests();

        // For a test: the replay shows its next frame only by NextReplayFrameForTests, never by its timer.
        internal void ReplayStepsOnlyForTests() => this.thisReplay!.StepsOnlyForTests = true;

        // The readings due again, at the next frame.
        internal void SayReadingsAgainForTests()
        {
            this.thisReadingsSaidAt = 0;
            this.thisReplay?.SayReadingsAgain();
        }

        // The loop reading the live screen - ended once it is not wanted (the window closed, another screen shown).
        internal Task LiveLoopForTests => this.thisLiveLoop;

        private void InitializeDeepCapture()
        {
            this.thisLiveEnd = this.thisLiveCancel.Token;
            this.thisReplay = new ScopeReplayPlayer(() => this.ScopeScreens, () => this.thisHost?.Scope?.Model)
            {
                IsOutOfSight = () => this.IsScreenOutOfSight,
            };
            this.thisReplay.ViewShown += (_, _) => this.ShowReplayView();

            // A part selected on the live screen is measured at its next frame.
            this.thisReplay.SelectionChanged += (_, _) => this.thisReadingsSaidAt = 0;
            this.thisReplay.PauseChanged += (_, _) => this.PauseReplayButton.Content = this.thisReplay.IsPaused ? "Play" : "Pause";
            this.EnterToCaptureCheckBox.IsCheckedChanged += (_, _) => this.OnEnterToCaptureChanged();
            this.SaysPinsCheckBox.IsCheckedChanged += (_, _) => this.OnSaysPinsChanged();
            this.PinGrid.LayoutUpdated += (_, _) => this.FitPinColumn();
        }

        // The virtual oscilloscope's screen - none while it is closed.
        private IEnumerable<VirtualScopeView> ScopeScreens =>
            this.thisRunWindow is { } window ? [window.ScreenView] : [];

        // Nothing on the screen is seen: the virtual oscilloscope closed, or minimized.
        private bool IsScreenOutOfSight => this.thisRunWindow is not { } window || window.WindowState == WindowState.Minimized;

        private void WireScreen(VirtualScopeView screen)
        {
            // All of it from the start, so that nothing in the screen moves as its first values come.
            screen.ControlValues = VirtualScopeWording.ControlValues(null, null, null, null);
            screen.Readings = VirtualScopeWording.Readings(null);
            screen.ControlTurned += (control, times) => this.Turn(control, times);
            screen.TriggerTypePicked += this.PickTriggerType;
            this.thisReplay!.Wire(screen);
        }

        private void WirePicker(PulsePicker picker)
        {
            picker.PulsePicked += (_, pulse) => this.PickPulse(pulse);
            picker.PulseUpWanted += (_, high) => this.PickPulseUp(high);
        }

        // The window closed: nothing is run, read or replayed any more, and a capture under way is called off.
        private void EndDeepCapture()
        {
            this.thisLiveCancel.Cancel();
            this.thisLiveCancel.Dispose();
            this.thisDeepCancel?.Cancel();
            this.thisReplay?.Stop();
            this.thisScreen = CaptureScreen.None;
            this.LeaveRun();
            this.CloseRunWindow();
        }

        // Whether a deep capture can be taken now - the model's live screen with it - and whether one is wanted ("Capture as").
        private bool IsDeepOffered => this.thisConnected && this.thisHost?.Scope?.DeepCapture is not null;

        private bool IsDeepWanted => this.IsDeepOffered && this.thisDeepChosen;

        // The live screen, and an automatic run, which tells what the probe does from it - in either way of capturing.
        private bool IsLiveOffered => this.IsDeepOffered;

        // "Capture as": a deep capture, else an image of the screen - the host's, remembered (ComponentPane.CaptureDeep for the run, a
        // collection's in UserSettings.CollectionDeepCapture).
        private bool thisDeepChosen = true;

        // ###########################################################################################
        // "DEEP CAPTURE" OR "IMAGE CAPTURE", in the virtual oscilloscope (owner requests, 2026-12-05: "a more prominent position", and
        // 2026-12-06: "it needs to be selectable inside the virtual oscilloscope window"): a run going stops, as it was going round the pins
        // the other way; the virtual oscilloscope stays, the capture on its screen too - the next is taken the way chosen.
        // ###########################################################################################
        private void OnImageModeClick(object? sender, RoutedEventArgs e) => this.PickCaptureMode(deep: false);

        private void OnDeepModeClick(object? sender, RoutedEventArgs e) => this.PickCaptureMode(deep: true);

        private void PickCaptureMode(bool deep)
        {
            if (!this.IsBusy)
            {
                this.UseCaptureMode(deep);
            }
        }

        internal void UseCaptureMode(bool deep)
        {
            this.thisDeepChosen = deep;

            if (this.thisHost is { } host)
            {
                host.CaptureDeep = deep;
            }

            this.StopRun(null);
            this.thisShowLive = false;
            this.ShowCurrent();
        }

        // ---- the virtual oscilloscope's screen ------------------------------------------------------

        // ###########################################################################################
        // What the virtual oscilloscope's screen shows of `target` - nothing while it is closed. `baselineToo` false: what it shows once the
        // current and active baseline is replayed on it no more.
        // ###########################################################################################
        private CaptureScreen ScreenFor(BaselineCaptureTarget target, bool baselineToo = true)
        {
            if (this.thisRunWindow is null)
            {
                return CaptureScreen.None;
            }

            if (baselineToo && this.IsBaselineOnScreen(target))
            {
                return CaptureScreen.Baseline;
            }

            // Captured here - set as its baseline, or waiting to be.
            bool captured = target.IsCapturedHere;
            CaptureScreen capture = target.Trace is not null && captured ? CaptureScreen.Replay : CaptureScreen.Picture;

            // Going round the pins on the probe, it is felt on it and the keys set it, a pin captured before too (owner report, 2026-12-02:
            // the keys turned the second pin's replay, not the oscilloscope) - unless its capture is asked for, and the round waits.
            if (this.thisRun is { Probe: not null })
            {
                return this.thisShowCapture && captured ? capture : CaptureScreen.Live;
            }

            if (captured)
            {
                return this.thisShowLive && this.IsLiveOffered ? CaptureScreen.Live : capture;
            }

            return this.IsLiveOffered ? CaptureScreen.Live : CaptureScreen.Picture;
        }

        // ###########################################################################################
        // The virtual oscilloscope's screen - live, a deep capture replayed, an image capture, or the current and active baseline replayed -
        // with that baseline's picture beside it, or alone where the pin has none; the buttons it offers said whether or not it is open.
        // ###########################################################################################
        private void ShowScreen(BaselineCaptureTarget target)
        {
            CaptureScreen screen = this.ScreenFor(target);
            bool replayed = screen is CaptureScreen.Replay or CaptureScreen.Baseline;
            bool captured = target.IsCapturedHere;

            // An image capture waiting is set as it is - "Set as baseline", as a replay's view is.
            bool pictureWaiting = screen == CaptureScreen.Picture && target.IsWaiting;

            this.thisScreen = screen;

            if (!replayed)
            {
                this.thisReplay?.Stop();
                this.ScreenLineText.IsVisible = false;
            }

            this.ShowBaselineBeside(target);
            this.ShowImage(this.NowImage, null);
            this.AsCapturedButton.IsVisible = replayed;
            this.PauseReplayButton.IsVisible = replayed;
            this.SetThumbnailButton.IsVisible = replayed || pictureWaiting;
            this.SetThumbnailButton.Content = this.IsForCollection ? ComponentPaneWording.SetViewAsThumbnail
                : pictureWaiting ? ComponentPaneWording.SetAsBaseline
                : ComponentPaneWording.SetViewAsBaseline;
            this.ReplayHintText.IsVisible = replayed;
            // What the screen showed before the baseline was replayed on it - from the baseline, a press goes back there.
            CaptureScreen behind = screen == CaptureScreen.Baseline ? this.ScreenFor(target, baselineToo: false) : screen;

            // From the baseline only to something to see: no oscilloscope live and nothing captured here (the virtual oscilloscope opened on
            // a deep capture with none connected - owner request, 2026-12-08), and nothing stands behind it but "not captured yet".
            this.ShowLiveButton.IsVisible = screen == CaptureScreen.Baseline
                ? behind != CaptureScreen.Picture || captured
                : screen != CaptureScreen.None && this.IsLiveOffered && captured;

            // What a press goes to: the other of live and the capture - from the baseline, what the screen showed before it.
            this.ShowLiveButton.Content = screen switch
            {
                CaptureScreen.Live => VirtualScopeWording.ShowCapture,
                CaptureScreen.Baseline when behind != CaptureScreen.Live => VirtualScopeWording.ShowCapture,
                _ => VirtualScopeWording.ShowLive,
            };

            if (this.thisRunWindow is not { } window)
            {
                return;
            }

            window.ScreenView.IsVisible = screen is CaptureScreen.Live or CaptureScreen.Replay or CaptureScreen.Baseline;
            window.PictureImage.IsVisible = screen == CaptureScreen.Picture && captured;
            window.NoScreenText.IsVisible = screen == CaptureScreen.Picture && !captured;

            switch (screen)
            {
                // A deep capture taken here, "Captured baseline" over it - or "Captured - not set as baseline yet" while it waits - started
                // by the view its picture is drawn by, the one CRT picked in a round going by the probe alone.
                case CaptureScreen.Replay:
                    BoldRuns.SetMarkedText(this.NewHeaderText, ComponentPaneWording.RunPictureHeader(this.CapturedWordsFor(target), target.ScreenSettings));
                    BaselineCaptureWindow.ShowCaptureState(window.LiveFrame, window.LiveHeader, BaselineCaptureWindow.IsSetHere(target));
                    this.thisReplay?.Start(target.Trace!, target.ShownView);
                    return;

                // An image capture taken here - the one waiting, else as the draft has it - or, with none, why there is nothing to see.
                case CaptureScreen.Picture:
                    if (target.Waiting is { } waiting)
                    {
                        this.ShowCaptureImage(this.NowImage, waiting.Path);
                    }
                    else if (target.Step.IsCaptured)
                    {
                        this.ShowImage(this.NowImage, target.Row);
                    }

                    BoldRuns.SetMarkedText(this.NewHeaderText, captured
                        ? ComponentPaneWording.RunPictureHeader(this.CapturedWordsFor(target), target.ScreenSettings)
                        : ComponentPaneWording.PictureNotCaptured);
                    BaselineCaptureWindow.ShowCaptureState(window.LiveFrame, window.LiveHeader, BaselineCaptureWindow.IsSetHere(target));
                    this.ShowTrigger(null);
                    return;

                // The baseline as the draft has it, started by the view its picture is drawn by - going on as it is when it is replayed already.
                case CaptureScreen.Baseline:
                    ComponentImageEntry baseline = target.Row!.Committed;

                    this.ShowScreenQuiet();
                    BoldRuns.SetMarkedText(this.NewHeaderText, ComponentPaneWording.RunPictureHeader(
                        ComponentPaneWording.ScreenCaptured, ComponentPaneWording.RunSettings(baseline)));
                    this.thisReplay?.Start(this.thisBaselineOnScreen!.Value.Trace, baseline.ThumbnailView);
                    return;

                // The oscilloscope gone - a run waits for it - its last reading is no screen of it: nothing on it but the grid.
                case CaptureScreen.Live:
                    this.ShowScreenQuiet();
                    this.ShowLiveFrame(this.IsLiveOffered ? this.thisLiveFrame : null);
                    this.FollowLive();
                    return;
            }
        }

        // Over a capture taken here: the pin's baseline, or one waiting to be - or, into a collection, one of its captures.
        private string CapturedWordsFor(BaselineCaptureTarget target) =>
            this.IsForCollection ? ComponentPaneWording.ScreenCapturedIntoCollection
            : target.IsWaiting ? ComponentPaneWording.RunCaptureWaiting
            : ComponentPaneWording.ScreenCaptured;

        // The capture on the screen set as the pin's baseline here - green; one waiting is not yet.
        private static bool IsSetHere(BaselineCaptureTarget target) => target.Step.IsCaptured && !target.IsWaiting;

        // The screen's frame and strip not green - live, or a baseline replayed.
        private void ShowScreenQuiet()
        {
            if (this.thisRunWindow is { } window)
            {
                window.LiveFrame.Classes.Set("Captured", false);
                window.LiveHeader.Classes.Set("Captured", false);
            }
        }

        // ###########################################################################################
        // Beside the screen, ONE PICTURE: THE PIN'S BASELINE AS THE DRAFT HAS IT NOW, "Current and active baseline" (owner request, 2026-12-04:
        // "I always only want to see ONE previous baseline, and if I click the "Set view as baseline" then it should that") - once captured
        // here that capture, drawn by the view "Set view as baseline" set. POINTED AT, its recording replays in it (RecordingHoverReplay) - and
        // so does the pin's picture on the selector page (owner request, 2026-12-06: "when hovering that larger image (not the smaller
        // thumbnail), then do replay it, as seen with the baseline data values"); CLICKED, on the screen (ReplayBaselineOnScreenAsync) -
        // owner request, the same day: "when I hover it, it can do the replay, but clicking that thumbnail will then go into this same "virtual
        // oscilloscope" window, where I can control this replay". None for a pin with no baseline yet: the screen takes all of it.
        // ###########################################################################################
        private void ShowBaselineBeside(BaselineCaptureTarget target)
        {
            // None into a collection (owner request, 2026-12-06: "it should not show the current and active baseline at the right-side, as
            // this is not relevant here"): its line's row is its latest capture, on the screen already.
            ComponentImageEntry? baseline = target.HasBaselinePicture && !this.IsForCollection ? target.Row!.Committed : null;

            this.OldFrame.IsVisible = baseline is not null;
            this.ShowImage(this.OldImage, baseline is null ? null : target.Row);
            this.UseBaselineHover(baseline);
            this.thisBaselineReplayable = baseline is not null && this.IsRecordingHere(baseline);

            if (baseline is not null)
            {
                BoldRuns.SetMarkedText(this.OldHeaderText, ComponentPaneWording.RunPictureHeader(
                    ComponentPaneWording.PictureActive, ComponentPaneWording.RunSettings(baseline)));
            }
        }

        // ---- the current and active baseline replayed ----------------------------------------------

        // Whether the current and active baseline of `target`, by the recording it has now, is the one replayed on the screen.
        private bool IsBaselineOnScreen(BaselineCaptureTarget target) =>
            this.thisBaselineOnScreen is { } shown && ReferenceEquals(shown.Target, target) &&
            string.Equals(shown.Recording, BaselineCaptureWindow.RecordingOf(target.Row?.Committed), StringComparison.Ordinal);

        private static string RecordingOf(ComponentImageEntry? baseline) => baseline?.Recording?.Trim() ?? string.Empty;

        // Whether `baseline`'s recording is on this computer to be replayed.
        private bool IsRecordingHere(ComponentImageEntry baseline) =>
            BaselineCaptureWindow.RecordingOf(baseline).Length > 0 && OscilloscopeRecording.IsRecording(this.thisHost?.ResolvePictureOf(baseline));

        // ###########################################################################################
        // `baseline`'s recording read, off the UI thread and once while it is among the last few - null where it is not on this computer, or
        // cannot be read (said in the log).
        // ###########################################################################################
        private Task<DeepTrace?> ReadBaselineTraceAsync(ComponentImageEntry baseline)
        {
            string? path = BaselineCaptureWindow.RecordingOf(baseline).Length == 0 ? null : this.thisHost?.ResolvePictureOf(baseline);

            if (!OscilloscopeRecording.IsRecording(path))
            {
                return Task.FromResult<DeepTrace?>(null);
            }

            if (this.thisBaselineTraces.TryGetValue(path!, out Task<DeepTrace?>? read))
            {
                return read;
            }

            read = Task.Run(() =>
            {
                DeepTrace? trace = RecordingTrace.ReadFile(path, out string reason);

                if (trace is null)
                {
                    Logger.Warning($"Could not read the oscilloscope recording [{path}] - [{reason}]");
                }

                return trace;
            });

            this.thisBaselineTraces[path!] = read;
            this.thisBaselineTraceOrder.Enqueue(path!);

            while (this.thisBaselineTraceOrder.Count > BaselineTracesKept)
            {
                this.thisBaselineTraces.Remove(this.thisBaselineTraceOrder.Dequeue());
            }

            return read;
        }

        // ###########################################################################################
        // What the baseline's picture - the pin's on this page, and beside the virtual oscilloscope's screen - replays as it is pointed at:
        // `baseline`'s recording by the view its picture is drawn by, nothing for none. Handed on only when that changes, so a replay going
        // is not started again.
        // ###########################################################################################
        private void UseBaselineHover(ComponentImageEntry? baseline)
        {
            string key = baseline is null || BaselineCaptureWindow.RecordingOf(baseline).Length == 0
                ? string.Empty
                : $"{BaselineCaptureWindow.RecordingOf(baseline)}|{baseline.ThumbnailView?.Trim()}";

            if (string.Equals(key, this.thisHoverKey, StringComparison.Ordinal))
            {
                return;
            }

            this.thisHoverKey = key;

            async Task<(DeepTrace Trace, string? View)?> Recording()
            {
                return await this.ReadBaselineTraceAsync(baseline!) is { } trace ? (trace, baseline!.ThumbnailView) : null;
            }

            Func<Task<(DeepTrace Trace, string? View)?>>? recording = key.Length == 0 ? null : Recording;

            this.thisHoverRecording = recording;
            this.SingleHover.Recording = recording;

            if (this.thisRunWindow is { } window)
            {
                window.BaselineHover.Recording = recording;
            }
        }

        // ###########################################################################################
        // THE CURRENT AND ACTIVE BASELINE REPLAYED ON THE SCREEN, its picture clicked - the replay's controls and keys turn it then, and "Set view
        // as baseline" draws its picture anew (owner request, 2026-12-04). In an automatic run too, which waits meanwhile as for a capture
        // looked at, until "Show live" or another pin (owner report, the same day: "clicking the "Current and active baseline" thumbnail only
        // opens it in a new static window - not in the "virtual scope" window?"). One whose recording is not on this computer is seen large
        // instead.
        // ###########################################################################################
        internal async Task ReplayBaselineOnScreenAsync(BaselineCaptureTarget target)
        {
            ArgumentNullException.ThrowIfNull(target);

            if (this.IsBusy || target.Row?.Committed is not { } baseline)
            {
                return;
            }

            DeepTrace? trace = await this.ReadBaselineTraceAsync(baseline);

            if (this.thisClosed || this.IsBusy || !ReferenceEquals(this.CurrentForTests, target))
            {
                return;
            }

            if (trace is null)
            {
                this.OpenPicture(target, baselineOnly: true);
                return;
            }

            // In a run it takes the place of a capture looked at: "Show live" goes back to the probe. Clicked in this window, the virtual
            // oscilloscope opens on it.
            this.thisShowCapture = false;
            this.thisBaselineOnScreen = (target, BaselineCaptureWindow.RecordingOf(baseline), trace);
            this.OpenRunWindow();
            this.ShowCurrent();

            if (this.thisRun is not null)
            {
                this.OnRunPinShown();
            }
        }

        // The least the picture of the pin shown is drawn at.
        private const double PicturesLeast = 170;

        // ###########################################################################################
        // The pin's column as high as its room while that leaves the picture its least - else just high enough for everything,
        // and scrolled (ScrollingPageGeometry). After every layout, as the parts round the picture come, go and wrap.
        // ###########################################################################################
        private void FitPinColumn()
        {
            double fixedParts = this.PicturesPanel.Margin.Top + this.PicturesPanel.Margin.Bottom + this.PinGrid.Children
                .Where(child => child.IsVisible && !ReferenceEquals(child, this.PicturesPanel))
                .Sum(child => child.DesiredSize.Height);
            double height = ScrollingPageGeometry.PageHeight(this.PinScroller.Bounds.Height, fixedParts, PicturesLeast);

            if (double.IsNaN(this.PinGrid.Height) || Math.Abs(this.PinGrid.Height - height) > 0.5)
            {
                this.PinGrid.Height = height;
            }
        }

        private void OnShowLiveClick(object? sender, RoutedEventArgs e)
        {
            if (this.IsBusy)
            {
                return;
            }

            // From the baseline replayed: back to what the screen showed before it - in a run, the probe, seen in the air first, and the
            // oscilloscope may have been set by hand while nothing was read.
            if (this.thisScreen == CaptureScreen.Baseline)
            {
                this.thisBaselineOnScreen = null;

                if (this.thisRun is not null)
                {
                    this.WantSettings();
                }

                this.ShowCurrent();

                if (this.thisRun is not null)
                {
                    this.OnRunPinShown();
                }

                return;
            }

            if (this.thisRun is null)
            {
                this.thisShowLive = !this.thisShowLive;
                this.ShowCurrent();
                return;
            }

            // The oscilloscope may be set by hand while nothing is read.
            this.thisShowCapture = !this.thisShowCapture;
            this.WantSettings();
            this.ShowCurrent();
            this.OnRunPinShown();
        }

        // ---- live -------------------------------------------------------------------------------------

        // Read while it is shown - an automatic run tells what the probe does from it.
        private bool IsLiveWanted => !this.thisClosed && this.IsLiveOffered && this.thisScreen == CaptureScreen.Live;

        private void FollowLive()
        {
            if (this.IsLiveWanted && this.thisLiveLoop.IsCompleted)
            {
                this.thisLiveLoop = this.ReadLiveAsync();
            }
        }

        // ###########################################################################################
        // The live screen read while it is wanted, the oscilloscope's waveform reader put back as that ends - and read on when it
        // is wanted again by then (a capture put in and the next pin shown at once). With no session it is asked again every
        // half second while it is wanted; said to be gone (ShowScopeConnected), it is not wanted.
        // ###########################################################################################
        private async Task ReadLiveAsync()
        {
            if (this.thisHost?.Scope is not { } scope)
            {
                return;
            }

            while (this.IsLiveWanted)
            {
                bool sessionThere = await this.ReadLiveWhileWantedAsync(scope);

                try
                {
                    await scope.EndLiveAsync();
                }
                catch (Exception ex)
                {
                    Logger.Warning($"The oscilloscope's waveform reader was not put back - [{ex.Message}]");
                }

                // Gone and back before it was said to be gone: asked again in a moment, while it is wanted.
                if (!sessionThere && this.IsLiveWanted)
                {
                    try
                    {
                        await Task.Delay(AskedAgainAfter, this.thisLiveEnd);
                    }
                    catch (OperationCanceledException)
                    {
                        return;
                    }
                }
            }
        }

        // One reading after the other while they are wanted - false once there is no session to read.
        private async Task<bool> ReadLiveWhileWantedAsync(IBaselineScope scope)
        {
            long settingsDue = 0;
            VirtualScopeFrame? before = null;

            try
            {
                while (this.IsLiveWanted)
                {
                    // A quick look at a pin reads on: its screens are what it looks at.
                    if ((this.IsBusy && !this.thisLooking) || this.IsScreenOutOfSight)
                    {
                        await Task.Delay(PauseBetweenReadings, this.thisLiveEnd);
                        continue;
                    }

                    bool again = this.thisSettingsAgainAt > 0 && Environment.TickCount64 >= this.thisSettingsAgainAt;
                    bool readSettings = this.thisLiveSettingsWanted || again || Environment.TickCount64 >= settingsDue;
                    this.thisLiveSettingsWanted = false;
                    this.thisSettingsAgainAt = again ? 0 : this.thisSettingsAgainAt;

                    if (await scope.ReadLiveAsync(readSettings, readStatus: this.thisRun is { Probe: not null }, this.thisLiveEnd) is not { } reading)
                    {
                        return false;
                    }

                    VirtualScopeFrame frame = reading.Frame;

                    if (readSettings)
                    {
                        // Set by hand before each capture, or nothing but felt: the settings are followed, or kept out of the way.
                        settingsDue = Environment.TickCount64 +
                            (this.thisRun is not { Probe: not null } || this.IsEnterToCapture ? SettingsEveryMilliseconds : SettingsEveryMillisecondsInARun);
                        this.thisKnownSettings = this.thisLiveSettingsWanted || this.thisSettingsAgainAt > 0 ? null : frame.Settings;

                        // Read once nothing has been set for a moment, they say the level a pulse was stepped to.
                        if (this.thisSettingsAgainAt == 0)
                        {
                            this.thisLiveLevelSent = null;
                        }
                    }

                    if (this.IsLiveWanted &&
                        (this.thisLiveFrame is null || !frame.HasSamePointsAs(before) || !ReferenceEquals(frame.Settings, before?.Settings)))
                    {
                        this.ShowLiveFrame(frame);
                    }

                    before = frame;
                    this.TakeLookScreen(frame);

                    if (this.IsLiveWanted && reading.TriggerStatus.Length > 0)
                    {
                        this.OnRunReading(reading);
                    }

                    // The oscilloscope's breathing room - without it, it takes hardly any new traces.
                    await Task.Delay(PauseBetweenReadings, this.thisLiveEnd);
                }

                return true;
            }
            catch (OperationCanceledException)
            {
                // The window closed.
                return false;
            }
            catch (Exception ex)
            {
                Logger.Warning($"Reading the oscilloscope's live screen failed - [{ex.Message}]");
                return false;
            }
        }

        private void ShowLiveFrame(VirtualScopeFrame? frame)
        {
            this.thisLiveFrame = frame;
            VirtualScopeChannel? channel = frame?.Channels.FirstOrDefault();
            IReadOnlyList<string> values = VirtualScopeWording.ControlValues(
                frame?.Settings.TriggerLevel,
                frame?.Settings.SecondsPerDivision,
                channel?.Settings.VoltsPerDivision,
                channel?.Settings is { VoltsPerDivision: > 0 } set ? set.Offset : null,
                frame is null ? "-" : VirtualScopeWording.TriggerTypeOf(frame.Settings.TriggerMode, frame.Settings.TriggerSlope, frame.Settings.Pulse));

            foreach (VirtualScopeView screen in this.ScopeScreens)
            {
                screen.CanMove = false;
                screen.ControlValues = values;
                screen.Show(frame);
            }

            this.ShowTrigger(frame?.Settings.Pulse);
            this.ScreenLineText.Text = string.Empty;
            this.ScreenLineText.IsVisible = false;

            BoldRuns.SetMarkedText(this.NewHeaderText, ComponentPaneWording.RunPictureHeader(
                ComponentPaneWording.ScreenLive, frame is null ? string.Empty : VirtualScopeWording.SettingsLine(frame.Settings)));

            if (frame is null || Environment.TickCount64 - this.thisReadingsSaidAt >= ReadingsEveryMilliseconds)
            {
                // No screen yet says nothing - the first that comes is said at once, whether or not the next one differs.
                this.thisReadingsSaidAt = frame is null ? 0 : Environment.TickCount64;
                TraceMeasurements? measured = channel is null ? null : TraceMeasurements.Of(channel.Volts, channel.Settings.Preamble.XIncrement);

                // The oscilloscope's own counter, to the last digit what its screen says.
                measured = measured is { IsSteady: false } && frame!.Settings.CounterHertz is double counted ? measured with { Frequency = counted } : measured;

                // A part selected: of it alone, under the graph - its times from the screen's middle, as the screen draws it.
                IReadOnlyList<(string Name, string Value)> readings = VirtualScopeWording.Readings(
                    this.thisReplay?.Selection is { } selected && channel is { Settings.VoltsPerDivision: > 0, Codes.Length: >= 2 } && frame is not null
                        ? selected.Measure(
                            DeepTrace.OfLive(frame, channel, VirtualScopeGeometry.HorizontalDivisions(channel.Volts.Length, channel.Settings.Preamble.XIncrement, frame.Settings.SecondsPerDivision)),
                            0,
                            channel.Codes.Length)
                        : measured);

                foreach (VirtualScopeView screen in this.ScopeScreens)
                {
                    screen.Readings = readings;
                }
            }
        }

        // The pulse triggered on, under the screen - none for an edge or another kind of trigger.
        private void ShowTrigger(PulseTrigger? pulse) => this.thisRunWindow?.PulsePicker.Show(pulse);

        // ###########################################################################################
        // A KIND OF TRIGGER PICKED in the screen's "Trigger type": the replay's - else, live, THE OSCILLOSCOPE'S (owner request, 2026-12-04:
        // "also be something that can be set by the scope"), set as its trigger now is: its level along, a pulse's width the one it has or,
        // picked anew, the one the screen's own pulses start it with.
        // ###########################################################################################
        private void PickTriggerType(int type)
        {
            if (this.thisReplay?.PickTriggerType(type) == true || this.thisLiveFrame?.Settings is not { } settings)
            {
                return;
            }

            PulseTrigger? pulse = type == 2 ? settings.Pulse ?? this.LivePulseToStartWith(true) : null;
            this.SetLiveTrigger(type == 1 ? TriggerEdges.Falling : TriggerEdges.Rising, pulse);
        }

        private void PickPulse(PulseTrigger pulse)
        {
            if (this.thisReplay?.PickPulse(pulse) != true && this.thisLiveFrame?.Settings is { } settings)
            {
                this.SetLiveTrigger(settings.TriggerSlope, pulse);
            }
        }

        private void PickPulseUp(bool high)
        {
            if (this.thisReplay?.PickPulseUp(high) != true && this.thisLiveFrame?.Settings is { Pulse: { } pulse } settings && pulse.High != high)
            {
                this.SetLiveTrigger(settings.TriggerSlope, pulse with { High = high });
            }
        }

        // The trigger set on the oscilloscope, at the level last sent or read - and its settings read again, then once more in a moment.
        private void SetLiveTrigger(string edge, PulseTrigger? pulse)
        {
            double? level = this.thisLiveLevelSent ?? this.thisLiveFrame?.Settings.TriggerLevel;

            this.WithScope(scope => scope.SetTrigger(edge, pulse, level));
            this.WantSettings();
            this.thisSettingsAgainAt = Environment.TickCount64 + SettingsAgainAfterMilliseconds;
        }

        // The pulses of the live screen to start a pulse trigger with - just over its narrowest, at its trigger level.
        private PulseTrigger LivePulseToStartWith(bool high) =>
            this.thisLiveFrame is { Channels: [{ Settings.VoltsPerDivision: > 0, Codes.Length: >= 2 } channel, ..] } frame &&
            frame.Settings.TriggerLevel is double level
                ? new DeepReplay(DeepTrace.OfLive(frame, channel, VirtualScopeGeometry.HorizontalDivisions(
                    channel.Volts.Length, channel.Settings.Preamble.XIncrement, frame.Settings.SecondsPerDivision))).PulseToStartWith(level, high)
                : new PulseTrigger(high, false, 1e-6);

        // A live pulse's trigger level as last stepped - its own command, not the edge's the model's keys send - until the settings say it.
        private double? thisLiveLevelSent;

        // ---- the controls and the keys ------------------------------------------------------------

        // ###########################################################################################
        // A control turned or a key pressed: in a replay the REPLAY is turned, by the model's own steps - else the oscilloscope is.
        // ###########################################################################################
        private void Turn(VirtualScopeControl control, int times = 1)
        {
            if (this.thisReplay?.Turn(control, times) == true)
            {
                return;
            }

            this.WithScope(scope =>
            {
                for (int i = 0; i < times; i++)
                {
                    this.TurnOscilloscope(scope, control);
                }
            });
            this.WantSettings();
            this.thisSettingsAgainAt = Environment.TickCount64 + SettingsAgainAfterMilliseconds;
        }

        // The oscilloscope set otherwise: what is known of its settings is so no more, until they are read again.
        private void WantSettings()
        {
            this.thisLiveSettingsWanted = true;
            this.thisKnownSettings = null;
        }

        private void TurnOscilloscope(IBaselineScope scope, VirtualScopeControl control)
        {
            switch (control)
            {
                // A pulse's level is the pulse's own: the model's keys send the edge's.
                case VirtualScopeControl.TriggerLevelUp or VirtualScopeControl.TriggerLevelDown
                    when this.thisLiveFrame?.Settings is { Pulse: { } pulse, TriggerLevel: double level } settings:
                    this.thisLiveLevelSent = ScopeFormatting.GetNextSnappedTriggerLevelVolts(
                        this.thisLiveLevelSent ?? level, control == VirtualScopeControl.TriggerLevelUp ? 1 : -1);
                    scope.SetTrigger(settings.TriggerSlope, pulse, this.thisLiveLevelSent);
                    break;

                case VirtualScopeControl.TriggerLevelUp:
                    scope.StepTriggerLevel(1);
                    break;

                case VirtualScopeControl.TriggerLevelDown:
                    scope.StepTriggerLevel(-1);
                    break;

                case VirtualScopeControl.TimeDivLonger:
                    scope.StepTimeDiv(1);
                    break;

                case VirtualScopeControl.TimeDivShorter:
                    scope.StepTimeDiv(-1);
                    break;

                case VirtualScopeControl.ZeroUp:
                    scope.StepZero(1);
                    break;

                case VirtualScopeControl.ZeroDown:
                    scope.StepZero(-1);
                    break;

                case VirtualScopeControl.VoltsDivOne:
                    scope.SetVoltsDiv(1.0);
                    break;

                case VirtualScopeControl.VoltsDivTwo:
                    scope.SetVoltsDiv(2.0);
                    break;

                // From what the live screen says it is set to: the model's next step up or down.
                case VirtualScopeControl.VoltsDivUp or VirtualScopeControl.VoltsDivDown
                    when scope.Model is { } model && this.thisLiveFrame?.Channels.FirstOrDefault() is { } channel &&
                         ScopeSteps.NextVoltsDiv(model, channel.Settings.VoltsPerDivision, control == VirtualScopeControl.VoltsDivUp) is double volts:
                    scope.SetVoltsDiv(volts);
                    break;
            }
        }

        // ---- capturing the memory ---------------------------------------------------------------

        // ###########################################################################################
        // The oscilloscope's memory captured for the pin shown, its steps in the notice over the buttons - kept as a recording for the
        // moment it goes into the draft. Null when it was called off, or nothing came - said.
        // ###########################################################################################
        private async Task<BaselineScopeCapture?> TakeDeepCaptureAsync(IBaselineCaptureHost host, IBaselineScope scope, BaselineRunPin pin)
        {
            using var cancel = new CancellationTokenSource();
            double bytesPerSecond = scope.DeepCapture?.ReadBytesPerSecond ?? 1;
            DeepCaptureInRun? inRun = this.CaptureInRun();

            // The time per division of this capture told by the pin's live screens (LiveScout): kept whatever it reads, never captured
            // again, longer - until the pin is done with, through a slip.
            bool scouted = ReferenceEquals(this.thisRunScouted, this.CurrentForTests);

            // Captured long at once for what a single screen of its look showed (LiveScout) - kept until the pin is done with, through a
            // slip.
            bool longAtOnce = ReferenceEquals(this.thisRunLongAtOnce, this.CurrentForTests);

            // Going by the probe alone, nobody sets the T/DIV before each pin: CRT picks the view its picture is shown by.
            bool picksView = inRun is not null && !this.IsEnterToCapture;

            // Its trigger is heard once - the DS2202A says "TD" and takes it back - and not at all where the touch was.
            bool triggerHeard = inRun is not null && this.thisRunTouchHeard;

            using var ticker = new DeepReadTicker(bytesPerSecond, text =>
            {
                if (ReferenceEquals(this.thisDeepCancel, cancel))
                {
                    this.ShowDeepStep(text);
                }
            });

            this.thisDeepCancel = cancel;
            this.ShowDeepStep(inRun is null ? VirtualScopeWording.DeepStarting : VirtualScopeWording.RunHold);

            try
            {
                DeepCaptureResult result = await scope.CaptureDeepAsync(
                    step =>
                    {
                        // On the thread it came on: a sound waits for nothing on the window's.
                        if (CaptureBeeps.Of(step.Stage, triggerHeard) is CaptureBeep beep)
                        {
                            scope.Beep(beep);
                        }

                        triggerHeard |= step.Stage == DeepCaptureStage.Triggered;
                        Dispatcher.UIThread.Post(() => this.OnDeepStep(cancel, step, ticker, bytesPerSecond));
                    },
                    inRun,
                    cancel.Token);

                this.thisRunSlipped = result.HasSlipped;

                if (result.HasSlipped)
                {
                    return null;
                }

                if (result.Trace is not { } trace)
                {
                    this.SayProblem(result.Problem is null ? null : ComponentPaneWording.DeepCaptureFailed(result.Problem));
                    return null;
                }

                // Going by the probe alone, what CRT makes of it: a pattern longer than it holds captured again, longer, nothing of this one
                // kept - else the view it is shown by.
                AutomaticCapture judged = picksView
                    ? await Task.Run(() => AutomaticView.Judge(trace, scope.Model), CancellationToken.None)
                    : AutomaticCapture.AsCaptured;

                // Captured long at once and steady after all: captured again at the detail, for its detail - nothing of this one kept.
                if (judged.IsSteady && longAtOnce && this.MayCaptureLonger)
                {
                    Logger.Info($"Pin [{pin.Pin}] captured long at once reads steady after all - captured again at the detail");
                    this.thisRunLongAtOnce = null;
                    this.thisRunLonger = new CaptureLonger(
                        this.thisRunTimeDivBefore, trace.Settings.SecondsPerDivision, null, trace.Settings.TriggerLevel, Steady: true, Shorter: true);
                    return null;
                }

                // Its live screens said what it does, at the look's length and the detail's: this capture is the one kept.
                if (judged.CaptureAgainAt is not null && scouted)
                {
                    Logger.Info($"Pin [{pin.Pin}] captured as its live screens asked - kept, with no second capture");
                }

                if (judged.CaptureAgainAt is double longer && this.MayCaptureLonger && !scouted)
                {
                    // A steady pin's capture held while it is looked at again - kept should that look find it steady too.
                    this.thisRunSteady = judged.IsSteady && this.CurrentForTests is { } steadyPin ? (steadyPin, trace, judged) : null;
                    this.thisRunLonger = new CaptureLonger(
                        longer, trace.Settings.SecondsPerDivision, judged.TriggerAgainAt, trace.Settings.TriggerLevel, judged.IsSteady);
                    return null;
                }

                // The long look at a steady pin found nothing it does now and then: the capture before it kept, for its detail - never in
                // place of one its live screens chose, which is kept whatever it reads (a third code review, 2026-12-11).
                if (judged.IsSteady && !scouted && this.thisRunSteady is { } held && ReferenceEquals(held.Target, this.CurrentForTests))
                {
                    (trace, judged) = (held.Trace, held.Judged);
                }

                this.thisRunSteady = null;

                BaselineScopeCapture? kept = await host.KeepDeepCaptureAsync(trace, pin.Direction, this.SayProblem);

                if (kept is not null && judged.Settings is { } settings)
                {
                    kept = kept with { ThumbnailView = judged.View, Settings = settings };
                }

                // Going by the probe, the long beep - or the pin said - is the next pin's, once that may be touched. A capture of its own is
                // "Done"; one of a round waiting for Enter beeps as it did, or with the pins said, the next pin is said.
                if (kept is not null && inRun is null && this.thisRun is null)
                {
                    this.SayDone(scope);
                }
                else if (kept is not null && inRun is null && !this.SaysPins)
                {
                    scope.Beep(CaptureBeep.Ready);
                }

                return kept;
            }
            finally
            {
                ticker.Stop();
                this.thisDeepCancel = null;
                this.DeepNotice.IsVisible = false;
                this.CancelDeepButton.IsVisible = false;
            }
        }

        // A step of `capture`, its read counted down by `ticker` - one that is over says nothing any more.
        private void OnDeepStep(CancellationTokenSource capture, DeepCaptureProgress step, DeepReadTicker ticker, double bytesPerSecond)
        {
            if (!ReferenceEquals(this.thisDeepCancel, capture))
            {
                return;
            }

            string said = ticker.Said(step, bytesPerSecond);
            this.ShowDeepStep(this.thisRun?.Probe is not null && step.Stage is (DeepCaptureStage.Waiting or DeepCaptureStage.Triggered) ? VirtualScopeWording.RunHold : said);
        }

        private void ShowDeepStep(string text)
        {
            BoldRuns.SetMarkedText(this.DeepNoticeText, text);
            this.CancelDeepButton.IsVisible = true;
            this.DeepNotice.IsVisible = true;
        }

        private void OnCancelDeepClick(object? sender, RoutedEventArgs e) => this.thisDeepCancel?.Cancel();

        // ---- the replay -----------------------------------------------------------------------------

        // How it is replayed, and what it triggers on.
        private void ShowReplayView()
        {
            this.ScreenLineText.Text = this.thisReplay!.Line;
            this.ScreenLineText.IsVisible = true;
            this.ShowTrigger(this.thisReplay.View!.Pulse);
        }

        private void OnAsCapturedClick(object? sender, RoutedEventArgs e) => this.thisReplay?.ShowAsCaptured();

        private void OnPauseReplayClick(object? sender, RoutedEventArgs e) => this.thisReplay?.Pause(!this.thisReplay.IsPaused);

        private void OnSetThumbnailClick(object? sender, RoutedEventArgs e) => this.SetThumbnailView();

        // ###########################################################################################
        // "Set view as baseline" ("Set view as thumbnail" until 2026-12-04 - owner request: "Maybe rename this to "Set view as baseline""):
        // the picture of the pin's baseline drawn by the view on the screen, its settings that view's (ScopeReplayPlayer.Picture) - of the
        // capture replayed, or of the current and active baseline where that is replayed. A CAPTURE WAITING ON THE SCREEN IS PUT IN by it
        // (owner request, 2026-12-10; Waiting.cs) - a deep capture with that view, an image capture ("Set as baseline") as it is.
        // ###########################################################################################
        private void SetThumbnailView()
        {
            if (this.IsBusy || this.CurrentForTests is not { } target)
            {
                return;
            }

            if (target.IsWaiting && this.thisScreen is CaptureScreen.Replay or CaptureScreen.Picture)
            {
                this.SetWaiting(target, this.thisScreen == CaptureScreen.Replay && this.thisReplay?.Picture() is { } shown ? (shown.View, shown.Settings) : null);
                return;
            }

            if (this.thisReplay?.Picture() is not { } picture)
            {
                return;
            }

            if (target.Row is { } row)
            {
                this.thisHost?.SetThumbnailView(row, picture.View, picture.Settings, this.thisReplay.Trace, this.SayProblem);

                // The current and active baseline's view, a capture waiting: its settings are the baseline's, not typed for the capture.
                target.BaselineChangedOnItsOwn();
            }

            // The settings it says, and every picture of it.
            this.ShowCurrent();
        }
    }
}
