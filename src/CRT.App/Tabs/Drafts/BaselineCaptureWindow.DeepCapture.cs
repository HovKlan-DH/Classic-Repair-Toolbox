using Avalonia;
using Avalonia.Controls;
using Avalonia.Interactivity;
using Avalonia.Threading;
using Handlers.DataHandling;
using Handlers.Geometry;
using Handlers.Oscilloscope;
using Handlers.Theming;
using System;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace CRT
{
    // ###########################################################################################
    // BaselineCaptureWindow's LIVE SCREEN, DEEP CAPTURES AND THEIR REPLAY (see BaselineCaptureWindow.axaml.cs for the file map; the
    // deep capture plan, phase 3, 2026-12-02 - the "Virtual oscilloscope" try-out of 2026-11-30 moved in here). Only where a deep
    // capture is offered (IBaselineScope.DeepCapture - the administrator's, for now) and "Deep capture" is checked; without it the
    // window is as it was.
    //
    //   - THE PIN SHOWN, NOT CAPTURED YET: the oscilloscope's screen LIVE beside its baseline (or alone), read over the
    //     "Oscilloscope" tab's one session (ReadLiveAsync) with 40 ms between two readings - read flat out, a DS2202A hardly takes
    //     new traces (VirtualScopeReader). A reading with the points of the one before is drawn no more. It pauses while
    //     anything is captured or put in, and while the window is minimized.
    //   - ENTER TAKES THE MEMORY: one deep capture as the oscilloscope is set - waiting for the trigger, two sounds, its steps in
    //     a notice over the buttons with "Cancel capture" (Escape too) - never under "please wait", which would take the
    //     probe's hand off the keys. It waits as a recording, not yet accepted, as a screen would (ComponentPane
    //     .KeepDeepCaptureAsync); accepted, the baseline has that recording and NO image (owner decision, 2026-12-01).
    //   - CAPTURED, IT IS REPLAYED beside the old baseline as if it were live (DeepReplay): its triggers played one after the
    //     other, one trace at a time (owner decision, 2026-12-02: no overlay of traces). The dials and the keys turn the REPLAY
    //     then, not the oscilloscope; a drag moves through time, the wheel zooms; "As captured" goes back, "Pause" holds a frame,
    //     "Show live" shows the oscilloscope.
    //   - THE READINGS under it are CRT's own (TraceMeasurements), four times a second.
    // ###########################################################################################
    public partial class BaselineCaptureWindow
    {
        private static readonly TimeSpan PauseBetweenReadings = TimeSpan.FromMilliseconds(40);
        private const int SettingsEveryMilliseconds = 1000;
        private const int ReadingsEveryMilliseconds = 250;

        // The readings of a replay measure at most this many of the points on screen - every so many of more.
        private const long MostPointsMeasured = 200_000;

        private enum CaptureScreen
        {
            None,
            Live,
            Replay,
        }

        private CaptureScreen thisScreen = CaptureScreen.None;

        // "Show live" pressed on a pin captured already - until another pin is shown or it is captured again.
        private bool thisShowLive;

        // The live screen: the loop reading it, its latest frame, whether its settings are wanted at the next reading, and when
        // its readings were last said.
        private Task thisLiveLoop = Task.CompletedTask;
        private readonly CancellationTokenSource thisLiveCancel = new();
        private CancellationToken thisLiveEnd;
        private VirtualScopeFrame? thisLiveFrame;
        private bool thisLiveSettingsWanted;
        private long thisReadingsSaidAt;

        // A deep capture under way - what "Cancel capture" calls off; null with none.
        private CancellationTokenSource? thisDeepCancel;

        // The replay: the recording, its triggers, the view it is drawn by, the frame on screen, and the timer stepping to the next.
        private DeepReplay? thisReplay;
        private ReplayView? thisReplayView;
        private DeepReplayFrames thisReplayFrames = DeepReplayFrames.StillFor(DeepReplayStill.NoTriggerLevel);
        private int thisReplayFrame;
        private bool thisReplayPaused;
        private DispatcherTimer? thisReplayTimer;

        internal bool IsLiveForTests => this.thisScreen == CaptureScreen.Live;

        internal bool IsReplayForTests => this.thisScreen == CaptureScreen.Replay;

        internal VirtualScopeFrame? LiveFrameForTests => this.thisLiveFrame;

        internal ReplayView? ReplayViewForTests => this.thisReplayView;

        // The loop reading the live screen - ended once it is not wanted (the window closed, another screen shown).
        internal Task LiveLoopForTests => this.thisLiveLoop;

        private void InitializeDeepCapture()
        {
            this.thisLiveEnd = this.thisLiveCancel.Token;
            this.TriggerDial.Turned += (_, steps) =>
                this.Turn(steps > 0 ? VirtualScopeControl.TriggerLevelUp : VirtualScopeControl.TriggerLevelDown, Math.Abs(steps));
            this.TimeDial.Turned += (_, steps) =>
                this.Turn(steps > 0 ? VirtualScopeControl.TimeDivLonger : VirtualScopeControl.TimeDivShorter, Math.Abs(steps));
            this.VoltsDial.Turned += (_, steps) =>
                this.Turn(steps > 0 ? VirtualScopeControl.VoltsDivUp : VirtualScopeControl.VoltsDivDown, Math.Abs(steps));

            this.ScreenView.Panned += (_, divisions) =>
            {
                if (this.thisReplayView is { } view)
                {
                    this.thisReplayView = view.PannedBy(divisions);
                    this.FollowReplayView();
                }
            };
            this.ScreenView.Zoomed += (_, steps) =>
                this.Turn(steps > 0 ? VirtualScopeControl.TimeDivShorter : VirtualScopeControl.TimeDivLonger, Math.Abs(steps));

            this.DeepCaptureCheckBox.IsCheckedChanged += (_, _) =>
            {
                if (!this.IsDeepWanted)
                {
                    this.StopRun(null);
                }

                this.ShowCurrent();
            };
            this.PinGrid.LayoutUpdated += (_, _) => this.FitPinColumn();

            // Below input and drawing: a frame that takes longer than the next is due slows the replay down, never the window.
            this.thisReplayTimer = new DispatcherTimer(DeepReplay.FrameEvery, DispatcherPriority.Background, (_, _) => this.ShowNextReplayFrame());
            this.thisReplayTimer.Stop();
        }

        // The window closed: nothing is run, read or replayed any more, and a capture under way is called off.
        private void EndDeepCapture()
        {
            this.thisLiveCancel.Cancel();
            this.thisLiveCancel.Dispose();
            this.thisDeepCancel?.Cancel();
            this.thisReplayTimer?.Stop();
            this.thisScreen = CaptureScreen.None;
            this.thisRun = null;
        }

        // Whether a deep capture can be taken now, and whether one is wanted.
        private bool IsDeepOffered => this.thisConnected && this.thisPane?.Scope?.DeepCapture is not null;

        private bool IsDeepWanted => this.IsDeepOffered && this.DeepCaptureCheckBox.IsChecked == true;

        // ---- the screen beside the baseline -------------------------------------------------------

        private CaptureScreen ScreenFor(BaselineCaptureTarget target)
        {
            bool live = this.IsDeepWanted && (this.thisShowLive || !target.Step.IsCaptured);

            return live ? CaptureScreen.Live
                : target.Step.IsCaptured && target.Trace is not null ? CaptureScreen.Replay
                : CaptureScreen.None;
        }

        // ###########################################################################################
        // The oscilloscope's screen - live, or the capture replayed - with the pin's baseline on its left, or alone where it has
        // none. False where the pin shown has no such screen: its pictures are shown as ever (ShowPictures).
        // ###########################################################################################
        private bool ShowScreen(BaselineCaptureTarget target)
        {
            CaptureScreen screen = this.ScreenFor(target);
            this.thisScreen = screen;
            this.ScreenView.IsVisible = screen != CaptureScreen.None;
            this.NowImage.IsVisible = screen == CaptureScreen.None;
            this.DeepPanel.IsVisible = screen != CaptureScreen.None;

            if (screen != CaptureScreen.Replay)
            {
                this.StopReplay();
            }

            if (screen == CaptureScreen.None)
            {
                this.ShowBesides(true, screen: false);
                this.OldFrame.Classes.Set("Old", true);
                this.OldHeader.Classes.Set("Old", true);
                return false;
            }

            this.SingleFrame.IsVisible = false;
            this.ComparePanel.IsVisible = true;
            this.ShowImage(this.CurrentImage, null);
            this.ShowImage(this.NowImage, null);
            this.ShowBaselineBeside(target);
            this.AsCapturedButton.IsVisible = screen == CaptureScreen.Replay;
            this.PauseReplayButton.IsVisible = screen == CaptureScreen.Replay;
            this.ShowLiveButton.IsVisible = target.Trace is not null && target.Step.IsCaptured && (this.thisShowLive || this.IsDeepWanted);
            this.ShowLiveButton.Content = this.thisShowLive ? "Show capture" : "Show live";

            if (screen == CaptureScreen.Replay)
            {
                BoldRuns.ShowMarked(this.NewHeaderText, ComponentPaneWording.RunPictureHeader(
                    ComponentPaneWording.PictureNewTitle(target.Step.IsAccepted), target.Settings));
                BaselineCaptureWindow.ShowCaptureState(this.NewFrame, this.NewHeader, target.Step);
                this.StartReplay(target.Trace!);

                // A run reads on: the probe lifted is told from the live screen.
                this.FollowLive();
                return true;
            }

            this.NewFrame.Classes.Set("ToCheck", false);
            this.NewFrame.Classes.Set("Accepted", false);
            this.NewHeader.Classes.Set("ToCheck", false);
            this.NewHeader.Classes.Set("Accepted", false);
            this.ShowLiveFrame(this.thisLiveFrame);
            this.FollowLive();
            return true;
        }

        // What the capture is compared with, on the left: the old baseline once captured again, else the baseline as it is.
        private void ShowBaselineBeside(BaselineCaptureTarget target)
        {
            bool old = target.IsComparable;
            bool shown = old || (!target.Step.IsCaptured && target.Row is not null && target.HasPicture);

            this.ShowBesides(shown, screen: true);
            this.OldFrame.Classes.Set("Old", old);
            this.OldHeader.Classes.Set("Old", old);

            if (old)
            {
                BoldRuns.ShowMarked(this.OldHeaderText, ComponentPaneWording.RunPictureHeader(
                    ComponentPaneWording.PictureOld,
                    target.BeforeEntry is null ? string.Empty : ComponentPaneWording.RunSettings(target.BeforeEntry)));
                this.ShowOldPicture(target);
                return;
            }

            this.NoOldImageText.IsVisible = false;
            this.ShowImage(this.OldImage, shown ? target.Row : null);

            if (shown)
            {
                BoldRuns.ShowMarked(this.OldHeaderText, ComponentPaneWording.RunPictureHeader(
                    ComponentPaneWording.PictureBaseline, ComponentPaneWording.RunSettings(target.Row!.Committed)));
            }
        }

        // ###########################################################################################
        // Two pictures take half each; the oscilloscope's screen takes two thirds beside its baseline, or all of it alone. The
        // places alone change - a Grid's columns changed in code are not looked at again.
        // ###########################################################################################
        private void ShowBesides(bool left, bool screen)
        {
            this.OldFrame.IsVisible = left;
            this.OldFrame.Margin = new Thickness(0, 0, screen ? 12 : 0, 0);
            Grid.SetColumnSpan(this.OldFrame, screen ? 2 : 3);
            Grid.SetColumn(this.NewFrame, !left ? 0 : screen ? 2 : 4);
            Grid.SetColumnSpan(this.NewFrame, !left ? 7 : screen ? 5 : 3);
        }

        // The least the pictures of the pin shown are drawn at.
        private const double PicturesLeast = 170;

        // ###########################################################################################
        // The pin's column as high as its room while that leaves the pictures their least - else just high enough for everything,
        // and scrolled (ScrollingPageGeometry). After every layout, as the parts round the pictures come, go and wrap.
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
            if (!this.IsBusy)
            {
                this.thisShowLive = !this.thisShowLive;
                this.ShowCurrent();
            }
        }

        // ---- live -------------------------------------------------------------------------------------

        // Read while it is shown - and through an automatic run, which tells what the probe does from it.
        private bool IsLiveWanted => !this.thisClosed && this.IsDeepWanted && (this.thisScreen == CaptureScreen.Live || this.thisRun is not null);

        private void FollowLive()
        {
            if (this.IsLiveWanted && this.thisLiveLoop.IsCompleted)
            {
                this.thisLiveLoop = this.ReadLiveAsync();
            }
        }

        // ###########################################################################################
        // The live screen read while it is wanted, the oscilloscope's waveform reader put back as that ends - and read on when it
        // is wanted again by then (a capture accepted and the next pin shown at once). Ended by the session gone: a new one
        // starts it again (ShowScopeConnected).
        // ###########################################################################################
        private async Task ReadLiveAsync()
        {
            if (this.thisPane?.Scope is not { } scope)
            {
                return;
            }

            bool sessionThere = true;

            while (sessionThere && this.IsLiveWanted)
            {
                sessionThere = await this.ReadLiveWhileWantedAsync(scope);

                try
                {
                    await scope.EndLiveAsync();
                }
                catch (Exception ex)
                {
                    Logger.Warning($"The oscilloscope's waveform reader was not put back - [{ex.Message}]");
                }
            }

            if (!sessionThere)
            {
                this.StopRun(ComponentPaneWording.ScopeNotConnected, CaptureBeep.Stopped);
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
                    if (this.IsBusy || this.WindowState == WindowState.Minimized)
                    {
                        await Task.Delay(PauseBetweenReadings, this.thisLiveEnd);
                        continue;
                    }

                    bool readSettings = this.thisLiveSettingsWanted || Environment.TickCount64 >= settingsDue;
                    this.thisLiveSettingsWanted = false;

                    if (await scope.ReadLiveAsync(readSettings, readStatus: this.thisRun is not null, this.thisLiveEnd) is not { } reading)
                    {
                        return false;
                    }

                    VirtualScopeFrame frame = reading.Frame;

                    if (readSettings)
                    {
                        settingsDue = Environment.TickCount64 + SettingsEveryMilliseconds;
                    }

                    if (this.IsLiveWanted && this.thisScreen == CaptureScreen.Live &&
                        (!frame.HasSamePointsAs(before) || !ReferenceEquals(frame.Settings, before?.Settings)))
                    {
                        this.ShowLiveFrame(frame);
                    }

                    before = frame;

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
            this.ScreenView.CanMove = false;
            this.ScreenView.Show(frame);
            this.ScreenLineText.Text = string.Empty;
            this.ScreenLineText.IsVisible = false;

            BoldRuns.ShowMarked(this.NewHeaderText, ComponentPaneWording.RunPictureHeader(
                VirtualScopeWording.Live, frame is null ? string.Empty : VirtualScopeWording.SettingsLine(frame.Settings)));

            VirtualScopeChannel? channel = frame?.Channels.FirstOrDefault();
            this.ShowDialValues(frame?.Settings.TriggerLevel, frame?.Settings.SecondsPerDivision, channel?.Settings.VoltsPerDivision);

            if (frame is null || Environment.TickCount64 - this.thisReadingsSaidAt >= ReadingsEveryMilliseconds)
            {
                this.SayReadings(channel is null ? null : TraceMeasurements.Of(channel.Volts, channel.Settings.Preamble.XIncrement));
            }
        }

        private void ShowDialValues(double? triggerLevel, double? secondsPerDivision, double? voltsPerDivision)
        {
            this.TriggerDialText.Text = BaselineSettingWords.TriggerLevel(triggerLevel) ?? "-";
            this.TimeDialText.Text = BaselineSettingWords.TimeDiv(secondsPerDivision) ?? "-";
            this.VoltsDialText.Text = BaselineSettingWords.VoltsDiv(voltsPerDivision) ?? "-";
        }

        private void SayReadings(TraceMeasurements? measured)
        {
            this.thisReadingsSaidAt = Environment.TickCount64;
            this.ReadingText.Text = measured?.Reading ?? string.Empty;
            this.ReadingNumbersText.Text = measured is null ? string.Empty : VirtualScopeWording.MeasuredLine(measured);
        }

        // ---- the dials and the keys ---------------------------------------------------------------

        // ###########################################################################################
        // A dial turned or a key pressed: in a replay the REPLAY is turned, by the model's own steps - else the oscilloscope is.
        // ###########################################################################################
        private void Turn(VirtualScopeControl control, int times = 1)
        {
            if (this.thisReplayView is { } view)
            {
                if (this.thisPane?.Scope?.Model is not { } model)
                {
                    return;
                }

                for (int i = 0; i < times; i++)
                {
                    view = view.With(model, control);
                }

                if (view != this.thisReplayView)
                {
                    this.thisReplayView = view;
                    this.FollowReplayView();
                }

                return;
            }

            this.WithScope(scope =>
            {
                for (int i = 0; i < times; i++)
                {
                    this.TurnOscilloscope(scope, control);
                }
            });
            this.thisLiveSettingsWanted = true;
        }

        private void TurnOscilloscope(IBaselineScope scope, VirtualScopeControl control)
        {
            switch (control)
            {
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

                case VirtualScopeControl.VoltsDivOne:
                    scope.SetVoltsDiv(1.0);
                    break;

                case VirtualScopeControl.VoltsDivTwo:
                    scope.SetVoltsDiv(2.0);
                    break;

                // From what the live screen says it is set to: the model's next step up or down.
                case VirtualScopeControl.VoltsDivUp or VirtualScopeControl.VoltsDivDown
                    when scope.Model is { } model && this.thisLiveFrame?.Channels.FirstOrDefault() is { } channel &&
                         ScopeValueMapper.TryGetAdjacentVoltsDivValue(
                             model, channel.Settings.VoltsPerDivision, control == VirtualScopeControl.VoltsDivUp ? 1 : -1, out ScopeMappedValue volts):
                    scope.SetVoltsDiv(volts.NumericValue);
                    break;
            }
        }

        // ---- capturing the memory ---------------------------------------------------------------

        // ###########################################################################################
        // The oscilloscope's memory captured for the pin shown, its steps in the notice over the buttons - kept waiting as a
        // recording, not yet accepted. Null when it was called off, or nothing came - said.
        // ###########################################################################################
        private async Task<ComponentPane.ScopeCapture?> TakeDeepCaptureAsync(ComponentPane pane, IBaselineScope scope, BaselineRunPin pin)
        {
            using var cancel = new CancellationTokenSource();
            double bytesPerSecond = scope.DeepCapture?.ReadBytesPerSecond ?? 1;

            this.thisDeepCancel = cancel;
            this.ShowDeepStep(VirtualScopeWording.DeepStarting);

            try
            {
                DeepCaptureResult result = await scope.CaptureDeepAsync(
                    step => Dispatcher.UIThread.Post(() => this.OnDeepStep(cancel, step, bytesPerSecond)),
                    cancel.Token);

                if (result.Trace is not { } trace)
                {
                    this.SayProblem(result.Problem is null ? null : ComponentPaneWording.DeepCaptureFailed(result.Problem));
                    return null;
                }

                return await pane.KeepDeepCaptureAsync(trace, pin.Direction, this.SayProblem);
            }
            finally
            {
                this.thisDeepCancel = null;
                this.DeepNotice.IsVisible = false;
            }
        }

        // A step of `capture` - one that is over says nothing any more.
        private void OnDeepStep(CancellationTokenSource capture, DeepCaptureProgress step, double bytesPerSecond)
        {
            if (!ReferenceEquals(this.thisDeepCancel, capture))
            {
                return;
            }

            this.ShowDeepStep(step.Stage switch
            {
                DeepCaptureStage.Waiting => VirtualScopeWording.DeepWaitingForTrigger,
                DeepCaptureStage.Triggered => VirtualScopeWording.DeepTriggered,
                DeepCaptureStage.Steady => VirtualScopeWording.DeepSteady,
                _ => VirtualScopeWording.DeepReading(step.Read, step.Total, bytesPerSecond),
            });
        }

        private void ShowDeepStep(string text)
        {
            BoldRuns.ShowMarked(this.DeepNoticeText, text);
            this.CancelDeepButton.IsVisible = true;
            this.DeepNotice.IsVisible = true;
        }

        private void OnCancelDeepClick(object? sender, RoutedEventArgs e) => this.thisDeepCancel?.Cancel();

        // ---- the replay -----------------------------------------------------------------------------

        // `trace` replayed as it was captured - going on as it is when it is the one replayed already.
        private void StartReplay(DeepTrace trace)
        {
            this.ScreenView.CanMove = true;

            if (ReferenceEquals(this.thisReplay?.Trace, trace))
            {
                return;
            }

            this.thisReplay = new DeepReplay(trace);
            this.thisReplayPaused = false;
            this.PauseReplayButton.Content = "Pause";
            this.ShowAsCaptured();
            this.thisReplayTimer?.Start();
        }

        private void StopReplay()
        {
            this.thisReplayTimer?.Stop();
            this.thisReplay = null;
            this.thisReplayView = null;
            this.ScreenView.CanMove = false;
        }

        private void ShowAsCaptured()
        {
            if (this.thisReplay is { } replay)
            {
                this.thisReplayView = ReplayView.Of(replay.Trace);
                this.thisReplayFrames = DeepReplayFrames.StillFor(DeepReplayStill.NoTriggerLevel);
                this.thisReplayFrame = 0;
                this.FollowReplayView();
            }
        }

        // The moment of the trigger the frame on screen is drawn around - 0, the capture's own, while it stands still.
        private double ReplayMoment =>
            this.thisReplayFrame < this.thisReplayFrames.Moments.Count ? this.thisReplayFrames.Moments[this.thisReplayFrame] : 0;

        // ###########################################################################################
        // The replay's frames worked out again for the view as it now is - going on from the frame nearest the one on screen -
        // and the line saying how it is replayed, or why it stands still.
        // ###########################################################################################
        private void FollowReplayView()
        {
            if (this.thisReplay is not { } replay || this.thisReplayView is not { } view)
            {
                return;
            }

            double shown = this.ReplayMoment;
            this.thisReplayFrames = replay.FramesFor(view);
            this.thisReplayFrame = this.thisReplayFrames.Moments.Count > 0 ? this.thisReplayFrames.NearestTo(shown) : 0;

            string line = VirtualScopeWording.DeepReplayLine(replay.Trace, this.thisReplayFrames, view.TriggerLevel);
            this.ScreenLineText.Text = VirtualScopeWording.ReplayedAt(view, replay.Trace) is { } turned ? $"{line}. {turned}." : line;
            this.ScreenLineText.IsVisible = true;
            this.thisReadingsSaidAt = 0;
            this.ShowReplay();
        }

        private void ShowNextReplayFrame()
        {
            if (this.thisReplayPaused || this.thisReplay is null || this.thisReplayFrames.Moments.Count < 2 || this.WindowState == WindowState.Minimized)
            {
                return;
            }

            this.thisReplayFrame = (this.thisReplayFrame + 1) % this.thisReplayFrames.Moments.Count;
            this.ShowReplay();
        }

        private void ShowReplay()
        {
            if (this.thisReplay?.Trace is not { } trace || this.thisReplayView is not { } view)
            {
                return;
            }

            this.ScreenView.ShowDeep(trace, view, this.ReplayMoment);
            this.ShowDialValues(view.TriggerLevel, view.SecondsPerDivision, view.VoltsPerDivision);

            if (Environment.TickCount64 - this.thisReadingsSaidAt >= ReadingsEveryMilliseconds)
            {
                double half = view.SecondsPerDivision * trace.ScreenDivisions / 2;
                double middle = this.ReplayMoment + view.TimeOffset;
                this.SayReadings(trace.MeasureBetween(trace.IndexAt(middle - half), trace.IndexAt(middle + half) + 1, MostPointsMeasured));
            }
        }

        private void OnAsCapturedClick(object? sender, RoutedEventArgs e) => this.ShowAsCaptured();

        private void OnPauseReplayClick(object? sender, RoutedEventArgs e)
        {
            this.thisReplayPaused = !this.thisReplayPaused;
            this.PauseReplayButton.Content = this.thisReplayPaused ? "Play" : "Pause";
        }
    }
}
