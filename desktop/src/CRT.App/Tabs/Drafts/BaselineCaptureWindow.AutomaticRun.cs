using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Interactivity;
using Handlers.DataHandling;
using Handlers.Oscilloscope;
using Handlers.Theming;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading.Tasks;

namespace CRT
{
    // ###########################################################################################
    // BaselineCaptureWindow's ROUND OF CAPTURES IN THE VIRTUAL OSCILLOSCOPE (see BaselineCaptureWindow.axaml.cs for the file map; the deep
    // capture plan, phase 4, 2026-12-02 - "Start automatic run" until 2026-12-06, owner request: "rename the button "Start automatic run"
    // to "Capture baseline for pin [4]""): "Capture baseline" opens the virtual oscilloscope on the pins CHECKED - else the one selected -
    // and captures them in turn, each waiting to be set as its pin's baseline (Waiting.cs). What the probe does is ProbeWatch's, told from
    // the live readings; what
    // is heard is CaptureBeep's.
    //
    //   - WHERE THE LIVE SCREEN IS OFFERED (the model's deep capture values), THE PROBE ALONE: in the air, a long beep: touch the pin shown.
    //     FELT, a short one: hold. Held, it is captured, and two high beeps: lift - or it has SLIPPED, no beeps: touch the same pin again. A
    //     slip is told by the live readings before the capture (ProbeWatch), and by the capture itself, its part round the trigger, before the
    //     rest is read (ProbeSlip) - twice in a row at most, so a signal that happens to look like it is captured all the same.
    //   - WITHOUT IT (Round.Probe null), each pin waits for Enter or "Capture" - and so does every pin with "ENTER to start each capture"
    //     (owner request, 2026-12-02: "I would maybe like to tweak my measurement before each measurement"; "ENTER to start capture" until
    //     2026-12-06): the touch is felt, not heard, and nothing is captured until Enter. NO LONG BEEP BEFORE THE FIRST CAPTURE (owner
    //     request, 2026-12-04): the long beep is the one after a capture, ready for the next pin (CaptureBeeps.IsReadyHeard).
    //   - WITH "SAY THE PINS OUT LOUD" (owner request, 2026-12-08: "use a speech engine to say the number I need to probe next"; CaptureVoice):
    //     the long beep is the pin to probe said, "Pin 14" - as the round begins too, and in a round waiting for Enter as each pin is shown -
    //     a slip or a capture again "Redo pin 14", and the round's end "Done". The short beep, the two high ones and the falling ones stay.
    //   - IN THE DRAFT AS SOON AS IT IS READ - one step "Undo" takes back - and the next pin of the round shown, the oscilloscope set for
    //     it, while the probe is on its way there (owner request, 2026-12-02: "can this be faster"). The oscilloscope is put back as it was
    //     found when the round ends, not after every pin (DeepMemoryRun) - the window closed, CRT quitting or an update installed too.
    //   - NEVER THE SAME PIN TWICE: a pin is felt only once the probe was seen in the air.
    //   - GROUND, AND A PIN NOT CONNECTED (owner report, 2026-12-02): felt by the board's noise it picks up (ProbeWatch) - and captured by
    //     itself after AutomaticAtGroundSeconds, felt or not, as it reads as the air does.
    //   - THE 0V POSITION SET AS IT STARTS (owner request, 2026-12-04): where the previous baseline of the pin it starts on puts it, a
    //     recording - else ZeroPosition.RunDefaultVolts. Once going the oscilloscope is left as it is set.
    //   - GOING BY THE PROBE ALONE, CRT PICKS THE VIEW A DEEP CAPTURE IS SHOWN BY (owner requests, 2026-12-08, a try-out): one repeat of
    //     the slowest pattern in the recording a division, the volts filling the screen and the trigger in the middle of the swing
    //     (AutomaticView), kept as "Set view as baseline" would keep it - the row's settings that view's. With "ENTER to start each capture"
    //     what was set is kept, as it may just have been set by hand.
    //   - EVERY PIN CAPTURED FIRST AT THE DETAIL TIME PER DIVISION (SetDetailTimeDiv; owner report, 2026-12-10), set as the round starts -
    //     the longest at which the memory still fills at the fastest sample rate - so the round does not go by whatever the oscilloscope
    //     was left at. A STEADY PIN IS LOOKED AT AGAIN AT THE LONGEST (owner decision, the same day: "Detail, then a long look"), the
    //     capture before it held (thisRunSteady) and kept should that look read steady too; one that finds it going away now and then is
    //     the one kept.
    //   - THE TIME PER DIVISION OF A PIN'S CAPTURE IS DECIDED BY ITS LIVE SCREENS, AND A SCREEN CUT OFF HAS THE VOLTS RAISED FIRST -
    //     LiveScout and ScreenClipping, in Scouting.cs.
    //   - AND A PIN WHOSE PATTERN IS LONGER THAN THE CAPTURE HELD IS CAPTURED AGAIN, LONGER - where its live screens could not decide,
    //     no look made (owner request, 2026-12-08: "do point 2, and
    //     then I probably need to get another distinct sound for that, so I know I need to repeat the same pin"): nothing of it goes in, the
    //     oscilloscope is set to the time per division AutomaticView's CaptureAgainAt says - LongerBy times longer, or one repeat a division
    //     where too few edges could not show one (a paddle line at 500 us/div) - and its trigger level to the middle of the pin's swing
    //     (TriggerAgainAt), the sound is CaptureBeep.Again, and the SAME pin is felt anew - whether the probe is back on it already or not -
    //     at most MostLongerCaptures times a pin. The time per division and trigger level the round went by are put back once the pin is
    //     done with: captured, another pin shown, or the round over.
    //   - IN THE VIRTUAL OSCILLOSCOPE (BaselineRunWindow; owner request, 2026-12-02: "popout to its own window ... The live view should be
    //     largest"). It STAYS as the round ends (owner request, the same day: "I cannot finish processing the image before it closes"), the
    //     last capture on its screen - until closed by hand, which ends a round too, or this window closes.
    //   - A CAPTURE LOOKED AT IN A ROUND ("Show capture", on a pin captured before): the round waits, nothing felt, until "Show live", or
    //     another pin is shown.
    //   - A PIN CLICKED, Left and Right go to another pin, and the round goes on from there.
    //   - IT STOPS, the reason said, when nothing came of a capture or it could not go in (a new pin with no signal name), it was called off
    //     - and, the long beep, with every pin of it captured. Escape stops it. THE OSCILLOSCOPE GONE IT WAITS FOR, and goes on once it is
    //     back (owner report, 2026-12-02).
    // ###########################################################################################
    public partial class BaselineCaptureWindow
    {
        private static readonly TimeSpan RunLoggedEvery = TimeSpan.FromSeconds(1);

        // A scope on its way from a capture back to its live screen says "STOP" for some tenths of a second.
        private static readonly TimeSpan StoppedSaidAfter = TimeSpan.FromSeconds(1.5);

        // In a row, on one pin - a third capture is taken as it is.
        private const int MostSlips = 2;

        // A pin captured again, longer, so many times at most - the next capture goes in as it is.
        private const int MostLongerCaptures = 2;

        // ###########################################################################################
        // A round going: the lines it captures, in the list's order, those not captured yet, and the probe's watch - null where there is
        // no live screen to feel it on, each pin then waiting for Enter or "Capture".
        // ###########################################################################################
        private sealed class Round(IReadOnlyList<BaselineCaptureTarget> targets, ProbeWatch? probe)
        {
            internal IReadOnlyList<BaselineCaptureTarget> Targets { get; } = targets;

            internal HashSet<BaselineCaptureTarget> Left { get; } = [.. targets];

            internal ProbeWatch? Probe { get; } = probe;
        }

        // The round going - null with none - and a clock for its probe.
        private Round? thisRun;
        private readonly Stopwatch thisRunClock = new();
        private TimeSpan thisRunLoggedAt;
        private TimeSpan thisRunReadyAt;
        private TimeSpan? thisRunStoppedSince;

        // The live screen the probe was felt on - null where nothing is known of what it should read - and whether the capture slipped.
        private VirtualScopeChannel? thisRunFelt;

        // With "ENTER to start each capture": the probe held on the pin shown, waiting for Enter.
        private bool thisRunAwaitsEnter;

        // The short beep was made as the probe was felt - so the capture it began makes none.
        private bool thisRunTouchHeard;

        // A capture of the round taken since the last long beep.
        private bool thisRunCaptured;
        private bool thisRunSlipped;
        private int thisRunSlips;

        // The capture just taken held less than its pin's pattern: the time per division to capture it again at, and the one it was taken at -
        // null with nothing to capture again.
        private CaptureLonger? thisRunLonger;

        // The pin captured again, longer - null with none - how many times, and the time per division and trigger level the round went by
        // before it.
        private BaselineCaptureTarget? thisRunLongerTarget;
        private int thisRunLongerCaptures;
        private double thisRunTimeDivBefore;
        private double? thisRunTriggerBefore;

        // ###########################################################################################
        // A capture to take again, longer: the time per division to take it at, and the one it was taken at - and the trigger level to take
        // it at (AutomaticCapture.TriggerAgainAt, null to leave it) and the one it was taken at. `Steady`: a steady pin, looked at again for
        // what it does now and then. `Shorter`: one captured long at once that read steady after all, taken again at the detail.
        // ###########################################################################################
        private sealed record CaptureLonger(double Longer, double Captured, double? Trigger, double? TriggerCaptured, bool Steady = false, bool Shorter = false);

        // ###########################################################################################
        // A STEADY PIN'S CAPTURE, HELD WHILE IT IS LOOKED AT AGAIN, LONGER (AutomaticCapture.IsSteady; owner decision, 2026-12-10): kept
        // in place of that look when it reads steady too, for its detail - of which line, the capture, and what CRT made of it. Null with
        // none; let go of as another pin is shown and as the round ends.
        // ###########################################################################################
        private (BaselineCaptureTarget Target, DeepTrace Trace, AutomaticCapture Judged)? thisRunSteady;

        // With "Say the pins out loud": the pin last said, "Pin 14" or "Redo pin 14" - said once each time it is the one to probe.
        private BaselineCaptureTarget? thisRunSaidFor;

        // The virtual oscilloscope, open - null while it is closed.
        private BaselineRunWindow? thisRunWindow;

        // "Show capture" pressed in a round, which waits - until another pin is shown or it is captured again.
        private bool thisShowCapture;

        internal BaselineRunWindow? RunWindowForTests => this.thisRunWindow;

        // The capture a round began, its going into the draft included.
        private Task thisRunWork = Task.CompletedTask;

        private bool IsEnterToCapture => this.EnterToCaptureCheckBox.IsChecked == true;

        private bool SaysPins => this.SaysPinsCheckBox.IsChecked == true;

        internal bool IsRunningForTests => this.thisRun is not null;

        internal string RunSaidForTests => this.DeepNotice.IsVisible ? BoldRuns.TextOf(this.DeepNoticeText) : string.Empty;

        internal Task RunWorkForTests => this.thisRunWork;

        // Whether the round has seen the probe in the air for the pin shown - a touch from now on is felt. (Not before the oscilloscope
        // set for the round is read back: a test touching sooner waits for ever, as a person holding the probe on the pin would.)
        internal bool IsProbeReadyForTests => this.thisRun?.Probe?.IsReady == true;

        // Stands in for how long a ground pin is waited for.
        internal TimeSpan AtGroundAfterForTests { get; set; } = TimeSpan.FromSeconds(VirtualScopeWording.AutomaticAtGroundSeconds);

        private void OnRunClick(object? sender, RoutedEventArgs e)
        {
            if (this.thisRun is not null)
            {
                this.StopRun(null);
            }
            else
            {
                this.StartRun();
            }
        }

        // The lines "Capture baseline" captures: those checked, in the list's order - else the one selected; none with neither.
        private List<BaselineCaptureTarget> RoundTargets()
        {
            List<BaselineCaptureTarget> picked = this.thisTargets.Where(target => target.Step.IsPicked).ToList();

            return picked.Count > 0 ? picked : this.CurrentForTests is { } shown ? [shown] : [];
        }

        // Their pins, each once, as the button names them.
        private IReadOnlyList<string> RoundPins() =>
            this.RoundTargets()
                .GroupBy(target => target.Step.Pin.Pin, StringComparer.OrdinalIgnoreCase)
                .Select(lines => lines.First().Step.PinText)
                .ToList();

        // ###########################################################################################
        // "CAPTURE BASELINE FOR PIN [4]" / "... FOR [12] PINS": the round begun in the virtual oscilloscope, at the pin shown when it is one of
        // it, else at its first.
        // ###########################################################################################
        internal void StartRun()
        {
            if (this.IsBusy || this.thisAskingNow || !this.thisConnected || this.thisClosed)
            {
                return;
            }

            List<BaselineCaptureTarget> targets = this.RoundTargets();

            if (targets.Count == 0)
            {
                this.SayProblem(ComponentPaneWording.RunNothingPicked);
                return;
            }

            this.CommitEdits();
            this.SayProblem(null);

            BaselineCaptureTarget first = this.CurrentForTests is { } shown && targets.Contains(shown) ? shown : targets[0];
            ProbeWatch? probe = this.IsLiveOffered ? new ProbeWatch() : null;

            this.thisRun = new Round(targets, probe);
            this.thisRunCaptured = false;
            this.thisRunSaidFor = null;
            this.thisRunClock.Restart();
            this.thisRunLoggedAt = TimeSpan.Zero;
            this.thisRunStoppedSince = null;

            // The probe is felt on the live screen, so its 0 V is set where the pin's previous baseline put it - and, going by the probe
            // alone, every pin captured at the detail time per division.
            if (probe is not null)
            {
                this.WithScope(scope => scope.SetZero(this.PreviousZeroOf(first) ?? ZeroPosition.RunDefaultVolts));
                this.thisSettingsAgainAt = Environment.TickCount64 + SettingsAgainAfterMilliseconds;
                this.WantSettings();
                this.SetDetailTimeDiv(first);
            }

            this.OpenRunWindow();

            int index = this.thisTargets.IndexOf(first);

            if (index == this.thisCurrentIndex)
            {
                this.OnRunPinShown();
                this.ShowCurrent();
                this.ShowProgress();
            }
            else
            {
                this.GoTo(index, setScope: true);
                this.ShowProgress();
            }
        }

        // Where the previous baseline of `target` puts 0 V - null where it is no recording on this computer, which says no number.
        private double? PreviousZeroOf(BaselineCaptureTarget target)
        {
            ComponentImageEntry? baseline = target.Row?.Committed ?? target.BeforeEntry;
            string? path = baseline is null ? null : this.thisHost?.ResolvePictureOf(baseline);

            if (!OscilloscopeRecording.IsRecording(path) || !File.Exists(path))
            {
                return null;
            }

            try
            {
                using FileStream file = File.OpenRead(path!);
                byte[] head = new byte[Math.Min(file.Length, OscilloscopeRecording.BytesNeeded)];
                file.ReadExactly(head);

                return OscilloscopeRecording.TryReadHeader(head, out OscilloscopeRecordingHeader header, out _)
                    ? ZeroPosition.OfRecording(header, baseline!.ThumbnailView)
                    : null;
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                Logger.Warning($"Could not read the previous baseline [{path}] - [{ex.Message}]");
                return null;
            }
        }

        // ---- the virtual oscilloscope ----------------------------------------------------------------

        // ###########################################################################################
        // THE VIRTUAL OSCILLOSCOPE OPENED - or brought to the front - on the pin shown, the oscilloscope set for it (owner request, 2026-12-05:
        // "the controlling should only happen in the "virtual oscilloscope" window"): by "Capture baseline", Enter here, a capture, and a
        // recording's picture clicked. ("Open virtual oscilloscope" went 2026-12-06 - owner request: "no need for that".)
        // ###########################################################################################
        internal void OpenRunWindow()
        {
            if (this.thisHost is not { } host || this.thisClosed || this.thisTargets.Count == 0)
            {
                return;
            }

            if (this.thisRunWindow is { } open)
            {
                open.Activate();
                return;
            }

            var window = new BaselineRunWindow();

            window.Follow(window.CurrentText, this.CurrentText);
            window.Follow(window.ProgressText, this.ProgressText);
            window.FollowValue(window.NextText, BoldRuns.MarkedTextProperty, this.NextText, BoldRuns.MarkedTextProperty);
            window.FollowValue(window.NextText, IsVisibleProperty, this.NextBorder, IsVisibleProperty);
            window.FollowValue(window.CurrentDetails, TextBlock.TextProperty, this.CurrentDetails, TextBlock.TextProperty);
            window.FollowValue(window.SaidText, BoldRuns.MarkedTextProperty, this.DeepNoticeText, BoldRuns.MarkedTextProperty);
            window.FollowValue(window.SaidText, IsVisibleProperty, this.DeepNotice, IsVisibleProperty);
            window.FollowValue(window.IdleText, IsVisibleProperty, this.DeepNotice, IsVisibleProperty, shown => !shown);
            window.FollowValue(window.CancelDeepButton, IsVisibleProperty, this.CancelDeepButton, IsVisibleProperty);

            // Whether it can be pressed - shown only while a round goes, "Stop capturing" (ShowButtons).
            window.FollowValue(window.RunButton, IsEnabledProperty, this.RunButton, IsEnabledProperty);
            window.Follow(window.SetThumbnailButton, this.SetThumbnailButton);
            window.Follow(window.AsCapturedButton, this.AsCapturedButton);
            window.Follow(window.PauseReplayButton, this.PauseReplayButton);
            window.Follow(window.ShowLiveButton, this.ShowLiveButton);
            window.FollowValue(window.ScreenLineText, TextBlock.TextProperty, this.ScreenLineText, TextBlock.TextProperty);
            window.FollowValue(window.ReplayHintText, TextBlock.TextProperty, this.ReplayHintText, TextBlock.TextProperty);
            window.FollowValue(window.ReplayHintText, IsVisibleProperty, this.ReplayHintText, IsVisibleProperty);
            window.FollowValue(window.ProblemText, TextBlock.TextProperty, this.ProblemText, TextBlock.TextProperty);
            window.FollowValue(window.ProblemText, IsVisibleProperty, this.ProblemText, IsVisibleProperty);
            window.Follow(window.LiveHeaderText, this.NewHeaderText);
            window.FollowValue(window.PictureImage, Image.SourceProperty, this.NowImage, Image.SourceProperty);
            window.Follow(window.BaselineHeaderText, this.OldHeaderText);
            window.FollowValue(window.BaselineFrame, IsVisibleProperty, this.OldFrame, IsVisibleProperty);
            window.FollowValue(window.BaselineImage, Image.SourceProperty, this.OldImage, Image.SourceProperty);

            // The baseline's picture replays as it is pointed at, and is replayed on the screen as it is clicked.
            window.BaselineHover.Recording = this.thisHoverRecording;
            window.BaselinePicture.PointerPressed += this.OnOldPicturePressed;
            window.BaselinePicture.PointerMoved += this.OnPicturePointerMoved;
            window.BaselinePicture.PointerExited += this.OnPicturePointerExited;
            this.FollowFacts(window);

            this.WireScreen(window.ScreenView);
            this.WirePicker(window.PulsePicker);
            window.ImageModeButton.Click += this.OnImageModeClick;
            window.DeepModeButton.Click += this.OnDeepModeClick;
            window.CaptureButton.Click += this.OnCaptureClick;
            window.RunButton.Click += this.OnRunClick;
            window.CancelDeepButton.Click += this.OnCancelDeepClick;
            window.SetThumbnailButton.Click += this.OnSetThumbnailClick;
            window.AsCapturedButton.Click += this.OnAsCapturedClick;
            window.PauseReplayButton.Click += this.OnPauseReplayClick;
            window.ShowLiveButton.Click += this.OnShowLiveClick;
            window.PreviousButton.Click += this.OnPreviousClick;
            window.NextButton.Click += this.OnNextClick;
            window.AddHandler(InputElement.KeyDownEvent, this.OnRunWindowKeyDown, RoutingStrategies.Tunnel);
            window.Closing += (_, e) =>
            {
                // Opened by itself and closed by hand with captures waiting to be set as baselines: asked first, as this page is (Waiting.cs).
                // Its owner closing, when that owner has one of its own - the component info window over CRT's: left to that window's own
                // Closing (OnAloneOverClosing), which knows whether it alone closes or CRT quits.
                if (this.IsVirtualScopeAlone && ReferenceEquals(this.thisRunWindow, window) &&
                    !(e.CloseReason == WindowCloseReason.OwnerWindowClosing && this.IsAskedByWindowUnder(window)) &&
                    this.AsksBeforeClosing(window, e.CloseReason))
                {
                    e.Cancel = true;
                    return;
                }

                host.RememberRunWindowPlace?.Invoke(window.CurrentPlace());
            };

            // Closed by hand: a round ends with it, and nothing sets the oscilloscope any more - a replay or the live screen no longer read.
            window.Closed += (_, _) =>
            {
                if (ReferenceEquals(this.thisRunWindow, window))
                {
                    this.thisRunWindow = null;
                    this.thisShowLive = false;
                    this.thisBaselineOnScreen = null;
                    this.StopRun(null);

                    if (!this.thisClosed)
                    {
                        this.ShowCurrent();
                    }

                    // The virtual oscilloscope alone - a collection's capturing, or the component info window's "Capture new baseline" -
                    // ends with it.
                    if (this.IsVirtualScopeAlone)
                    {
                        this.LetGo();
                    }
                }
            };

            this.thisRunWindow = window;
            this.ShowTitles();

            // The screen as it is now with its readings, whether or not the next one differs.
            this.thisReadingsSaidAt = 0;
            window.UsePlace(host.RunWindowPlace?.Invoke(), this.OwnerScreenOf(host));

            // Over this page - or, alone, over the component info window it was asked from, this page never shown (by itself while that
            // window is not on screen: Avalonia shows no window over one that is not).
            if (!this.IsVirtualScopeAlone)
            {
                window.Show(this);
            }
            else if ((this.thisAloneOver ?? host.OwnerWindow) is { IsVisible: true } owner)
            {
                window.Show(owner);
            }
            else
            {
                window.Show();
            }

            // The oscilloscope set for the pin shown - nothing set it while this window was closed - and the screen of it.
            if (this.CurrentForTests?.Row is { } row)
            {
                this.SetScopeFor(row);
            }

            this.ShowCurrent();
        }

        // Its keys are this window's - Escape with no round going and nothing under way closes that window, and not this one.
        private void OnRunWindowKeyDown(object? sender, KeyEventArgs e)
        {
            if (e.Key == Key.Escape && this.thisRun is null && !this.IsBusy && sender is BaselineRunWindow window)
            {
                e.Handled = true;
                window.Close();
                return;
            }

            this.OnWindowKeyDown(sender, e);
        }

        // The fields of the baseline shown, one under the other there.
        private void FollowFacts(BaselineRunWindow window)
        {
            int row = 0;

            foreach ((string name, _, _) in FactPlaces)
            {
                (TextBlock label, TextBlock value) = this.thisFactCells[name];
                var theirLabel = new TextBlock { Text = name };
                var theirValue = new TextBlock();

                Grid.SetRow(theirLabel, row);
                Grid.SetRow(theirValue, row);
                Grid.SetColumn(theirValue, 2);
                window.FactsGrid.Children.Add(theirLabel);
                window.FactsGrid.Children.Add(theirValue);
                window.FollowValue(theirLabel, IsVisibleProperty, label, IsVisibleProperty);
                window.Follow(theirValue, value);
                row++;
            }
        }

        private void CloseRunWindow()
        {
            if (this.thisRunWindow is { } window)
            {
                this.thisRunWindow = null;
                window.Close();
            }
        }

        // ###########################################################################################
        // The round over - why said, or null for one stopped or done. Its last capture stays on the screen.
        // ###########################################################################################
        private void StopRun(string? why)
        {
            if (this.thisRun is null)
            {
                return;
            }

            this.LeaveRun();
            this.DeepNotice.IsVisible = this.thisDeepCancel is not null;

            if (!this.thisClosed)
            {
                this.ShowButtons();
                this.ShowNext();
                this.ShowProgress();

                if (this.CurrentForTests is { } shown)
                {
                    this.ShowPictures(shown);
                }

                if (!string.IsNullOrEmpty(why))
                {
                    this.SayProblem(why);
                }
            }
        }

        // The oscilloscope gone: the round waits for it - nothing is felt until it is back, and the probe is seen in the air again then.
        private void PauseRun()
        {
            if (this.thisRun is not null)
            {
                this.thisRun.Probe?.SeeAirFirst();
                this.thisRunAwaitsEnter = false;
                this.ShowRun(VirtualScopeWording.RunScopeGone);
            }
        }

        // ###########################################################################################
        // No round any more: THE OSCILLOSCOPE PUT BACK AS THE ROUND FOUND IT (DeepMemoryRun) - its memory depth above all, which a deep
        // capture of the round sets and keeps from pin to pin (2026-12-06: a depth left at 1.4M ghosted the owner's DS2202A's screen). The
        // scope is the "Oscilloscope" tab's, whose session outlives this window; CRT quitting waits for it (IBaselineScope.EndDeepRunAsync).
        // ###########################################################################################
        private void LeaveRun()
        {
            if (this.thisRun is null)
            {
                return;
            }

            this.PutRoundSettingsBack();

            // A quick look under way set the longest for its pin: the detail back as the look would have put it - here, so that nothing
            // reaches the oscilloscope after the round's own put-back (the look, ending, sets nothing once its round is over).
            if (this.thisQuickLookAt is { } look)
            {
                this.thisQuickLookAt = null;
                this.SetRunTimeDiv(look.Pin, look.Detail, null);
            }

            this.PutRoundVoltsBack();
            this.thisRun = null;
            this.thisRunSteady = null;
            this.thisRunLongAtOnce = null;
            this.thisRunScouted = null;
            this.thisRunHeld = null;
            this.thisRunFelt = null;
            this.thisRunAwaitsEnter = false;
            this.thisShowCapture = false;

            if (this.thisHost?.Scope is { } scope)
            {
                _ = BaselineCaptureWindow.EndDeepRunAsync(scope);
            }
        }

        private static async Task EndDeepRunAsync(IBaselineScope scope)
        {
            try
            {
                await scope.EndDeepRunAsync();
            }
            catch (Exception ex)
            {
                Logger.Warning($"The oscilloscope was not put back after going round the pins - [{ex.Message}]");
            }
        }

        // ###########################################################################################
        // Another pin shown, or the round just begun: the probe in the air first - or, with no probe, the pin waits for Enter or "Capture".
        // With none going, what the last one said goes.
        // ###########################################################################################
        private void OnRunPinShown()
        {
            // Another pin than the one captured again, longer: the round's time per division back.
            if (this.thisRunLongerTarget is not null && !ReferenceEquals(this.thisRunLongerTarget, this.CurrentForTests))
            {
                this.PutRoundSettingsBack();
            }

            // And another than the one the volts were raised for: the round's volts a division and 0 V back.
            if (this.thisRunVoltsTarget is not null && !ReferenceEquals(this.thisRunVoltsTarget, this.CurrentForTests))
            {
                this.PutRoundVoltsBack();
            }

            if (this.thisRunSteady is { } held && !ReferenceEquals(held.Target, this.CurrentForTests))
            {
                this.thisRunSteady = null;
            }

            if (!ReferenceEquals(this.thisRunScouted, this.CurrentForTests))
            {
                this.thisRunScouted = null;
            }

            this.thisRunHeld = null;

            if (this.thisRun is { Probe: { } probe })
            {
                this.thisRunSlips = 0;
                this.thisRunAwaitsEnter = false;
                probe.SeeAirFirst();
                this.ShowRun(
                    this.thisShowCapture ? VirtualScopeWording.RunHeldForCapture
                    : this.thisScreen == CaptureScreen.Baseline ? VirtualScopeWording.RunHeldForBaseline
                    : VirtualScopeWording.RunAirFirst);
            }
            else if (this.thisRun is not null && this.CurrentForTests is { } shown)
            {
                this.SaidPin(shown);
                this.ShowRun(VirtualScopeWording.RunProbe(ComponentPaneWording.RunPinMarked(shown.Step)));
            }
            else if (this.thisDeepCancel is null)
            {
                this.DeepNotice.IsVisible = false;
            }
        }

        // Everything the round said, in its order - null, nothing kept, but where a test asks: a sentence may be said for a moment only, a
        // probe felt again at once taking its place (the flake hunt, 2026-12-11).
        internal List<string>? RunSaidLogForTests { get; set; }

        private void ShowRun(string text)
        {
            this.RunSaidLogForTests?.Add(BoldRuns.Plain(text));
            BoldRuns.SetMarkedText(this.DeepNoticeText, text);
            this.CancelDeepButton.IsVisible = false;
            this.DeepNotice.IsVisible = true;
        }

        // ###########################################################################################
        // A live reading, and what the probe does in it - nothing while a capture is taken, put in or looked at, nor while the
        // oscilloscope is still being set, its settings not read since: what it reads then is as it was set before. Nor while captures
        // waiting are asked about (Waiting.cs): the round waits for the answer.
        // ###########################################################################################
        private void OnRunReading(LiveReading reading)
        {
            if (this.thisRun?.Probe is not { } run || this.thisScreen != CaptureScreen.Live || this.IsBusy || this.thisAskingNow || !this.thisScopeSet.IsCompleted ||
                this.thisKnownSettings is null || this.CurrentForTests is not { } shown)
            {
                return;
            }

            VirtualScopeChannel? channel = reading.Frame.Channels.FirstOrDefault();
            WaveformPreamble? scale = channel?.Settings.Preamble;
            TraceMeasurements? now = channel is null ? null : TraceMeasurements.Of(channel.Volts, scale!.XIncrement);
            TimeSpan at = this.thisRunClock.Elapsed;

            ProbeSign sign = run.Observe(
                at, reading.TriggerStatus, now, scale?.YIncrement ?? 0,
                string.Create(CultureInfo.InvariantCulture, $"{scale?.XIncrement} {scale?.YIncrement}"));
            this.LogRun(sign, reading.TriggerStatus, now, shown);
            this.KeepHeldScreen(sign, channel, reading.Frame.Settings.SecondsPerDivision);

            this.thisRunStoppedSince = sign == ProbeSign.ScopeStopped ? this.thisRunStoppedSince ?? at : null;

            // Waiting for Enter: what the pin reads as it is being set, the last of it what the capture is held against.
            if (this.thisRunAwaitsEnter && sign == ProbeSign.None && this.thisRunFelt is not null)
            {
                this.thisRunFelt = channel;
            }

            switch (sign)
            {
                // Lifted with nothing captured: let go of before Enter.
                case ProbeSign.InTheAir when this.thisRunAwaitsEnter:
                    this.thisRunAwaitsEnter = false;
                    this.thisRunFelt = null;
                    this.SaySlipped(shown);
                    break;

                case ProbeSign.InTheAir:
                    this.SayReady(shown);
                    break;

                case ProbeSign.Held:
                    this.SayFelt();
                    this.ShowRun(VirtualScopeWording.RunHold);
                    break;

                case ProbeSign.Slipped:
                    this.SaySlipped(shown);
                    break;

                case ProbeSign.Touched when this.IsEnterToCapture:
                    this.thisRunFelt = run.TouchedFaintly ? null : channel;
                    this.SayEnter(shown);
                    break;

                case ProbeSign.Touched:
                    this.thisRunFelt = run.TouchedFaintly ? null : channel;
                    this.thisRunWork = this.CaptureOrLookFirstAsync(shown, channel);
                    break;

                case ProbeSign.ScopeStopped when at - this.thisRunStoppedSince >= StoppedSaidAfter:
                    this.ShowRun(VirtualScopeWording.RunScopeStopped);
                    run.SeeAirFirst();
                    break;

                // A ground pin not felt: it reads as the air does, so it is captured all the same.
                case ProbeSign.None when run.IsReady && !this.IsEnterToCapture && PinReadingWords.ReadsAsTheAir(shown.Step.Pin.Direction) &&
                                         at - this.thisRunReadyAt >= this.AtGroundAfterForTests:
                    this.SayFelt();
                    this.thisRunFelt = null;
                    this.thisRunWork = this.CaptureOrLookFirstAsync(shown, channel);
                    break;
            }
        }

        // Nothing is heard of a touch that Enter is yet to make a capture of.
        private void SayFelt()
        {
            this.thisRunTouchHeard = !this.IsEnterToCapture;

            if (this.thisRunTouchHeard)
            {
                this.thisHost?.Scope?.Beep(CaptureBeep.Felt);
            }
        }

        private void SayReady(BaselineCaptureTarget shown)
        {
            bool atGround = PinReadingWords.ReadsAsTheAir(shown.Step.Pin.Direction);

            this.thisRunReadyAt = this.thisRunClock.Elapsed;

            if (!this.SaidPin(shown) && CaptureBeeps.IsReadyHeard(this.IsEnterToCapture, this.thisRunCaptured))
            {
                this.thisHost?.Scope?.Beep(CaptureBeep.Ready);
            }

            this.thisRunCaptured = false;
            this.ShowRun(VirtualScopeWording.RunTouch(ComponentPaneWording.RunPinMarked(shown.Step), atGround, this.IsEnterToCapture));
        }

        private void SayEnter(BaselineCaptureTarget shown)
        {
            this.thisRunAwaitsEnter = true;
            this.ShowRun(VirtualScopeWording.RunEnter(ComponentPaneWording.RunPinMarked(shown.Step)));
        }

        // Checked or unchecked in a round: the probe is felt anew, so what is said is what happens next - unchecked, the pins captured at
        // the detail time per division from here on.
        private void OnEnterToCaptureChanged()
        {
            if (this.thisHost is { } host)
            {
                host.EnterToCapture = this.IsEnterToCapture;
            }

            if (!this.IsBusy)
            {
                if (this.CurrentForTests is { } shown)
                {
                    this.SetDetailTimeDiv(shown);
                }

                this.OnRunPinShown();
            }
        }

        // ###########################################################################################
        // GOING ROUND THE PINS BY THE PROBE ALONE, EVERY PIN IS CAPTURED AT THE DETAIL TIME PER DIVISION FIRST (AutomaticView.DetailTimeDiv;
        // owner report, 2026-12-10: the round began with the oscilloscope at 10 ms/div, nothing set it shorter, and every pin of the 250425's
        // U18 came out at 10 MSa/s) - the longest at which its memory still fills at the fastest sample rate, 50 us/div on a DS2202A. Set as
        // the round starts; a pin captured again, longer, has it put back after (PutRoundSettingsBack) - and keeps the longer one until then
        // (code review, 2026-12-11: "ENTER to start each capture" unchecked meanwhile set the detail, and the longer capture was taken at
        // it). With "ENTER to start each capture", or "Image capture", the oscilloscope is left as it is set.
        // ###########################################################################################
        private void SetDetailTimeDiv(BaselineCaptureTarget pin)
        {
            if (this.thisRun?.Probe is not null && !this.IsEnterToCapture && this.IsDeepWanted && !ReferenceEquals(this.thisRunLongerTarget, pin) &&
                this.thisHost?.Scope is { DeepCapture: { } profile } scope &&
                AutomaticView.DetailTimeDiv(scope.Model, profile) is double detail)
            {
                this.SetRunTimeDiv(pin, detail, null);
            }
        }

        private void SaySlipped(BaselineCaptureTarget shown)
        {
            this.thisRunReadyAt = this.thisRunClock.Elapsed;
            this.SayRedo(shown);
            this.ShowRun(VirtualScopeWording.RunSlipped(ComponentPaneWording.RunPinMarked(shown.Step)));
        }

        // ###########################################################################################
        // "SAY THE PINS OUT LOUD" (CaptureVoice; owner request, 2026-12-08: "I cannot look up and check it afterwards, as I then loose
        // track on exactly which pin I need to go to next"): the pin to probe said in place of the long beep - once while it is the one to
        // probe, as the round begins on it too - true where the voice says it, false where the beeps are left to (unchecked, or a pin with
        // no clip: named, or past CaptureVoice.HighestPin).
        // ###########################################################################################
        private bool SaidPin(BaselineCaptureTarget shown)
        {
            if (!this.SaysPins || CaptureVoice.NextPin(shown.Step.PinText) is not { } saying)
            {
                return false;
            }

            if (!ReferenceEquals(this.thisRunSaidFor, shown))
            {
                this.thisRunSaidFor = shown;
                this.thisHost?.Scope?.Say(saying);
            }

            return true;
        }

        // The same pin to probe again: "Redo pin 14" - a slip, or a pattern longer than the capture held. Nothing beeps for a slip.
        private void SayRedo(BaselineCaptureTarget shown)
        {
            if (this.SaysPins)
            {
                this.thisRunSaidFor = shown;
                this.thisHost?.Scope?.Say(CaptureVoice.Redo(shown.Step.PinText));
            }
        }

        // The round over, or a capture of its own taken: "Done" - else the long beep.
        private void SayDone(IBaselineScope? scope)
        {
            if (this.SaysPins)
            {
                scope?.Say(CaptureVoice.Done);
            }
            else
            {
                scope?.Beep(CaptureBeep.Ready);
            }
        }

        // Checked or unchecked: remembered (UserSettings.CaptureSaysPins), and the pin shown said at its next turn.
        private void OnSaysPinsChanged()
        {
            this.thisRunSaidFor = null;

            if (this.thisHost is { } host)
            {
                host.SaysPins = this.SaysPins;
            }
        }

        // Into the log: what each sign was told from, and once a second what is read while there is none - why a touch or a lift was
        // not felt can be read off it.
        private void LogRun(ProbeSign sign, string status, TraceMeasurements? now, BaselineCaptureTarget shown)
        {
            if (sign is ProbeSign.None or ProbeSign.ScopeStopped && this.thisRunClock.Elapsed - this.thisRunLoggedAt < RunLoggedEvery)
            {
                return;
            }

            this.thisRunLoggedAt = this.thisRunClock.Elapsed;
            string read = now is null
                ? "nothing read"
                : string.Create(CultureInfo.InvariantCulture, $"average {now.Average:0.00} V, peak to peak {now.PeakToPeak:0.00} V");
            Logger.Debug(string.Create(
                CultureInfo.InvariantCulture,
                $"Going round the pins, {this.thisRunClock.Elapsed.TotalSeconds:0.00} s, pin [{shown.Step.PinText}]: [{sign}] - trigger [{status.Trim()}], {read}"));
        }

        // How a capture is taken now - null with no round going on the probe: a capture of its own, the oscilloscope put back after it.
        private DeepCaptureInRun? CaptureInRun()
        {
            if (this.thisRun?.Probe is not { } run)
            {
                return null;
            }

            VirtualScopeChannel? felt = this.thisRunSlips < MostSlips ? this.thisRunFelt : null;
            double? air = run.AirLevel;

            // Set by hand a moment ago, as Enter may follow: its settings are asked for, not taken as last read. Going by the probe alone a
            // steady pin is captured from its memory too, for its detail.
            return new DeepCaptureInRun(
                this.IsEnterToCapture ? null : this.thisKnownSettings,
                part => felt is null || air is not { } level || !ProbeSlip.HasSlipped(felt, level, part),
                KeepsSteadyScreen: this.IsEnterToCapture);
        }

        // ###########################################################################################
        // Enter, or "Capture": the pin shown captured - with no round going, that pin alone, the capture then on the screen; in a round, as a
        // touch captures it, and the round goes on.
        // ###########################################################################################
        private Task CaptureAsAskedAsync()
        {
            if (this.thisRun is null)
            {
                return this.CaptureCurrentAsync();
            }

            if (!this.IsBusy && this.thisConnected)
            {
                if (this.thisShowCapture || this.thisBaselineOnScreen is not null)
                {
                    this.thisShowCapture = false;
                    this.thisBaselineOnScreen = null;
                    this.ShowCurrent();
                }

                // Waited for, the probe is on the pin, and what it read there is known; else nothing is.
                this.thisRunFelt = this.thisRunAwaitsEnter ? this.thisRunFelt : null;
                this.thisRunTouchHeard = false;
                this.thisRunWork = this.CaptureInRunAsync();
            }

            return this.thisRunWork;
        }

        // ###########################################################################################
        // The pin shown captured in a round - by a touch, or Enter - waiting to be set as its baseline, and the next pin of the round shown;
        // with none left, the round done, its last capture on the screen.
        // ###########################################################################################
        private async Task CaptureInRunAsync()
        {
            try
            {
                // Under the pane's question about the captures waiting nothing is captured, and the round only waits: it goes on once the
                // question is answered, the pin felt anew (Waiting.cs; a third code review, 2026-12-11 - the capture was refused, and that
                // ended the round).
                if (this.thisAskingNow)
                {
                    return;
                }

                BaselineCaptureTarget? capturing = this.CurrentForTests;

                this.thisRunSlipped = false;
                this.thisRunLonger = null;
                bool captured = await this.CaptureCurrentAsync();

                if (this.thisRun is not { } run)
                {
                    return;
                }

                this.thisRunAwaitsEnter = false;

                if (this.thisRunSlipped && this.CurrentForTests is { } slipped)
                {
                    this.thisRunSlips++;
                    run.Probe?.TouchAgain();
                    this.SaySlipped(slipped);
                    return;
                }

                if (this.thisRunLonger is { } longer && this.CurrentForTests is { } again)
                {
                    this.CaptureAgainLonger(run, again, longer);
                    return;
                }

                if (!captured || capturing is null)
                {
                    // Called off, or nothing came of it - said already; the oscilloscope gone in the middle of it is waited for.
                    if (this.thisConnected)
                    {
                        this.StopRun(null);
                    }
                    else
                    {
                        this.PauseRun();
                    }

                    return;
                }

                run.Left.Remove(capturing);
                this.thisRunCaptured = true;
                this.thisRunScouted = null;
                this.PutRoundSettingsBack();
                this.PutRoundVoltsBack();
                run.Probe?.SeeAirFirst();

                if (this.NextInRound() is int next and >= 0)
                {
                    this.GoTo(next, setScope: true);
                    this.ShowProgress();
                    return;
                }

                // Every pin of it captured: the long beep - or "Done" - and the last capture on the screen.
                this.StopRun(null);
                this.SayDone(this.thisHost?.Scope);
                this.ShowRun(VirtualScopeWording.RunDone);
            }
            catch (Exception ex)
            {
                // Nothing may leave it: no one awaits a round's work.
                Logger.Critical($"Capturing a pin while going round the pins failed - [{ex}]");
                this.StopRun(null);
            }
        }

        // ###########################################################################################
        // THE PIN'S PATTERN LONGER THAN THE CAPTURE HELD (AutomaticView; owner requests, 2026-12-08): nothing of it in the draft, the
        // oscilloscope set to the longer time per division - and to the trigger level in the middle of the pin's swing, where the capture's
        // trigger was above or below all of it (U28's paddle lines, 0 to 1.4 V under a trigger at 2.1 V: "then it should have its trigger
        // level adjusted so it is within range of the measurement") - the sound for the same pin again, and the probe felt on it anew,
        // whether it is back on it already or not, once the oscilloscope is set and read again.
        // ###########################################################################################
        private void CaptureAgainLonger(Round run, BaselineCaptureTarget again, CaptureLonger longer)
        {
            if (!ReferenceEquals(this.thisRunLongerTarget, again))
            {
                this.PutRoundSettingsBack();
                this.thisRunLongerTarget = again;
                this.thisRunTimeDivBefore = longer.Captured;
                this.thisRunTriggerBefore = longer.Trigger is null ? null : longer.TriggerCaptured;
            }

            this.thisRunLongerCaptures++;
            this.SetRunTimeDiv(again, longer.Longer, longer.Trigger);
            run.Probe?.TouchAgain();
            this.thisHost?.Scope?.Beep(CaptureBeep.Again);
            this.SayRedo(again);
            this.thisRunReadyAt = this.thisRunClock.Elapsed;
            string pin = ComponentPaneWording.RunPinMarked(again.Step);
            string timeDiv = MicroSign.Shown(BaselineSettingWords.TimeDiv(longer.Longer));
            this.ShowRun(
                longer.Shorter ? VirtualScopeWording.RunSteadyShorter(pin, timeDiv)
                : longer.Steady ? VirtualScopeWording.RunSteadyLonger(pin, timeDiv)
                : VirtualScopeWording.RunLonger(pin, timeDiv));
        }

        // Whether the pin shown may be captured again, longer - so many times a pin.
        private bool MayCaptureLonger =>
            (ReferenceEquals(this.thisRunLongerTarget, this.CurrentForTests) ? this.thisRunLongerCaptures : 0) < MostLongerCaptures;

        // The pin captured again, longer, done with: the time per division and trigger level the round went by before it, put back.
        private void PutRoundSettingsBack()
        {
            if (this.thisRunLongerTarget is not { } target)
            {
                return;
            }

            this.thisRunLongerTarget = null;
            this.thisRunLongerCaptures = 0;
            this.thisRunLongAtOnce = null;
            this.SetRunTimeDiv(target, this.thisRunTimeDivBefore, this.thisRunTriggerBefore);
            this.thisRunTriggerBefore = null;
        }

        // ###########################################################################################
        // The oscilloscope set to `seconds` a division - and `trigger` volts, when given - and nothing else, after any setting under way,
        // which a capture waits for (thisScopeSet) - and what it is set to read again then, as nothing is felt before.
        // ###########################################################################################
        private void SetRunTimeDiv(BaselineCaptureTarget pin, double seconds, double? trigger)
        {
            if (this.thisHost is not { Scope: { } scope } host || BaselineSettingWords.TimeDiv(seconds) is not { } words ||
                !this.SetsNow(() => this.SetRunTimeDiv(pin, seconds, trigger)))
            {
                return;
            }

            var setting = new ComponentImageEntry
            {
                BoardLabel = host.ShownLabel,
                Pin = pin.Step.PinText,
                TimeDiv = words,
                TriggerLevelVolts = BaselineSettingWords.TriggerLevel(trigger) ?? string.Empty,
            };

            this.thisScopeSet = this.SetTimeDivAfterAsync(this.thisScopeSet, scope, setting);
            this.WantSettings();
        }

        // ###########################################################################################
        // THE ROUND'S SETTINGS ASKED FOR WHILE THE OSCILLOSCOPE IS GONE ARE SENT ONCE IT IS BACK, in turn (ShowScopeConnected; code review,
        // 2026-12-11): sent to no session, the volts and time per division a round put back as it ended - or as a look was given up - were
        // lost, and the oscilloscope came back at the pin's. False, the setting kept, while it is gone.
        // ###########################################################################################
        private readonly List<Action> thisSetWhenBack = new();

        private bool SetsNow(Action set)
        {
            if (this.thisConnected)
            {
                return true;
            }

            this.thisSetWhenBack.Add(set);
            return false;
        }

        private void SetWhatWaitedForTheOscilloscope()
        {
            List<Action> sets = [.. this.thisSetWhenBack];
            this.thisSetWhenBack.Clear();

            foreach (Action set in sets)
            {
                set();
            }
        }

        private async Task SetTimeDivAfterAsync(Task before, IBaselineScope scope, ComponentImageEntry setting)
        {
            await before;
            await BaselineCaptureWindow.SetScopeAsync(scope, setting);
            this.WantSettings();

            // A pin shown meanwhile, its set-up waiting behind this one (SendScopeWantedAsync).
            await this.SendScopeWantedAsync(scope);
        }

        // ###########################################################################################
        // In a round, the next line after the pin shown not captured yet - round to the start - -1 for none.
        // ###########################################################################################
        private int NextInRound()
        {
            if (this.thisRun is not { Left.Count: > 0 } run)
            {
                return -1;
            }

            int count = this.thisTargets.Count;
            int from = this.thisCurrentIndex;

            for (int offset = 1; offset <= count; offset++)
            {
                int index = ((from + offset) % count + count) % count;

                if (index != from && run.Left.Contains(this.thisTargets[index]))
                {
                    return index;
                }
            }

            return -1;
        }
    }
}
