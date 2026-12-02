using Avalonia.Interactivity;
using Handlers.DataHandling;
using Handlers.Oscilloscope;
using Handlers.Theming;
using System;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Threading.Tasks;

namespace CRT
{
    // ###########################################################################################
    // BaselineCaptureWindow's AUTOMATIC RUN (see BaselineCaptureWindow.axaml.cs for the file map; the deep capture plan, phase 4,
    // 2026-12-02): the picked pins gone round with the probe alone, the eyes on the board.
    //
    //   - THE PROBE IN THE AIR, then - a tick - ON THE PIN SHOWN: held there, it is captured (the two sounds of every deep
    //     capture); LIFTED, the capture is accepted by itself - one step of the draft, "Undo" takes it back (owner decision,
    //     2026-12-01) - and the next picked pin shown, the oscilloscope set for it. Every step of it is ProbeWatch's, told from
    //     the live readings, which go on while a capture is replayed.
    //   - NEVER THE SAME PIN TWICE: armed only once the probe was seen in the air. GROUND reads as the air does: Enter - the
    //     footswitch - captures the pin shown at any time, as it always did.
    //   - A PIN CLICKED, Left and Right go to another pin, and the run goes on from there - a pin accepted may be captured again so.
    //   - IT STOPS, a low tone and the reason said, when nothing came of a capture, one cannot be accepted (a new pin with no
    //     signal name), it was called off, or the oscilloscope is gone - and, three rising tones, with every picked pin accepted.
    //     Escape stops it, and so does closing that asks about captures not yet accepted.
    // ###########################################################################################
    public partial class BaselineCaptureWindow
    {
        // The probe's watch - null with no run going. A clock for it, and whether the capture of the pin shown waits for the lift.
        private ProbeWatch? thisRun;
        private readonly Stopwatch thisRunClock = new();
        private bool thisRunLifting;
        private TimeSpan thisRunLoggedAt;
        private static readonly TimeSpan RunLoggedEvery = TimeSpan.FromSeconds(1);
        private Task thisRunWork = Task.CompletedTask;

        internal bool IsRunningForTests => this.thisRun is not null;

        internal string RunSaidForTests => this.DeepNotice.IsVisible ? BoldRuns.TextOf(this.DeepNoticeText) : string.Empty;

        // The capture or the accepting a run began - a test waits for it.
        internal Task RunWorkForTests => this.thisRunWork;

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

        // ###########################################################################################
        // The run begun at the pin shown while it is picked and not accepted - else at the next that is.
        // ###########################################################################################
        internal void StartRun()
        {
            if (this.IsBusy || !this.IsDeepWanted || this.CurrentForTests is not { } shown)
            {
                return;
            }

            int start = shown.Step is { IsPicked: true, IsAccepted: false } ? this.thisCurrentIndex : BaselineRunPins.NextToAccept(this.Steps(), this.thisCurrentIndex);

            if (start < 0)
            {
                this.SayProblem(VirtualScopeWording.RunNothingToDo);
                return;
            }

            this.CommitName();
            this.SayProblem(null);
            this.thisRun = new ProbeWatch();
            this.thisRunClock.Restart();
            this.thisRunLoggedAt = TimeSpan.Zero;

            if (start == this.thisCurrentIndex)
            {
                this.OnRunPinShown();
                this.ShowCurrent();
            }
            else
            {
                this.GoTo(start, setScope: true);
            }
        }

        // ###########################################################################################
        // The run over - why said, with its tone, or "" for one the contributor stopped.
        // ###########################################################################################
        private void StopRun(string? why, CaptureBeep? beep = null)
        {
            if (this.thisRun is null)
            {
                return;
            }

            this.thisRun = null;
            this.thisRunLifting = false;
            this.DeepNotice.IsVisible = this.thisDeepCancel is not null;

            if (beep is { } sound)
            {
                this.thisPane?.Scope?.Beep(sound);
            }

            if (!this.thisClosed)
            {
                this.ShowButtons();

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

        // Another pin shown, or the run just begun: the probe in the air first. With none going, what the last one said goes.
        private void OnRunPinShown()
        {
            if (this.thisRun is { } run)
            {
                this.thisRunLifting = false;
                run.SeeAirFirst();
                this.ShowRun(VirtualScopeWording.RunAirFirst);
            }
            else if (this.thisDeepCancel is null)
            {
                this.DeepNotice.IsVisible = false;
            }
        }

        private void ShowRun(string text)
        {
            BoldRuns.ShowMarked(this.DeepNoticeText, text);
            this.CancelDeepButton.IsVisible = false;
            this.DeepNotice.IsVisible = true;
        }

        // ###########################################################################################
        // A live reading, and what the probe does in it - nothing while a capture is taken or put in, nor while the oscilloscope is
        // still being set for the pin shown: what it reads then is the pin's before.
        // ###########################################################################################
        private void OnRunReading(LiveReading reading)
        {
            if (this.thisRun is not { } run || this.IsBusy || !this.thisScopeSet.IsCompleted || this.CurrentForTests is not { } shown)
            {
                return;
            }

            VirtualScopeChannel? channel = reading.Frame.Channels.FirstOrDefault();
            TraceMeasurements? now = channel is null ? null : TraceMeasurements.Of(channel.Volts, channel.Settings.Preamble.XIncrement);

            ProbeSign sign = run.Observe(this.thisRunClock.Elapsed, reading.TriggerStatus, now);
            this.LogRun(sign, reading.TriggerStatus, now, shown);

            switch (sign)
            {
                case ProbeSign.InTheAir when this.thisRunLifting:
                    this.thisRunWork = this.AcceptInRunAsync();
                    break;

                case ProbeSign.InTheAir:
                    this.thisPane?.Scope?.Beep(CaptureBeep.Ready);
                    this.ShowRun(VirtualScopeWording.RunTouch(
                        ComponentPaneWording.RunPinMarked(shown.Step),
                        PinReadingWords.ReadsAsTheAir(shown.Step.Pin.Direction, shown.Row?.Committed.ExpectedOscilloscopeReading)));
                    break;

                case ProbeSign.Touched:
                    this.thisRunWork = this.CaptureInRunAsync();
                    break;

                case ProbeSign.ScopeStopped:
                    this.ShowRun(VirtualScopeWording.RunScopeStopped);
                    run.SeeAirFirst();
                    break;
            }
        }

        // Into the log: what each sign was told from, and once a second what is read while there is none - why a touch or a lift was
        // not felt can be read off it.
        private void LogRun(ProbeSign sign, string status, TraceMeasurements? now, BaselineCaptureTarget shown)
        {
            if (sign == ProbeSign.None && this.thisRunClock.Elapsed - this.thisRunLoggedAt < RunLoggedEvery)
            {
                return;
            }

            this.thisRunLoggedAt = this.thisRunClock.Elapsed;
            string read = now is null
                ? "nothing read"
                : string.Create(CultureInfo.InvariantCulture, $"average {now.Average:0.00} V, peak to peak {now.PeakToPeak:0.00} V");
            Logger.Debug($"Automatic run, pin [{shown.Step.PinText}]: [{sign}] - trigger [{status.Trim()}], {read}");
        }

        // Enter, or "Capture": the pin shown captured - in a run, as a touch captures it.
        private Task CaptureAsAskedAsync()
        {
            if (this.thisRun is null)
            {
                return this.CaptureCurrentAsync();
            }

            if (!this.IsBusy)
            {
                this.thisRunWork = this.CaptureInRunAsync();
            }

            return this.thisRunWork;
        }

        // The pin shown captured - by a touch, or Enter - and then the lift waited for.
        private async Task CaptureInRunAsync()
        {
            try
            {
                ComponentPane.ScopeCapture? before = this.CurrentForTests?.Waiting;

                await this.CaptureCurrentAsync();

                if (this.thisRun is not { } run)
                {
                    return;
                }

                if (this.CurrentForTests?.Waiting is not { } captured || ReferenceEquals(captured, before))
                {
                    // Called off, or nothing came of it - said already.
                    this.StopRun(null, CaptureBeep.Stopped);
                    return;
                }

                run.SeeAirFirst();
                this.thisRunLifting = true;
                this.ShowRun(VirtualScopeWording.RunCaptured);
            }
            catch (Exception ex)
            {
                // Nothing may leave it: no one awaits a run's work.
                Logger.Critical($"Capturing a pin in an automatic run failed - [{ex}]");
                this.StopRun(null, CaptureBeep.Stopped);
            }
        }

        // The capture accepted as the probe was lifted, and the next pin shown - or the run done, or stopped where it cannot be.
        private async Task AcceptInRunAsync()
        {
            try
            {
                BaselineCaptureTarget? accepting = this.CurrentForTests;

                await this.AcceptAndContinueAsync();

                if (this.thisRun is null)
                {
                    return;
                }

                if (accepting is { IsWaiting: true })
                {
                    this.StopRun(null, CaptureBeep.Stopped);
                    return;
                }

                if (this.Steps().Where(step => step.IsPicked).All(step => step.IsAccepted))
                {
                    this.StopRun(null, CaptureBeep.Finished);
                    this.ShowRun(VirtualScopeWording.RunDone);
                }
            }
            catch (Exception ex)
            {
                Logger.Critical($"Accepting a pin in an automatic run failed - [{ex}]");
                this.StopRun(null, CaptureBeep.Stopped);
            }
        }
    }
}
