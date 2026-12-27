using Avalonia.Controls;
using Handlers.DataHandling;
using Handlers.Oscilloscope;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;

namespace CRT
{
    // ###########################################################################################
    // BaselineCaptureWindow's CAPTURES WAITING TO BE SET AS BASELINES (see BaselineCaptureWindow.axaml.cs for the file map; owner request,
    // 2026-12-10: "when doing the capturing then do not set a new baseline image until the user click this "Set as baseline" (do not recall
    // the exact name). Until this is clicked then I want to see the old baseline image as-is"; asked, "Waits, not in the draft"):
    //
    //   - A CAPTURE WAITS ON ITS LINE (BaselineCaptureTarget.Waiting), in the user's own folder (ScopeCaptureFiles), the draft keeping the
    //     baseline it had - the current and active baseline beside the screen that one - and the line saying "Captured - not set as baseline
    //     yet". On the screen as captured, it is replayed - or its picture shown - over the same words. Captured again, the new one waits
    //     in its place, the one before let go of. A round goes on from it as from any capture.
    //   - "SET VIEW AS BASELINE" PUTS IT IN, a deep capture with the view on the screen ("Set as baseline" for an image capture): ONE step
    //     of the draft, as every capture went in until then (IBaselineCaptureHost.PutCaptureAsync). One that cannot go in stays waiting,
    //     why said.
    //   - CLOSED BY HAND WITH CAPTURES WAITING - "Close capturing", Escape, the title bar, the virtual oscilloscope opened by itself
    //     closed, or CRT quitting - IT ASKS (CapturesWaitingWindow): set each as it waits, throw them all away, or stay open. Quitting goes
    //     on once answered (the owner closed again) - with the virtual oscilloscope opened alone over the component info window too, asked
    //     by that window's own Closing, the one that knows whether CRT quits (OnAloneOverClosing).
    //   - NOTHING GOES ON UNDER THE QUESTION (NothingUnderWayAsync; code review, 2026-12-11) - so the captures it counts are those it sets
    //     or throws away: what is taken, looked at or put in is waited for first, a round feels no probe while it is asked (it would beep
    //     and capture pins the question had not counted), and no capture is started from either window. Asked as the window closes, the
    //     round is stopped and a deep capture under way called off first, as closing does; asked by the pane, the round only waits, and
    //     goes on once it is answered - "Cancel" included (a second code review the same day: going back to the "Contribute" tab after a
    //     pick on another tab asks, and stopped it).
    //   - THEY HOLD THE PANE ON THEIR COMPONENT (HoldsCaptures, AskAboutWaitingCaptures; the rule of 2026-11-22's code review, back): another
    //     component, part of the board, "Table", a region or "Clear" picked - and installing an update - are refused while any waits,
    //     the window brought to the front asking the same; answered, the person picks again. A close coming while that is asked is made
    //     once it is answered, unless the answer is "Cancel". Another board shown, or the draft let go of, cannot be called off: they are
    //     thrown away then (LetGo), each named in the log - nothing can be asked, nor put into a draft that no longer shows the
    //     component. So is an edit taking the component's region away under them. A line gone from under one (its baseline deleted in
    //     the pane) lets go of it too, named in the log. A capture being put in as the window is closed by force is left to the put,
    //     which lets go of it should it not go in.
    // ###########################################################################################
    public partial class BaselineCaptureWindow
    {
        // Let go of by the pane - nothing is asked (LetGo).
        private bool thisLettingGo;

        // The question answered, the close it was asked for going ahead - asked no more.
        private bool thisWaitingAnswered;

        // The question being asked - and what was answered being done - and a close that came meanwhile, made once it is answered.
        private Task thisAsking = Task.CompletedTask;
        private bool thisAskingNow;
        private Window? thisCloseAfterAnswer;

        // The capture being put into the draft (PutCaptureAsync) - left to the put by whatever lets go of captures meanwhile.
        private string? thisPuttingPath;

        // A capture waiting being set as a baseline ("Set view as baseline").
        private Task thisSetting = Task.CompletedTask;

        // Stands in for the question, for a test - handed how many wait.
        internal Func<int, Task<CapturesWaitingChoice>>? AskAboutWaitingForTests { get; set; }

        internal Task AskingForTests => this.thisAsking;

        internal bool IsAskingAboutWaitingForTests => this.thisAskingNow;

        internal Task SettingForTests => this.thisSetting;

        // The lines whose capture waits, in the list's order.
        private List<BaselineCaptureTarget> WaitingTargets() => this.thisTargets.Where(target => target.IsWaiting).ToList();

        internal int WaitingForTests => this.WaitingTargets().Count;

        // ###########################################################################################
        // `capture` of `target` waiting to be set as its baseline - in place of the one before, which is let go of, unless it is being put
        // in (its put lets go of it should it not go in).
        // ###########################################################################################
        private void Wait(BaselineCaptureTarget target, BaselineScopeCapture capture)
        {
            if (target.Wait(capture) is { } before)
            {
                this.DeleteUnlessBeingPut(before.Path);
            }
        }

        // ###########################################################################################
        // The capture waiting on the screen put in: a deep capture with the view the screen replays (`view` and `settings`), an image
        // capture as it is. Done or not, the screen and the lines say so.
        // ###########################################################################################
        private void SetWaiting(BaselineCaptureTarget target, (string View, ScopeSettingsReading Settings)? replayed)
        {
            if (target.Waiting is not { } waiting)
            {
                return;
            }

            BaselineScopeCapture setting = replayed is { } shown ? waiting with { ThumbnailView = shown.View, Settings = shown.Settings } : waiting;

            this.thisSetting = this.SetWaitingAsync(target, setting);
        }

        private async Task SetWaitingAsync(BaselineCaptureTarget target, BaselineScopeCapture setting)
        {
            try
            {
                await this.PutWaitingAsync(target, setting);
                this.OnPickedChanged();
                this.ShowCurrent();
            }
            catch (Exception ex)
            {
                // Nothing may leave it: a click awaits nothing.
                Logger.Critical($"Setting a capture as the pin's baseline failed - [{ex}]");
            }
        }

        // ###########################################################################################
        // `setting` - `target`'s capture waiting, its view as chosen - into the draft as its baseline. False, with why said, when it could not
        // go in: it waits still.
        // ###########################################################################################
        private async Task<bool> PutWaitingAsync(BaselineCaptureTarget target, BaselineScopeCapture setting)
        {
            if (this.thisHost is not { } host || !ReferenceEquals(target.Waiting?.Path, setting.Path))
            {
                return false;
            }

            // Said, as a refusal the person would otherwise not see - the window staying open after "Set all as baselines" (a fourth code
            // review, 2026-12-11).
            if (this.IsBusy)
            {
                this.SayProblem(ComponentPaneWording.RunSetWhenDone);
                return false;
            }

            this.SayProblem(null);
            return await this.PutCaptureAsync(host, target, target.WithSettingsTyped(setting), letGoIfNotPut: false);
        }

        // ###########################################################################################
        // Every capture waiting set as its baseline, in the list's order - each as it waits, a deep capture with the view it is replayed
        // from. False at the first that could not go in, why said; those after it wait still.
        // ###########################################################################################
        internal async Task<bool> SetAllWaitingAsync()
        {
            foreach (BaselineCaptureTarget target in this.WaitingTargets())
            {
                if (target.Waiting is { } waiting && !await this.PutWaitingAsync(target, waiting))
                {
                    return false;
                }
            }

            this.OnPickedChanged();
            this.ShowCurrent();
            return true;
        }

        // ###########################################################################################
        // Every capture waiting thrown away - `forced`, by the pane letting go, each named in the log, as nobody was asked. Asked, the
        // settings typed while each waited go back as they were, ONE step (BaselineCaptureTarget.PutBackSettingsTyped); let go of by
        // the pane, whose draft no longer shows the component, nothing is changed.
        // ###########################################################################################
        private void ThrowAwayWaiting(bool forced)
        {
            bool putBack = false;

            foreach (BaselineCaptureTarget target in this.WaitingTargets())
            {
                putBack |= !forced && target.PutBackSettingsTyped();

                if (target.TakeWaiting() is { } waiting)
                {
                    if (forced)
                    {
                        Logger.Warning(
                            $"A capture of pin [{target.Step.PinText}] of [{this.thisHost?.ShownLabel}] was not set as its baseline, and is thrown " +
                            "away as \"Capture from oscilloscope pin-by-pin\" closed with the component");
                    }

                    this.DeleteUnlessBeingPut(waiting.Path);
                }
            }

            // Every baseline's fields, whichever pin is shown.
            if (putBack && !this.thisPutting && !this.thisClosed)
            {
                this.thisHost?.CommitBaselineEdits();
            }
        }

        // ###########################################################################################
        // A line gone from the list - its baseline deleted, or given another pin or region, in the pane: its capture waiting let go of,
        // named in the log, as nobody was asked (code review, 2026-12-11: it went without a word).
        // ###########################################################################################
        private void LetGoOfWaitingOf(IEnumerable<BaselineCaptureTarget> gone)
        {
            foreach (BaselineCaptureTarget target in gone)
            {
                if (target.TakeWaiting() is { } waiting)
                {
                    Logger.Warning(
                        $"A capture of pin [{target.Step.PinText}] of [{this.thisHost?.ShownLabel}] was not set as its baseline, and is thrown " +
                        "away as its line went - its baseline deleted, or given another pin or region");
                    this.DeleteUnlessBeingPut(waiting.Path);
                }
            }
        }

        // A capture's file deleted - but the one being put into the draft, whose put lets go of it should it not go in (PutCaptureAsync).
        private void DeleteUnlessBeingPut(string path)
        {
            if (!string.Equals(path, this.thisPuttingPath, StringComparison.Ordinal))
            {
                ScopeCaptureFiles.Delete(path);
            }
        }

        // Whether captures wait to be set as baselines - the pane stays on their component while any does (ComponentPane
        // .KeepsWaitingCaptures).
        internal bool HoldsCaptures => !this.thisClosed && !this.thisLettingGo && !this.IsForCollection && this.WaitingTargets().Count > 0;

        // ###########################################################################################
        // Asked before the pane leaves their component: the window the person works in brought to the front, asking what its own close
        // asks - set them, throw them away, or keep them - and staying open whatever is answered. Asked once at a time.
        // ###########################################################################################
        internal void AskAboutWaitingCaptures()
        {
            Window over = this.thisRunWindow ?? (Window)this;
            over.Activate();

            if (!this.thisAskingNow && this.HoldsCaptures)
            {
                this.thisAskingNow = true;
                this.thisAsking = this.AskThenCloseAsync(over, close: null);
            }
        }

        // ###########################################################################################
        // Closing by hand - this page, or the virtual oscilloscope opened by itself (`closing`), or its owner closing (CRT quitting; the popup
        // the virtual oscilloscope stands over): with captures waiting, called off and asked first - over `askOver`, else `closing` - the
        // owner's close then made again, as nothing else of it ran. True when it was called off.
        // ###########################################################################################
        private bool AsksBeforeClosing(Window closing, WindowCloseReason reason, Window? askOver = null)
        {
            if (this.thisLettingGo || this.thisWaitingAnswered || this.thisClosed || this.IsForCollection || this.WaitingTargets().Count == 0)
            {
                return false;
            }

            Window asked = askOver ?? closing;
            asked.Activate();

            Window close = reason == WindowCloseReason.OwnerWindowClosing && closing.Owner is Window owner ? owner : closing;

            if (this.thisAskingNow)
            {
                // Asked already - the pane's question, which closes nothing: this close made once it is answered (code review,
                // 2026-12-11: it was called off for good, and CRT stayed open).
                this.thisCloseAfterAnswer ??= close;
            }
            else
            {
                this.thisAskingNow = true;
                this.thisAsking = this.AskThenCloseAsync(asked, close);
            }

            return true;
        }

        // ###########################################################################################
        // *** THE VIRTUAL OSCILLOSCOPE ALONE OVER A WINDOW WITH AN OWNER OF ITS OWN - the component info window over CRT's (a second code
        // review, 2026-12-11). *** Avalonia asks a window's children before the window itself, and tells a grandchild only that its owner
        // closes - so the virtual oscilloscope could not tell CRT quitting from the popup closed, and closed the popup alone once answered:
        // CRT stayed open. The popup's own Closing knows (its reason is CRT's when CRT closes it): asked there, over the virtual
        // oscilloscope, and CRT's window closed again once answered when it was CRT's close.
        // ###########################################################################################
        private bool IsAskedByWindowUnder(Window scope) => scope.Owner is Window { Owner: not null } over && ReferenceEquals(over, this.thisAloneOver);

        private void OnAloneOverClosing(object? sender, WindowClosingEventArgs e)
        {
            if (!e.Cancel && sender is Window over && this.thisRunWindow is { } scope && ReferenceEquals(scope.Owner, over) &&
                this.IsAskedByWindowUnder(scope) && this.AsksBeforeClosing(over, e.CloseReason, askOver: scope))
            {
                e.Cancel = true;
            }
        }

        // ###########################################################################################
        // Asked over `over`; answered with captures set or thrown away, `close` closed - or a close that came while it was asked - or, with
        // none, the window stays as it is. "Cancel" keeps everything open.
        // ###########################################################################################
        private async Task AskThenCloseAsync(Window over, Window? close)
        {
            try
            {
                // Asked once the close called off has ended - a window is never closed from inside its own Closing.
                await Task.Yield();

                // Asked by the pane with a capture still under way: said, as the question waits for it - a deep capture waiting for its
                // trigger can wait for ever, and the window came to the front asking nothing (code review loop, 2026-12-11).
                bool said = close is null && this.IsBusy;

                if (said)
                {
                    this.SayProblem(ComponentPaneWording.RunAskedWhenDone);
                }

                await this.NothingUnderWayAsync(closing: close is not null);

                if (said && this.ProblemText.Text == ComponentPaneWording.RunAskedWhenDone)
                {
                    this.SayProblem(null);
                }

                int count = this.WaitingTargets().Count;

                if (this.thisClosed)
                {
                    return;
                }

                if (count > 0)
                {
                    CapturesWaitingChoice choice = await this.AskAboutWaitingAsync(over, count);

                    if (choice == CapturesWaitingChoice.Cancel || this.thisClosed)
                    {
                        return;
                    }

                    // Nothing taken or put in while it was asked either.
                    await this.NothingUnderWayAsync(closing: false);

                    if (choice == CapturesWaitingChoice.ThrowAway)
                    {
                        this.ThrowAwayWaiting(forced: false);
                        this.OnPickedChanged();
                        this.ShowCurrent();
                    }
                    else if (!await this.SetAllWaitingAsync())
                    {
                        // One could not go in, why said - the window stays, with what still waits.
                        return;
                    }
                }

                if ((close ?? this.thisCloseAfterAnswer) is { } closing)
                {
                    this.thisWaitingAnswered = true;
                    closing.Close();
                }
            }
            catch (Exception ex)
            {
                // Nothing may leave it: a close awaits nothing.
                Logger.Critical($"Asking about the captures not set as baselines failed - [{ex}]");
            }
            finally
            {
                this.thisAskingNow = false;
                this.thisCloseAfterAnswer = null;

                // A round that waited under the question goes on - the probe seen in the air first, as a touch held meanwhile is no touch.
                if (this.thisRun is not null && !this.thisClosed)
                {
                    this.OnRunPinShown();
                }
            }
        }

        // ###########################################################################################
        // NOTHING GOING ON UNDER THE QUESTION (code review, 2026-12-11): what is still being taken, looked at or put in waited for - and
        // `closing`, a round stopped and a deep capture under way called off first, as closing does. A round going on waits meanwhile:
        // its probe is felt by nothing while a question is asked (OnRunReading).
        // ###########################################################################################
        private async Task NothingUnderWayAsync(bool closing)
        {
            if (closing)
            {
                this.StopRun(null);
                this.thisDeepCancel?.Cancel();
            }

            while ((this.IsBusy || !this.thisSetting.IsCompleted) && !this.thisClosed)
            {
                await Task.Delay(PauseBetweenReadings);
            }
        }

        private async Task<CapturesWaitingChoice> AskAboutWaitingAsync(Window over, int count)
        {
            if (this.AskAboutWaitingForTests is { } ask)
            {
                return await ask(count);
            }

            var question = new CapturesWaitingWindow();
            question.Initialize(count);

            return await question.ShowDialog<CapturesWaitingChoice?>(over) ?? CapturesWaitingChoice.Cancel;
        }
    }
}
