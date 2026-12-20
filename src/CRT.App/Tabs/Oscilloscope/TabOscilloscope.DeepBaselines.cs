using Avalonia.Threading;
using Handlers.DataHandling;
using Handlers.Oscilloscope;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace CRT
{
    // ###########################################################################################
    // TabOscilloscope.DeepBaselines.cs - THE OSCILLOSCOPE'S LIVE SCREEN AND ITS DEEP MEMORY for "Capture from oscilloscope
    // pin-by-pin" (IBaselineScope; the deep capture plan, phase 3, 2026-12-02): both over the tab's ONE session, in turn with
    // everything else it sends (thisOscilloscopeSessionSemaphore) - never on a connection of their own, as a second one knocked
    // a DS2202A off the network.
    //
    //   - Offered for a model whose "Deep capture" values CRT can read.
    //   - A reading of the live screen writes nothing to the communication log - there are some eleven a second - and greys no
    //     button out; its first on a session sets the waveform reader (VirtualScopeReader.PrepareAsync), and EndLiveAsync puts
    //     that back.
    //   - A CAPTURE OF AN AUTOMATIC RUN (DeepCaptureInRun) is given as soon as it is read, the oscilloscope going back to its live
    //     screen meanwhile, in the same turn - what is asked of it next waits for that. Its depth goes back as the run ends.
    //   - A STEADY PIN THAT NEVER TRIGGERS - the oscilloscope running on its own, "AUTO", for NoTriggerFor, and its screen
    //     swinging less than SteadySwing from top to bottom: seven seconds of its memory hold nothing its screen does not, so
    //     its screen is kept (owner decision, 2026-12-01). One that pulses below the trigger level is captured as ever - and so
    //     is one waiting for its trigger ("WAIT") or stopped, as that shows an old screen. NOT IN A ROUND GOING BY THE PROBE ALONE
    //     (DeepCaptureInRun.KeepsSteadyScreen; owner report, 2026-12-10): there every pin is captured from its memory, in full detail -
    //     but where the model has no "Force trigger", which alone ends the wait of a pin that never triggers.
    //   - A reading the scope leaves unanswered ends the session, as any command does - and automatic connecting brings it back,
    //     as after any command (owner report, 2026-12-04: the first reading after minutes with nothing sent went unanswered, and
    //     holding automatic connecting back left the oscilloscope "not connected" until "Connect to oscilloscope" was pressed,
    //     which connected at once). Only "Try it" holds it, as connecting would send the command it tried again and again.
    // ###########################################################################################
    public partial class TabOscilloscope
    {
        private static readonly TimeSpan LiveAnswerWithin = TimeSpan.FromSeconds(5);
        private static readonly TimeSpan NoTriggerFor = TimeSpan.FromSeconds(0.6);
        private static readonly TimeSpan NoTriggerLookEvery = TimeSpan.FromMilliseconds(50);

        // The live screen's reader and the connection it is of.
        private VirtualScopeReader? thisLiveReader;
        private IScopeClient? thisLiveClient;

        // ### What puts the oscilloscope back as the live screen FIRST found it - null with nothing to put back. Kept over a session dropped
        // and opened again until it has gone back (code review, 2026-12-20): what the second session finds is what CRT set on the first,
        // and a MXO 4, whose record is kept short while its screen is read, was left at those 10,000 points.
        private IReadOnlyList<ScopeSetting>? thisLivePutBack;

        // The oscilloscope's frequency counter - asked no more once it did not answer, until another oscilloscope is picked.
        private ScopeCounter thisCounter = new();

        // The automatic run's, and the connection it is of.
        private DeepMemoryRun thisDeepRun = new();
        private IScopeClient? thisDeepRunClient;

        // What the run's first capture went by - its end puts the oscilloscope back by it, whatever the model says by then.
        private (DeepMemoryProfile Profile, ScopeCommands Commands)? thisDeepRunWith;

        // Stand in for the sounds and the voice - a test hears nothing.
        internal Action<CaptureBeep>? BeepOverrideForTests { get; set; }

        internal Action<CaptureSaying>? SayOverrideForTests { get; set; }

        DeepMemoryProfile? IBaselineScope.DeepCapture => this.DeepCaptureOffered();

        OscilloscopeEntry? IBaselineScope.Model => this.CreateOscilloscopeSelectionSnapshot().SelectedOscilloscope;

        // ###########################################################################################
        // A DEEP CAPTURE IS OFFERED ONLY ONCE "TEST DEEP CAPTURE" HAS PASSED ON THE MODEL AS IT IS NOW (owner request, 2026-12-05: "that
        // should be mandatory to pass, before "Deep capture" can be run"): what it measured - the divisions across and the read speed -
        // with the model's values (DeepCaptureTestPass).
        // ###########################################################################################
        private DeepMemoryProfile? DeepCaptureOffered() =>
            this.CreateOscilloscopeSelectionSnapshot().SelectedOscilloscope is { } model && TabOscilloscope.MeasuredOn(model) is { } measured
                ? ScopeModelFields.DeepMemoryOf(model, measured, out _)
                : null;

        // What "Test deep capture" measured on `model` on this computer - null unless it passed on the model as it is now.
        internal static DeepCaptureMeasured? MeasuredOn(OscilloscopeEntry model) =>
            model.Row is { } row ? UserSettings.DeepCaptureTestPassed(model.Brand, model.SeriesOrModel)?.MeasuredFor(row) : null;

        void IBaselineScope.Beep(CaptureBeep beep)
        {
            if (this.BeepOverrideForTests is { } hear)
            {
                hear(beep);
            }
            else
            {
                CaptureBeeps.Sound(beep);
            }
        }

        void IBaselineScope.Say(CaptureSaying saying)
        {
            if (this.SayOverrideForTests is { } hear)
            {
                hear(saying);
            }
            else
            {
                CaptureVoice.Say(saying);
            }
        }

        Task<LiveReading?> IBaselineScope.ReadLiveAsync(bool readSettings, bool readStatus, CancellationToken cancellationToken) =>
            this.UseSessionAsync(
                async client =>
                {
                    VirtualScopeReader reader = await this.LiveReaderAsync(client);
                    using var within = new CancellationTokenSource(LiveAnswerWithin);
                    VirtualScopeFrame frame = await reader.ReadFrameAsync(readSettings, within.Token);
                    return new LiveReading(frame, readStatus ? await reader.ReadTriggerStatusAsync(within.Token) : string.Empty);
                },
                _ => { },
                cancellationToken);

        // ###########################################################################################
        // Steps of the 0 V position, in turn with all else and gathered while one is under way: a marker dragged asks for many. On the
        // UI thread, as is every step between two awaits - so none is added after the last was taken and before the task is done.
        // ###########################################################################################
        void IBaselineScope.StepZero(int steps)
        {
            this.thisZeroSteps += steps;

            if (this.thisZeroMoving.IsCompleted)
            {
                this.thisZeroMoving = this.MoveZeroAsync();
            }
        }

        void IBaselineScope.SetZero(double volts)
        {
            this.thisZeroWanted = volts;
            this.thisZeroSteps = 0;

            if (this.thisZeroMoving.IsCompleted)
            {
                this.thisZeroMoving = this.MoveZeroAsync();
            }
        }

        private int thisZeroSteps;
        private double? thisZeroWanted;
        private Task thisZeroMoving = Task.CompletedTask;

        internal Task ZeroMovingForTests => this.thisZeroMoving;

        private async Task MoveZeroAsync()
        {
            while (this.thisZeroWanted is not null || this.thisZeroSteps != 0)
            {
                // A position set first, the steps after it from there.
                double? wanted = this.thisZeroWanted;
                int steps = wanted is null ? this.thisZeroSteps : 0;
                this.thisZeroWanted = null;
                this.thisZeroSteps -= steps;

                await this.UseSessionAsync(
                    async client =>
                    {
                        using var within = new CancellationTokenSource(LiveAnswerWithin);
                        var reader = new VirtualScopeReader(client, this.Commands());

                        if (wanted is double volts)
                        {
                            await reader.SetZeroAsync(volts, within.Token);
                        }
                        else
                        {
                            await reader.MoveZeroAsync(steps, within.Token);
                        }

                        return string.Empty;
                    },
                    _ => { },
                    CancellationToken.None);
            }
        }

        // ###########################################################################################
        // What it triggers on, set in turn with all else - the latest asked for, as a step of the level may come many times a second (owner
        // request, 2026-12-04; VirtualScopeReader.SetTriggerAsync).
        // ###########################################################################################
        void IBaselineScope.SetTrigger(string edge, PulseTrigger? pulse, double? level)
        {
            this.thisTriggerWanted = (edge, pulse, level);

            if (this.thisTriggerSetting.IsCompleted)
            {
                this.thisTriggerSetting = this.SetTriggerAsync();
            }
        }

        private (string Edge, PulseTrigger? Pulse, double? Level)? thisTriggerWanted;
        private Task thisTriggerSetting = Task.CompletedTask;

        internal Task TriggerSettingForTests => this.thisTriggerSetting;

        private async Task SetTriggerAsync()
        {
            while (this.thisTriggerWanted is { } wanted)
            {
                this.thisTriggerWanted = null;

                await this.UseSessionAsync(
                    async client =>
                    {
                        using var within = new CancellationTokenSource(LiveAnswerWithin);
                        if (await new VirtualScopeReader(client, this.Commands()).SetTriggerAsync(wanted.Edge, wanted.Pulse, wanted.Level, within.Token))
                        {
                            // ### What the keys step the edge's level from (code review, 2026-12-07; TabOscilloscope.Keyboard.cs): an edge's
                            // level as sent with it, and with a pulse - whose level is its own - read from the oscilloscope at the next step.
                            // Left as it was, a pulse's level moved and "Rising" picked with it, the next Up stepped from the old level and
                            // the trigger jumped back. On the session, as the steps set it.
                            if (wanted.Pulse is not null)
                            {
                                this.thisLastTriggerLevelVolts = null;
                            }
                            else if (wanted.Level is double volts)
                            {
                                this.thisLastTriggerLevelVolts = volts;
                            }
                        }

                        return string.Empty;
                    },
                    _ => { },
                    CancellationToken.None);
            }
        }

        async Task IBaselineScope.EndLiveAsync()
        {
            await this.UseSessionAsync(
                async client =>
                {
                    if (this.thisLivePutBack is { } putBack)
                    {
                        using var within = new CancellationTokenSource(LiveAnswerWithin);

                        foreach (ScopeSetting setting in putBack)
                        {
                            foreach (string command in ScopeFormatting.SplitCommands(setting.Command))
                            {
                                await client.SendAsync(command, within.Token);
                            }
                        }

                        this.thisLivePutBack = null;
                    }

                    this.thisLiveClient = null;
                    this.thisLiveReader = null;
                    return string.Empty;
                },
                _ => { },
                CancellationToken.None);
        }

        async Task<DeepCaptureResult> IBaselineScope.CaptureDeepAsync(
            Action<DeepCaptureProgress> progress, DeepCaptureInRun? inRun, CancellationToken cancellationToken)
        {
            ArgumentNullException.ThrowIfNull(progress);

            if (this.DeepCaptureOffered() is not { } profile || this.CreateOscilloscopeSelectionSnapshot().SelectedOscilloscope is not { } model)
            {
                return new DeepCaptureResult(null, VirtualScopeWording.DeepNotOffered);
            }

            ScopeCommands commands = ScopeCommands.Of(model);

            // Set on the pool, read once the work that sets it is over.
            string? problem = null;
            bool hasSlipped = false;
            var read = new TaskCompletionSource<DeepTrace>(TaskCreationOptions.RunContinuationsAsynchronously);

            // ### Called off by the caller, or by CRT going (code review, 2026-12-07; PutBackDeepRunAsync) - let go of once the capture
            // is over, which may be after this returns: a capture of a round is handed on as soon as it is read.
            var calledOff = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken, this.thisLeaving.Token);
            CancellationToken calledOffToken = calledOff.Token;

            await Dispatcher.UIThread.InvokeAsync(() => this.SetOscilloscopeButtonsEnabled(false), DispatcherPriority.Background);

            Task<DeepTrace?> capturing = CaptureAsync();

            if (await Task.WhenAny((Task)read.Task, capturing) == read.Task)
            {
                return new DeepCaptureResult(await read.Task, null);
            }

            DeepTrace? trace = await capturing;

            // Session gone, with no more said of it.
            return new DeepCaptureResult(
                trace,
                trace is null && !hasSlipped && !calledOffToken.IsCancellationRequested ? problem ?? VirtualScopeWording.DeepNoSession : null,
                hasSlipped);

            async Task<DeepTrace?> CaptureAsync()
            {
                try
                {
                    Task<DeepTrace?> onSession = this.UseSessionAsync(
                    async client =>
                    {
                        VirtualScopeReader reader = await this.LiveReaderAsync(client);
                        VirtualScopeSettings settings;

                        if (inRun?.Settings is { } known)
                        {
                            settings = known;
                        }
                        else
                        {
                            using var within = new CancellationTokenSource(LiveAnswerWithin);
                            settings = (await reader.ReadFrameAsync(readSettings: true, within.Token)).Settings;
                        }

                        if (settings.Channels.FirstOrDefault() is not { } channel)
                        {
                            problem = VirtualScopeWording.ChannelOff;
                            return null;
                        }

                        progress(new DeepCaptureProgress(DeepCaptureStage.Waiting));

                        // A round that captures every pin from its memory still keeps the screen of a model with no "Force trigger":
                        // nothing would end the wait for a pin that never triggers (code review, 2026-12-11: the round stood still on GND).
                        if ((inRun?.KeepsSteadyScreen != false || !commands.Has(ScopeCommand.ForceTrigger)) &&
                            await TabOscilloscope.NeverTriggersAsync(reader, calledOffToken) &&
                            await TabOscilloscope.SteadyScreenAsync(reader, profile) is { } screen)
                        {
                            if (inRun?.IsGood(screen) == false)
                            {
                                hasSlipped = true;
                                return null;
                            }

                            progress(new DeepCaptureProgress(DeepCaptureStage.Steady));
                            this.AppendOutputLine("Info", "Nothing triggers on this pin, and it is steady - its screen is kept");
                            return screen;
                        }

                        this.AppendOutputLine("Debug", "---");
                        this.AppendOutputLine("Debug", $"Deep capture of {VirtualScopeWording.DepthText(profile.PinDepth)}:");

                        var deep = new DeepMemoryReader(client, profile, commands, counter: this.thisCounter, said: this.SayPutBack);
                        DeepTrace? captured;

                        if (inRun is null)
                        {
                            captured = await deep.CaptureAsync(profile.PinDepth, null, settings, channel, progress, calledOffToken);
                        }
                        else
                        {
                            // A session opened anew in the middle of it: what it found at first stays what is put back.
                            this.thisDeepRun.IsOnNewSession |= this.thisDeepRunClient is not null && !ReferenceEquals(this.thisDeepRunClient, client);
                            this.thisDeepRunClient = client;
                            this.thisDeepRunWith ??= (profile, commands);

                            try
                            {
                                captured = await deep.CaptureInRunAsync(
                                    this.thisDeepRun, profile.PinDepth, settings, channel, inRun.IsGood, trace => read.TrySetResult(trace), progress, calledOffToken);
                            }
                            finally
                            {
                                // The record is the run's from here on.
                                this.ForgetThinnedScreen(commands);
                            }

                            hasSlipped = captured is null;
                        }

                        this.AppendOutputLine("Info", captured is null
                            ? "The probe slipped off the pin"
                            : $"Deep capture read: {VirtualScopeWording.DeepReplayLine(captured)}");
                        return captured;
                    },
                    reason => problem = reason,
                    calledOffToken);

                    // What holds the oscilloscope, which CRT going waits for (HoldsDeepRun) - noted on the UI thread, before any await here.
                    this.thisDeepCapturing = this.thisDeepCapturing.IsCompleted ? onSession : Task.WhenAll(this.thisDeepCapturing, onSession);
                    return await onSession;
                }
                finally
                {
                    calledOff.Dispose();
                    await Dispatcher.UIThread.InvokeAsync(() => this.SetOscilloscopeButtonsEnabled(true), DispatcherPriority.Background);
                }
            }
        }

        // ###########################################################################################
        // Going round the pins over: the oscilloscope put back as the first capture found it (DeepMemoryReader.EndRunAsync) - the task kept,
        // so that CRT going waits for it (PutBackDeepRunAsync).
        //
        // *** BY THE PROFILE AND COMMANDS THE RUN CAPTURED WITH (code review, 2026-12-07). *** It asked whether a deep capture is still
        // offered, and put nothing back when not: a value of the model changed in "Edit my model" during the run - so that "Test deep
        // capture" no longer counts - left the oscilloscope at the run's depth, and the run forgotten.
        // ###########################################################################################
        Task IBaselineScope.EndDeepRunAsync()
        {
            this.thisDeepRunEnding = this.EndDeepRunAsync();
            return this.thisDeepRunEnding;
        }

        private async Task EndDeepRunAsync()
        {
            await this.UseSessionAsync(
                async client =>
                {
                    if (this.thisDeepRunClient is not null && this.thisDeepRunWith is { } with)
                    {
                        await new DeepMemoryReader(client, with.Profile, with.Commands, said: this.SayPutBack).EndRunAsync(this.thisDeepRun);
                        this.ForgetThinnedScreen(with.Commands);
                    }

                    this.ForgetDeepRun();
                    return string.Empty;
                },
                _ => { },
                CancellationToken.None);
        }

        // The put-back of the last round of deep captures, under way or done.
        private Task thisDeepRunEnding = Task.CompletedTask;

        // How long CRT going waits for it - some three times the DS2202A's longest measured.
        private static readonly TimeSpan PutBackOnLeavingWithin = TimeSpan.FromSeconds(15);

        // ###########################################################################################
        // ### A SINGLE DEEP CAPTURE AND "TEST DEEP CAPTURE" TOO (code review, 2026-12-07). Each sets the memory depth and stops the
        // oscilloscope, and puts it back only in its own finally - and this knew only a round: quitting or an update's restart in the
        // middle of one's eight seconds waited for nothing, and the DS2202A was left deep and stopped. The captures under way, and
        // what calls them and the test off as CRT goes (thisDeepTestRun is the test's).
        // ###########################################################################################
        private Task thisDeepCapturing = Task.CompletedTask;
        private CancellationTokenSource thisLeaving = new();

        // Whether a round of deep captures holds the oscilloscope otherwise than it was found, or is putting it back - or a single
        // deep capture or "Test deep capture" is under way.
        internal bool HoldsDeepRun =>
            this.thisDeepRun.Found is not null ||
            !this.thisDeepRunEnding.IsCompleted ||
            !this.thisDeepCapturing.IsCompleted ||
            !this.thisDeepTestRun.IsCompleted;

        // ###########################################################################################
        // *** BEFORE CRT GOES - QUITTING, OR AN UPDATE'S RESTART - A ROUND OF DEEP CAPTURES PUTS THE OSCILLOSCOPE BACK (2026-12-06). ***
        // Its put-back was started as the capture window closed and nothing waited for it: CRT's process ended first, and the owner's
        // DS2202A was left at a memory depth of 1.4M, its screen ghosting. Its round ended if it still holds one, then waited for - at
        // most PutBackOnLeavingWithin, so an oscilloscope gone keeps nobody waiting for long.
        //
        // ### A single deep capture and "Test deep capture" under way are called off and waited for with it (code review, 2026-12-07):
        // each stops at its next exchange, its finally putting the oscilloscope back. What comes after - CRT staying, as after an
        // update's restart that failed - is called off by nothing.
        // ###########################################################################################
        internal async Task PutBackDeepRunAsync()
        {
            TabOscilloscope.CallOff(this.thisLeaving);
            this.thisLeaving = new CancellationTokenSource();

            if (this.thisDeepRun.Found is not null && this.thisDeepRunEnding.IsCompleted)
            {
                this.thisDeepRunEnding = this.EndDeepRunAsync();
            }

            await Task.WhenAny(
                Task.WhenAll(this.thisDeepRunEnding, this.thisDeepCapturing, this.thisDeepTestRun),
                Task.Delay(PutBackOnLeavingWithin));
        }

        // ###########################################################################################
        // The captures under way called off AT ONCE - each capture's own token, linked to `leaving`, cancelled before this returns, so
        // none reads another block of the memory once CRT has begun to go (flake hunt, 2026-12-08: with CancelAsync the linked tokens
        // were cancelled later, on the pool, and a capture let go of in that moment read the rest of the memory and came back whole).
        // Synchronous on purpose, so not in an async method.
        // ###########################################################################################
        private static void CallOff(CancellationTokenSource leaving)
        {
            using (leaving)
            {
                leaving.Cancel();
            }
        }

        // What a deep capture found the oscilloscope as, and whether it went back so - in the output, as every exchange is.
        private void SayPutBack(string line) => this.AppendOutputLine("Info", line);

        // Put back, or another oscilloscope picked: what the run found is not that one's.
        private void ForgetDeepRun()
        {
            this.thisDeepRunClient = null;
            this.thisDeepRunWith = null;
            this.thisDeepRun = new DeepMemoryRun();
        }

        // The record is of another length now: a live screen that is the record thinned is asked for its scale anew.
        private void ForgetThinnedScreen(ScopeCommands commands)
        {
            if (commands.Family.ScreenIsThinnedRecord)
            {
                this.thisLiveReader?.ForgetSettings();
            }
        }

        // Another oscilloscope picked.
        private void ForgetOscilloscope()
        {
            this.ForgetDeepRun();
            this.thisLivePutBack = null;
            this.thisCounter = new ScopeCounter();
        }

        // Whether the oscilloscope runs on its own the whole of NoTriggerFor - nothing crossing its trigger level.
        private static async Task<bool> NeverTriggersAsync(VirtualScopeReader reader, CancellationToken cancellationToken)
        {
            for (TimeSpan waited = TimeSpan.Zero; waited < NoTriggerFor; waited += NoTriggerLookEvery)
            {
                cancellationToken.ThrowIfCancellationRequested();

                using (var within = new CancellationTokenSource(LiveAnswerWithin))
                {
                    if (!string.Equals(await reader.ReadTriggerStatusAsync(within.Token), "AUTO", StringComparison.OrdinalIgnoreCase))
                    {
                        return false;
                    }
                }

                await Task.Delay(NoTriggerLookEvery, cancellationToken);
            }

            return true;
        }

        // The screen as it is now - null when it is not steady, or there is nothing on it.
        private static async Task<DeepTrace?> SteadyScreenAsync(VirtualScopeReader reader, DeepMemoryProfile profile)
        {
            using var within = new CancellationTokenSource(LiveAnswerWithin);
            VirtualScopeFrame frame = await reader.ReadFrameAsync(readSettings: true, within.Token);

            return frame.Channels.FirstOrDefault() is { Codes.Length: > 1 } channel &&
                   TraceMeasurements.Of(channel.Volts, channel.Settings.Preamble.XIncrement)?.PeakToPeak < TraceMeasurements.SteadySwing
                ? DeepTrace.OfScreen(frame, channel, profile.ScreenDivisions)
                : null;
        }

        // The commands of the model shown (owner request, 2026-12-04: "do not use any builtin commands") - none with no model.
        private ScopeCommands Commands() => ScopeCommands.Of(this.GetSelectedOscilloscope() ?? new OscilloscopeEntry());

        // The live screen's reader on `client` - made, and the waveform reader set, as the session is new.
        private async Task<VirtualScopeReader> LiveReaderAsync(IScopeClient client)
        {
            if (this.thisLiveReader is { } made && ReferenceEquals(client, this.thisLiveClient))
            {
                return made;
            }

            var reader = new VirtualScopeReader(
                client, this.Commands(), this.thisCounter, this.DeepCaptureOffered()?.DivisionsDown ?? Handlers.Geometry.VirtualScopeGeometry.VerticalDivisions);
            using var within = new CancellationTokenSource(LiveAnswerWithin);

            IReadOnlyList<ScopeSetting> found = await reader.PrepareAsync(within.Token);
            this.thisLivePutBack ??= found;
            this.thisLiveClient = client;
            this.thisLiveReader = reader;
            return reader;
        }

        // ###########################################################################################
        // `work` on the session there is, in turn with everything else the tab sends - nothing greyed out and nothing logged.
        // Null with no session, called off while it waited for its turn, or failed: what went wrong ends the session, as it
        // does for every command, and is said to `failed`.
        // ###########################################################################################
        private async Task<T?> UseSessionAsync<T>(Func<IScopeClient, Task<T?>> work, Action<string> failed, CancellationToken cancellationToken)
            where T : class
        {
            OscilloscopeSelectionSnapshot selection = this.CreateOscilloscopeSelectionSnapshot();

            if (!this.TryValidateOscilloscopeSelectionSnapshot(selection, writeWarnings: false))
            {
                return null;
            }

            bool entered = false;

            try
            {
                await this.thisOscilloscopeSessionSemaphore.WaitAsync(cancellationToken).ConfigureAwait(false);
                entered = true;

                if (!selection.HasActiveEstablishedSession || this.thisConnectedScopeClient is not { } client)
                {
                    return null;
                }

                T? done = await work(client).ConfigureAwait(false);
                this.NoteScopeAnswered();
                return done;
            }
            catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
            {
                return null;
            }
            catch (Exception ex)
            {
                string reason = ex is OperationCanceledException ? VirtualScopeWording.NoAnswerInTime : ex.Message;

                await this.HandleOscilloscopeSessionFailureCoreAsync(reason);
                failed(reason);
                return null;
            }
            finally
            {
                if (entered)
                {
                    this.thisOscilloscopeSessionSemaphore.Release();
                }
            }
        }
    }
}
