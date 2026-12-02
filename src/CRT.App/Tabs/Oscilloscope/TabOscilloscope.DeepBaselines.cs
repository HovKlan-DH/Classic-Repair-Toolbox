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
    //   - Offered only to the administrator for now (DeepCaptureTest.cs says why), and only for a model whose "Deep capture"
    //     values CRT can read.
    //   - A reading of the live screen writes nothing to the communication log - there are some eleven a second - and greys no
    //     button out; its first on a session sets the waveform reader (VirtualScopeReader.PrepareAsync), and EndLiveAsync puts
    //     that back.
    //   - A deep capture beeps as it triggers (hold the probe steady) and as the memory is full (the probe may be lifted) - the
    //     owner's two sounds, 2026-11-30.
    //   - A STEADY PIN THAT NEVER TRIGGERS - the oscilloscope running on its own, "AUTO", for NoTriggerFor, and its screen
    //     swinging less than SteadySwing from top to bottom: seven seconds of its memory hold nothing its screen does not, so
    //     its screen is kept (owner decision, 2026-12-01). One that pulses below the trigger level is captured as ever - and so
    //     is one waiting for its trigger ("WAIT") or stopped, as that shows an old screen.
    //   - A reading the scope leaves unanswered ends the session, as any command does, and holds automatic connecting back: a
    //     scope whose port has hung is not asked again and again.
    // ###########################################################################################
    public partial class TabOscilloscope
    {
        private static readonly TimeSpan LiveAnswerWithin = TimeSpan.FromSeconds(5);
        private static readonly TimeSpan NoTriggerFor = TimeSpan.FromSeconds(1);
        private static readonly TimeSpan NoTriggerLookEvery = TimeSpan.FromMilliseconds(50);

        private bool thisIsAdministrator;

        // The live screen's reader, the connection it is of, and what puts the waveform reader back.
        private VirtualScopeReader? thisLiveReader;
        private IScopeClient? thisLiveClient;
        private IReadOnlyList<string> thisLivePutBack = [];

        // Stands in for the sounds - a test hears nothing.
        internal Action<CaptureBeep>? BeepOverrideForTests { get; set; }

        DeepMemoryProfile? IBaselineScope.DeepCapture => this.DeepCaptureOffered();

        OscilloscopeEntry? IBaselineScope.Model => this.CreateOscilloscopeSelectionSnapshot().SelectedOscilloscope;

        private DeepMemoryProfile? DeepCaptureOffered() =>
            this.thisIsAdministrator && this.CreateOscilloscopeSelectionSnapshot().SelectedOscilloscope is { } model
                ? ScopeModelFields.DeepMemoryOf(model, out _)
                : null;

        void IBaselineScope.Beep(CaptureBeep beep) => this.Beep(beep);

        private void Beep(CaptureBeep beep)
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

        async Task IBaselineScope.EndLiveAsync()
        {
            await this.UseSessionAsync(
                async client =>
                {
                    if (ReferenceEquals(client, this.thisLiveClient))
                    {
                        using var within = new CancellationTokenSource(LiveAnswerWithin);

                        foreach (string command in this.thisLivePutBack)
                        {
                            await client.SendAsync(command, within.Token);
                        }
                    }

                    this.thisLiveClient = null;
                    this.thisLiveReader = null;
                    return string.Empty;
                },
                _ => { },
                CancellationToken.None);
        }

        async Task<DeepCaptureResult> IBaselineScope.CaptureDeepAsync(Action<DeepCaptureProgress> progress, CancellationToken cancellationToken)
        {
            ArgumentNullException.ThrowIfNull(progress);

            if (this.DeepCaptureOffered() is not { } profile || this.CreateOscilloscopeSelectionSnapshot().SelectedOscilloscope is not { } model)
            {
                return new DeepCaptureResult(null, VirtualScopeWording.DeepNotOffered);
            }

            string? problem = null;

            await Dispatcher.UIThread.InvokeAsync(() => this.SetOscilloscopeButtonsEnabled(false), DispatcherPriority.Background);

            try
            {
                DeepTrace? trace = await this.UseSessionAsync(
                    async client =>
                    {
                        VirtualScopeReader reader = await this.LiveReaderAsync(client);
                        VirtualScopeSettings settings;

                        using (var within = new CancellationTokenSource(LiveAnswerWithin))
                        {
                            settings = (await reader.ReadFrameAsync(readSettings: true, within.Token)).Settings;
                        }

                        if (settings.Channels.FirstOrDefault() is not { } channel)
                        {
                            problem = VirtualScopeWording.ChannelOff;
                            return null;
                        }

                        progress(new DeepCaptureProgress(DeepCaptureStage.Waiting));

                        if (await TabOscilloscope.NeverTriggersAsync(reader, cancellationToken) &&
                            await TabOscilloscope.SteadyScreenAsync(reader, profile) is { } screen)
                        {
                            progress(new DeepCaptureProgress(DeepCaptureStage.Steady));
                            this.Beep(CaptureBeep.Started);
                            this.AppendOutputLine("Info", "Nothing triggers on this pin, and it is steady - its screen is kept");
                            this.Beep(CaptureBeep.Done);
                            return screen;
                        }

                        this.AppendOutputLine("Debug", "---");
                        this.AppendOutputLine("Debug", $"Deep capture of {VirtualScopeWording.DepthText(profile.PinDepth)}:");

                        DeepTrace captured = await new DeepMemoryReader(client, profile, model.ForceTrigger).CaptureAsync(
                            profile.PinDepth, null, settings, channel, step => this.OnDeepProgress(step, progress), cancellationToken);

                        this.AppendOutputLine("Info", $"Deep capture read: {VirtualScopeWording.DeepReplayLine(captured)}");
                        return captured;
                    },
                    reason => problem = reason,
                    cancellationToken);

                // Session gone, with no more said of it.
                return new DeepCaptureResult(trace, trace is null && !cancellationToken.IsCancellationRequested ? problem ?? VirtualScopeWording.DeepNoSession : null);
            }
            finally
            {
                await Dispatcher.UIThread.InvokeAsync(() => this.SetOscilloscopeButtonsEnabled(true), DispatcherPriority.Background);
            }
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

        private void OnDeepProgress(DeepCaptureProgress step, Action<DeepCaptureProgress> progress)
        {
            if (step.Stage is DeepCaptureStage.Triggered or DeepCaptureStage.Full)
            {
                this.Beep(step.Stage == DeepCaptureStage.Triggered ? CaptureBeep.Started : CaptureBeep.Done);
            }

            progress(step);
        }

        // The live screen's reader on `client` - made, and the waveform reader set, as the session is new.
        private async Task<VirtualScopeReader> LiveReaderAsync(IScopeClient client)
        {
            if (this.thisLiveReader is { } made && ReferenceEquals(client, this.thisLiveClient))
            {
                return made;
            }

            var reader = new VirtualScopeReader(client);
            using var within = new CancellationTokenSource(LiveAnswerWithin);

            this.thisLivePutBack = await reader.PrepareAsync(within.Token);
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

                return selection.HasActiveEstablishedSession && this.thisConnectedScopeClient is { } client
                    ? await work(client).ConfigureAwait(false)
                    : null;
            }
            catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
            {
                return null;
            }
            catch (Exception ex)
            {
                string reason = ex is OperationCanceledException ? VirtualScopeWording.NoAnswerInTime : ex.Message;

                await this.HandleOscilloscopeSessionFailureCoreAsync(reason);
                this.HoldAutomaticConnectIf(hold: true);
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
