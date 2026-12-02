using System;
using System.Globalization;
using System.Threading;
using System.Threading.Tasks;

namespace Handlers.Oscilloscope
{
    // How far a deep capture is: waiting for the trigger, triggered and filling, full, or reading - or Steady, a pin that never
    // triggers, of which the screen's points are all there is to keep.
    public enum DeepCaptureStage
    {
        Waiting,
        Triggered,
        Full,
        Reading,
        Steady,
    }

    public sealed record DeepCaptureProgress(DeepCaptureStage Stage, long Read = 0, long Total = 0);

    // ###########################################################################################
    // ONE DEEP CAPTURE OF THE OSCILLOSCOPE'S MEMORY (owner request, 2026-11-30): the memory depth asked for,
    // one acquisition armed (":SINGle") - waiting, as the snapshots' capture does, for the probe: here the trigger alone, as
    // a single acquisition begins at nothing else - then, the scope stopped by itself with its memory full, the part asked
    // for read out in blocks (DeepMemoryPlan), as the DS2000 programming guide reads the internal memory: RAW mode, BYTE
    // format, :WAVeform:STARt and :WAVeform:STOP.
    //
    // Whatever happens - done, called off, failed - the oscilloscope is put back as it was found: the waveform reader to the
    // screen's points, the memory depth, the trigger's sweep and running again if it was - and returns only once it runs
    // (ScopePutBack). Channel 1 only.
    //
    // A single acquisition stops by itself once full. One filled between two looks shows as stopped at once: so a stop is
    // taken as the end only after the acquisition was seen armed or triggered, or after ArmGrace - a scope that stopped
    // straight away triggered straight away. Found RUNNING, a stop can only be the acquisition's own, and ArmGraceRunning is
    // enough (2026-12-02: every capture of a fast signal waited the whole second for nothing).
    //
    // A SIGNAL THAT NEVER CROSSES THE TRIGGER LEVEL - a pin sitting at one level, a probe on nothing - never fills the memory
    // by itself: given the model's "force trigger" command, it is sent once the acquisition has waited ForceAfter, and the
    // memory fills with what the pin does then (the deep capture plan, 2026-12-01). The block size and the screen are the
    // model's (DeepMemoryProfile).
    //
    // *** CALLED OFF ONLY BETWEEN TWO EXCHANGES (2026-12-02). *** A read given up halfway leaves the rest of its answer on the
    // connection, and everything asked after it gets the answer before: so a command, its answer and a block of points are
    // each seen through - within their own time - and a capture called off stops at the next.
    // ###########################################################################################
    public sealed class DeepMemoryReader
    {
        public static readonly TimeSpan PollEvery = TimeSpan.FromMilliseconds(50);
        public static readonly TimeSpan ArmGrace = TimeSpan.FromSeconds(1);
        public static readonly TimeSpan ArmGraceRunning = TimeSpan.FromSeconds(0.3);
        public static readonly TimeSpan ForceAfter = TimeSpan.FromSeconds(2);
        private static readonly TimeSpan AnswerWithin = TimeSpan.FromSeconds(10);
        private static readonly TimeSpan BlockWithin = TimeSpan.FromSeconds(60);

        private readonly IScopeClient thisScope;
        private readonly DeepMemoryProfile thisProfile;
        private readonly string? thisForceTrigger;
        private readonly Func<TimeSpan, CancellationToken, Task> thisPause;

        // `forceTrigger` the model's command, none without; `pause` is Task.Delay - a test's waits nothing.
        public DeepMemoryReader(
            IScopeClient scope,
            DeepMemoryProfile profile,
            string? forceTrigger = null,
            Func<TimeSpan, CancellationToken, Task>? pause = null)
        {
            this.thisScope = scope;
            this.thisProfile = profile;
            this.thisForceTrigger = string.IsNullOrWhiteSpace(forceTrigger) ? null : forceTrigger.Trim();
            this.thisPause = pause ?? Task.Delay;
        }

        public async Task<DeepTrace> CaptureAsync(
            long depth,
            long? aroundTrigger,
            VirtualScopeSettings settings,
            VirtualScopeChannelSettings channel,
            Action<DeepCaptureProgress> progress,
            CancellationToken cancellationToken)
        {
            string depthBefore = await this.Ask(":ACQuire:MDEPth?", cancellationToken);
            string sweepBefore = await this.Ask(":TRIGger:SWEep?", cancellationToken);
            string statusBefore = await this.Ask(":TRIGger:STATus?", cancellationToken);
            var readerBefore = new WaveformReaderState(
                await this.Ask(":WAVeform:SOURce?", cancellationToken),
                await this.Ask(":WAVeform:MODE?", cancellationToken),
                await this.Ask(":WAVeform:FORMat?", cancellationToken),
                await this.Ask(":WAVeform:STARt?", cancellationToken),
                await this.Ask(":WAVeform:STOP?", cancellationToken));
            string depthText = depth.ToString(CultureInfo.InvariantCulture);
            try
            {
                if (depthBefore != depthText)
                {
                    await this.Send(":ACQuire:MDEPth " + depthText, cancellationToken);
                }

                await this.Send(":SINGle", cancellationToken);
                progress(new DeepCaptureProgress(DeepCaptureStage.Waiting));
                await this.WaitForTheAcquisitionAsync(
                    string.Equals(statusBefore, "STOP", StringComparison.OrdinalIgnoreCase) ? ArmGrace : ArmGraceRunning, progress, cancellationToken);
                progress(new DeepCaptureProgress(DeepCaptureStage.Full));

                await this.Send(":WAVeform:SOURce CHANnel1", cancellationToken);
                await this.Send(":WAVeform:MODE RAW", cancellationToken);
                await this.Send(":WAVeform:FORMat BYTE", cancellationToken);
                string preambleAnswer = await this.Ask(":WAVeform:PREamble?", cancellationToken);
                WaveformPreamble memory = WaveformPreamble.TryParse(preambleAnswer)
                    ?? throw new InvalidOperationException($"The memory's scale could not be read: \"{preambleAnswer}\"");

                (long start, long count) = DeepMemoryPlan.Range(memory, aroundTrigger);
                var codes = new byte[count];
                long read = 0;
                progress(new DeepCaptureProgress(DeepCaptureStage.Reading, 0, count));
                foreach ((long blockStart, long blockCount) in DeepMemoryPlan.Blocks(start, count, this.thisProfile.PointsPerRead))
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    await this.Send($":WAVeform:STARt {blockStart}", cancellationToken);
                    await this.Send($":WAVeform:STOP {blockStart + blockCount - 1}", cancellationToken);
                    byte[] raw = await this.ReadBlock(cancellationToken);
                    if (!ScopePayloadParser.TryExtractBinaryPayload(raw, out byte[] points) || points.Length != blockCount)
                    {
                        throw new InvalidOperationException(
                            $"The memory from point {blockStart:N0} came back with {points.Length:N0} of its {blockCount:N0} points");
                    }

                    Buffer.BlockCopy(points, 0, codes, (int)read, points.Length);
                    read += points.Length;
                    progress(new DeepCaptureProgress(DeepCaptureStage.Reading, read, count));
                }

                WaveformPreamble part = memory with
                {
                    Points = (int)count,
                    XOrigin = memory.SecondsAt((int)(start - 1)),
                    XReference = 0,
                };
                return new DeepTrace(codes, part, settings, channel, memory.Points, this.thisProfile.ScreenDivisions);
            }
            finally
            {
                await this.PutBackAsync(depthBefore, depthText, sweepBefore, statusBefore, readerBefore);
            }
        }

        // ###########################################################################################
        // Until the single acquisition is done: "TD" triggered (filling), "WAIT"/"RUN"/"AUTO" armed, "STOP" done - once it
        // was seen armed or triggered, or after the grace given.
        // ###########################################################################################
        private async Task WaitForTheAcquisitionAsync(TimeSpan grace, Action<DeepCaptureProgress> progress, CancellationToken cancellationToken)
        {
            bool armed = false;
            bool triggered = false;
            bool forced = false;
            TimeSpan waited = TimeSpan.Zero;
            while (true)
            {
                await this.thisPause(PollEvery, cancellationToken);
                waited += PollEvery;
                if (!triggered && !forced && waited >= ForceAfter && this.thisForceTrigger is { } force)
                {
                    await this.Send(force, cancellationToken);
                    forced = true;
                }

                string status = (await this.Ask(":TRIGger:STATus?", cancellationToken)).ToUpperInvariant();
                if (status == "TD")
                {
                    armed = true;
                    if (!triggered)
                    {
                        triggered = true;
                        progress(new DeepCaptureProgress(DeepCaptureStage.Triggered));
                    }
                }
                else if (status == "STOP")
                {
                    if (armed || waited >= grace)
                    {
                        break;
                    }
                }
                else
                {
                    armed = true;

                    // Said to be triggered, and waiting after all: a DS2202A says "TD" for some 0.3 s after ":SINGle" with nothing
                    // to trigger on (measured 2026-12-02).
                    if (triggered)
                    {
                        triggered = false;
                        progress(new DeepCaptureProgress(DeepCaptureStage.Waiting));
                    }
                }
            }

            // Triggered and filled between two looks: it was triggered all the same.
            if (!triggered)
            {
                progress(new DeepCaptureProgress(DeepCaptureStage.Triggered));
            }
        }

        // The waveform reader as found: its channel, mode, format and read range.
        private sealed record WaveformReaderState(string Source, string Mode, string Format, string Start, string Stop);

        // ###########################################################################################
        // The oscilloscope as it was found - each step sent, waited for and checked (ScopePutBack), whatever came of the one
        // before. Three things measured on the DS2202A, none with an error said:
        //   - *** THE READ RANGE TOO *** (2026-11-30) - :WAVeform:STARt and :WAVeform:STOP count in the screen's points as
        //     well: left at the deep read's last block, 650,001 to 750,000, the screen's read gave 0 points and the live
        //     screen stayed empty;
        //   - *** THE DEPTH ONLY WHILE IT RUNS *** (2026-11-30) - set back while stopped, after the single acquisition, it
        //     kept 1.4M: so it runs first, has its depth set back, and is stopped again when it was found stopped;
        //   - *** NOT IN ONE BURST *** (2026-12-01) - sent all at once, the read range behind the mode change was lost and the
        //     scope said "STOP" when asked straight after ":RUN" - so each is waited for and read back, and running again too;
        //   - *** THE RANGE WHILE STILL IN RAW *** (2026-12-01) - back in the screen's mode first, the DS2202A refused the
        //     screen's range, 1 to 1,400, one run of five - start and stop each twice, kept at the memory's 20,001 to 120,000 -
        //     while the memory's own mode, which every block of the read set a range in, takes any range within the memory. So
        //     the range goes back in RAW and the mode after it - and should the mode change not keep it, in RAW once more.
        // ###########################################################################################
        private async Task PutBackAsync(
            string depthBefore, string depthAsked, string sweepBefore, string statusBefore, WaveformReaderState readerBefore)
        {
            using var within = new CancellationTokenSource(ScopePutBack.Within);
            bool depthChanged = depthBefore != depthAsked;
            bool wasRunning = !string.Equals(statusBefore, "STOP", StringComparison.OrdinalIgnoreCase);
            string rangeStart = ":WAVeform:STARt " + readerBefore.Start;
            string rangeStop = ":WAVeform:STOP " + readerBefore.Stop;
            string modeFound = ":WAVeform:MODE " + readerBefore.Mode;
            try
            {
                await ScopePutBack.SendAsync(this.thisScope, [":WAVeform:SOURce " + readerBefore.Source], within.Token);
                await ScopePutBack.RangeAsync(this.thisScope, rangeStart, rangeStop, within.Token);
                await ScopePutBack.SendAsync(this.thisScope, [modeFound], within.Token);
                if (!await ScopePutBack.HoldsAsync(this.thisScope, rangeStart, within.Token)
                    || !await ScopePutBack.HoldsAsync(this.thisScope, rangeStop, within.Token))
                {
                    await ScopePutBack.SendAsync(this.thisScope, [":WAVeform:MODE RAW"], within.Token);
                    await ScopePutBack.RangeAsync(this.thisScope, rangeStart, rangeStop, within.Token);
                    await ScopePutBack.SendAsync(this.thisScope, [modeFound], within.Token);
                }

                await ScopePutBack.SendAsync(
                    this.thisScope,
                    [
                        ":WAVeform:FORMat " + readerBefore.Format,
                        ":TRIGger:SWEep " + sweepBefore,
                        wasRunning || depthChanged ? ScopePutBack.Run : string.Empty,
                        depthChanged ? ":ACQuire:MDEPth " + depthBefore : string.Empty,
                        !wasRunning && depthChanged ? ":STOP" : string.Empty,
                    ],
                    within.Token);
                if (wasRunning)
                {
                    await ScopePutBack.RunningAgainAsync(this.thisScope, this.thisPause, within.Token);
                }
            }
            catch (Exception)
            {
                // Out of time, or the scope gone - whoever asks next hears of it; a snapshot says what did not go back.
            }
        }

        private async Task Send(string command, CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            using var within = new CancellationTokenSource(AnswerWithin);
            await this.thisScope.SendAsync(command, within.Token);
        }

        private async Task<string> Ask(string query, CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            using var within = new CancellationTokenSource(AnswerWithin);
            return (await this.thisScope.QueryLineAsync(query, within.Token)).Trim();
        }

        private async Task<byte[]> ReadBlock(CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            using var within = new CancellationTokenSource(BlockWithin);
            return await this.thisScope.QueryBinaryBlockAsync(":WAVeform:DATA?", within.Token);
        }
    }
}
