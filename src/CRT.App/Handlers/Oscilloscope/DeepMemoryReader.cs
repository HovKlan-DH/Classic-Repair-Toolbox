using Handlers.DataHandling;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Threading;
using System.Threading.Tasks;

namespace Handlers.Oscilloscope
{
    // How far a deep capture is: waiting for the trigger, triggered and filling, full - and, in an automatic run, found to be of the
    // pin - or reading; or Steady, a pin that never triggers, of which the screen's points are all there is to keep.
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
    // What an automatic run keeps from one capture to the next (owner request, 2026-12-02: "can this be faster, so I can finish the
    // full capture of the IC faster?"): how the oscilloscope was found, before the first - put back as the run ends (EndRunAsync),
    // and only its live screen in between.
    // ###########################################################################################
    public sealed class DeepMemoryRun
    {
        internal DeepMemoryFound? Found { get; set; }

        // On a session opened anew since: the depth is set again by the next capture, as the oscilloscope may have been switched off.
        internal bool IsOnNewSession { get; set; }
    }

    // An oscilloscope as it was found: its depth, sweep and trigger status, and its waveform reader's channel, mode, format and range -
    // and the depth it was given.
    internal sealed record DeepMemoryFound(
        string Depth, string DepthGiven, string Sweep, string Status, string Source, string Mode, string Format, string Start, string Stop)
    {
        public bool WasRunning => !string.Equals(this.Status, "STOP", StringComparison.OrdinalIgnoreCase);

        // As said in the "Oscilloscope" tab's output: what a capture puts back once it is done.
        public string Said =>
            $"memory depth {this.Depth}, trigger sweep {this.Sweep}, {(this.WasRunning ? "running" : "stopped")}, waveform reader " +
            $"{this.Source} {this.Mode} {this.Format} points {this.Start} to {this.Stop}";

        // ###########################################################################################
        // What `now` - the oscilloscope read again after it was put back - has otherwise than it was found, each "memory depth 1400000 (was
        // 56000000)"; none when it is as found. Its words compared as the oscilloscope says them, capitals aside - its depth as its model's
        // family judges it (ScopeCommands.IsDepthBack); running or not by its trigger status, which says more than whether it runs.
        // ###########################################################################################
        public IReadOnlyList<string> NotAsFound(DeepMemoryFound now, ScopeCommands commands)
        {
            ArgumentNullException.ThrowIfNull(now);

            var differs = new List<string>();

            void Compare(string name, string was, string isNow)
            {
                if (!string.Equals(was.Trim(), isNow.Trim(), StringComparison.OrdinalIgnoreCase))
                {
                    differs.Add($"{name} {isNow.Trim()} (was {was.Trim()})");
                }
            }

            if (this.DepthDiffers(now, commands))
            {
                differs.Add($"memory depth {now.Depth.Trim()} (was {this.Depth.Trim()})");
            }

            Compare("trigger sweep", this.Sweep, now.Sweep);

            if (this.WasRunning != now.WasRunning)
            {
                differs.Add(now.WasRunning ? "running (was stopped)" : "stopped (was running)");
            }

            Compare("waveform source", this.Source, now.Source);
            Compare("waveform mode", this.Mode, now.Mode);
            Compare("waveform format", this.Format, now.Format);
            Compare("first point", this.Start, now.Start);
            Compare("last point", this.Stop, now.Stop);
            return differs;
        }

        // Whether `now` has another memory depth than it was found with.
        public bool DepthDiffers(DeepMemoryFound now, ScopeCommands commands)
        {
            ArgumentNullException.ThrowIfNull(now);
            ArgumentNullException.ThrowIfNull(commands);

            return !commands.IsDepthBack(this.Depth, this.DepthGiven, now.Depth);
        }
    }

    // ###########################################################################################
    // ONE DEEP CAPTURE OF THE OSCILLOSCOPE'S MEMORY (owner request, 2026-11-30): the memory depth asked for,
    // one acquisition armed ("Single") - waiting, as the snapshots' capture does, for the probe: here the trigger alone, as
    // a single acquisition begins at nothing else - then, the scope stopped by itself with its memory full, the part asked
    // for read out in blocks (DeepMemoryPlan), as the DS2000 programming guide reads the internal memory: RAW mode, BYTE
    // format, :WAVeform:STARt and :WAVeform:STOP. EVERY COMMAND IS THE MODEL'S (ScopeCommands; owner request, 2026-12-04: "do not
    // use any builtin commands") - its answers read as Rigol's.
    //
    // Whatever happens - done, called off, failed - the oscilloscope is put back as it was found: the waveform reader to the
    // screen's points, the memory depth, the trigger's sweep and running again if it was - and returns only once it runs
    // (ScopePutBack). Channel 1 only.
    //
    // A single acquisition stops by itself once full. One filled between two looks shows as stopped at once: so a stop is
    // taken as the end only after the acquisition was seen armed or triggered, or after ArmGrace - a scope that stopped
    // straight away triggered straight away. Found RUNNING, a stop can only be the acquisition's own: the DS2202A answers the
    // first look after ":SINGle" only once it has armed, some 0.15 s later, and ArmGraceRunning is enough (2026-12-02: every
    // capture of a fast signal waited a second for nothing). The waits go by the clock, not by the pauses counted: each look
    // takes its own time, and 0.3 s of pauses were 0.9 s. And NO STOP IS THE END BEFORE THE MEMORY CAN HAVE FILLED - 14 divisions
    // of 10 ms take 0.14 s: there the DS2202A, just put back from another depth, said "STOP" at once with nothing in its memory.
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
        public static readonly TimeSpan PollEvery = TimeSpan.FromMilliseconds(20);
        public static readonly TimeSpan ArmGrace = TimeSpan.FromSeconds(1);
        public static readonly TimeSpan ArmGraceRunning = TimeSpan.FromSeconds(0.1);
        public static readonly TimeSpan ForceAfter = TimeSpan.FromSeconds(2);

        // Read first in a run, round the trigger: 0.25 s of the DS2202A's, and 25 us at its fastest.
        public const long FirstPointsInARun = 50_000;

        // A time per division read wrong holds no capture up for ever - and "Test deep capture" may take that much longer than other
        // work on the oscilloscope's session (TabOscilloscope.DeepCaptureTest.cs).
        internal const double MostFillSeconds = 60;

        // An empty memory is asked again for this long.
        private static readonly TimeSpan FilledWithin = TimeSpan.FromSeconds(2);

        private static readonly TimeSpan AnswerWithin = TimeSpan.FromSeconds(10);
        private static readonly TimeSpan BlockWithin = TimeSpan.FromSeconds(60);

        private readonly IScopeClient thisScope;
        private readonly DeepMemoryProfile thisProfile;
        private readonly ScopeCommands thisCommands;
        private readonly ScopeCounter? thisCounter;
        private readonly Func<TimeSpan, CancellationToken, Task> thisPause;
        private readonly Action<string>? thisSaid;
        private readonly bool thisAsksDepthHeld;

        // The depth the oscilloscope had as its memory was read, where it was asked for it - null where it was not, or did not say.
        public long? DepthHeld { get; private set; }

        // `commands` the model's - its "Force trigger" sent to a pin that never triggers, none without; `counter` its frequency counter,
        // asked as the memory is full - the probe is on the pin still - and null not asked; `pause` is Task.Delay - a test's waits nothing.
        // `said` hears how the oscilloscope was found and whether it was put back so - read again once it is (SayPutBackAsync); null, it
        // is not read again. `asksDepthHeld` for "Test deep capture", which tells a depth not taken from a memory not read (DepthHeld).
        public DeepMemoryReader(
            IScopeClient scope,
            DeepMemoryProfile profile,
            ScopeCommands commands,
            Func<TimeSpan, CancellationToken, Task>? pause = null,
            ScopeCounter? counter = null,
            Action<string>? said = null,
            bool asksDepthHeld = false)
        {
            ArgumentNullException.ThrowIfNull(commands);

            this.thisScope = scope;
            this.thisCounter = counter;
            this.thisProfile = profile;
            this.thisCommands = commands;
            this.thisPause = pause ?? Task.Delay;
            this.thisSaid = said;
            this.thisAsksDepthHeld = asksDepthHeld;
        }

        public async Task<DeepTrace> CaptureAsync(
            long depth,
            long? aroundTrigger,
            VirtualScopeSettings settings,
            VirtualScopeChannelSettings channel,
            Action<DeepCaptureProgress> progress,
            CancellationToken cancellationToken) =>
            (await this.CaptureAsync(depth, aroundTrigger, settings, channel, progress, null, null, null, cancellationToken))!;

        // ###########################################################################################
        // One capture of an automatic run (DeepMemoryRun): the depth set once, by the first; the points round the trigger read first
        // and asked of `isGood` - null, nothing read on, when it is not; `read` handed the capture before the oscilloscope is on
        // its way back to its live screen, which is all that is put back.
        // ###########################################################################################
        public Task<DeepTrace?> CaptureInRunAsync(
            DeepMemoryRun run,
            long depth,
            VirtualScopeSettings settings,
            VirtualScopeChannelSettings channel,
            Func<DeepTrace, bool> isGood,
            Action<DeepTrace> read,
            Action<DeepCaptureProgress> progress,
            CancellationToken cancellationToken) =>
            this.CaptureAsync(depth, null, settings, channel, progress, run, isGood, read, cancellationToken);

        // The run over: the oscilloscope as it was found before its first capture.
        public async Task EndRunAsync(DeepMemoryRun run)
        {
            ArgumentNullException.ThrowIfNull(run);

            if (run.Found is { } found)
            {
                run.Found = null;
                await this.PutBackAsync(found, afterRun: true);
            }
        }

        // A scope that picks its memory depth by itself is found with the depth it is given: nothing of it is set, or put back.
        private async Task<DeepMemoryFound> FoundAsync(string depthText, CancellationToken cancellationToken) => new(
            this.thisCommands.SetsDepth ? await this.Ask(ScopeCommand.QueryMemoryDepth, cancellationToken) : depthText,
            depthText,
            await this.Ask(ScopeCommand.QueryTriggerSweep, cancellationToken),
            await this.Ask(ScopeCommand.QueryActiveTrigger, cancellationToken),
            await this.Ask(ScopeCommand.QueryWaveformSource, cancellationToken),
            await this.Ask(ScopeCommand.QueryWaveformMode, cancellationToken),
            await this.Ask(ScopeCommand.QueryWaveformFormat, cancellationToken),
            await this.Ask(ScopeCommand.QueryWaveformStart, cancellationToken),
            await this.Ask(ScopeCommand.QueryWaveformStop, cancellationToken));

        private async Task<DeepTrace?> CaptureAsync(
            long depth,
            long? aroundTrigger,
            VirtualScopeSettings settings,
            VirtualScopeChannelSettings channel,
            Action<DeepCaptureProgress> progress,
            DeepMemoryRun? run,
            Func<DeepTrace, bool>? isGood,
            Action<DeepTrace>? read,
            CancellationToken cancellationToken)
        {
            WaveformFamily family = this.thisCommands.Family;
            string depthText = depth.ToString(CultureInfo.InvariantCulture);
            bool setsDepth = this.thisCommands.SetsDepth && (run is null || run.Found is null || run.IsOnNewSession || family.ScreenIsTheRecord);
            DeepMemoryFound? kept = run?.Found;
            DeepMemoryFound found = kept ?? await this.FoundAsync(depthText, cancellationToken);

            if (kept is null)
            {
                this.thisSaid?.Invoke($"Found the oscilloscope with {found.Said} - put back so once {(run is null ? "the capture" : "going round the pins")} is done");
            }

            if (run is not null)
            {
                run.Found = found;
            }

            try
            {
                // Set though it is the depth answered, where that may be the scope's own pick: turned to another time per division
                // between two pins of a run, it would pick another.
                if (setsDepth && (found.Depth != depthText || run?.IsOnNewSession == true || family.DepthMayBeItsOwn))
                {
                    // Between two captures of a run it runs (BackToLiveAsync) - unless it was switched off since.
                    bool isStopped = kept is null
                        ? !found.WasRunning
                        : run!.IsOnNewSession && ScopeAnswers.Is(await this.Ask(ScopeCommand.QueryActiveTrigger, cancellationToken), ScopeAnswers.Stopped);

                    if (isStopped)
                    {
                        await this.RunForTheDepthAsync(cancellationToken);
                    }

                    await this.Send(this.thisCommands.Fill(ScopeCommand.SetMemoryDepth, depthText), cancellationToken);
                }

                if (run is not null)
                {
                    run.IsOnNewSession = false;
                }

                await this.ForgetTriggerSeenAsync(cancellationToken);
                await this.Send(ScopeCommand.Single, cancellationToken);
                progress(new DeepCaptureProgress(DeepCaptureStage.Waiting));
                await this.WaitForTheAcquisitionAsync(
                    found.WasRunning && !family.TriggeredIsSeenOnce ? ArmGraceRunning : ArmGrace,
                    TimeSpan.FromSeconds(Math.Min(MostFillSeconds, this.FillSecondsOf(depth, settings))),
                    progress,
                    cancellationToken);

                if (this.thisCounter is not null)
                {
                    settings = settings with { CounterHertz = await this.thisCounter.ReadAsync(this.thisScope, this.thisCommands, cancellationToken) ?? settings.CounterHertz };
                }

                if (isGood is null)
                {
                    progress(new DeepCaptureProgress(DeepCaptureStage.Full));
                }

                await this.Send(ScopeCommand.WaveformFromChannel1, cancellationToken);
                await this.Send(this.thisCommands.WaveformFromMemory(await this.DepthToReadAsync(depthText, cancellationToken)), cancellationToken);
                await this.Send(ScopeCommand.WaveformAsBytes, cancellationToken);
                WaveformPreamble memory = await this.MemoryAsync(cancellationToken);
                (long start, long count) = DeepMemoryPlan.Range(memory, aroundTrigger);
                var codes = new byte[count];
                long done = 0;

                if (isGood is null)
                {
                    progress(new DeepCaptureProgress(DeepCaptureStage.Reading, 0, count));
                }

                IEnumerable<(long Start, long Count)> blocks = isGood is null
                    ? DeepMemoryPlan.Blocks(start, count, this.thisProfile.PointsPerRead)
                    : DeepMemoryPlan.BlocksFromTheTrigger(memory, start, count, this.thisProfile.PointsPerRead, FirstPointsInARun);

                // A scope that sends its memory only as a whole: read once, and its parts taken from that in the same order.
                byte[]? allOfIt = family.ReadsInParts ? null : await this.WholeMemoryAsync(memory, cancellationToken);

                foreach ((long blockStart, long blockCount) in blocks)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    byte[] points;

                    if (allOfIt is not null)
                    {
                        points = allOfIt.AsSpan((int)(blockStart - 1), (int)blockCount).ToArray();
                    }
                    else
                    {
                        (string rangeStart, string rangeStop) = family.RangeOf(blockStart, blockCount);
                        await this.Send(this.thisCommands.Fill(ScopeCommand.SetWaveformStart, rangeStart), cancellationToken);
                        await this.Send(this.thisCommands.Fill(ScopeCommand.SetWaveformStop, rangeStop), cancellationToken);
                        points = await this.ReadBlock((blockStart, blockCount), cancellationToken) ?? [];
                    }

                    if (points.Length != blockCount)
                    {
                        throw new InvalidOperationException(
                            $"The memory from point {blockStart:N0} came back with {points.Length:N0} of its {blockCount:N0} points");
                    }

                    Buffer.BlockCopy(points, 0, codes, (int)(blockStart - start), points.Length);

                    if (done == 0 && isGood is not null)
                    {
                        if (!isGood(PartOf(points, blockStart)))
                        {
                            return null;
                        }

                        progress(new DeepCaptureProgress(DeepCaptureStage.Full));
                    }

                    done += points.Length;
                    progress(new DeepCaptureProgress(DeepCaptureStage.Reading, done, count));
                }

                // Its 0 s on its trigger, which the memory's own is not (DeepTrigger).
                WaveformPreamble whole = ScaleFrom(start, codes.Length);
                DeepTrace trace = TraceOf(
                    codes, whole with { XOrigin = whole.XOrigin - DeepTrigger.OffsetOf(codes, whole, memory.Points, settings, channel) });
                read?.Invoke(trace);
                return trace;

                WaveformPreamble ScaleFrom(long first, int points) =>
                    memory with { Points = points, XOrigin = memory.SecondsAt((int)(first - 1)), XReference = 0 };

                // What was read from `first` on, as a trace of its own.
                DeepTrace PartOf(byte[] points, long first) => TraceOf(points, ScaleFrom(first, points.Length));

                DeepTrace TraceOf(byte[] points, WaveformPreamble scale) => new(
                    points,
                    scale,
                    settings,
                    channel,
                    memory.Points,
                    this.thisProfile.ScreenDivisions);
            }
            finally
            {
                if (run is null)
                {
                    await this.PutBackAsync(found);
                }
                else
                {
                    await this.BackToLiveAsync(found);
                }
            }
        }

        // ###########################################################################################
        // *** A DEPTH IS SET ONLY WHILE IT RUNS *** - stopped, the DS2202A keeps the one it has and says no error (2026-11-30), which the put-back
        // minded and the capture did not: one of a scope found stopped had the depth it was found with (code review, 2026-12-23). So it
        // runs, and says so, before its depth is set. The single acquisition stops it again, and the put-back leaves it stopped.
        // ###########################################################################################
        private async Task RunForTheDepthAsync(CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            using var within = new CancellationTokenSource(ScopePutBack.Within);
            string run = this.thisCommands[ScopeCommand.Run];

            await ScopePutBack.SendAndWaitAsync(this.thisScope, this.thisCommands, run, within.Token);
            await ScopePutBack.RunningAgainAsync(this.thisScope, this.thisCommands, run, this.thisPause, within.Token);
        }

        // ###########################################################################################
        // *** A TRIGGER FROM BEFORE THE ACQUISITION IS NOT THIS ONE'S (code review, 2026-12-20). *** Where "triggered" is an event the scope
        // keeps until it is asked (WaveformFamily.TriggeredIsSeenOnce - Keysight's ":TER?"), the triggers of its running screen are still
        // in it as a single acquisition is armed, and the first look read them as the acquisition's own: on a pin that never triggers, no
        // trigger was forced and the capture waited for ever. So it is stopped, where no trigger can come any more, and asked once - which
        // empties it - before it is armed. Stopped, it may say so once more before it says it is armed, as a scope found stopped does:
        // hence ArmGrace, which costs nothing where a trigger is said at the first look.
        // ###########################################################################################
        private async Task ForgetTriggerSeenAsync(CancellationToken cancellationToken)
        {
            if (this.thisCommands.Family.TriggeredIsSeenOnce)
            {
                await this.Send(ScopeCommand.Stop, cancellationToken);
                await this.Ask(ScopeCommand.QueryActiveTrigger, cancellationToken);
            }
        }

        // ###########################################################################################
        // How many points of its memory the scope is told to send: as many as were asked for - or, where its scale counts the range it is
        // told and not its memory (WaveformFamily.ScaleCountsTheRange), as many as it says it has. One that did not take the depth had
        // the range of another refused, and the screen's 1,000 points read for its whole memory (code review, 2026-12-23). Asked too
        // where whoever captures wants to know (DepthHeld) - but not of a scope that has no depth to set.
        // ###########################################################################################
        private async Task<string> DepthToReadAsync(string asked, CancellationToken cancellationToken)
        {
            bool countsTheRange = this.thisCommands.Family.ScaleCountsTheRange;
            this.DepthHeld = null;

            if (!countsTheRange && !(this.thisAsksDepthHeld && this.thisCommands.SetsDepth))
            {
                return asked;
            }

            string held = await this.Ask(ScopeCommand.QueryMemoryDepth, cancellationToken);

            if (!double.TryParse(held, NumberStyles.Float, CultureInfo.InvariantCulture, out double points) || points is < 1 or >= 1e15)
            {
                return asked;
            }

            this.DepthHeld = (long)Math.Round(points);
            return countsTheRange ? held : asked;
        }

        // How long a memory of `depth` takes to fill: at its fastest, or - a deep memory - as long as the screen is.
        private double FillSecondsOf(long depth, VirtualScopeSettings settings) =>
            Math.Max(depth / this.thisProfile.FastestSampleRate, settings.SecondsPerDivision * this.thisProfile.ScreenDivisions);

        // The memory's scale - asked again while it says it holds nothing.
        private async Task<WaveformPreamble> MemoryAsync(CancellationToken cancellationToken)
        {
            TimeSpan waited = TimeSpan.Zero;

            while (true)
            {
                string answer = await this.Ask(ScopeCommand.QueryWaveformPreamble, cancellationToken);
                WaveformPreamble memory = WaveformPreamble.TryParse(answer)
                    ?? throw new InvalidOperationException($"The memory's scale could not be read: \"{answer}\"");

                if (memory.Points > 0)
                {
                    return memory;
                }

                if (waited >= FilledWithin)
                {
                    throw new InvalidOperationException("The oscilloscope stopped with its memory empty");
                }

                await this.thisPause(PollEvery, cancellationToken);
                waited += PollEvery;
            }
        }

        // ###########################################################################################
        // Until the single acquisition is done: "TD" triggered (filling), "WAIT"/"RUN"/"AUTO" armed, "STOP" done - once its memory
        // can have filled, and it was seen armed or triggered, or the grace given is over too.
        // ###########################################################################################
        private async Task WaitForTheAcquisitionAsync(TimeSpan grace, TimeSpan fills, Action<DeepCaptureProgress> progress, CancellationToken cancellationToken)
        {
            bool armed = false;
            bool triggered = false;
            bool forced = false;
            TimeSpan paused = TimeSpan.Zero;
            TimeSpan lookEvery = this.thisCommands.Family.StatusLookEvery;
            var clock = Stopwatch.StartNew();
            TimeSpan Waited() => clock.Elapsed > paused ? clock.Elapsed : paused;
            while (true)
            {
                await this.thisPause(lookEvery, cancellationToken);
                paused += lookEvery;
                if (!triggered && !forced && Waited() >= ForceAfter && this.thisCommands.Has(ScopeCommand.ForceTrigger))
                {
                    await this.Send(ScopeCommand.ForceTrigger, cancellationToken);
                    forced = true;
                }

                string status = (await this.Ask(ScopeCommand.QueryActiveTrigger, cancellationToken)).ToUpperInvariant();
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
                    if (Waited() >= (armed ? fills : fills + grace))
                    {
                        break;
                    }
                }
                else
                {
                    armed = true;

                    // Said to be triggered, and waiting after all: a DS2202A says "TD" for some 0.3 s after ":SINGle" with nothing
                    // to trigger on (measured 2026-12-02). Not on a scope that says "triggered" at one look only: it fills still.
                    if (triggered && !this.thisCommands.Family.TriggeredIsSeenOnce)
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
        private async Task PutBackAsync(DeepMemoryFound found, bool afterRun = false)
        {
            using var within = new CancellationTokenSource(ScopePutBack.Within);
            bool depthChanged = found.Depth != found.DepthGiven;
            ScopeCommands commands = this.thisCommands;

            ScopeSetting format = commands.Setting(ScopeCommand.SetWaveformFormat, ScopeCommand.QueryWaveformFormat, found.Format);
            ScopeSetting sweep = commands.Setting(ScopeCommand.SetTriggerSweep, ScopeCommand.QueryTriggerSweep, found.Sweep);
            ScopeSetting depth = depthChanged ? commands.Setting(ScopeCommand.SetMemoryDepth, ScopeCommand.QueryMemoryDepth, found.Depth) : Nothing;

            // WHERE THE SWEEP PUT BACK MAKES THE SCOPE RUN, and "Run" may itself name a sweep (Siglent's "TRIG_MODE AUTO"): it runs
            // only for a depth to go back in, the sweep found comes AFTER that - a scope found running then runs again in the sweep it
            // had - and one found stopped is stopped again, whatever the sweep put back started. Anywhere else as measured on the
            // DS2202A: the sweep, running, the depth, and stopped again where it was.
            IReadOnlyList<ScopeSetting> last = commands.Family.SweepSetsRunning
                ? [format, depthChanged ? commands.Plain(ScopeCommand.Run) : Nothing, depth, sweep, found.WasRunning ? Nothing : commands.Plain(ScopeCommand.Stop)]
                :
                [
                    format,
                    sweep,
                    found.WasRunning || depthChanged ? commands.Plain(ScopeCommand.Run) : Nothing,
                    depth,
                    !found.WasRunning && (depthChanged || afterRun) ? commands.Plain(ScopeCommand.Stop) : Nothing,
                ];
            try
            {
                await ScopePutBack.SendAsync(
                    this.thisScope, commands, [commands.Setting(ScopeCommand.SetWaveformSource, ScopeCommand.QueryWaveformSource, found.Source)], within.Token);
                await this.RangeAndModeAsync(found, within.Token);
                await ScopePutBack.SendAsync(this.thisScope, commands, last, within.Token);
                if (found.WasRunning)
                {
                    await ScopePutBack.RunningAgainAsync(this.thisScope, commands, commands.RunAgain(found.Sweep), this.thisPause, within.Token);
                }
            }
            catch (Exception ex)
            {
                // Out of time, or the scope gone - whoever asks next hears of it; what did not go back is said as it is read again.
                this.thisSaid?.Invoke($"Putting the oscilloscope back stopped: {ex.Message}");
            }

            await this.SayPutBackAsync(found);
        }

        // ###########################################################################################
        // *** WHETHER IT WAS PUT BACK AS FOUND, SAID (2026-12-06). *** A put-back that failed said nothing - every error is swallowed, the
        // capture is done - and the owner's DS2202A was left at a memory depth of 1.4M, its screen ghosting, with nothing in CRT's log to
        // say when. Read again with the very queries a capture reads it with: what differs said in the "Oscilloscope" tab's output and
        // listed under "Errors and warnings" - THE DEPTH AN ERROR, said on the screen, as only the person at the oscilloscope can set it
        // back. Only where `said` was handed over; a test's reader asks nothing more.
        // ###########################################################################################
        private async Task SayPutBackAsync(DeepMemoryFound found)
        {
            if (this.thisSaid is not { } said)
            {
                return;
            }

            try
            {
                using var within = new CancellationTokenSource(ScopePutBack.Within);
                DeepMemoryFound now = await this.FoundAsync(found.DepthGiven, within.Token);
                IReadOnlyList<string> notBack = found.NotAsFound(now, this.thisCommands);

                if (notBack.Count == 0)
                {
                    string ofTheDepth = this.thisCommands.SaidOfDepth(found.Depth, now.Depth);
                    said(ofTheDepth.Length > 0 ? $"Put back as found. {ofTheDepth}" : "Put back as found");
                    return;
                }

                said($"NOT put back as found: {string.Join(", ", notBack)}");

                if (found.DepthDiffers(now, this.thisCommands))
                {
                    Logger.Critical(
                        $"The oscilloscope's memory depth could not be put back to {found.Depth.Trim()} after a deep capture - it is {now.Depth.Trim()} " +
                        "now. Set it back on the oscilloscope.");
                }
                else
                {
                    Logger.Warning($"The oscilloscope was not put back as found after a deep capture: {string.Join(", ", notBack)}");
                }
            }
            catch (Exception ex)
            {
                said($"Could not read the oscilloscope again after putting it back: {ex.Message}");
            }
        }

        private static readonly ScopeSetting Nothing = new(string.Empty);

        // ###########################################################################################
        // Between two captures of a run: the screen's range and mode, the sweep and running - 0.25 s of the DS2202A's where the whole
        // put-back took 0.7 s. It RUNS, found stopped or not: the next pin is felt on its live screen - it is stopped again as the run
        // ends. That it runs is not waited for: it says "STOP" until it does, which tells nothing of the probe.
        // ###########################################################################################
        private async Task BackToLiveAsync(DeepMemoryFound found)
        {
            using var within = new CancellationTokenSource(ScopePutBack.Within);
            ScopeCommands commands = this.thisCommands;

            // As in the whole put-back: the sweep put back makes a scope found running run again, where it does (SweepSetsRunning).
            bool runsBySweep = commands.Family.SweepSetsRunning && found.WasRunning;
            try
            {
                await this.RangeAndModeAsync(found, within.Token);
                await ScopePutBack.SendAsync(
                    this.thisScope,
                    commands,
                    [
                        commands.Setting(ScopeCommand.SetTriggerSweep, ScopeCommand.QueryTriggerSweep, found.Sweep),
                        runsBySweep ? Nothing : commands.Plain(ScopeCommand.Run),

                        // A scope whose live screen is its record: the short record again, or every reading of the screen would be the
                        // capture's memory.
                        commands.Family.ScreenIsTheRecord
                            ? commands.Setting(ScopeCommand.SetMemoryDepth, ScopeCommand.QueryMemoryDepth, found.Depth)
                            : Nothing,
                    ],
                    within.Token);
            }
            catch (Exception)
            {
                // Out of time, or the scope gone - whoever asks next hears of it.
            }
        }

        private async Task RangeAndModeAsync(DeepMemoryFound found, CancellationToken cancellationToken)
        {
            ScopeCommands commands = this.thisCommands;
            ScopeSetting rangeStart = commands.Setting(ScopeCommand.SetWaveformStart, ScopeCommand.QueryWaveformStart, found.Start);
            ScopeSetting rangeStop = commands.Setting(ScopeCommand.SetWaveformStop, ScopeCommand.QueryWaveformStop, found.Stop);

            // A scope whose mode cannot be asked and set back goes back to its screen's points - what the live screen reads by.
            ScopeSetting modeFound = commands.Has(ScopeCommand.SetWaveformMode)
                ? commands.Setting(ScopeCommand.SetWaveformMode, ScopeCommand.QueryWaveformMode, found.Mode)
                : commands.Plain(ScopeCommand.WaveformFromScreen);

            await ScopePutBack.RangeAsync(this.thisScope, commands, rangeStart, rangeStop, cancellationToken);
            await ScopePutBack.SendAsync(this.thisScope, commands, [modeFound], cancellationToken);
            if (!await ScopePutBack.HoldsAsync(this.thisScope, commands, rangeStart, cancellationToken)
                || !await ScopePutBack.HoldsAsync(this.thisScope, commands, rangeStop, cancellationToken))
            {
                await ScopePutBack.SendAsync(this.thisScope, commands, [new ScopeSetting(commands.WaveformFromMemory(found.DepthGiven))], cancellationToken);
                await ScopePutBack.RangeAsync(this.thisScope, commands, rangeStart, rangeStop, cancellationToken);
                await ScopePutBack.SendAsync(this.thisScope, commands, [modeFound], cancellationToken);
            }
        }

        private Task Send(ScopeCommand command, CancellationToken cancellationToken) => this.Send(this.thisCommands[command], cancellationToken);

        // `command` - each of its commands on its own (ScopeFormatting.SplitCommands); nothing for an empty one.
        private async Task Send(string command, CancellationToken cancellationToken)
        {
            foreach (string part in ScopeFormatting.SplitCommands(command))
            {
                cancellationToken.ThrowIfCancellationRequested();
                using var within = new CancellationTokenSource(AnswerWithin);
                await this.thisScope.SendAsync(part, within.Token);
            }
        }

        // The model's `query`, its answer as CRT reads answers (WaveformFamily.Read).
        private async Task<string> Ask(ScopeCommand query, CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            using var within = new CancellationTokenSource(AnswerWithin);
            return await this.thisCommands.AskAsync(this.thisScope, query, within.Token);
        }

        // The points the waveform reader is set to - `range` the part of the memory they are - null for an answer that is none.
        private async Task<byte[]?> ReadBlock((long First, long Count) range, CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            using var within = new CancellationTokenSource(BlockWithin);
            return await this.thisCommands.PointsAsync(this.thisScope, within.Token, range);
        }

        // ###########################################################################################
        // ALL OF THE MEMORY IN ONE READ, for a scope that sends it no other way (WaveformFamily.ReadsInParts) - as many points as its
        // scale says, or it is not the memory the scale is of. A block with not one point in it is a memory nothing was measured in
        // (a Keysight's holes: KeysightFamily.CodesOf), and said as that.
        // ###########################################################################################
        private async Task<byte[]> WholeMemoryAsync(WaveformPreamble memory, CancellationToken cancellationToken)
        {
            byte[]? points = await this.ReadBlock((1, memory.Points), cancellationToken);

            if (points is { Length: 0 })
            {
                throw new InvalidOperationException(NothingMeasured);
            }

            return points?.Length == memory.Points
                ? points
                : throw new InvalidOperationException($"The memory came back with {points?.Length ?? 0:N0} of its {memory.Points:N0} points");
        }

        private const string NothingMeasured =
            "The oscilloscope has no points in its memory yet - nothing was measured on channel 1. Let it run with the probe on a signal, and capture again.";
    }
}
