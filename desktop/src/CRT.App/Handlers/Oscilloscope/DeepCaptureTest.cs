using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Handlers.DataHandling;

namespace Handlers.Oscilloscope
{
    public enum TestOutcome
    {
        Passed,
        Failed,
        Skipped,
    }

    // One step of a test of a model on the scope connected - "Test deep capture" or "Run full test suite": its name, how it went, and
    // what it found in words.
    public sealed record TestStep(string Name, TestOutcome Outcome, string Detail);

    // ###########################################################################################
    // The steps as they went; what was measured - the divisions across the screen once its points were read, the read speed once
    // the capture was - and the values of the model to look at for the steps that failed (ScopeModelFields' keys), which "Edit my
    // model" frames.
    // ###########################################################################################
    public sealed record DeepTestResult(IReadOnlyList<TestStep> Steps, int? MeasuredDivisions, double? MeasuredBytesPerSecond, IReadOnlyList<string> ProblemKeys)
    {
        public bool Passed => this.Steps.All(step => step.Outcome == TestOutcome.Passed);

        // What a deep capture uses on this computer once the test passed - null until it has.
        public DeepCaptureMeasured? Measured => this.Passed && this.MeasuredDivisions is int divisions && this.MeasuredBytesPerSecond is double speed
            ? new DeepCaptureMeasured(divisions, speed)
            : null;
    }

    // ###########################################################################################
    // "TEST DEEP CAPTURE" ON THE "Oscilloscope" TAB (the deep capture plan, owner request 2026-12-01: "The tests that can be done
    // in "Oscilloscope" tab to test this for my scope and other scopes"): whether CRT can take a deep capture of a pin on the
    // scope connected, with the model's values - each step said as it ends, a step that cannot go on leaving the rest skipped:
    //
    //   1. The model's values      - its deep capture's values and commands (ScopeModelFields.DeepMemoryOf) - else nothing is sent;
    //   2. The screen's points     - the trace of channel 1 is read, as the replay and the live screen read it;
    //   3. Scale                   - so many codes a division (25 on Rigol's DS and MSO), and the divisions across the screen
    //                                MEASURED from the points' time - a whole number of them;
    //   4. Memory depths           - each depth the model lists is set, while it runs, and read back;
    //   5. Single capture          - one acquisition, a trigger forced when nothing triggers it, and CapturePoints read out;
    //   6. Read speed              - how fast those came, MEASURED;
    //   7. Put back as found       - every setting the test touched read again and compared with how it was found: the one
    //                                check that would have caught the DS2202A's traps (a depth set while stopped kept, a read
    //                                range left on the memory's) on any model.
    //
    // A DEEP CAPTURE IS OFFERED ONLY ONCE IT HAS PASSED, on the model as it is then (owner request, 2026-12-05: "use the speed value from
    // the test, that should be mandatory to pass, before "Deep capture" can be run"; DeepCaptureTestPass): what it measured - the
    // divisions across and the read speed, no values of the model any more - is what a deep capture uses on this computer.
    //
    // A step that fails names the values of the model to look at (DeepTestResult.ProblemKeys): the values said wrong, the commands a
    // deep capture lacks, the command sent last before a step went wrong, the depths, and the commands setting back what was not
    // put back as found.
    //
    // NOT the scope's own measurements beside CRT's: on Rigol, asking for one can switch it on on the scope's screen, and the
    // test changes nothing a person set up. The model's commands (ScopeCommands), their answers read as Rigol's
    // (WaveformFamilies.RigolDs), and channel 1 only.
    // ###########################################################################################
    public sealed class DeepCaptureTest
    {
        public const string ValuesStep = "The model's values";
        public const string PointsStep = "The screen's points";
        public const string ScaleStep = "Scale";
        public const string DepthsStep = "Memory depths";
        public const string CaptureStep = "Single capture";
        public const string SpeedStep = "Read speed";
        public const string PutBackStep = "Put back as found";

        public const long CapturePoints = 100_000;
        public const double RigolCodesPerDivision = 25;

        // Before the divisions and the read speed are measured: the profile the values make, these in their place - neither read by
        // anything the test does before it has measured them.
        private static readonly DeepCaptureMeasured NotMeasuredYet = new(Geometry.VirtualScopeGeometry.VerticalDivisions, 1);

        private readonly SentTracker thisScope;
        private readonly OscilloscopeEntry thisModel;
        private readonly ScopeCommands thisCommands;
        private readonly Func<TimeSpan> thisClock;
        private readonly Func<TimeSpan, CancellationToken, Task>? thisPause;
        private readonly List<string> thisProblemKeys = [];

        // `clock` the time now, a Stopwatch's; `pause` Task.Delay - a test's own of both.
        public DeepCaptureTest(
            IScopeClient scope,
            OscilloscopeEntry model,
            Func<TimeSpan>? clock = null,
            Func<TimeSpan, CancellationToken, Task>? pause = null)
        {
            this.thisScope = new SentTracker(scope);
            this.thisModel = model;
            this.thisCommands = ScopeCommands.Of(model);
            Stopwatch running = Stopwatch.StartNew();
            this.thisClock = clock ?? (() => running.Elapsed);
            this.thisPause = pause;
        }

        // Every step, in its order.
        public static readonly IReadOnlyList<string> Steps = [ValuesStep, PointsStep, ScaleStep, DepthsStep, CaptureStep, SpeedStep, PutBackStep];

        public async Task<DeepTestResult> RunAsync(Action<TestStep> stepDone, CancellationToken cancellationToken)
        {
            var steps = new List<TestStep>();
            void Done(string name, TestOutcome outcome, string detail)
            {
                var step = new TestStep(name, outcome, detail);
                steps.Add(step);
                stepDone(step);
            }

            // The steps not taken yet skipped - the put-back's too, unless it is still to be checked.
            void SkipRest(string because, bool butThePutBack)
            {
                foreach (string name in Steps.Where(name => steps.TrueForAll(step => step.Name != name)))
                {
                    if (!(butThePutBack && name == PutBackStep))
                    {
                        Done(name, TestOutcome.Skipped, because);
                    }
                }
            }

            DeepTestResult Result(int? divisions, double? speed) => new(steps, divisions, speed, this.thisProblemKeys.Distinct(StringComparer.Ordinal).ToList());

            // 1. The model's values - nothing is sent without them.
            DeepMemoryProfile? profile = ScopeModelFields.DeepMemoryOf(this.thisModel, NotMeasuredYet, out IReadOnlyList<DeepValueProblem> problems);
            if (profile == null)
            {
                this.thisProblemKeys.AddRange(problems.SelectMany(problem => problem.Keys));
                Done(ValuesStep, TestOutcome.Failed, string.Join(" ", problems.Select(problem => problem.Text)));
                SkipRest("The model's values come first.", butThePutBack: false);
                return Result(null, null);
            }

            Done(ValuesStep, TestOutcome.Passed, DeepCaptureTestWording.ProfileLine(profile));

            ScopeSnapshot found;
            try
            {
                found = await ScopeSnapshot.TakeAsync(this.thisScope, this.thisCommands, cancellationToken);
            }
            catch (Exception ex) when (ex is not OperationCanceledException)
            {
                this.NoteLastSent();
                Done(PointsStep, TestOutcome.Failed, $"The scope did not answer: {ex.Message}");
                SkipRest("The scope did not answer.", butThePutBack: false);
                return Result(null, null);
            }

            // 2. and 3. The screen's points, and their scale - the divisions across measured.
            var reader = new VirtualScopeReader(this.thisScope, this.thisCommands);
            VirtualScopeFrame? frame = null;
            IReadOnlyList<ScopeSetting> readerBack = [];
            try
            {
                readerBack = await reader.PrepareAsync(cancellationToken);
                frame = await reader.ReadFrameAsync(readSettings: true, cancellationToken);
            }
            catch (Exception ex) when (ex is not OperationCanceledException)
            {
                this.NoteLastSent();
                Done(PointsStep, TestOutcome.Failed, ex.Message);
            }
            finally
            {
                await ScopePutBack.QuietlyAsync(this.thisScope, this.thisCommands, readerBack);
            }

            int? divisions = null;
            VirtualScopeChannel? channel = frame?.Channels.FirstOrDefault();
            if (frame != null && channel == null)
            {
                Done(PointsStep, TestOutcome.Failed, "Channel 1 is switched off - switch it on and test again.");
            }
            else if (frame != null && channel is { Codes.Length: 0 })
            {
                // A scope that sends its points only as a whole has no read range they could lie outside.
                bool hasARange = this.thisCommands.Family.ReadsInParts;

                if (hasARange)
                {
                    this.NoteKeys(ScopeCommand.SetWaveformStart, ScopeCommand.SetWaveformStop);
                }

                Done(PointsStep, TestOutcome.Failed, hasARange ? DeepCaptureTestWording.NoScreenPoints : DeepCaptureTestWording.NothingMeasuredYet);
                channel = null;
            }
            else if (frame != null && channel != null)
            {
                Done(PointsStep, TestOutcome.Passed, DeepCaptureTestWording.PointsLine(frame, channel));
                (bool scaleRight, string scaleSaid, int? across) = DeepCaptureTest.CheckScale(frame, channel, this.thisCommands.Family.CodesPerDivision);
                if (!scaleRight)
                {
                    this.thisProblemKeys.Add(ScopeModelFields.FamilyKey);
                }

                divisions = across;
                Done(ScaleStep, scaleRight ? TestOutcome.Passed : TestOutcome.Failed, scaleSaid);
            }

            if (channel == null || frame == null)
            {
                SkipRest("The screen's points come first.", butThePutBack: true);
                await this.CheckPutBackAsync(found, depthWasSet: false, Done, cancellationToken);
                return Result(divisions, null);
            }

            // With the divisions measured - those of the model's own screen, or as many as it is read with when they could not be.
            profile = profile with { ScreenDivisions = divisions ?? profile.ScreenDivisions };

            // 4. Every depth the model lists, set while it runs and read back - then the depth found. None is set on a scope that picks its
            // depth by itself: the capture that follows shows what it holds.
            try
            {
                if (!this.thisCommands.SetsDepth)
                {
                    Done(DepthsStep, TestOutcome.Passed, DeepCaptureTestWording.NoDepthToSet);
                }
                else
                {
                    IReadOnlyList<string> refused = await DeepValueTrial.SetEveryDepthAsync(
                        this.thisScope, this.thisCommands, profile.Depths, found.Settings[ScopeSnapshot.DepthSetting], found.Running, cancellationToken);
                    if (refused.Count > 0)
                    {
                        this.thisProblemKeys.Add(ScopeModelFields.DepthsKey);
                    }

                    Done(DepthsStep, refused.Count == 0 ? TestOutcome.Passed : TestOutcome.Failed, DeepCaptureTestWording.DepthsLine(profile, refused));
                }
            }
            catch (Exception ex) when (ex is not OperationCanceledException)
            {
                this.NoteLastSent();
                Done(DepthsStep, TestOutcome.Failed, ex.Message);
            }

            // 5. and 6. One acquisition, read out, and how fast.
            double? speed = null;
            try
            {
                long depth = profile.Depths.Where(points => points >= CapturePoints).DefaultIfEmpty(profile.Depths.Max()).Min();

                // A scope that sends its memory only as a whole is timed over all of it: a part of it kept, the rest of the read
                // would count as time and not as points, and the speed come out too low.
                long? around = depth > CapturePoints && this.thisCommands.Family.ReadsInParts ? CapturePoints : null;
                var timing = new ReadTiming(this.thisClock);
                bool memoryIsItsDepth = this.thisCommands.SetsDepth && this.thisCommands.Family.MemoryIsItsDepth;
                var memoryReader = new DeepMemoryReader(
                    this.thisScope, profile, this.thisCommands, this.thisPause, asksDepthHeld: memoryIsItsDepth);
                DeepTrace trace = await memoryReader.CaptureAsync(
                    depth,
                    around,
                    reader.Settings!,
                    channel.Settings,
                    timing.Follow,
                    cancellationToken);
                TimeSpan took = timing.Took;
                string? tooFew = memoryIsItsDepth ? this.TooFew(trace.MemoryPoints, memoryReader.DepthHeld ?? depth, depth) : null;

                Done(CaptureStep, tooFew is null ? TestOutcome.Passed : TestOutcome.Failed, tooFew ?? DeepCaptureTestWording.CaptureLine(trace, depth));
                if (took > TimeSpan.Zero)
                {
                    speed = trace.Count * profile.BytesPerPoint / took.TotalSeconds;
                    Done(SpeedStep, TestOutcome.Passed, DeepCaptureTestWording.SpeedLine(profile with { ReadBytesPerSecond = speed.Value }));
                }
                else
                {
                    Done(SpeedStep, TestOutcome.Failed, "Too quick to measure - test again.");
                }
            }
            catch (Exception ex) when (ex is not OperationCanceledException)
            {
                this.NoteLastSent();
                Done(CaptureStep, TestOutcome.Failed, ex.Message);
                Done(SpeedStep, TestOutcome.Skipped, "The capture comes first.");
            }

            // 7. Every setting touched, as found.
            await this.CheckPutBackAsync(found, depthWasSet: true, Done, cancellationToken);
            return Result(divisions, speed);
        }

        // ###########################################################################################
        // The scale of the screen's points against the scope's own settings: codes a division from the scale's volts a code and
        // the channel's volts per division, and the divisions across measured from the points' time and the time per division -
        // a whole number of them within 4 and 30, or the screen's points cannot be what CRT takes them for.
        // ###########################################################################################
        internal static (bool Right, string Said, int? Divisions) CheckScale(VirtualScopeFrame frame, VirtualScopeChannel channel) =>
            DeepCaptureTest.CheckScale(frame, channel, RigolDsFamily.Instance.CodesPerDivision);

        // `expected` the codes a division the model's family has (WaveformFamily.CodesPerDivision).
        internal static (bool Right, string Said, int? Divisions) CheckScale(
            VirtualScopeFrame frame, VirtualScopeChannel channel, (double Least, double Most) expected)
        {
            WaveformPreamble preamble = channel.Settings.Preamble;
            double codesPerDivision = preamble.YIncrement > 0 ? channel.Settings.VoltsPerDivision / preamble.YIncrement : 0;
            double across = DeepCaptureTest.DivisionsAcross(frame, channel);
            bool codesRight = codesPerDivision > expected.Least && codesPerDivision < expected.Most;
            int whole = (int)Math.Round(across);
            int? divisions = Math.Abs(across - whole) < 0.1 && whole is >= 4 and <= 30 ? whole : null;
            return (codesRight && divisions is not null, DeepCaptureTestWording.ScaleLine(codesPerDivision, across, codesRight, divisions, expected), divisions);
        }

        // Of a depth set, a memory must hold as much as this - a scope that keeps to its depth holds all of it.
        private const double LeastOfItsDepth = 0.9;

        // ###########################################################################################
        // What is wrong with a memory of `memoryPoints`, read where the scope `held` that depth and was given `depth` - null for one that
        // holds all of it. Asked only where a full memory is as deep as was set (WaveformFamily.MemoryIsItsDepth), and the scope takes a
        // depth. Two things make it too small, and the box to look at is another for each:
        //   - the scope did not take the depth - another channel is on, say, which halves it (code review, 2026-12-23: said of the reader);
        //   - its memory is deeper than what was read. Far fewer points are the screen's: "Waveform from the memory" did not turn the reader to
        //     the memory, or did not set its range - every pin's capture would be those few, and the test had passed.
        // ###########################################################################################
        private string? TooFew(long memoryPoints, long held, long depth)
        {
            if (held < depth * LeastOfItsDepth)
            {
                this.thisProblemKeys.Add(ScopeModelFields.DepthsKey);
                return DeepCaptureTestWording.DepthNotTaken(held, depth);
            }

            if (memoryPoints < held * LeastOfItsDepth)
            {
                this.NoteKeys(ScopeCommand.WaveformFromMemory);
                return DeepCaptureTestWording.TooFewPoints(memoryPoints, held);
            }

            return null;
        }

        // How many divisions the screen's points span - 0 where it sent none.
        internal static double DivisionsAcross(VirtualScopeFrame frame, VirtualScopeChannel channel) => frame.Settings.SecondsPerDivision > 0
            ? channel.Codes.Length * channel.Settings.Preamble.XIncrement / frame.Settings.SecondsPerDivision
            : 0;

        // Every setting as found - asked of a scope found running only once it runs again: a depth set back restarts it, and
        // asked at once the DS2202A says "STOP" (2026-12-01). What its answers do not tell of a depth that was set is said too
        // (ScopeCommands.SaidOfDepth).
        private async Task CheckPutBackAsync(
            ScopeSnapshot found, bool depthWasSet, Action<string, TestOutcome, string> done, CancellationToken cancellationToken)
        {
            try
            {
                if (found.Running)
                {
                    string sweep = found.Settings.GetValueOrDefault(ScopeSnapshot.SweepSetting, string.Empty);
                    await ScopePutBack.RunningAgainQuietlyAsync(
                        this.thisScope, this.thisCommands, this.thisCommands.RunAgain(sweep), this.thisPause ?? Task.Delay);
                }

                ScopeSnapshot now = await ScopeSnapshot.TakeAsync(this.thisScope, this.thisCommands, cancellationToken);
                IReadOnlyList<string> changed = found.ChangesTo(now);
                this.NoteKeys([.. found.CommandsSettingBack(now)]);
                string ofTheDepth = depthWasSet && found.Settings.TryGetValue(ScopeSnapshot.DepthSetting, out string? was)
                    ? this.thisCommands.SaidOfDepth(was, now.Settings.GetValueOrDefault(ScopeSnapshot.DepthSetting, string.Empty))
                    : string.Empty;
                done(
                    PutBackStep,
                    changed.Count == 0 ? TestOutcome.Passed : TestOutcome.Failed,
                    changed.Count == 0 ? $"Every setting the test touched is as it was found. {ofTheDepth}".TrimEnd() : string.Join(" ", changed));
            }
            catch (Exception ex) when (ex is not OperationCanceledException)
            {
                this.NoteLastSent();
                done(PutBackStep, TestOutcome.Failed, $"The scope did not answer: {ex.Message}");
            }
        }

        // The value of the command sent last - the one a step went wrong at.
        private void NoteLastSent()
        {
            if (this.thisScope.LastSent is { Length: > 0 } sent && this.thisCommands.CommandOf(sent) is ScopeCommand command)
            {
                this.NoteKeys(command);
            }
        }

        private void NoteKeys(params ScopeCommand[] commands) =>
            this.thisProblemKeys.AddRange(commands.Select(command => ScopeModelFields.Of(command).Key));

        // The scope's connection, the text sent last remembered.
        private sealed class SentTracker(IScopeClient scope) : IScopeClient
        {
            public string LastSent { get; private set; } = string.Empty;

            public Task SendAsync(string commandText, CancellationToken cancellationToken)
            {
                this.LastSent = commandText;
                return scope.SendAsync(commandText, cancellationToken);
            }

            public Task<string> QueryLineAsync(string commandText, CancellationToken cancellationToken)
            {
                this.LastSent = commandText;
                return scope.QueryLineAsync(commandText, cancellationToken);
            }

            public Task<byte[]> QueryBinaryBlockAsync(string commandText, CancellationToken cancellationToken)
            {
                this.LastSent = commandText;
                return scope.QueryBinaryBlockAsync(commandText, cancellationToken);
            }

            public Task<byte[]> QueryBinaryBlockAsync(string commandText, Func<int, long> bytesOf, CancellationToken cancellationToken)
            {
                this.LastSent = commandText;
                return scope.QueryBinaryBlockAsync(commandText, bytesOf, cancellationToken);
            }
        }
    }

    // ###########################################################################################
    // How long a capture's memory took to read: from full to its last block - never the put-back after it, which waits for
    // every setting and for running again (ScopePutBack): timed to the capture's end, the DS2202A's 179 KB/s read 96 KB/s
    // (2026-12-01).
    // ###########################################################################################
    internal sealed class ReadTiming(Func<TimeSpan> clock)
    {
        private TimeSpan? thisFull;
        private TimeSpan? thisRead;

        public TimeSpan Took => this.thisFull is { } full && this.thisRead is { } read ? read - full : TimeSpan.Zero;

        public void Follow(DeepCaptureProgress progress)
        {
            if (progress.Stage == DeepCaptureStage.Full)
            {
                this.thisFull = clock();
            }
            else if (progress.Stage == DeepCaptureStage.Reading && progress.Total > 0 && progress.Read >= progress.Total)
            {
                this.thisRead = clock();
            }
        }
    }

    // ###########################################################################################
    // The words "Test deep capture" says - its steps' findings, and the results copied for the "Feedback" tab.
    // ###########################################################################################
    public static class DeepCaptureTestWording
    {
        // "Rigol DS: memory 14k to 56M points, 2 GSa/s, 250k points a read."
        public static string ProfileLine(DeepMemoryProfile profile) =>
            $"{profile.Family}: memory {VirtualScopeWording.Count(profile.Depths.Min())} to {VirtualScopeWording.DepthText(profile.Depths.Max())}, " +
            $"{VirtualScopeWording.SampleRateText(profile.FastestSampleRate)}, {VirtualScopeWording.Count(profile.PointsPerRead)} points a read.";

        // "1,400 points at 1V/div and 50us/div."
        // A screen read of no points: the waveform reader's read range lies past the screen's points (left there by a deep
        // read not put back - 2026-12-01, a build of that day).
        public const string NoScreenPoints = "The scope sent none of its screen's points - its read range is set outside them.";

        // The same of a scope with no read range: a Keysight's points nothing was measured at yet are none (KeysightFamily.CodesOf).
        public const string NothingMeasuredYet =
            "The scope sent none of its screen's points - it has measured nothing on channel 1 yet. Let it run with the probe on a signal, and test again.";

        public static string PointsLine(VirtualScopeFrame frame, VirtualScopeChannel channel) =>
            $"{channel.Codes.Length.ToString("N0", CultureInfo.InvariantCulture)} points at " +
            $"{BaselineSettingWords.VoltsDiv(channel.Settings.VoltsPerDivision) ?? "?"}/div and " +
            $"{BaselineSettingWords.TimeDiv(frame.Settings.SecondsPerDivision) ?? "?"}/div.";

        // A scope that picks its memory depth by itself (WaveformFamily.SetsDepth).
        public const string NoDepthToSet = "This scope picks its memory depth by itself - there is none to set.";

        public static string ScaleLine(double codesPerDivision, double across, bool codesRight, int? divisions) =>
            DeepCaptureTestWording.ScaleLine(codesPerDivision, across, codesRight, divisions, RigolDsFamily.Instance.CodesPerDivision);

        // "25 codes a division; 14 divisions across." - `expected` the codes a division the model's family has.
        public static string ScaleLine(double codesPerDivision, double across, bool codesRight, int? divisions, (double Least, double Most) expected)
        {
            // One number where the family has one ("25"), else the range it may lie in.
            string wanted = expected.Most - expected.Least <= 1.5
                ? ((expected.Least + expected.Most) / 2).ToString("0", CultureInfo.InvariantCulture)
                : $"{expected.Least.ToString("0", CultureInfo.InvariantCulture)} to {expected.Most.ToString("0", CultureInfo.InvariantCulture)}";
            string codes = codesRight
                ? $"{codesPerDivision.ToString("0", CultureInfo.InvariantCulture)} codes a division"
                : $"{codesPerDivision.ToString("0.#", CultureInfo.InvariantCulture)} codes a division, where {wanted} were expected - " +
                  "the scope does not say its points as \"How CRT reads its points\" says";
            string screen = divisions is int whole
                ? $"{whole} divisions across"
                : $"its screen's points span {across.ToString("0.#", CultureInfo.InvariantCulture)} divisions - not the whole number of divisions of a screen";
            return $"{codes}; {screen}.";
        }

        // "56M: the scope kept 14000000"
        public static string RefusedDepth(long depth, string answer) =>
            $"{VirtualScopeWording.DepthText(depth)}: the scope kept {(answer.Length == 0 ? "nothing" : answer)}.";

        public static string DepthsLine(DeepMemoryProfile profile, IReadOnlyList<string> refused) =>
            refused.Count == 0
                ? $"Every depth set and read back: {string.Join(", ", profile.Depths.Select(VirtualScopeWording.Count))}."
                : string.Join(" ", refused);

        // "100,000 points read from a memory of 140k points"
        public static string CaptureLine(DeepTrace trace, long depth) =>
            $"{trace.Count.ToString("N0", CultureInfo.InvariantCulture)} points read from a memory of {VirtualScopeWording.DepthText(depth)}.";

        // "The scope kept a memory depth of 14k points, where 140k points was set - see whether another channel is on."
        public static string DepthNotTaken(long held, long depth) =>
            $"The scope kept a memory depth of {VirtualScopeWording.DepthText(held)}, where {VirtualScopeWording.DepthText(depth)} was set - see whether " +
            "another channel is on.";

        // "The memory came back with 1,000 points, where it was set to 100k points: CRT read something else than the whole memory."
        public static string TooFewPoints(long memoryPoints, long depth) =>
            $"The memory came back with {memoryPoints.ToString("N0", CultureInfo.InvariantCulture)} points, where it was set to " +
            $"{VirtualScopeWording.DepthText(depth)}: CRT read something else than the whole memory.";

        // "198KB/s - a pin's capture reads 1.4M points, some 7 seconds."
        public static string SpeedLine(DeepMemoryProfile measured) =>
            $"{ScopeModelNumbers.BytesPerSecondText(measured.ReadBytesPerSecond)} - a pin's capture reads {VirtualScopeWording.DepthText(measured.PinDepth)}, " +
            $"some {Math.Max(1, Math.Round(measured.ReadSecondsOf(measured.PinDepth))).ToString("0", CultureInfo.InvariantCulture)} seconds.";

        // "Memory depth: 56000000 when found, 14000000 now."
        public static string ChangedSetting(string name, string found, string now) =>
            $"{name}: {(found.Length == 0 ? "nothing" : found)} when found, {(now.Length == 0 ? "nothing" : now)} now.";

        // ###########################################################################################
        // The results as copied for the "Feedback" tab: which test, on what, when, by which CRT, and each step.
        // ###########################################################################################
        public static string ResultsText(string test, string model, string crtVersion, DateTime when, IReadOnlyList<TestStep> steps, bool passed) =>
            string.Join(
                Environment.NewLine,
                new[]
                {
                    $"\"{test}\" on {model}, {when.ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture)}, CRT {crtVersion}: " +
                    (passed ? "passed" : "not passed"),
                }.Concat(steps.Select(step => $"- {step.Name}: {OutcomeText(step.Outcome)}{(step.Detail.Length > 0 ? " - " + step.Detail : string.Empty)}")));

        public static string OutcomeText(TestOutcome outcome) => outcome switch
        {
            TestOutcome.Passed => "passed",
            TestOutcome.Failed => "failed",
            _ => "skipped",
        };
    }
}
