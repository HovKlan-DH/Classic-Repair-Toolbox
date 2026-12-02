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
    public enum DeepTestOutcome
    {
        Passed,
        Failed,
        Skipped,
    }

    // One step of "Test deep capture": its name, how it went, and what it found in words.
    public sealed record DeepTestStep(string Name, DeepTestOutcome Outcome, string Detail);

    // The steps as they went, and the read speed measured - null when the capture was not read.
    public sealed record DeepTestResult(IReadOnlyList<DeepTestStep> Steps, double? MeasuredBytesPerSecond)
    {
        public bool Passed => this.Steps.All(step => step.Outcome == DeepTestOutcome.Passed);
    }

    // ###########################################################################################
    // "TEST DEEP CAPTURE" ON THE "Oscilloscope" TAB (the deep capture plan, owner request 2026-12-01: "The tests that can be done
    // in "Oscilloscope" tab to test this for my scope and other scopes"): whether CRT can take a deep capture of a pin on the
    // scope connected, with the model's values - each step said as it ends, a step that cannot go on leaving the rest skipped:
    //
    //   1. The model's values      - its deep capture's values make a profile (DeepMemoryProfile) - else nothing is sent;
    //   2. The screen's points     - the trace of channel 1 is read, as the replay and the live screen read it;
    //   3. Scale                   - its scale agrees with the scope's own settings: so many codes a division (25 on Rigol's DS
    //                                and MSO), and the divisions across the screen the model says;
    //   4. Memory depths           - each depth the model lists is set, while it runs, and read back;
    //   5. Single capture          - one acquisition, a trigger forced when nothing triggers it, and CapturePoints read out;
    //   6. Read speed              - how fast those came, beside what the model says;
    //   7. Put back as found       - every setting the test touched read again and compared with how it was found: the one
    //                                check that would have caught the DS2202A's traps (a depth set while stopped kept, a read
    //                                range left on the memory's) on any model.
    //
    // NOT the scope's own measurements beside CRT's: on Rigol, asking for one can switch it on on the scope's screen, and the
    // test changes nothing a person set up. Rigol's commands only (WaveformFamilies.RigolDs) and channel 1 only.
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

        private readonly IScopeClient thisScope;
        private readonly OscilloscopeEntry thisModel;
        private readonly Func<TimeSpan> thisClock;
        private readonly Func<TimeSpan, CancellationToken, Task>? thisPause;

        // `clock` the time now, a Stopwatch's; `pause` Task.Delay - a test's own of both.
        public DeepCaptureTest(
            IScopeClient scope,
            OscilloscopeEntry model,
            Func<TimeSpan>? clock = null,
            Func<TimeSpan, CancellationToken, Task>? pause = null)
        {
            this.thisScope = scope;
            this.thisModel = model;
            Stopwatch running = Stopwatch.StartNew();
            this.thisClock = clock ?? (() => running.Elapsed);
            this.thisPause = pause;
        }

        // Every step, in its order.
        public static readonly IReadOnlyList<string> Steps = [ValuesStep, PointsStep, ScaleStep, DepthsStep, CaptureStep, SpeedStep, PutBackStep];

        public async Task<DeepTestResult> RunAsync(Action<DeepTestStep> stepDone, CancellationToken cancellationToken)
        {
            var steps = new List<DeepTestStep>();
            void Done(string name, DeepTestOutcome outcome, string detail)
            {
                var step = new DeepTestStep(name, outcome, detail);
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
                        Done(name, DeepTestOutcome.Skipped, because);
                    }
                }
            }

            // 1. The model's values - nothing is sent without them.
            DeepMemoryProfile? profile = ScopeModelFields.DeepMemoryOf(this.thisModel, out IReadOnlyList<string> problems);
            if (profile == null)
            {
                Done(ValuesStep, DeepTestOutcome.Failed, string.Join(" ", problems));
                SkipRest("The model's values come first.", butThePutBack: false);
                return new DeepTestResult(steps, null);
            }

            Done(ValuesStep, DeepTestOutcome.Passed, DeepCaptureTestWording.ProfileLine(profile));

            ScopeSnapshot found;
            try
            {
                found = await ScopeSnapshot.TakeAsync(this.thisScope, cancellationToken);
            }
            catch (Exception ex) when (ex is not OperationCanceledException)
            {
                Done(PointsStep, DeepTestOutcome.Failed, $"The scope did not answer: {ex.Message}");
                SkipRest("The scope did not answer.", butThePutBack: false);
                return new DeepTestResult(steps, null);
            }

            // 2. and 3. The screen's points, and their scale.
            var reader = new VirtualScopeReader(this.thisScope);
            VirtualScopeFrame? frame = null;
            IReadOnlyList<string> readerBack = [];
            try
            {
                readerBack = await reader.PrepareAsync(cancellationToken);
                frame = await reader.ReadFrameAsync(readSettings: true, cancellationToken);
            }
            catch (Exception ex) when (ex is not OperationCanceledException)
            {
                Done(PointsStep, DeepTestOutcome.Failed, ex.Message);
            }
            finally
            {
                await ScopePutBack.QuietlyAsync(this.thisScope, readerBack);
            }

            VirtualScopeChannel? channel = frame?.Channels.FirstOrDefault();
            if (frame != null && channel == null)
            {
                Done(PointsStep, DeepTestOutcome.Failed, "Channel 1 is switched off - switch it on and test again.");
            }
            else if (frame != null && channel is { Codes.Length: 0 })
            {
                Done(PointsStep, DeepTestOutcome.Failed, DeepCaptureTestWording.NoScreenPoints);
                channel = null;
            }
            else if (frame != null && channel != null)
            {
                Done(PointsStep, DeepTestOutcome.Passed, DeepCaptureTestWording.PointsLine(frame, channel));
                (bool scaleRight, string scaleSaid) = DeepCaptureTest.CheckScale(frame, channel, profile);
                Done(ScaleStep, scaleRight ? DeepTestOutcome.Passed : DeepTestOutcome.Failed, scaleSaid);
            }

            if (channel == null || frame == null)
            {
                SkipRest("The screen's points come first.", butThePutBack: true);
                await this.CheckPutBackAsync(found, Done, cancellationToken);
                return new DeepTestResult(steps, null);
            }

            // 4. Every depth the model lists, set while it runs and read back - then the depth found.
            try
            {
                IReadOnlyList<string> refused = await this.SetEveryDepthAsync(profile, found.Settings[ScopeSnapshot.DepthSetting], found.Running, cancellationToken);
                Done(DepthsStep, refused.Count == 0 ? DeepTestOutcome.Passed : DeepTestOutcome.Failed, DeepCaptureTestWording.DepthsLine(profile, refused));
            }
            catch (Exception ex) when (ex is not OperationCanceledException)
            {
                Done(DepthsStep, DeepTestOutcome.Failed, ex.Message);
            }

            // 5. and 6. One acquisition, read out, and how fast.
            double? speed = null;
            try
            {
                long depth = profile.Depths.Where(points => points >= CapturePoints).DefaultIfEmpty(profile.Depths.Max()).Min();
                long? around = depth > CapturePoints ? CapturePoints : null;
                var timing = new ReadTiming(this.thisClock);
                DeepTrace trace = await new DeepMemoryReader(this.thisScope, profile, this.thisModel.ForceTrigger, this.thisPause).CaptureAsync(
                    depth,
                    around,
                    reader.Settings!,
                    channel.Settings,
                    timing.Follow,
                    cancellationToken);
                TimeSpan took = timing.Took;
                Done(CaptureStep, DeepTestOutcome.Passed, DeepCaptureTestWording.CaptureLine(trace, depth));
                if (took > TimeSpan.Zero)
                {
                    speed = trace.Count * profile.BytesPerPoint / took.TotalSeconds;
                    Done(SpeedStep, DeepTestOutcome.Passed, DeepCaptureTestWording.SpeedLine(speed.Value, profile));
                }
                else
                {
                    Done(SpeedStep, DeepTestOutcome.Skipped, "Too quick to measure.");
                }
            }
            catch (Exception ex) when (ex is not OperationCanceledException)
            {
                Done(CaptureStep, DeepTestOutcome.Failed, ex.Message);
                Done(SpeedStep, DeepTestOutcome.Skipped, "The capture comes first.");
            }

            // 7. Every setting touched, as found.
            await this.CheckPutBackAsync(found, Done, cancellationToken);
            return new DeepTestResult(steps, speed);
        }

        // ###########################################################################################
        // The scale of the screen's points against the scope's own settings: codes a division from the scale's volts a code and
        // the channel's volts per division, divisions across from the points' time and the time per division.
        // ###########################################################################################
        internal static (bool Right, string Said) CheckScale(VirtualScopeFrame frame, VirtualScopeChannel channel, DeepMemoryProfile profile)
        {
            WaveformPreamble preamble = channel.Settings.Preamble;
            double codesPerDivision = preamble.YIncrement > 0 ? channel.Settings.VoltsPerDivision / preamble.YIncrement : 0;
            double across = frame.Settings.SecondsPerDivision > 0
                ? channel.Codes.Length * preamble.XIncrement / frame.Settings.SecondsPerDivision
                : 0;
            bool codesRight = Math.Abs(codesPerDivision - RigolCodesPerDivision) < 0.5;
            bool acrossRight = Math.Abs(across - profile.ScreenDivisions) < 0.1;
            return (codesRight && acrossRight, DeepCaptureTestWording.ScaleLine(codesPerDivision, across, profile.ScreenDivisions, codesRight, acrossRight));
        }

        // ###########################################################################################
        // Each depth set and read back - only while it runs: set while stopped, the DS2202A keeps the depth it had and says no
        // error (2026-11-30) - and then the depth found, and stopped again when it was found stopped. The depths it did not keep.
        // ###########################################################################################
        private async Task<IReadOnlyList<string>> SetEveryDepthAsync(
            DeepMemoryProfile profile, string foundDepth, bool foundRunning, CancellationToken cancellationToken)
        {
            var refused = new List<string>();
            try
            {
                if (!foundRunning)
                {
                    await this.thisScope.SendAsync(":RUN", cancellationToken);
                }

                foreach (long depth in profile.Depths)
                {
                    await this.thisScope.SendAsync(":ACQuire:MDEPth " + depth.ToString(CultureInfo.InvariantCulture), cancellationToken);
                    string answer = (await this.thisScope.QueryLineAsync(":ACQuire:MDEPth?", cancellationToken)).Trim();
                    if (!double.TryParse(answer, NumberStyles.Float, CultureInfo.InvariantCulture, out double kept) || Math.Abs(kept - depth) > 0.5)
                    {
                        refused.Add(DeepCaptureTestWording.RefusedDepth(depth, answer));
                    }
                }
            }
            finally
            {
                await ScopePutBack.QuietlyAsync(this.thisScope, [":ACQuire:MDEPth " + foundDepth, foundRunning ? string.Empty : ":STOP"]);
            }

            return refused;
        }

        // Every setting as found - asked of a scope found running only once it runs again: a depth set back restarts it, and
        // asked at once the DS2202A says "STOP" (2026-12-01).
        private async Task CheckPutBackAsync(ScopeSnapshot found, Action<string, DeepTestOutcome, string> done, CancellationToken cancellationToken)
        {
            try
            {
                if (found.Running)
                {
                    await ScopePutBack.RunningAgainQuietlyAsync(this.thisScope, this.thisPause ?? Task.Delay);
                }

                IReadOnlyList<string> changed = found.ChangesTo(await ScopeSnapshot.TakeAsync(this.thisScope, cancellationToken));
                done(
                    PutBackStep,
                    changed.Count == 0 ? DeepTestOutcome.Passed : DeepTestOutcome.Failed,
                    changed.Count == 0 ? "Every setting the test touched is as it was found." : string.Join(" ", changed));
            }
            catch (Exception ex) when (ex is not OperationCanceledException)
            {
                done(PutBackStep, DeepTestOutcome.Failed, $"The scope did not answer: {ex.Message}");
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
        // "Rigol DS: memory 14k to 56M points, 14 divisions across, 2 GSa/s, 250k points a read, 200KB/s."
        public static string ProfileLine(DeepMemoryProfile profile) =>
            $"{profile.Family}: memory {VirtualScopeWording.Count(profile.Depths.Min())} to {VirtualScopeWording.DepthText(profile.Depths.Max())}, " +
            $"{profile.ScreenDivisions} divisions across, {VirtualScopeWording.SampleRateText(profile.FastestSampleRate)}, " +
            $"{VirtualScopeWording.Count(profile.PointsPerRead)} points a read, {ScopeModelNumbers.BytesPerSecondText(profile.ReadBytesPerSecond)}.";

        // "1,400 points at 1V/div and 50us/div."
        // A screen read of no points: the waveform reader's read range lies past the screen's points (left there by a deep
        // read not put back - 2026-12-01, a build of that day).
        public const string NoScreenPoints = "The scope sent none of its screen's points - its read range is set outside them.";

        public static string PointsLine(VirtualScopeFrame frame, VirtualScopeChannel channel) =>
            $"{channel.Codes.Length.ToString("N0", CultureInfo.InvariantCulture)} points at " +
            $"{BaselineSettingWords.VoltsDiv(channel.Settings.VoltsPerDivision) ?? "?"}/div and " +
            $"{BaselineSettingWords.TimeDiv(frame.Settings.SecondsPerDivision) ?? "?"}/div.";

        public static string ScaleLine(double codesPerDivision, double across, int divisions, bool codesRight, bool acrossRight)
        {
            string codes = codesRight
                ? $"{DeepCaptureTest.RigolCodesPerDivision:0} codes a division"
                : $"{codesPerDivision.ToString("0.#", CultureInfo.InvariantCulture)} codes a division, where {DeepCaptureTest.RigolCodesPerDivision:0} were expected";
            string screen = acrossRight
                ? $"{divisions} divisions across, as the model says"
                : $"{across.ToString("0.#", CultureInfo.InvariantCulture)} divisions across - the model says {divisions}";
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

        // "198KB/s - the model says 200KB/s"
        public static string SpeedLine(double measured, DeepMemoryProfile profile) =>
            $"{ScopeModelNumbers.BytesPerSecondText(measured)} - the model says {ScopeModelNumbers.BytesPerSecondText(profile.ReadBytesPerSecond)}.";

        // "Memory depth: 56000000 when found, 14000000 now."
        public static string ChangedSetting(string name, string found, string now) =>
            $"{name}: {(found.Length == 0 ? "nothing" : found)} when found, {(now.Length == 0 ? "nothing" : now)} now.";

        // ###########################################################################################
        // The results as copied for the "Feedback" tab: what was tested, when, by which CRT, and each step.
        // ###########################################################################################
        public static string ResultsText(string model, string crtVersion, DateTime when, DeepTestResult result) =>
            string.Join(
                Environment.NewLine,
                new[]
                {
                    $"\"Test deep capture\" on {model}, {when.ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture)}, CRT {crtVersion}: " +
                    (result.Passed ? "passed" : "not passed"),
                }.Concat(result.Steps.Select(step => $"- {step.Name}: {OutcomeText(step.Outcome)}{(step.Detail.Length > 0 ? " - " + step.Detail : string.Empty)}")));

        public static string OutcomeText(DeepTestOutcome outcome) => outcome switch
        {
            DeepTestOutcome.Passed => "passed",
            DeepTestOutcome.Failed => "failed",
            _ => "skipped",
        };
    }
}
