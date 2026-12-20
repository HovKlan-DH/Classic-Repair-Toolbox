using Handlers.DataHandling;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // "TRY IT" BESIDE A DEEP CAPTURE'S VALUE (owner request, 2026-12-03: "We need to help the user as best as possible to find these
    // commands to insert here, so it does not become a bottleneck"): what the oscilloscope connected says of it, in plain words, for whoever
    // types it. It fills in nothing (owner decision, 2026-12-01: "error prone ... people complain that the 'fill data from scope' does
    // not work"): its answer is read beside the box, and what is typed stays the user's.
    //
    //   - how CRT reads its points: whether it answers the question CRT asks of them as the family chosen does;
    //   - the memory depths: each one typed set and read back, and the one found put back - with none typed, the one it is set to;
    //   - the fastest sample rate: what it samples at as it is set.
    //
    // The rest is asked by "Test deep capture" as a whole (DeepCaptureTest), as a capture of its own is needed for it - and the divisions
    // across the screen and the read speed it measures (no values of the model since 2026-12-05).
    // ###########################################################################################
    public static class DeepValueTrial
    {
        public const string NoFamily = "Choose how CRT reads its points first - CRT knows what to ask by that.";

        public static bool CanTry(ScopeModelField field) =>
            field.Key is ScopeModelFields.FamilyKey or ScopeModelFields.DepthsKey or ScopeModelFields.SampleRateKey;

        // What the oscilloscope says of the model's value `key` - as typed in `model`.
        public static async Task<ScopeTrialOutcome> TryAsync(
            IScopeClient scope,
            MainDocument.OscilloscopeRow model,
            string key,
            CancellationToken cancellationToken)
        {
            ArgumentNullException.ThrowIfNull(scope);
            ArgumentNullException.ThrowIfNull(model);

            if (WaveformFamilies.Find(model.WaveformReading) is null)
            {
                return new ScopeTrialOutcome(false, NoFamily);
            }

            // Each asks the oscilloscope by the model's own commands - those it needs filled in first.
            // A scope that picks its memory depth by itself is only asked what it holds - where its model has a reading of it.
            ScopeCommands commands = ScopeCommands.Of(model);
            IReadOnlyList<ScopeCommand> needed = key == ScopeModelFields.DepthsKey && !commands.SetsDepth
                ? [.. new[] { ScopeCommand.QueryMemoryDepth }.Where(commands.Has)]
                : DeepValueTrial.NeededFor(key);
            if (DeepCaptureCommands.Problem(commands, needed) is { } missing)
            {
                return new ScopeTrialOutcome(false, missing);
            }

            return key switch
            {
                ScopeModelFields.FamilyKey => await DeepValueTrial.TryFamilyAsync(scope, commands, cancellationToken).ConfigureAwait(false),
                ScopeModelFields.DepthsKey => await DeepValueTrial.TryDepthsAsync(scope, commands, model.MemoryDepths, cancellationToken).ConfigureAwait(false),
                ScopeModelFields.SampleRateKey => await DeepValueTrial.TrySampleRateAsync(scope, commands, model.FastestSampleRate, cancellationToken).ConfigureAwait(false),
                _ => throw new ArgumentOutOfRangeException(nameof(key), key, "A value with nothing to ask the oscilloscope"),
            };
        }

        // ###########################################################################################
        // The commands trying the value `key` sends: its points' scale for the family; the depth read, set, the status, running and
        // stopping for the depths; and the sample rate for the fastest sample rate.
        // ###########################################################################################
        internal static IReadOnlyList<ScopeCommand> NeededFor(string key) => key switch
        {
            ScopeModelFields.FamilyKey => [ScopeCommand.QueryWaveformPreamble],
            ScopeModelFields.DepthsKey => DepthCommands,
            ScopeModelFields.SampleRateKey => [ScopeCommand.QuerySampleRate],
            _ => [],
        };

        internal static readonly IReadOnlyList<ScopeCommand> DepthCommands =
        [
            ScopeCommand.QueryMemoryDepth,
            ScopeCommand.SetMemoryDepth,
            ScopeCommand.QueryActiveTrigger,
            ScopeCommand.Run,
            ScopeCommand.Stop,
        ];

        private static async Task<ScopeTrialOutcome> TryFamilyAsync(IScopeClient scope, ScopeCommands commands, CancellationToken cancellationToken)
        {
            WaveformFamily family = commands.Family;
            string answer;

            try
            {
                answer = await commands.AskAsync(scope, ScopeCommand.QueryWaveformPreamble, cancellationToken).ConfigureAwait(false);
            }
            catch (InvalidOperationException ex)
            {
                // An answer of another shape than the family's - a line where a block of bytes was expected, say.
                return new ScopeTrialOutcome(false, $"{ex.Message} - that is not how {family.Makers} say their points' scale, and CRT cannot read them.");
            }

            return WaveformPreamble.TryParse(answer) is null
                ? new ScopeTrialOutcome(false, $"The scope answered \"{answer}\", which is not how {family.Makers} say their points' scale - CRT cannot read them.")
                : new ScopeTrialOutcome(true, $"The scope says its points' scale as {family.Makers} do - CRT can read them.");
        }

        private static async Task<ScopeTrialOutcome> TryDepthsAsync(IScopeClient scope, ScopeCommands commands, string? typed, CancellationToken cancellationToken)
        {
            string found = await commands.AskAsync(scope, ScopeCommand.QueryMemoryDepth, cancellationToken).ConfigureAwait(false);

            // A scope that picks its depth by itself: nothing is set - what it holds now is all there is to say, where it says it.
            if (!commands.SetsDepth)
            {
                return new ScopeTrialOutcome(true, DeepValueTrial.NoDepthToSet(commands, found));
            }

            if (!ScopeModelNumbers.TryParsePointsList(typed, out IReadOnlyList<long> depths))
            {
                return new ScopeTrialOutcome(
                    false,
                    $"Its memory depth is {DeepValueTrial.PointsOf(found)} now - type every choice of its acquire menu here, and \"Try it\" tries each of them.");
            }

            bool running = !string.Equals(
                await commands.AskAsync(scope, ScopeCommand.QueryActiveTrigger, cancellationToken).ConfigureAwait(false),
                ScopeAnswers.Stopped,
                StringComparison.OrdinalIgnoreCase);
            IReadOnlyList<string> refused = await DeepValueTrial.SetEveryDepthAsync(scope, commands, depths, found, running, cancellationToken).ConfigureAwait(false);

            return refused.Count == 0
                ? new ScopeTrialOutcome(true, $"The scope took every one of them, and is back at {DeepValueTrial.PointsOf(found)}.")
                : new ScopeTrialOutcome(false, string.Join(" ", refused) + " Take those out, or see whether another channel is on.");
        }

        // What "Try it" says of the depths of a scope no depth is set on: one whose family picks it by itself, or a model with no
        // commands for it - what it holds now where it says so.
        internal static string NoDepthToSet(ScopeCommands commands, string found)
        {
            string holds = found.Length > 0 ? $"Its memory holds {DeepValueTrial.PointsOf(found)} now. " : string.Empty;
            string why = commands.Family.SetsDepth
                ? "This model has no commands reading and setting a memory depth, so CRT takes what the scope holds"
                : $"{commands.Family.Makers} pick the depth by themselves";

            return $"{holds}{why} - type the most it holds with one channel on.";
        }

        // ###########################################################################################
        // Each depth set and read back - only while it runs: set while stopped, the DS2202A keeps the depth it had and says no
        // error (2026-11-30) - and then the depth found, and stopped again when it was found stopped. The depths it did not keep, said.
        // Where "Run" may itself name a sweep (WaveformFamily.SweepSetsRunning - Siglent's "TRIG_MODE AUTO"), the sweep of a scope
        // found stopped is read first and put back before it is stopped again.
        // ###########################################################################################
        internal static async Task<IReadOnlyList<string>> SetEveryDepthAsync(
            IScopeClient scope, ScopeCommands commands, IReadOnlyList<long> depths, string foundDepth, bool foundRunning, CancellationToken cancellationToken)
        {
            var refused = new List<string>();
            ScopeSetting sweepBack = new(string.Empty);

            try
            {
                if (!foundRunning)
                {
                    if (commands.Family.SweepSetsRunning && commands.Has(ScopeCommand.SetTriggerSweep))
                    {
                        string sweep = await commands.AskAsync(scope, ScopeCommand.QueryTriggerSweep, cancellationToken).ConfigureAwait(false);
                        sweepBack = sweep.Length > 0 ? commands.Setting(ScopeCommand.SetTriggerSweep, ScopeCommand.QueryTriggerSweep, sweep) : sweepBack;
                    }

                    foreach (string run in ScopeFormatting.SplitCommands(commands[ScopeCommand.Run]))
                    {
                        await scope.SendAsync(run, cancellationToken).ConfigureAwait(false);
                    }
                }

                foreach (long depth in depths)
                {
                    foreach (string set in ScopeFormatting.SplitCommands(
                                 commands.Fill(ScopeCommand.SetMemoryDepth, depth.ToString(CultureInfo.InvariantCulture))))
                    {
                        await scope.SendAsync(set, cancellationToken).ConfigureAwait(false);
                    }

                    string answer = await commands.AskAsync(scope, ScopeCommand.QueryMemoryDepth, cancellationToken).ConfigureAwait(false);

                    if (!double.TryParse(answer, NumberStyles.Float, CultureInfo.InvariantCulture, out double kept) || Math.Abs(kept - depth) > 0.5)
                    {
                        refused.Add(DeepCaptureTestWording.RefusedDepth(depth, DeepValueTrial.PointsOf(answer)));
                    }
                }
            }
            finally
            {
                await ScopePutBack.QuietlyAsync(
                        scope,
                        commands,
                        [
                            commands.Setting(ScopeCommand.SetMemoryDepth, ScopeCommand.QueryMemoryDepth, foundDepth),
                            sweepBack,
                            foundRunning ? new ScopeSetting(string.Empty) : commands.Plain(ScopeCommand.Stop),
                        ])
                    .ConfigureAwait(false);
            }

            return refused;
        }

        private static async Task<ScopeTrialOutcome> TrySampleRateAsync(IScopeClient scope, ScopeCommands commands, string? typed, CancellationToken cancellationToken)
        {
            string answer = await commands.AskAsync(scope, ScopeCommand.QuerySampleRate, cancellationToken).ConfigureAwait(false);

            if (!double.TryParse(answer, NumberStyles.Float, CultureInfo.InvariantCulture, out double rate) || rate <= 0)
            {
                return new ScopeTrialOutcome(false, $"The scope answered \"{answer}\", which is no sample rate CRT can read.");
            }

            string now = $"It samples at {VirtualScopeWording.SampleRateText(rate)} as it is set now";

            if (!ScopeModelNumbers.TryParseSampleRate(typed, out double fastest))
            {
                return new ScopeTrialOutcome(false, now + " - set its time per division to the fastest with only channel 1 on, and try again: that is the number.");
            }

            return rate > fastest * 1.001
                ? new ScopeTrialOutcome(false, now + ", faster than typed.")
                : new ScopeTrialOutcome(true, rate < fastest * 0.999 ? now + " - its fastest time per division shows its fastest rate." : now + ".");
        }

        private static string PointsOf(string answer) =>
            double.TryParse(answer, NumberStyles.Float, CultureInfo.InvariantCulture, out double points) && points is >= 1 and < 1e12
                ? VirtualScopeWording.DepthText((long)Math.Round(points))
                : answer.Length == 0 ? "not answered" : answer;
    }
}
