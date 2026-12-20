using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // WHAT AN OSCILLOSCOPE IS FOUND WITH, AND WHAT DIFFERS AFTERWARDS (the deep capture plan, 2026-12-01): every setting "Test
    // deep capture" may touch - the memory depth, the trigger's sweep, the waveform reader's
    // channel, mode, format and read range, the time and volts per division - and whether it runs. Taken before they touch
    // anything and compared after: the check that would have caught the DS2202A's traps (a depth set while stopped kept, a
    // read range left on the memory's) on any model. Asked by the model's own readings (ScopeCommands) - one it has none of is
    // left out.
    // ###########################################################################################
    public sealed record ScopeSnapshot(IReadOnlyDictionary<string, string> Settings, bool Running)
    {
        public const string DepthSetting = "Memory depth";
        public const string TimeDivSetting = "Time per division";
        public const string SweepSetting = "Trigger sweep";

        // The setting's name a person reads, the model's reading of it, and its command setting it back.
        private static readonly (string Name, ScopeCommand Query, ScopeCommand SetBack)[] Found =
        [
            (DepthSetting, ScopeCommand.QueryMemoryDepth, ScopeCommand.SetMemoryDepth),
            (SweepSetting, ScopeCommand.QueryTriggerSweep, ScopeCommand.SetTriggerSweep),
            ("Waveform channel", ScopeCommand.QueryWaveformSource, ScopeCommand.SetWaveformSource),
            ("Waveform mode", ScopeCommand.QueryWaveformMode, ScopeCommand.SetWaveformMode),
            ("Waveform format", ScopeCommand.QueryWaveformFormat, ScopeCommand.SetWaveformFormat),
            ("Read range start", ScopeCommand.QueryWaveformStart, ScopeCommand.SetWaveformStart),
            ("Read range end", ScopeCommand.QueryWaveformStop, ScopeCommand.SetWaveformStop),
            (TimeDivSetting, ScopeCommand.QueryTimeDiv, ScopeCommand.SetTimeDiv),
            ("Volts per division", ScopeCommand.QueryVoltsDiv, ScopeCommand.SetVoltsDiv),
        ];

        public static async Task<ScopeSnapshot> TakeAsync(IScopeClient scope, ScopeCommands commands, CancellationToken cancellationToken)
        {
            ArgumentNullException.ThrowIfNull(commands);

            // Each answer as CRT reads answers (WaveformFamily.Read) - and no memory depth of a scope that picks it by itself, where it
            // follows the time per division and whether it runs.
            var settings = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach ((string name, ScopeCommand query, _) in Found.Where(found => commands.Has(found.Query)))
            {
                if (name != DepthSetting || commands.SetsDepth)
                {
                    settings[name] = await commands.AskAsync(scope, query, cancellationToken);
                }
            }

            bool running = !commands.Has(ScopeCommand.QueryActiveTrigger) || !string.Equals(
                await commands.AskAsync(scope, ScopeCommand.QueryActiveTrigger, cancellationToken), ScopeAnswers.Stopped, StringComparison.OrdinalIgnoreCase);
            return new ScopeSnapshot(settings, running);
        }

        // ###########################################################################################
        // What differs in `now` from this, said setting by setting - none when it is as it was.
        // ###########################################################################################
        public IReadOnlyList<string> ChangesTo(ScopeSnapshot now)
        {
            var changed = this.Settings
                .Where(pair => now.Settings.ContainsKey(pair.Key) && !ScopeSnapshot.SameAnswer(pair.Value, now.Settings[pair.Key]))
                .Select(pair => DeepCaptureTestWording.ChangedSetting(pair.Key, pair.Value, now.Settings[pair.Key]))
                .ToList();
            if (now.Running != this.Running)
            {
                changed.Add(this.Running ? "It was running, and is stopped now." : "It was stopped, and runs now.");
            }

            return changed;
        }

        // ###########################################################################################
        // The commands that should have set back what differs in `now` - a stopped scope left running, or the reverse, by its
        // "Run" or "Stop" - the values of the model "Edit my model" frames when "Test deep capture" did not put everything back.
        // ###########################################################################################
        public IReadOnlyList<ScopeCommand> CommandsSettingBack(ScopeSnapshot now)
        {
            ArgumentNullException.ThrowIfNull(now);

            var commands = Found
                .Where(found => this.Settings.TryGetValue(found.Name, out string? before)
                                && now.Settings.TryGetValue(found.Name, out string? after) && !ScopeSnapshot.SameAnswer(before, after))
                .Select(found => found.SetBack)
                .ToList();
            if (now.Running != this.Running)
            {
                commands.Add(this.Running ? ScopeCommand.Run : ScopeCommand.Stop);
            }

            return commands;
        }

        // Two answers to one query alike - as numbers when both are ("1.400000e+06" and "1400000").
        public static bool SameAnswer(string a, string b) =>
            double.TryParse(a, NumberStyles.Float, CultureInfo.InvariantCulture, out double x)
            && double.TryParse(b, NumberStyles.Float, CultureInfo.InvariantCulture, out double y)
                ? Math.Abs(x - y) <= Math.Abs(x) * 1e-6
                : string.Equals(a.Trim(), b.Trim(), StringComparison.OrdinalIgnoreCase);
    }
}
