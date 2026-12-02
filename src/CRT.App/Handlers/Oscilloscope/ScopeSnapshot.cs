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
    // read range left on the memory's) on any model. Rigol's commands (WaveformFamilies.RigolDs), channel 1 only.
    // ###########################################################################################
    public sealed record ScopeSnapshot(IReadOnlyDictionary<string, string> Settings, bool Running)
    {
        public const string DepthSetting = "Memory depth";
        public const string TimeDivSetting = "Time per division";

        // The setting's name a person reads, and its query.
        private static readonly (string Name, string Query)[] Found =
        [
            (DepthSetting, ":ACQuire:MDEPth?"),
            ("Trigger sweep", ":TRIGger:SWEep?"),
            ("Waveform channel", ":WAVeform:SOURce?"),
            ("Waveform mode", ":WAVeform:MODE?"),
            ("Waveform format", ":WAVeform:FORMat?"),
            ("Read range start", ":WAVeform:STARt?"),
            ("Read range end", ":WAVeform:STOP?"),
            (TimeDivSetting, ":TIMebase:SCALe?"),
            ("Volts per division", ":CHANnel1:SCALe?"),
        ];

        public static async Task<ScopeSnapshot> TakeAsync(IScopeClient scope, CancellationToken cancellationToken)
        {
            var settings = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach ((string name, string query) in Found)
            {
                settings[name] = (await scope.QueryLineAsync(query, cancellationToken)).Trim();
            }

            bool running = !string.Equals(
                (await scope.QueryLineAsync(":TRIGger:STATus?", cancellationToken)).Trim(), "STOP", StringComparison.OrdinalIgnoreCase);
            return new ScopeSnapshot(settings, running);
        }

        // ###########################################################################################
        // What differs in `now` from this, said setting by setting - none when it is as it was.
        // ###########################################################################################
        public IReadOnlyList<string> ChangesTo(ScopeSnapshot now)
        {
            var changed = this.Settings
                .Where(pair => !ScopeSnapshot.SameAnswer(pair.Value, now.Settings[pair.Key]))
                .Select(pair => DeepCaptureTestWording.ChangedSetting(pair.Key, pair.Value, now.Settings[pair.Key]))
                .ToList();
            if (now.Running != this.Running)
            {
                changed.Add(this.Running ? "It was running, and is stopped now." : "It was stopped, and runs now.");
            }

            return changed;
        }

        // Two answers to one query alike - as numbers when both are ("1.400000e+06" and "1400000").
        public static bool SameAnswer(string a, string b) =>
            double.TryParse(a, NumberStyles.Float, CultureInfo.InvariantCulture, out double x)
            && double.TryParse(b, NumberStyles.Float, CultureInfo.InvariantCulture, out double y)
                ? Math.Abs(x - y) <= Math.Abs(x) * 1e-6
                : string.Equals(a.Trim(), b.Trim(), StringComparison.OrdinalIgnoreCase);
    }
}
