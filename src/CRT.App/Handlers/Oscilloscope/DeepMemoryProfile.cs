using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // HOW CRT READS A MODEL'S TRACE AND DEEP MEMORY - its "family" (the deep capture plan, owner request 2026-12-01: "what kind
    // of extra information is needed, to support other scopes than mine?"). The commands for the points, their scale, the
    // memory and the trigger's state differ too much between makers to be typed into the main file as text, so each family is
    // code in CRT (WaveformFamily), and a model names the one it reads by. "Rigol DS" - the commands of Rigol's MSO2000A/DS2000A
    // programming guide - is the one tried on a scope, the owner's DS2202A; the others are written from their makers' programming
    // guides (owner request, 2026-12-20: "I do want to support all scopes in the list"). Which model reads by which is said by whoever
    // tries one ("Test deep capture"), never guessed from a name (owner decision, 2026-12-01).
    // ###########################################################################################
    public static class WaveformFamilies
    {
        public const string RigolDs = "Rigol DS";

        // Every family, in the order the editor lists them.
        public static readonly IReadOnlyList<WaveformFamily> Known =
        [
            RigolDsFamily.Instance,
            RigolDhoFamily.Instance,
            KeysightFamily.Instance,
            RohdeSchwarzRtaFamily.Instance,
            RohdeSchwarzMxoFamily.Instance,
            SiglentFamily.Instance,
            SiglentOlderFamily.Instance,
        ];

        public static readonly IReadOnlyList<string> All = [.. Known.Select(family => family.Name)];

        // The family named, in its own spelling - null for none CRT knows.
        public static string? Find(string? name) => WaveformFamilies.FamilyOf(name)?.Name;

        // The family named - null for none CRT knows.
        public static WaveformFamily? FamilyOf(string? name) =>
            WaveformFamilies.Known.FirstOrDefault(family => string.Equals(family.Name, name?.Trim(), StringComparison.OrdinalIgnoreCase));

        // The family a model's answers are read by: the one it names, and Rigol's - answers as they come - for one that names none.
        public static WaveformFamily Of(string? name) => WaveformFamilies.FamilyOf(name) ?? RigolDsFamily.Instance;

        // How many bytes a point takes as the family sends it - one for an 8-bit scope.
        public static int BytesPerPointOf(string family) => WaveformFamilies.Of(family).BytesPerPoint;
    }

    // ###########################################################################################
    // WHAT "TEST DEEP CAPTURE" MEASURED OF A MODEL ON THIS COMPUTER (owner request, 2026-12-05: "I do not understand the value for
    // the user to provide this, when it can be measured ... use the speed value from the test, that should be mandatory to pass,
    // before "Deep capture" can be run"; asked, "Read speed + X-axis"): how many divisions its screen's points span from left to right,
    // and how fast it sends its points - no values of the model any more, kept with the test's pass (UserSettings).
    // ###########################################################################################
    public sealed record DeepCaptureMeasured(int ScreenDivisions, double ReadBytesPerSecond);

    // A value of the model a deep capture cannot use as it is, and what is wrong - the keys of the values (ScopeModelFields) to look
    // at, which "Test deep capture" frames in "Edit my model".
    public sealed record DeepValueProblem(IReadOnlyList<string> Keys, string Text);

    // ###########################################################################################
    // A MODEL'S DEEP MEMORY, as its values in the main file and what "Test deep capture" measured say it: the family it is read
    // by, the memory depths it offers with one channel on, the divisions across its screen (measured) and down it, its fastest
    // sample rate with one channel on, the most points one read gives and how fast it sends them (measured). They decide how its
    // memory fills (DeepMemoryPlan), how it is read (DeepMemoryReader) and how much a pin's capture holds:
    //
    //   A PIN'S CAPTURE READS THE DEEPEST MEMORY THAT TAKES PinReadSeconds OR LESS (PinDepth; owner's decision, 2026-12-01: 1.4M
    //   points and "All of it" on his DS2202A, at the time per division the pin's baseline is measured at - 7 to 8 s, by the read
    //   speed measured; kept on 2026-12-02, with 8.4 s a pin and 140k at 2 s the choice).
    //
    // The values are read as typed by ScopeModelNumbers, the model editor's rules too.
    // ###########################################################################################
    public sealed record DeepMemoryProfile(
        string Family,
        IReadOnlyList<long> Depths,
        int ScreenDivisions,
        double FastestSampleRate,
        long PointsPerRead,
        double ReadBytesPerSecond,
        int DivisionsDown = Geometry.VirtualScopeGeometry.VerticalDivisions)
    {
        // Well over what the decided depth takes: a read speed measured a little slower chose the next depth down, unsaid (2026-12-02).
        public const double PinReadSeconds = 12;

        public int BytesPerPoint => WaveformFamilies.BytesPerPointOf(this.Family);

        // The deepest memory a pin's capture reads within PinReadSeconds - the least there is when none does.
        public long PinDepth =>
            this.Depths.Where(depth => this.ReadSecondsOf(depth) <= PinReadSeconds).DefaultIfEmpty(this.Depths.Min()).Max();

        public double ReadSecondsOf(long points) => points * this.BytesPerPoint / this.ReadBytesPerSecond;

        // ###########################################################################################
        // The profile of a model's values as typed, with what "Test deep capture" measured - null, with what is wrong said, when
        // any value is missing or cannot be read.
        // ###########################################################################################
        public static DeepMemoryProfile? Read(
            string? family,
            string? depths,
            string? fastestSampleRate,
            string? pointsPerRead,
            string? divisionsDown,
            DeepCaptureMeasured measured,
            out IReadOnlyList<DeepValueProblem> problems)
        {
            ArgumentNullException.ThrowIfNull(measured);

            var said = new List<DeepValueProblem>();
            void Said(string key, string text) => said.Add(new DeepValueProblem([key], text));

            string? known = WaveformFamilies.Find(family);
            if (known == null)
            {
                Said(ScopeModelFields.FamilyKey, string.IsNullOrWhiteSpace(family)
                    ? "No way of reading its trace is chosen."
                    : $"CRT has no way of reading \"{family!.Trim()}\" - choose one of {string.Join(", ", WaveformFamilies.All)}.");
            }

            IReadOnlyList<long>? depthList = ScopeModelNumbers.TryParsePointsList(depths, out IReadOnlyList<long> parsedDepths) ? parsedDepths : null;
            if (depthList == null)
            {
                Said(ScopeModelFields.DepthsKey, "Memory depths: " + ScopeModelNumbers.PointsListProblem(depths));
            }

            double rate = 0;
            if (!ScopeModelNumbers.TryParseSampleRate(fastestSampleRate, out rate))
            {
                Said(ScopeModelFields.SampleRateKey, "Fastest sample rate: " + ScopeModelNumbers.SampleRateProblem);
            }

            long perRead = 0;
            if (!ScopeModelNumbers.TryParsePoints(pointsPerRead, out perRead))
            {
                Said(ScopeModelFields.PointsPerReadKey, "Points a read: " + ScopeModelNumbers.PointsProblem);
            }

            // 8 on most oscilloscopes, so empty is no problem.
            int down = Geometry.VirtualScopeGeometry.VerticalDivisions;
            if (!string.IsNullOrWhiteSpace(divisionsDown) && !ScopeModelNumbers.TryParseDivisions(divisionsDown, out down))
            {
                Said(ScopeModelFields.DivisionsDownKey, "Y-axis divisions: " + ScopeModelNumbers.DivisionsDownProblem);
            }

            problems = said;
            return said.Count == 0
                ? new DeepMemoryProfile(known!, depthList!, measured.ScreenDivisions, rate, perRead, measured.ReadBytesPerSecond, down)
                : null;
        }
    }

    // ###########################################################################################
    // A model's deep-memory values as they are typed into the main file and the model editor - with their units, as the time
    // and volts steps are: points as "14k", "1.4M" or "250000", a sample rate as "2GSa/s", "500MSa/s" or "2G". A read speed is
    // said as "200KB/s" (a thousand bytes a KB, as a network is counted). Each rule's sentence is what the editor says under a
    // value it cannot read.
    // ###########################################################################################
    public static class ScopeModelNumbers
    {
        public const string PointsProblem = "Write a number of points, such as 250k or 1.4M.";

        public const string DivisionsDownProblem = "Write how many divisions the screen has from top to bottom, such as 8 or 10 - or leave it empty for 8.";

        public const string SampleRateProblem = "Write a sample rate with its unit, such as 2GSa/s or 500MSa/s.";

        public static bool TryParsePoints(string? text, out long points)
        {
            points = 0;
            if (!ScopeModelNumbers.TryParseScaled(text, [("k", 1e3), ("m", 1e6), ("g", 1e9)], out double value)
                || value < 1 || value > 1e10 || Math.Abs(value - Math.Round(value)) > 1e-6)
            {
                return false;
            }

            points = (long)Math.Round(value);
            return true;
        }

        public static bool TryParsePointsList(string? text, out IReadOnlyList<long> list)
        {
            var parsed = new List<long>();
            list = parsed;
            string[] parts = (text ?? string.Empty).Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
            foreach (string part in parts)
            {
                if (!ScopeModelNumbers.TryParsePoints(part, out long points))
                {
                    return false;
                }

                parsed.Add(points);
            }

            return parsed.Count > 0;
        }

        // What is wrong with a list of depths - the steps CRT cannot read named.
        public static string PointsListProblem(string? text)
        {
            string[] unreadable = (text ?? string.Empty)
                .Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
                .Where(part => !ScopeModelNumbers.TryParsePoints(part, out _))
                .ToArray();
            return unreadable.Length == 0
                ? "Write every memory depth it offers with one channel, separated by commas, such as 14k,140k,1.4M."
                : $"CRT cannot read {string.Join(", ", unreadable.Select(part => $"\"{part}\""))} - write each as points, such as 14k or 1.4M.";
        }

        public static bool TryParseDivisions(string? text, out int divisions) =>
            int.TryParse(text?.Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out divisions) && divisions is >= 4 and <= 30;

        public static bool TryParseSampleRate(string? text, out double samplesPerSecond)
        {
            samplesPerSecond = 0;
            string trimmed = (text ?? string.Empty).Trim();
            foreach (string unit in new[] { "sa/s", "s/s", "sps" })
            {
                if (trimmed.EndsWith(unit, StringComparison.OrdinalIgnoreCase))
                {
                    trimmed = trimmed[..^unit.Length];
                    break;
                }
            }

            return ScopeModelNumbers.TryParseScaled(trimmed, [("k", 1e3), ("m", 1e6), ("g", 1e9)], out samplesPerSecond)
                && samplesPerSecond >= 1e3 && samplesPerSecond <= 1e12;
        }

        // A read speed as it is said: "200KB/s", "1.5MB/s".
        public static string BytesPerSecondText(double bytesPerSecond) => bytesPerSecond >= 1e6
            ? (bytesPerSecond / 1e6).ToString("0.##", CultureInfo.InvariantCulture) + "MB/s"
            : (bytesPerSecond / 1e3).ToString("0", CultureInfo.InvariantCulture) + "KB/s";

        // A number, then perhaps one of `units` (its letters, any capitals) - a space between allowed.
        private static bool TryParseScaled(string? text, IReadOnlyList<(string Unit, double Scale)> units, out double value)
        {
            value = 0;
            string trimmed = (text ?? string.Empty).Trim();
            if (trimmed.Length == 0)
            {
                return false;
            }

            double scale = 1;
            foreach ((string unit, double unitScale) in units)
            {
                if (unit.Length > 0 && trimmed.EndsWith(unit, StringComparison.OrdinalIgnoreCase))
                {
                    trimmed = trimmed[..^unit.Length].TrimEnd();
                    scale = unitScale;
                    break;
                }
            }

            if (!double.TryParse(trimmed, NumberStyles.Float, CultureInfo.InvariantCulture, out double number) || !double.IsFinite(number))
            {
                return false;
            }

            value = number * scale;
            return true;
        }
    }
}
