using System;
using System.Globalization;
using System.Linq;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // A BASELINE'S "Expected reading" FROM ITS DEEP CAPTURE (owner decision, 2026-12-01), in the words the 13,862 published
    // baselines use (counted 2026-12-02): by what the pin is - its direction on the pinout - then by what it does:
    //
    //   - "Not connected" for a pin the pinout says is; "0V (GND)" for a ground pin at 0 V; a supply pin its voltage and its rail,
    //     "4.8V (+5VDC power rail)";
    //   - a steady level "Low" (0.8 V or less), "High" (2.0 V or more) or "Floating" between;
    //   - anything changing "Pulsing" - but a regular clock its frequency, six digits as the published ones: "1.02272 MHz",
    //     "985.232 kHz".
    //
    // It is filled in only where the baseline has none: a reading typed is never replaced - but by a clock's frequency, measured here
    // and now (owner request, 2026-12-03: "show the frequency in the "Expected reading""; BaselineSettingWords.Captured).
    // ###########################################################################################
    public static class PinReadingWords
    {
        public const string Low = "Low";
        public const string High = "High";
        public const string Floating = "Floating";
        public const string Pulsing = "Pulsing";
        public const string Ground = "0V (GND)";
        public const string NotConnected = "Not connected";

        // A supply measured this near a rail's voltage is that rail: a +5 V pin reads 4.5 V to 5.5 V on the published boards.
        private static readonly double[] Rails = [3.3, 5, 9, 12, -5, -9, -12];
        private const double RailWithin = 0.15;

        // A clock has at least this many periods in the capture, all of them this near their average.
        private const int ClockPeriodsLeast = 20;
        private const double ClockSpread = 0.03;
        private const double ClockFurthest = 0.25;

        // The points measured at most - every so many of more; the clock's own are all of them.
        private const long MostPointsMeasured = 200_000;

        public static string Of(DeepTrace trace, string? direction)
        {
            ArgumentNullException.ThrowIfNull(trace);

            TraceMeasurements? measured = trace.MeasureBetween(0, trace.Count, MostPointsMeasured);

            if (string.Equals(direction?.Trim(), "Not connected", StringComparison.OrdinalIgnoreCase))
            {
                return NotConnected;
            }

            if (measured is null)
            {
                return string.Empty;
            }

            bool steady = measured.IsSteady;

            if (steady && string.Equals(direction?.Trim(), "Ground", StringComparison.OrdinalIgnoreCase) && Math.Abs(measured.Average) < TraceMeasurements.SteadySwing)
            {
                return Ground;
            }

            if (steady && string.Equals(direction?.Trim(), "Power", StringComparison.OrdinalIgnoreCase) && Math.Abs(measured.Average) >= TraceMeasurements.HighAtLeast)
            {
                return PinReadingWords.Supply(measured.Average);
            }

            return steady
                ? measured.Average <= TraceMeasurements.LowAtMost ? Low : measured.Average >= TraceMeasurements.HighAtLeast ? High : Floating
                : PinReadingWords.FrequencyOf(trace, measured) is double hertz ? PinReadingWords.Frequency(hertz) : Pulsing;
        }

        // Whether a reading is a frequency: "985.257 kHz".
        public static bool IsFrequency(string? reading) => reading?.TrimEnd().EndsWith("Hz", StringComparison.Ordinal) == true;

        // ###########################################################################################
        // Whether a probe held on the pin reads as one in the air, whatever else is wrong with the board: a ground pin, or one not
        // connected to anything - by the pinout alone, as a baseline's "Low" may not be what the pin reads today.
        // ###########################################################################################
        public static bool ReadsAsTheAir(string? direction) =>
            string.Equals(direction?.Trim(), "Ground", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(direction?.Trim(), NotConnected, StringComparison.OrdinalIgnoreCase);

        // "4.8V (+5VDC power rail)" - its voltage alone near no rail.
        internal static string Supply(double volts)
        {
            string measured = volts.ToString("0.0", CultureInfo.InvariantCulture) + "V";
            double rail = Rails.MinBy(nominal => Math.Abs(nominal - volts));

            return Math.Abs(rail - volts) <= Math.Abs(rail) * RailWithin
                ? $"{measured} ({(rail > 0 ? "+" : string.Empty)}{rail.ToString("0.#", CultureInfo.InvariantCulture)}VDC power rail)"
                : measured;
        }

        // Six digits in the unit people say it in: "1.02272 MHz", "985.240 kHz", "14.3180 MHz".
        internal static string Frequency(double hertz)
        {
            // Rounded first: 999,999.9996 Hz is a megahertz, never "1000.000 kHz".
            hertz = double.Parse(hertz.ToString("E5", CultureInfo.InvariantCulture), CultureInfo.InvariantCulture);

            (double scale, string unit) = hertz >= 1e6 ? (1e6, "MHz") : hertz >= 1e3 ? (1e3, "kHz") : (1, "Hz");
            double value = hertz / scale;
            int whole = value >= 100 ? 3 : value >= 10 ? 2 : 1;
            return value.ToString("F" + (6 - whole).ToString(CultureInfo.InvariantCulture), CultureInfo.InvariantCulture) + " " + unit;
        }

        // ###########################################################################################
        // The frequency of a regular clock as the oscilloscope says it: its own counter's number, where that is of this very clock - else
        // the recording's (ScopeCounter says why the two are not the same). Null for anything that is no clock.
        // ###########################################################################################
        internal static double? FrequencyOf(DeepTrace trace, TraceMeasurements measured) =>
            PinReadingWords.ClockOf(trace, measured) is not double own ? null
            : trace.Settings.CounterHertz is double counted && Math.Abs(counted / own - 1) < CounterWithin ? counted
            : own;

        private const double CounterWithin = 2e-4;

        // ###########################################################################################
        // The frequency of a regular clock in the recording - null for anything that is none: its rising edges through the middle of its
        // swing, all of the capture's, one period apart like the next - by the line through every one of them, as the first and the last alone
        // may each be a nanosecond off.
        // ###########################################################################################
        internal static double? ClockOf(DeepTrace trace, TraceMeasurements measured)
        {
            double[] edges = DeepReplay.CrossingsOf(trace, (measured.Top + measured.Base) / 2, "POS");

            if (edges.Length <= ClockPeriodsLeast)
            {
                return null;
            }

            double period = (edges[^1] - edges[0]) / (edges.Length - 1);
            double middle = (edges.Length - 1) / 2.0;
            double meanEdge = edges.Average();
            double along = 0;
            double indexes = 0;
            double squares = 0;

            for (int i = 0; i < edges.Length; i++)
            {
                along += (i - middle) * (edges[i] - meanEdge);
                indexes += (i - middle) * (i - middle);
            }

            for (int i = 1; i < edges.Length; i++)
            {
                double off = edges[i] - edges[i - 1] - period;

                if (Math.Abs(off) > period * ClockFurthest)
                {
                    return null;
                }

                squares += off * off;
            }

            return Math.Sqrt(squares / (edges.Length - 1)) <= period * ClockSpread ? indexes / along : null;
        }
    }
}
