using System;
using System.Globalization;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // THE NUMBERS THAT TURN AN OSCILLOSCOPE'S RAW POINTS INTO VOLTS AND SECONDS - the ten a Rigol answers to
    // ":WAVeform:PREamble?" (format, type, points, count, x increment, x origin, x reference, y increment, y origin,
    // y reference), as "0,0,1400,1,2.000000e-06,-1.400000e-03,0,8.000000e-02,-75,127" from a DS2202A at 200 us/div.
    //
    // Rigol's reading: a point's volts are (code - y origin - y reference) x
    // y increment. Keysight's preamble has the same ten numbers but its y origin is in VOLTS - (code - y reference) x y
    // increment + y origin - so every other maker's scale is turned into Rigol's ten numbers before it is read here
    // (WaveformFamily.Read, ScopeAnswers.Preamble).
    // ###########################################################################################
    public sealed record WaveformPreamble(
        int Points,
        double XIncrement,
        double XOrigin,
        double XReference,
        double YIncrement,
        double YOrigin,
        double YReference)
    {
        // ###########################################################################################
        // The ten numbers, or null for anything else - a number short, one that is no number, or an increment that is not
        // positive (no scale can come of it).
        // ###########################################################################################
        public static WaveformPreamble? TryParse(string? answer)
        {
            string[] parts = (answer ?? string.Empty).Split(',');
            if (parts.Length != 10)
            {
                return null;
            }

            var values = new double[10];
            for (int i = 0; i < parts.Length; i++)
            {
                if (!double.TryParse(parts[i].Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out values[i])
                    || !double.IsFinite(values[i]))
                {
                    return null;
                }
            }

            if (values[4] <= 0 || values[7] <= 0)
            {
                return null;
            }

            return new WaveformPreamble((int)values[2], values[4], values[5], values[6], values[7], values[8], values[9]);
        }

        // ###########################################################################################
        // Each raw point in volts.
        // ###########################################################################################
        public double[] VoltsOf(ReadOnlySpan<byte> codes)
        {
            var volts = new double[codes.Length];
            for (int i = 0; i < codes.Length; i++)
            {
                volts[i] = (codes[i] - this.YOrigin - this.YReference) * this.YIncrement;
            }

            return volts;
        }

        // ###########################################################################################
        // When a point was measured, the trigger being 0.
        // ###########################################################################################
        public double SecondsAt(int index) => this.XOrigin + (index - this.XReference) * this.XIncrement;
    }
}
