using System;
using System.Collections.Generic;
using System.Globalization;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // WHAT A TRACE MEASURES, WORKED OUT BY CRT FROM ITS POINTS - the same way whichever oscilloscope sent them
    // (2026-11-30). Checked against a DS2202A's own readouts on its 1 kHz probe signal:
    // Max 3.08 V, Min -80 mV, Vpp 3.16 V, Avg 1.50 V and a period of 1.000 ms, the same to the last digit.
    //
    // Top and Base are the 95th and 5th percentile, the levels a square wave sits at, its overshoot and noise aside. A
    // frequency needs two rising edges on screen, each counted once a point has passed the middle by a tenth of the swing
    // (so noise on a level counts as none) and placed between the two points either side of the middle: to a whole point, it
    // jumped about with every trace. The reading is in TTL's levels: at most 0.8 V low, at least 2.0 V high.
    // ###########################################################################################
    public sealed record TraceMeasurements(
        double Maximum,
        double Minimum,
        double Average,
        double Top,
        double Base,
        double? Frequency,
        double? Duty)
    {
        public const double LowAtMost = 0.8;
        public const double HighAtLeast = 2.0;

        // Less swing than this between Top and Base is a steady level.
        public const double SteadySwing = 0.5;

        public double PeakToPeak => this.Maximum - this.Minimum;

        // ###########################################################################################
        // The measurements of a trace, or null with fewer than two points.
        // ###########################################################################################
        public static TraceMeasurements? Of(IReadOnlyList<double> volts, double secondsPerPoint)
        {
            if (volts.Count < 2)
            {
                return null;
            }

            var sorted = new double[volts.Count];
            double sum = 0;
            for (int i = 0; i < volts.Count; i++)
            {
                sorted[i] = volts[i];
                sum += volts[i];
            }

            Array.Sort(sorted);
            int count = sorted.Length;
            double top = sorted[(int)(count * 0.95)];
            double bottom = sorted[(int)(count * 0.05)];
            double swing = top - bottom;

            double? frequency = null;
            double? duty = null;
            if (swing >= TraceMeasurements.SteadySwing && secondsPerPoint > 0)
            {
                double middle = (top + bottom) / 2;
                double hysteresis = swing * 0.1;
                bool high = volts[0] > middle;
                int firstRise = -1;
                int lastRise = -1;
                int rises = 0;
                double firstAt = 0;
                double lastAt = 0;

                for (int i = 0; i < volts.Count; i++)
                {
                    if (!high && volts[i] > middle + hysteresis)
                    {
                        high = true;
                        lastAt = TraceMeasurements.CrossingBefore(volts, i, middle);
                        firstAt = firstRise < 0 ? lastAt : firstAt;
                        firstRise = firstRise < 0 ? i : firstRise;
                        lastRise = i;
                        rises++;
                    }
                    else if (high && volts[i] < middle - hysteresis)
                    {
                        high = false;
                    }
                }

                if (rises >= 2)
                {
                    int span = lastRise - firstRise;
                    frequency = (rises - 1) / ((lastAt - firstAt) * secondsPerPoint);

                    int above = 0;
                    for (int i = firstRise; i < lastRise; i++)
                    {
                        above += volts[i] > middle ? 1 : 0;
                    }

                    duty = (double)above / span;
                }
            }

            return new TraceMeasurements(sorted[count - 1], sorted[0], sum / count, top, bottom, frequency, duty);
        }

        // Where the trace last crossed `middle` on its way up to point `i`, between two points.
        private static double CrossingBefore(IReadOnlyList<double> volts, int i, double middle)
        {
            int above = i;

            while (above > 0 && volts[above - 1] > middle)
            {
                above--;
            }

            return above == 0 ? 0 : above - 1 + (middle - volts[above - 1]) / (volts[above] - volts[above - 1]);
        }

        public bool IsSteady => this.Top - this.Base < TraceMeasurements.SteadySwing;

        // ###########################################################################################
        // What the trace reads as, in the words a baseline's "Expected reading" uses where they fit.
        // ###########################################################################################
        public string Reading
        {
            get
            {
                if (this.IsSteady)
                {
                    return this.Average >= TraceMeasurements.HighAtLeast ? "High"
                        : this.Average <= TraceMeasurements.LowAtMost ? "Low"
                        : "In between - floating or weak?";
                }

                if (this.Frequency is not double hertz)
                {
                    return "Changing";
                }

                string duty = ((this.Duty ?? 0) * 100).ToString("0.#", CultureInfo.InvariantCulture);
                return $"Frequency {TraceMeasurements.FrequencyText(hertz)}, duty {duty}%";
            }
        }

        // ###########################################################################################
        // A frequency in six digits, as an oscilloscope's counter and a baseline's expected reading say it: a C64's PAL clock "985.249 kHz",
        // its NTSC one "1.02273 MHz".
        // ###########################################################################################
        public static string FrequencyText(double hertz) => PinReadingWords.Frequency(hertz);
    }
}
