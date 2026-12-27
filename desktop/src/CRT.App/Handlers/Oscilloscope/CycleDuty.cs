using System;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // THE DUTY CYCLE OF A RECORDING (owner requests, 2026-12-04: "Can we include the "Duty cycle" ...", then, in the bottom row along the other
    // values and not where the pointer is: "Isn't "Duty" more for the general picture, and not one-frame?"): the share of its time the signal
    // is HIGH over its whole cycles - from its first rising edge to its last - above the middle between its top and its base, the levels a
    // square wave sits at, as an oscilloscope's "+Duty" is. Not "not 0 V": a low that sits at 0.3 V is low all the same. An edge counts once
    // past the middle by a tenth of the swing (noise on a level is none) - as TraceMeasurements counts them, which says the same of a live
    // screen.
    //
    // Of the WHOLE recording, so a replay says it the same on every frame, as its frequency (DeepReplay.Duty). Null for a steady trace, and
    // for fewer than two rising edges. The page's replay of a collection works it out the same way (CollectionReplay.js, duty) - a change
    // here goes there too.
    // ###########################################################################################
    public static class CycleDuty
    {
        // At most so many points are counted for its levels, evenly among more.
        private const long MostPointsForLevels = 200_000;

        // Of the points of `trace` from `from` up to `to` - all of them, unsaid.
        public static double? Of(DeepTrace trace, long from = 0, long to = long.MaxValue)
        {
            ArgumentNullException.ThrowIfNull(trace);

            byte[] codes = trace.Codes;
            long lo = Math.Max(0, from);
            long hi = Math.Min(codes.LongLength, to);

            if (hi - lo < 3)
            {
                return null;
            }

            (double top, double bottom) = CycleDuty.Levels(trace, lo, hi);

            if (top - bottom < TraceMeasurements.SteadySwing)
            {
                return null;
            }

            double middle = (top + bottom) / 2;
            double past = (top - bottom) / 10;

            // Which side of the middle each code is on, by a tenth of the swing - 0 between - and in halves how much of a point it counts as
            // high: one above the middle whole, one on it half, as a slow edge crosses it there.
            var side = new sbyte[256];
            var above = new byte[256];
            for (int code = 0; code < 256; code++)
            {
                double volts = trace.VoltsOf(code);
                side[code] = (sbyte)(volts > middle + past ? 1 : volts < middle - past ? -1 : 0);
                above[code] = (byte)(volts > middle ? 2 : volts == middle ? 1 : 0);
            }

            // The half points above the middle counted as they come, and how many there were at the first rising edge and at the last.
            int state = 0;
            long firstRise = -1;
            long lastRise = -1;
            long aboveSoFar = 0;
            long aboveAtFirst = 0;
            long aboveAtLast = 0;

            for (long j = lo; j < hi; j++)
            {
                byte code = codes[j];
                int now = side[code];

                if (now > 0 && state < 0)
                {
                    if (firstRise < 0)
                    {
                        firstRise = j;
                        aboveAtFirst = aboveSoFar;
                    }

                    lastRise = j;
                    aboveAtLast = aboveSoFar;
                }

                state = now != 0 ? now : state;
                aboveSoFar += above[code];
            }

            return lastRise > firstRise ? (aboveAtLast - aboveAtFirst) / (2.0 * (lastRise - firstRise)) : null;
        }

        // The top and the base of the points from `from` up to `to`: their 95th and 5th percentile, of a count of each code.
        private static (double Top, double Base) Levels(DeepTrace trace, long from, long to)
        {
            long step = Math.Max(1, (to - from + MostPointsForLevels - 1) / MostPointsForLevels);
            var counts = new long[256];
            long count = 0;

            for (long i = from; i < to; i += step)
            {
                counts[trace.Codes[i]]++;
                count++;
            }

            double At(double fraction)
            {
                long wanted = (long)Math.Floor(count * fraction);
                long seen = 0;

                for (int code = 0; code < 256; code++)
                {
                    seen += counts[code];
                    if (seen > wanted)
                    {
                        return trace.VoltsOf(code);
                    }
                }

                return trace.VoltsOf(255);
            }

            // Codes count up as volts do on every oscilloscope known - the other way round, the two change places.
            double high = At(0.95);
            double low = At(0.05);
            return (Math.Max(high, low), Math.Min(high, low));
        }
    }
}
