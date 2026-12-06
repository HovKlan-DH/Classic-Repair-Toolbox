using System;
using System.Collections.Generic;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // WHAT OF THE OSCILLOSCOPE'S MEMORY A DEEP CAPTURE READS, AND IN WHICH BLOCKS (DeepMemoryReader) - only while stopped, in
    // :WAVeform:MODE RAW, any part of it by :WAVeform:STARt and :WAVeform:STOP. Measured on the owner's DS2202A, 2026-11-30:
    //   - a fixed depth fills ALL of it, at the fastest sample rate the time per division allows - so a shorter time per
    //     division gives more screens to replay, and, below 2 GSa/s, a deeper memory only more points in the one;
    //   - it is read at a flat 0.20 MB/s, a point a byte, whatever the block size - about 5 s a million points. Of each
    //     250k-point block the scope spends some 0.92 s before its first byte and 0.33 s sending it (2026-12-01), so the
    //     scope sets the pace; CRT reaches it only with Nagle off (ScopeScpiClient).
    // ###########################################################################################
    public static class DeepMemoryPlan
    {
        // ###########################################################################################
        // The part of the memory to read, as the oscilloscope counts it - from 1: all of it, or `around` points centred on
        // the trigger (the point at 0 s, from the memory's preamble), moved inside the memory where it would stick out.
        // ###########################################################################################
        public static (long Start, long Count) Range(WaveformPreamble memory, long? around)
        {
            long points = memory.Points;
            if (around is not long count || count >= points)
            {
                return (1, points);
            }

            double triggerIndex = memory.XReference - memory.XOrigin / memory.XIncrement;
            long start = (long)Math.Round(triggerIndex) - count / 2 + 1;
            return (Math.Clamp(start, 1, points - count + 1), count);
        }

        // ###########################################################################################
        // The part read in blocks with the `first` points round the trigger before all others - what tells whether the capture is
        // worth reading on (ProbeSlip) - then what is before them, and what is after.
        // ###########################################################################################
        public static IEnumerable<(long Start, long Count)> BlocksFromTheTrigger(WaveformPreamble memory, long start, long count, long blockPoints, long first)
        {
            (long middle, long most) = Range(memory, Math.Min(first, blockPoints));
            long from = Math.Clamp(middle, start, start + count - Math.Min(most, count));
            long length = Math.Min(most, count);

            yield return (from, length);

            foreach ((long Start, long Count) block in Blocks(start, from - start, blockPoints))
            {
                yield return block;
            }

            foreach ((long Start, long Count) block in Blocks(from + length, start + count - from - length, blockPoints))
            {
                yield return block;
            }
        }

        // The part read in blocks, each its own :WAVeform:STARt and :WAVeform:STOP - so the read can say how far it is.
        public static IEnumerable<(long Start, long Count)> Blocks(long start, long count, long blockPoints)
        {
            for (long done = 0; done < count; done += blockPoints)
            {
                yield return (start + done, Math.Min(blockPoints, count - done));
            }
        }
    }
}
