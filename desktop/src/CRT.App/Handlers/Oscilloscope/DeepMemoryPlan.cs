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
        // The deepest memory of the oscilloscopes whose memory CRT reads - Rigol's DS7000 and MSO8000, 500 million points.
        public const long MostPoints = 500_000_000;

        // ###########################################################################################
        // The part of the memory to read, as the oscilloscope counts it - from 1: all of it, or `around` points centred on
        // the trigger (the point at 0 s, from the memory's preamble), moved inside the memory where it would stick out.
        //
        // ### A memory deeper than MostPoints is refused (code review, 2026-12-07, Security): the preamble's count sizes the array
        // the memory is read into (DeepMemoryReader), and a faulty device, or anything answering at the address typed, had CRT set
        // aside up to 2 GB. Not the depth asked: a stopped oscilloscope refuses a new depth, and its whole memory is read then.
        // ###########################################################################################
        public static (long Start, long Count) Range(WaveformPreamble memory, long? around)
        {
            long points = memory.Points;

            if (points > MostPoints)
            {
                throw new InvalidOperationException(
                    $"The oscilloscope says its memory holds {points:N0} points - more than the {MostPoints:N0} of the deepest one CRT reads");
            }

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
