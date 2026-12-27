using System;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // ONE LONG TRACE FROM THE OSCILLOSCOPE'S DEEP MEMORY (DeepMemoryReader, 2026-11-30): its points kept as the oscilloscope sent them, a byte each - 56 million of them are 56 MB, where as volts
    // they would be 450 MB - turned into volts only as they are drawn or measured. Its preamble is the part read: the
    // first point's moment from the trigger and the time between two points.
    //
    // Drawn, a column of the screen can stand for thousands of points; the least and most of every BlockPoints points are
    // kept beside them (MinMax), so a whole 56M-point trace on screen looks at some 55,000 blocks, not every point - and of
    // every FineBlockPoints too, so the ends of a stretch are read 32 points at a time.
    // ###########################################################################################
    public sealed class DeepTrace
    {
        public const int BlockPoints = 1024;
        public const int FineBlockPoints = 32;

        private readonly byte[] thisBlockLeast;
        private readonly byte[] thisBlockMost;
        private readonly byte[] thisFineLeast;
        private readonly byte[] thisFineMost;

        public DeepTrace(
            byte[] codes,
            WaveformPreamble preamble,
            VirtualScopeSettings settings,
            VirtualScopeChannelSettings channel,
            long memoryPoints,
            int screenDivisions)
        {
            this.Codes = codes;
            this.Preamble = preamble;
            this.Settings = settings;
            this.Channel = channel;
            this.MemoryPoints = memoryPoints;
            this.ScreenDivisions = screenDivisions;

            int fines = (codes.Length + FineBlockPoints - 1) / FineBlockPoints;
            this.thisFineLeast = new byte[fines];
            this.thisFineMost = new byte[fines];
            for (int fine = 0; fine < fines; fine++)
            {
                int from = fine * FineBlockPoints;
                int to = Math.Min(codes.Length, from + FineBlockPoints);
                byte least = byte.MaxValue;
                byte most = byte.MinValue;
                for (int i = from; i < to; i++)
                {
                    least = Math.Min(least, codes[i]);
                    most = Math.Max(most, codes[i]);
                }

                this.thisFineLeast[fine] = least;
                this.thisFineMost[fine] = most;
            }

            const int FinesPerBlock = BlockPoints / FineBlockPoints;
            int blocks = (codes.Length + BlockPoints - 1) / BlockPoints;
            this.thisBlockLeast = new byte[blocks];
            this.thisBlockMost = new byte[blocks];
            for (int block = 0; block < blocks; block++)
            {
                int from = block * FinesPerBlock;
                int to = Math.Min(fines, from + FinesPerBlock);
                byte least = byte.MaxValue;
                byte most = byte.MinValue;
                for (int fine = from; fine < to; fine++)
                {
                    least = Math.Min(least, this.thisFineLeast[fine]);
                    most = Math.Max(most, this.thisFineMost[fine]);
                }

                this.thisBlockLeast[block] = least;
                this.thisBlockMost[block] = most;
            }
        }

        // ###########################################################################################
        // The points on the oscilloscope's screen as a capture of their own - all there is to keep of a pin that never triggers
        // (owner decision, 2026-12-01: a steady pin skips the deep read). There is no trigger it could be drawn around: its middle is
        // the middle of the screen, wherever that had been moved to.
        // ###########################################################################################
        public static DeepTrace OfScreen(VirtualScopeFrame frame, VirtualScopeChannel channel, int screenDivisions)
        {
            WaveformPreamble preamble = channel.Settings.Preamble;
            WaveformPreamble part = preamble with
            {
                Points = channel.Codes.Length,
                XOrigin = -preamble.XIncrement * channel.Codes.Length / 2,
                XReference = 0,
            };

            return new DeepTrace(channel.Codes, part, frame.Settings, channel.Settings, channel.Codes.Length, screenDivisions);
        }

        // ###########################################################################################
        // The live screen's points as a trace, its middle - the screen's time offset - at 0 s, where the screen draws it: what the crosshair
        // reads of a live screen (VirtualScopeView; owner request, 2026-12-04).
        // ###########################################################################################
        public static DeepTrace OfLive(VirtualScopeFrame frame, VirtualScopeChannel channel, int screenDivisions)
        {
            ArgumentNullException.ThrowIfNull(frame);
            ArgumentNullException.ThrowIfNull(channel);

            WaveformPreamble preamble = channel.Settings.Preamble;
            WaveformPreamble part = preamble with
            {
                Points = channel.Codes.Length,
                XOrigin = preamble.SecondsAt(0) - frame.Settings.TimeOffset,
                XReference = 0,
            };

            return new DeepTrace(channel.Codes, part, frame.Settings, channel.Settings, channel.Codes.Length, screenDivisions);
        }

        public byte[] Codes { get; }

        // The part read: its first point's moment (XOrigin) from the trigger, XReference 0.
        public WaveformPreamble Preamble { get; }

        // The settings and channel it was captured with.
        public VirtualScopeSettings Settings { get; }

        public VirtualScopeChannelSettings Channel { get; }

        // How many points the memory held - the part read may be fewer.
        public long MemoryPoints { get; }

        // The divisions across the screen of the oscilloscope it was captured on (DeepMemoryProfile) - its replay's screen.
        public int ScreenDivisions { get; }

        // And down it.
        public int DivisionsDown => this.Settings.DivisionsDown;

        public int Count => this.Codes.Length;

        public double SampleRate => 1 / this.Preamble.XIncrement;

        public double SecondsAt(long index) => this.Preamble.XOrigin + index * this.Preamble.XIncrement;

        // The point at `seconds`, or the one before - not held inside the trace: it may lie outside it. A millionth of a point
        // of rounding is forgiven, so a moment exactly at a point is that point (0 s is not the one before the trigger).
        public long IndexAt(double seconds) => (long)Math.Floor((seconds - this.Preamble.XOrigin) / this.Preamble.XIncrement + 1e-6);

        public double VoltsOf(double code) => (code - this.Preamble.YOrigin - this.Preamble.YReference) * this.Preamble.YIncrement;

        // ###########################################################################################
        // The least and most code of the points from `from` up to `to` (not included), the range held inside the trace -
        // false when nothing of it is. Whole blocks are read off their kept least and most, then whole fine blocks, the
        // last few points one by one.
        // ###########################################################################################
        public bool TryMinMax(long from, long to, out byte least, out byte most)
        {
            least = byte.MaxValue;
            most = byte.MinValue;
            long start = Math.Max(0, from);
            long end = Math.Min(this.Codes.Length, to);
            if (start >= end)
            {
                return false;
            }

            long i = start;
            while (i < end)
            {
                if (i % BlockPoints == 0 && i + BlockPoints <= end)
                {
                    long block = i / BlockPoints;
                    least = Math.Min(least, this.thisBlockLeast[block]);
                    most = Math.Max(most, this.thisBlockMost[block]);
                    i += BlockPoints;
                }
                else if (i % FineBlockPoints == 0 && i + FineBlockPoints <= end)
                {
                    long fine = i / FineBlockPoints;
                    least = Math.Min(least, this.thisFineLeast[fine]);
                    most = Math.Max(most, this.thisFineMost[fine]);
                    i += FineBlockPoints;
                }
                else
                {
                    least = Math.Min(least, this.Codes[i]);
                    most = Math.Max(most, this.Codes[i]);
                    i++;
                }
            }

            return true;
        }

        // ###########################################################################################
        // The points from `from` up to `to` in volts - every `step`th of them from the first - the range held inside the trace.
        // ###########################################################################################
        public double[] VoltsBetween(long from, long to, long step = 1)
        {
            long start = Math.Max(0, from);
            long end = Math.Min(this.Codes.Length, to);
            if (start >= end || step < 1)
            {
                return [];
            }

            var volts = new double[(end - start + step - 1) / step];
            for (long i = 0; i < volts.Length; i++)
            {
                volts[i] = this.VoltsOf(this.Codes[start + i * step]);
            }

            return volts;
        }

        // ###########################################################################################
        // The readings of the points from `from` up to `to` - of what is on screen. More than `mostPoints` of them are
        // measured every so many - the time between two counted as such - and their maximum and minimum then taken of
        // EVERY point, off the blocks' least and most, so a glitch the screen shows between two measured points counts too.
        // ###########################################################################################
        public TraceMeasurements? MeasureBetween(long from, long to, long mostPoints)
        {
            long start = Math.Max(0, from);
            long end = Math.Min(this.Codes.Length, to);
            long step = Math.Max(1, (end - start + mostPoints - 1) / Math.Max(1, mostPoints));
            TraceMeasurements? measured = TraceMeasurements.Of(this.VoltsBetween(start, end, step), this.Preamble.XIncrement * step);
            if (measured == null || step == 1 || !this.TryMinMax(start, end, out byte least, out byte most))
            {
                return measured;
            }

            return measured with { Maximum = this.VoltsOf(most), Minimum = this.VoltsOf(least) };
        }
    }
}
