using System;
using System.Linq;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // WHERE IN A DEEP CAPTURE ITS TRIGGER REALLY IS. Measured on a DS2202A, 2026-12-02, the stopped screen laid over the memory: the
    // trigger lies 126 to 142 points after the memory's own 0 s at 140k points, 1,024 to 1,050 at 1.4M - which at 2 GSa/s and
    // 1 us a division is half a division: a still drawn round 0 had its edge beside the trigger's mark, and so had the first
    // frame of a replay.
    //
    // So 0 s is put on the crossing of the trigger level nearest the memory's 0, in the trigger's own direction, when there is one
    // that near (WithinOf). A signal that crosses more often than that may get another of its edges - one like the next - and a
    // capture whose trigger was forced crosses nothing: it stays as the memory says.
    // ###########################################################################################
    public static class DeepTrigger
    {
        // Looked at either side of what is taken, so that a crossing at its very edge is seen to be one.
        private const int Margin = 512;

        // The furthest the trigger is looked for: the thousandth of the memory measured, and a little.
        internal static int WithinOf(long memoryPoints) => (int)(memoryPoints / 1000) + 256;

        // ###########################################################################################
        // The seconds the trigger lies after `preamble`'s 0 - 0 where none is near. `codes` is what was read, its first point
        // `preamble`'s first.
        // ###########################################################################################
        public static double OffsetOf(byte[] codes, WaveformPreamble preamble, long memoryPoints, VirtualScopeSettings settings, VirtualScopeChannelSettings channel)
        {
            ArgumentNullException.ThrowIfNull(codes);
            ArgumentNullException.ThrowIfNull(preamble);
            ArgumentNullException.ThrowIfNull(settings);

            if (settings.TriggerLevel is not double level)
            {
                return 0;
            }

            int within = WithinOf(memoryPoints);
            long zero = (long)Math.Round(preamble.XReference - (preamble.XOrigin / preamble.XIncrement));
            long from = Math.Max(0, zero - within - Margin);
            long to = Math.Min(codes.Length, zero + within + Margin);

            if (to - from < 2)
            {
                return 0;
            }

            byte[] near = codes[(int)from..(int)to];
            var part = new DeepTrace(
                near,
                preamble with { Points = near.Length, XOrigin = preamble.SecondsAt((int)from), XReference = 0 },
                settings,
                channel,
                memoryPoints,
                1);

            double most = within * preamble.XIncrement;

            return DeepReplay.CrossingsOf(part, level, settings.TriggerSlope)
                .Where(crossing => Math.Abs(crossing) <= most)
                .DefaultIfEmpty(0)
                .MinBy(Math.Abs);
        }
    }
}
