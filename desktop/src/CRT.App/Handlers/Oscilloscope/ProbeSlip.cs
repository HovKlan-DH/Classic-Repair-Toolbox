using System;
using System.Linq;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // WHETHER THE PROBE SLIPPED OFF AS IT WAS CAPTURED (owner report, 2026-12-02: "I put the probe on and I did and it slipped") -
    // told from the capture itself, its part around the trigger, as soon as that much of it is read: before its trigger or after
    // it, it reads as the air does - near the air's level and still - where the live screen the touch was felt on did not.
    //
    // Told by halves: a probe put back makes the trigger the capture waited for, and what is before it is the air. Compared with
    // the same half of the live screen: a pin low until its rare pulse reads as the air before its trigger too - there as well,
    // so that is no slip.
    // ###########################################################################################
    public static class ProbeSlip
    {
        // Fewer points of the live screen in the stretch the part covers, and its whole half is asked.
        private const int PointsLeast = 20;

        // Of more, every so many are measured - their least and most of every point.
        private const long MostPointsMeasured = 100_000;

        // Round the trigger is its edge, which is neither before it nor after it: this much of each half is left out.
        private const double EdgeShare = 0.05;

        public static bool HasSlipped(VirtualScopeChannel felt, double airLevel, DeepTrace part)
        {
            ArgumentNullException.ThrowIfNull(felt);
            ArgumentNullException.ThrowIfNull(part);

            double from = part.SecondsAt(0);
            double to = part.SecondsAt(part.Count - 1);

            return IsLost(felt, airLevel, part, from, Math.Min(0, to) + (Math.Min(0, from) * EdgeShare)) ||
                   IsLost(felt, airLevel, part, Math.Max(0, from) + (Math.Max(0, to) * EdgeShare), to);
        }

        private static bool IsLost(VirtualScopeChannel felt, double airLevel, DeepTrace part, double from, double to)
        {
            long first = part.IndexAt(from);
            long last = part.IndexAt(to);

            if (to <= from || last - first < PointsLeast || part.MeasureBetween(first, last, MostPointsMeasured) is not { } captured || !IsAir(captured, airLevel))
            {
                return false;
            }

            return FeltBetween(felt, from, to) is { } before && !IsAir(before, airLevel);
        }

        private static TraceMeasurements? FeltBetween(VirtualScopeChannel felt, double from, double to)
        {
            WaveformPreamble scale = felt.Settings.Preamble;
            double[] there = [.. felt.Volts.Where((_, index) => scale.SecondsAt(index) >= from && scale.SecondsAt(index) <= to)];

            if (there.Length < PointsLeast)
            {
                there = [.. felt.Volts.Where((_, index) => from < 0 ? scale.SecondsAt(index) < 0 : scale.SecondsAt(index) > 0)];
            }

            return TraceMeasurements.Of(there, scale.XIncrement);
        }

        private static bool IsAir(TraceMeasurements measured, double airLevel) =>
            measured.PeakToPeak < ProbeTouch.SwingLeast && Math.Abs(measured.Average - airLevel) < ProbeTouch.LevelMoved;
    }
}
