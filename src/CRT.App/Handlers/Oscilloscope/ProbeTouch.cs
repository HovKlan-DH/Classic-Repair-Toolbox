using System;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // WHETHER THE PROBE HAS TOUCHED SOMETHING (for the automatic run of the deep capture plan, its phase 4; owner request,
    // 2026-11-30: "it should await capturing until I put my probe on something - maybe this can be detected with the
    // trigger level?"). Either of two:
    //
    //   - the oscilloscope TRIGGERED - Rigol's trigger status "TD", where a probe in the air leaves it running on its own
    //     ("AUTO") or waiting ("WAIT"): a signal crossing the trigger level - one that swings (SwingLeast), as a level near 0 V
    //     triggers on the air's own noise;
    //   - the trace's level MOVED at least LevelMoved from what the probe read in the air as the capture was asked for - a
    //     pin at a steady level (5V, say) crosses no trigger level and never triggers.
    //
    // A probe on something already as the capture is asked for has touched it: the second starts at once. A pin at the
    // very level the probe read in the air, crossing no trigger level, is not told from the air.
    // ###########################################################################################
    public static class ProbeTouch
    {
        public const double LevelMoved = 0.5;
        public const double SwingLeast = 0.5;

        public static bool HasTouched(string triggerStatus, TraceMeasurements? inTheAir, TraceMeasurements? now)
        {
            if (string.Equals(triggerStatus.Trim(), "TD", StringComparison.OrdinalIgnoreCase) &&
                (now == null || now.PeakToPeak >= ProbeTouch.SwingLeast))
            {
                return true;
            }

            return inTheAir != null && now != null && Math.Abs(now.Average - inTheAir.Average) >= ProbeTouch.LevelMoved;
        }
    }
}
