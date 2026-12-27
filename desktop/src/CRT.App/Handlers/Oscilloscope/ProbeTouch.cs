using System;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // WHAT SAYS THE PROBE HAS TOUCHED SOMETHING (for the automatic run of the deep capture plan, its phase 4; owner request,
    // 2026-11-30: "it should await capturing until I put my probe on something - maybe this can be detected with the
    // trigger level?"). Either of two, which ProbeWatch asks of every live reading:
    //
    //   - the oscilloscope TRIGGERED - Rigol's trigger status "TD", where a probe in the air leaves it running on its own
    //     ("AUTO") or waiting ("WAIT"): a signal crossing the trigger level - one that swings (SwingLeast), as a level near 0 V
    //     triggers on the air's own noise;
    //   - the trace's level MOVED at least LevelMoved from what the probe read in the air - a pin at a steady level (5V, say)
    //     crosses no trigger level and never triggers.
    // ###########################################################################################
    public static class ProbeTouch
    {
        public const double LevelMoved = 0.5;
        public const double SwingLeast = 0.5;

        public static bool HasTriggered(string triggerStatus, TraceMeasurements now) =>
            string.Equals(triggerStatus.Trim(), "TD", StringComparison.OrdinalIgnoreCase) && now.PeakToPeak >= ProbeTouch.SwingLeast;
    }
}
