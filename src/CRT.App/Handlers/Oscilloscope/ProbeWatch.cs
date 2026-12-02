using System;

namespace Handlers.Oscilloscope
{
    // What a reading told: nothing new, the probe seen in the air, the probe held on something, or an oscilloscope that stands
    // still and so shows neither.
    public enum ProbeSign
    {
        None,
        InTheAir,
        Touched,
        ScopeStopped,
    }

    // ###########################################################################################
    // THE PROBE OF AN AUTOMATIC RUN (the deep capture plan, phase 4, 2026-12-02): in the air, then held on a pin, then in the air
    // again - told from the live readings alone (ProbeTouch), one after the other.
    //
    //   - IN THE AIR FIRST, ALWAYS: a pin is only touched once the probe was seen in the air before it, for SteadyFor - so the
    //     pin captured last, the probe still on it, is never captured as the next one (owner's plan). What it reads there is what a
    //     touch is measured from: near 0 V to begin with, near what it was then.
    //   - HELD, NOT BRUSHED: touched at the first reading of it and still SteadyFor later - a signal that triggers only now and
    //     then flickers between the two, so only SteadyFor of air in a row takes a touch back.
    //   - A PIN AT THE VERY LEVEL OF THE AIR, crossing no trigger level - ground - cannot be told from it: Enter captures that one.
    // ###########################################################################################
    public sealed class ProbeWatch
    {
        public static readonly TimeSpan SteadyFor = TimeSpan.FromSeconds(0.3);

        // The air is near this, and this near to where it was - a pin further off is something touched.
        private const double AirMost = ProbeTouch.LevelMoved;

        private TraceMeasurements? thisAir;
        private bool thisAirSeen;
        private TimeSpan? thisAirSince;
        private TimeSpan? thisTouchedSince;

        // Captured, or another pin shown: the probe has to be seen in the air before anything is touched again.
        public void SeeAirFirst()
        {
            this.thisAirSeen = false;
            this.thisAirSince = null;
            this.thisTouchedSince = null;
        }

        // ###########################################################################################
        // A reading at `at`, on a clock of the caller's: the trigger's status and what the trace measures. InTheAir and Touched are
        // told once each, the moment they are so.
        // ###########################################################################################
        public ProbeSign Observe(TimeSpan at, string status, TraceMeasurements? now)
        {
            if (string.Equals(status.Trim(), "STOP", StringComparison.OrdinalIgnoreCase))
            {
                return ProbeSign.ScopeStopped;
            }

            bool inTheAir = this.IsAir(status, now);

            if (!inTheAir)
            {
                this.thisAirSince = null;

                if (!this.thisAirSeen)
                {
                    return ProbeSign.None;
                }

                this.thisTouchedSince ??= at;

                if (at - this.thisTouchedSince < SteadyFor)
                {
                    return ProbeSign.None;
                }

                this.SeeAirFirst();
                return ProbeSign.Touched;
            }

            this.thisAirSince ??= at;

            if (at - this.thisAirSince < SteadyFor)
            {
                return ProbeSign.None;
            }

            // Air for that long: what was brushed is let go of, and what the air reads is followed.
            this.thisTouchedSince = null;
            this.thisAir = now;

            if (this.thisAirSeen)
            {
                return ProbeSign.None;
            }

            this.thisAirSeen = true;
            return ProbeSign.InTheAir;
        }

        private bool IsAir(string status, TraceMeasurements? now) =>
            now is not null &&
            !ProbeTouch.HasTouched(status, this.thisAir, now) &&
            (this.thisAir is not null || Math.Abs(now.Average) < AirMost);
    }
}
