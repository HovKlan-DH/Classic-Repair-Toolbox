using System;
using System.Collections.Generic;
using System.Linq;

namespace Handlers.Oscilloscope
{
    // What a reading told: nothing new; the probe seen in the air; the probe felt on something, and held there long enough; let go of
    // before that; or an oscilloscope that stands still and so shows neither.
    public enum ProbeSign
    {
        None,
        InTheAir,
        Held,
        Touched,
        Slipped,
        ScopeStopped,
    }

    // ###########################################################################################
    // THE PROBE OF AN AUTOMATIC RUN (the deep capture plan, phase 4, 2026-12-02): in the air, then held on a pin, then in the air
    // again - told from the live readings alone, one after the other.
    //
    //   - IN THE AIR FIRST, ALWAYS: a pin is only touched once the probe was seen in the air before it, for AirFor - so the
    //     pin captured last, the probe still on it, is never captured as the next one (owner's plan). What it reads there is what a
    //     touch is measured from.
    //   - FELT AT ONCE, TOUCHED ONCE HELD: the first reading of a touch says Held - so the contributor hears it is felt - and TouchFor
    //     later Touched. Air for SlippedFor in between is a SLIP, and the pin is waited for again (owner report, 2026-12-02: "it
    //     slipped, and it then made another sound - when I reconnected the probe to same pin it did not measure it again?").
    //     A signal that triggers only now and then flickers between the two, so it takes that much air in a row.
    //   - FELT FAINTLY (owner report, the same day: "how to deal with measuring a GND pin, as it will never trigger"): a pin at 0 V moves
    //     no level and crosses no trigger level - but a probe on the board's ground picks up the board's noise. Measured on a
    //     74-series chip's GND, 1 V/div: 0.28 to 0.36 V peak to peak on the pin, 0.12 to 0.16 V in the air, not one reading in between.
    //     So: more noise than the air's (FaintNoise times it and FaintCodes of the converter's steps), or a level a tenth of a
    //     volt away (a logic low), held for FaintFor - longer, as it is less sure. Noise goes by the scale: at another time or
    //     volts per division the air is learned anew.
    // ###########################################################################################
    public sealed class ProbeWatch
    {
        public static readonly TimeSpan AirFor = TimeSpan.FromSeconds(0.15);
        public static readonly TimeSpan SlippedFor = TimeSpan.FromSeconds(0.3);
        public static readonly TimeSpan TouchFor = TimeSpan.FromSeconds(0.25);
        public static readonly TimeSpan FaintHeldFor = TimeSpan.FromSeconds(0.35);
        public static readonly TimeSpan FaintFor = TimeSpan.FromSeconds(0.7);

        // Faint for this long with the air wanted: the air itself has become noisier - learned anew, or the run would wait for ever.
        public static readonly TimeSpan AirLearnedAnewAfter = TimeSpan.FromSeconds(3);

        // With nothing known of the air, it is near 0 V - anything further off is something touched.
        private const double AirMost = ProbeTouch.LevelMoved;

        private const double FaintNoise = 1.6;
        private const double FaintCodes = 2;
        private const double FaintLevel = 0.1;
        private const double FaintLevelCodes = 2.5;

        // The air's readings kept - enough for a median no single one moves, and how many say anything of its noise.
        private const int AirKept = 10;
        private const int AirLeast = 2;

        private const double Hair = 1e-9;

        private enum Kind
        {
            Air,
            Faint,
            Strong,
        }

        private readonly Queue<TraceMeasurements> thisAir = new();
        private string thisScale = string.Empty;
        private bool thisReady;
        private bool thisHeld;
        private TimeSpan? thisAirSince;
        private TimeSpan? thisStrongSince;
        private TimeSpan? thisFaintSince;

        // Whether the probe was seen in the air since the last capture, or pin, and touches nothing yet.
        public bool IsReady => this.thisReady && this.thisFaintSince is null;

        // Whether what was touched last was felt faintly alone - so nothing is known of what it should read.
        public bool TouchedFaintly { get; private set; }

        // The level of the air - null while not known.
        public double? AirLevel => this.thisAir.Count == 0 ? null : Median(this.thisAir.Select(air => air.Average));

        // Captured, or another pin shown: the probe has to be seen in the air before anything is touched again.
        public void SeeAirFirst()
        {
            this.thisReady = false;
            this.LetGo();
        }

        // Slipped as it was captured: the same pin again, whether the probe is back on it already or not.
        public void TouchAgain()
        {
            this.thisReady = true;
            this.LetGo();
        }

        private void LetGo()
        {
            this.thisHeld = false;
            this.thisAirSince = null;
            this.thisStrongSince = null;
            this.thisFaintSince = null;
        }

        // ###########################################################################################
        // A reading at `at`, on a clock of the caller's: the trigger's status, what the trace measures, the volts of one step of the
        // converter, and the scale it was read at - another scale, and the air's noise is learned anew. Each sign is told once.
        // ###########################################################################################
        public ProbeSign Observe(TimeSpan at, string status, TraceMeasurements? now, double voltsPerCode = 0.04, string scale = "")
        {
            ArgumentNullException.ThrowIfNull(status);

            if (string.Equals(status.Trim(), "STOP", StringComparison.OrdinalIgnoreCase))
            {
                return ProbeSign.ScopeStopped;
            }

            if (now is null)
            {
                return ProbeSign.None;
            }

            if (!string.Equals(scale, this.thisScale, StringComparison.Ordinal))
            {
                this.thisScale = scale;
                this.thisAir.Clear();
            }

            Kind kind = this.KindOf(status, now, voltsPerCode);

            if (kind == Kind.Air)
            {
                return this.ObserveAir(at, now);
            }

            this.thisAirSince = null;
            this.thisFaintSince ??= at;

            if (kind == Kind.Strong)
            {
                this.thisStrongSince ??= at;
            }

            return this.thisReady ? this.ObserveTouch(at, kind) : this.ObserveNotReady(at, kind);
        }

        private ProbeSign ObserveAir(TimeSpan at, TraceMeasurements now)
        {
            this.thisAir.Enqueue(now);

            if (this.thisAir.Count > AirKept)
            {
                this.thisAir.Dequeue();
            }

            this.thisAirSince ??= at;

            if (at - this.thisAirSince < (this.thisReady ? SlippedFor : AirFor))
            {
                return ProbeSign.None;
            }

            // Air for that long: what was brushed is let go of.
            bool slipped = this.thisReady && this.thisHeld;
            bool ready = !this.thisReady;

            this.thisReady = true;
            this.thisHeld = false;
            this.thisStrongSince = null;
            this.thisFaintSince = null;

            return slipped ? ProbeSign.Slipped : ready ? ProbeSign.InTheAir : ProbeSign.None;
        }

        private ProbeSign ObserveTouch(TimeSpan at, Kind kind)
        {
            if (!this.thisHeld)
            {
                if (kind == Kind.Strong || at - this.thisFaintSince >= FaintHeldFor)
                {
                    this.thisHeld = true;
                    return ProbeSign.Held;
                }

                return ProbeSign.None;
            }

            bool strongly = kind == Kind.Strong && at - this.thisStrongSince >= TouchFor;

            if (!strongly && at - this.thisFaintSince < FaintFor)
            {
                return ProbeSign.None;
            }

            this.TouchedFaintly = this.thisStrongSince is null;
            this.SeeAirFirst();
            return ProbeSign.Touched;
        }

        private ProbeSign ObserveNotReady(TimeSpan at, Kind kind)
        {
            if (kind == Kind.Strong)
            {
                this.thisFaintSince = null;
                return ProbeSign.None;
            }

            if (at - this.thisFaintSince >= AirLearnedAnewAfter)
            {
                this.thisAir.Clear();
                this.thisFaintSince = null;
            }

            return ProbeSign.None;
        }

        private Kind KindOf(string status, TraceMeasurements now, double voltsPerCode)
        {
            double? level = this.AirLevel;

            if (level is null ? Math.Abs(now.Average) >= AirMost : Math.Abs(now.Average - level.Value) >= ProbeTouch.LevelMoved)
            {
                return Kind.Strong;
            }

            if (ProbeTouch.HasTriggered(status, now))
            {
                return Kind.Strong;
            }

            if (this.thisAir.Count < AirLeast)
            {
                return Kind.Air;
            }

            double noise = Median(this.thisAir.Select(air => air.PeakToPeak));
            bool noisier = now.PeakToPeak >= Math.Max(noise * FaintNoise, noise + (FaintCodes * voltsPerCode)) - Hair;
            bool moved = Math.Abs(now.Average - level!.Value) >= Math.Max(FaintLevel, FaintLevelCodes * voltsPerCode) - Hair;

            return noisier || moved ? Kind.Faint : Kind.Air;
        }

        private static double Median(IEnumerable<double> values)
        {
            double[] sorted = [.. values.Order()];
            return sorted[sorted.Length / 2];
        }
    }
}
