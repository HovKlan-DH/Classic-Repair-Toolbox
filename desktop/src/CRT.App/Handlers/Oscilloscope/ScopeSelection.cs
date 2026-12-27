using System;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // A PART OF THE SCREEN'S TIME SELECTED WITH SHIFT AND A DRAG (owner request, 2026-12-04: "When I hold down SHIFT, then I want to see a
    // highlighted/selected area, and then the bottom row of data should show data for this selected area only. Also, I would like somehow to
    // see the selected time span"): from `From` to `To` seconds from the trigger - the screen's middle, live - as the times along the axis
    // say them, so it goes with the trace as it is moved and zoomed. Each end where the crosshair stands - a fiftieth of a division or so
    // (ScopeSnap).
    //
    // What it measures is its own points', its frequency and duty cycle too - not the whole recording's, which the readings say without one.
    // The page's replay of a collection selects the same way (CollectionReplay.js) - a change here goes there too.
    // ###########################################################################################
    public readonly record struct ScopeSelection(double From, double To)
    {
        public double Seconds => this.To - this.From;

        // ###########################################################################################
        // From one moment to another, either way round, each snapped as the crosshair is at `secondsPerDivision` - null where they are the same.
        // ###########################################################################################
        public static ScopeSelection? Between(double one, double other, double secondsPerDivision)
        {
            double step = ScopeSnap.PointerSecondsStep(secondsPerDivision);
            double a = ScopeSnap.To(one, step);
            double b = ScopeSnap.To(other, step);

            return !double.IsFinite(a) || !double.IsFinite(b) || Math.Abs(a - b) < step / 2 ? null : new ScopeSelection(Math.Min(a, b), Math.Max(a, b));
        }

        // ###########################################################################################
        // What it measures of `trace` around its trigger at `trigger` seconds - at most `mostPoints` of its points for all but the duty
        // cycle, which counts every one. Null with fewer than two points in it.
        // ###########################################################################################
        public TraceMeasurements? Measure(DeepTrace trace, double trigger, long mostPoints)
        {
            ArgumentNullException.ThrowIfNull(trace);

            long from = Math.Max(0, trace.IndexAt(trigger + this.From));
            long to = Math.Min(trace.Count, trace.IndexAt(trigger + this.To) + 1);

            if (to - from < 2)
            {
                return null;
            }

            TraceMeasurements? measured = trace.MeasureBetween(from, to, mostPoints);
            return measured is { IsSteady: false } ? measured with { Duty = CycleDuty.Of(trace, from, to) } : measured;
        }
    }
}
