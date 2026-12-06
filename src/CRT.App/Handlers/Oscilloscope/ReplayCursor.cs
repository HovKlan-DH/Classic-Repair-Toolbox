using System;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // WHAT A RECORDING'S REPLAY READS WHERE THE POINTER IS (owner request, 2026-12-02: "show a vertical line with its data"): the moment,
    // in seconds from the trigger - in the middle of the screen, or the view's TimeOffset from it - as the axis under it counts, and snapped (ScopeSnap), `Across` being
    // where that is on the screen, 0 its left edge and 1 its right - and the volts of the trace THERE AS DRAWN (VirtualScopeView): zoomed
    // in to two points a column or fewer the line between the two points either side, else the least to the most of the points
    // in the pointer's column - hundreds of them swing from low to high there, and any one of them would say one of the two.
    // Outside the recording it has no volts.
    //
    // And WHAT IT MEASURES THERE (Reading; owner request, the next day: "Time ... Vpp ... Vmax ... Vavg ... Vmin"): of the step the crosshair
    // snaps to - about a fiftieth of a division since 2026-12-04, a tenth until then (ScopeSnap) - so that the screen's own readings are said
    // of a place in it. (Its duty cycle stood in it for a day; it is the
    // recording's, in the row under the graph - owner request, 2026-12-04: "Isn't "Duty" more for the general picture".)
    // ###########################################################################################
    public sealed record ReplayCursor(double Seconds, double Across, double? Least, double? Most, CursorReading? Reading = null)
    {
        // A column stands for more points than this: drawn, and read, from their least to their most.
        public const double MostPointsDrawn = 2;

        // The average is of at most so many points, evenly among more.
        private const long MostPointsAveraged = 20_000;

        // ###########################################################################################
        // At `pointed` of the screen, which is drawn `columns` wide by its view around the trigger at `trigger`.
        // ###########################################################################################
        public static ReplayCursor At(DeepTrace trace, ReplayView view, double trigger, double pointed, double columns)
        {
            double span = view.SecondsPerDivision * trace.ScreenDivisions;
            double middle = trigger + view.TimeOffset;
            double left = middle - span / 2;
            double fromMiddle = ScopeSnap.To((pointed - 0.5) * span, ScopeSnap.PointerSecondsStep(view.SecondsPerDivision));
            double across = fromMiddle / span + 0.5;
            double seconds = middle + fromMiddle;
            double perColumn = span / Math.Max(1, columns);
            CursorReading? reading = ReplayCursor.ReadingRound(trace, seconds, ScopeSnap.PointerSecondsStep(view.SecondsPerDivision));

            if (perColumn / trace.Preamble.XIncrement <= MostPointsDrawn)
            {
                double? volts = DeepTraceColumns.CodeAt(trace, (seconds - trace.Preamble.XOrigin) / trace.Preamble.XIncrement) is double code
                    ? trace.VoltsOf(code)
                    : null;

                return new ReplayCursor(view.TimeOffset + fromMiddle, across, volts, volts, reading);
            }

            double from = left + Math.Floor(across * columns) * perColumn;

            return trace.TryMinMax(trace.IndexAt(from), trace.IndexAt(from + perColumn) + 1, out byte least, out byte most)
                ? new ReplayCursor(view.TimeOffset + fromMiddle, across, trace.VoltsOf(least), trace.VoltsOf(most), reading)
                : new ReplayCursor(view.TimeOffset + fromMiddle, across, null, null);
        }

        // Of the points within `wide` seconds round `seconds` - with fewer than two there, of the line between the two either side.
        private static CursorReading? ReadingRound(DeepTrace trace, double seconds, double wide)
        {
            long from = Math.Max(0, trace.IndexAt(seconds - wide / 2));
            long to = Math.Min(trace.Count, trace.IndexAt(seconds + wide / 2) + 1);

            if (wide / trace.Preamble.XIncrement < 2)
            {
                return DeepTraceColumns.CodeAt(trace, (seconds - trace.Preamble.XOrigin) / trace.Preamble.XIncrement) is double code
                    ? new CursorReading(trace.VoltsOf(code), trace.VoltsOf(code), trace.VoltsOf(code))
                    : null;
            }

            if (to <= from || !trace.TryMinMax(from, to, out byte least, out byte most))
            {
                return null;
            }

            long every = Math.Max(1, (to - from) / MostPointsAveraged);
            double sum = 0;
            long count = 0;

            for (long i = from; i < to; i += every)
            {
                sum += trace.Codes[i];
                count++;
            }

            return new CursorReading(trace.VoltsOf(most), trace.VoltsOf(sum / count), trace.VoltsOf(least));
        }
    }

    // The most, the average and the least of a trace's volts at the crosshair.
    public sealed record CursorReading(double Most, double Average, double Least)
    {
        public double PeakToPeak => this.Most - this.Least;
    }
}
