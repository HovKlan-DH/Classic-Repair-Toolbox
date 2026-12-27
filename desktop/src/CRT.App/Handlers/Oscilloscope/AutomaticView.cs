using Handlers.DataHandling;
using System;
using System.Collections.Generic;
using System.Linq;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // WHAT CRT MAKES OF A ROUND'S DEEP CAPTURE GOING BY THE PROBE ALONE (owner requests, 2026-12-08: "let us try your suggestion for option
    // 2", then "Do the automatic V/DIV and trigger level, but leave the 0V position as-is. Also do point 2") - so the oscilloscope need not
    // be set by hand before each pin to see the trend; a capture asked for with Enter keeps what was set.
    //
    // THE VIEW ITS PICTURE IS SHOWN BY (Judge's View, as "Set view as baseline" keeps one):
    //   - THE TIME PER DIVISION: ONE REPEAT OF THE SLOWEST PATTERN THE RECORDING SHOWS, A DIVISION - as people set them: a PHI2 of about
    //     1 MHz at 1 us/div in 47 of the 62 published baselines of one, the frequencies read beside the rest some 14 periods across 14
    //     divisions (counted 2026-12-08), and the owner's own deep captures of AEC at 500 us/div, the bad lines rather than the clock in them.
    //       - THE EDGES' PATTERN (EdgesPattern): a regular clock's period, else what the edges repeat in (a video signal's line), else the
    //         middle one of the times between two rising edges.
    //       - A SLOWER ONE WHERE THERE IS: how much of the time the pin is high, window by window of EnvelopePeriods of those, swings by
    //         StructureSwing or more, smoothly from one window to the next (AEC held low for a bad line - a data line's random bits swing
    //         too, but no two windows alike) - and then the time that repeats in, seen at least RepeatsLeast times in the recording; where it
    //         does not repeat in it, the whole recording.
    //     Within what a replay can show: no closer than ReplayView.LeastPointsAcross, out to the whole recording on the screen - the step
    //     the model has nearest (ScopeSteps.NearestTimeDiv). Its trigger in the middle, kept as a zoom keeps it.
    //   - THE VOLTS PER DIVISION, 1 V, AND 0 V THREE DIVISIONS BELOW THE MIDDLE - 2 V or more only where the trace needs it, a 12 V signal,
    //     and 0 V in the middle only for one swinging well below 0 V, a 9 V AC line (VoltsFor; owner request, 2026-12-09 - the fewest volts
    //     that filled the screen, 0 V as captured, until then).
    //   - THE TRIGGER LEVEL in the middle of its swing, in the trigger level's steps - drawn around the trigger nearest the capture's own;
    //     its edge as captured, and a pulse trigger's level as captured.
    //
    // CAPTURED AGAIN, LONGER (Judge's CaptureAgainAt) - at most LongestTimeDiv, as a slower one is a screen the probe is hardly felt on, and
    // Rigol's slow sweep beyond it:
    //   - where the slowest pattern does not repeat RepeatsLeast times in the recording, LongerBy times the time per division it was
    //     captured at;
    //   - WHERE FEWER RISING EDGES THAN THE SCREEN HAS DIVISIONS CANNOT SHOW ONE REPEAT A DIVISION (owner request, 2026-12-08: a C64's paddle
    //     line, one edge in 0.7 ms at 10 us/div - "it should much better use 500uS to capture many more of those spikes"), at the step
    //     nearest the longest stretch between them (FewEdgesPattern, AgainAt) - so it is captured at the time per division it is shown by;
    //     WITH TOO FEW OF THEM TO TELL A PATTERN BY, under LeastEdges, AS LONG AS CAN BE (owner request, 2026-12-09: "I would rather start out
    //     in a higher T/DIV and then have less details in the lower T/DIVs but then being capable of viewing the overal trend") - the view
    //     zooms in to what that capture finds. Never so long that the narrowest run seen gets fewer than LeastPointsPerRun points.
    //     A busy line's own patterns, guessed from thousands of edges, never capture again: measured on the owner's 64 deep captures of a
    //     C64 the same day, its PLA's address and select lines found ones scaling with the recording, and would have been captured again and
    //     again.
    //   - TRIGGERED IN THE MIDDLE OF THE SWING (TriggerAgainAt; the same day: "then it should have its trigger level adjusted so it is within
    //     range of the measurement" - the paddle lines, 0 to 1.4 V, were captured under a trigger at 2.1 V), a pulse trigger as it is.
    //
    // EVERY PIN IS CAPTURED FIRST AT THE DETAIL TIME PER DIVISION (DetailTimeDiv; owner report, 2026-12-10, of the 250425's U18 - the round
    // began with the oscilloscope at 10 ms/div, nothing set it shorter, and every pin was 140 ms at 10 MSa/s: "when I zoom in and use e.g.
    // 200 us, then the line has lost so much detail, that it will not look like this on the real scope"): the longest one at which the
    // memory still fills at the fastest sample rate - so a clock or a busy line is as detailed at the shortest time per division as it
    // can be, with as much of its trend as that allows, and only a pin whose pattern needs more is captured again, longer.
    //
    // A STEADY PIN - "High" or "Low" - is shown as captured but for its volts, its 0 V and its trigger level, where its noise crosses it
    // (owner request, 2026-12-08: "ideally the trigger level is still set in a way so it will trigger something") - AND, CAPTURED SHORTER
    // THAN LongestTimeDiv, CAPTURED AGAIN AT THE LONGEST, as what it does now and then is seen only there (owner decision, 2026-12-10: of
    // "Detail, then a long look" and "Detail only", the first): kept from that look when it finds the pin going away from where it sits
    // (the trend - U18's pin 8, U28's pin 6), else the capture before it is kept, for its detail (U18's pin 1) - IsSteady says which.
    // ONE GOING AWAY FROM WHERE IT SITS NOW AND THEN IS NONE (ExcursionsOf; owner reports, 2026-12-09: the 250425's U28 pin 6, one 39 us dip
    // in 7 ms, was kept as a steady 5 V, and its pin 1, humps to 0.6 V every 16.7 ms, as a steady 0 V) - it is told by when it goes, shown
    // and captured again as a pin with that many edges.
    //
    // Measured on the owner's ten deep captures of a C64 (2026-12-08): the clocks at 1 us/div, AEC at 500 us/div, SYNC/LUM a raster line
    // a division, U28's 1.9 kHz at 500 us/div; the three steady data lines as captured.
    // ###########################################################################################
    public static class AutomaticView
    {
        // Rising edges at least - two times between them.
        internal const int LeastEdges = 3;

        // The windows the edges' own pattern is told in, a part of the middle gap each (windows of a quarter found a video signal's two lines,
        // not one, where a line was no whole number of them).
        internal const int GapParts = 16;

        // The windows the share of high time is told in: so many of the edges' pattern - whole ones, so a clock comes out the same in each -
        // at most MostWindows of them, at least LeastWindows to tell a pattern by.
        internal const int EnvelopePeriods = 4;
        internal const int MostWindows = 2000;
        internal const int LeastWindows = 12;

        // A share of high time swinging this much between its 5th and 95th percentile window, each window this alike the next, is a
        // pattern of its own.
        internal const double StructureSwing = 0.2;
        internal const double SmoothlyAlike = 0.5;

        // A repeat of it: the windows that far apart this alike (their correlation), after being unalike first, seen so many times.
        internal const double RepeatCorrelation = 0.5;
        internal const double RepeatDip = 0.2;
        internal const int RepeatsLeast = 3;

        // A repeat this alike, of the most alike, is the pattern's own - the most alike may be twice or three times its length.
        internal const double NearlyAsAlike = 0.9;

        // The trace's levels so many divisions inside the screen's top and bottom (its highest and lowest points on it) - and the volts per
        // division no finer than so many times the one it was captured at, where the oscilloscope's steps of its codes would show.
        internal const double EdgeRoom = 0.25;
        internal const double MostVoltsZoom = 5;

        // The share of a trace's points that may go off the screen - a few spikes (owner request, 2026-12-08). Measured on the owner's 26
        // deep captures the same day: the SID's address lines' ringing 0.001-0.05%, SYNC/LUM's white line at the screen's left 0.2%.
        internal const double MostOffScreen = 0.001;

        // A pattern longer than the recording: captured again at so many times its time per division, at most so long a one.
        internal const double LongerBy = 10;
        internal const double LongestTimeDiv = 0.02;

        // A recording holds one repeat a division where the step it wants is no longer than its own division by more than this - a
        // recording at 500 us/div holds a point less than 7 ms.
        internal const double HoldsAlready = 1.02;

        // Captured again, the narrowest run seen in the recording is still so many points at least - a dip of 0.3 us (the PLA's /I/O) at
        // 5 ms/div of 1.4M points is 6.
        internal const int LeastPointsPerRun = 5;

        // A steady pin going so far from where it sits for so long, two points at the least, goes away now and then (ExcursionsOf); nearer
        // or shorter, it is noise, ringing or a glitch, no pattern.
        internal const double ExcursionVolts = 0.5;
        internal const double ExcursionLeast = 50e-9;

        // A view's volts a division, and 0 V so many divisions below the middle of the screen (owner request, 2026-12-09) - 3 V at 1 V.
        internal const double DefaultVolts = 1;
        internal const double ZeroDivisions = -3;

        // The points measured at most - every so many of more.
        private const long MostPointsMeasured = 200_000;

        // ###########################################################################################
        // What CRT makes of `trace`, by the steps `model` has.
        // ###########################################################################################
        public static AutomaticCapture Judge(DeepTrace trace, OscilloscopeEntry? model)
        {
            ArgumentNullException.ThrowIfNull(trace);

            if (trace.Count < 2 || trace.ScreenDivisions <= 0)
            {
                return AutomaticCapture.AsCaptured;
            }

            if (trace.MeasureBetween(0, trace.Count, MostPointsMeasured) is not { } whole)
            {
                return AutomaticCapture.AsCaptured;
            }

            Excursions? excursions = whole.IsSteady ? AutomaticView.ExcursionsOf(trace, whole) : null;

            // Steady: looked at again at the longest there is - none for a capture that long already - this capture kept should that look
            // find nothing either.
            if (whole.IsSteady && excursions is null)
            {
                double held = trace.SecondsAt(trace.Count - 1) - trace.SecondsAt(0);

                return AutomaticView.SteadyView(trace, model, whole) with
                {
                    CaptureAgainAt = AutomaticView.AgainAt(trace, model, new FewEdges(double.PositiveInfinity, 0), held),
                    IsSteady = true,
                };
            }

            TraceMeasurements measured = excursions?.Measured ?? whole;

            // A pin going away from where it sits now and then is told by when it goes - every wobble while away is one going; any other
            // by its rising edges.
            double? found = excursions is { } away
                ? away.Starts.Length >= LeastEdges ? AutomaticView.MiddleGap(away.Starts) : null
                : AutomaticView.RepeatOf(trace, measured);
            FewEdges? few = excursions is { } gone ? AutomaticView.FewEdgesOf(trace, gone.Starts) : AutomaticView.FewEdgesPattern(trace, measured);
            double repeat = found ?? few?.Stretch ?? double.PositiveInfinity;

            // A pattern told by few edges is captured again where the recording cannot show it a division; one that does not repeat in it,
            // longer; anything else - a busy line's thousands of edges, whose own patterns are guessed - as it is.
            double? again = few is { } told
                ? AutomaticView.AgainAt(trace, model, told, excursions?.Narrowest ?? AutomaticView.NarrowestRun(trace, measured))
                : found is double f && double.IsPositiveInfinity(f) ? AutomaticView.LongerTimeDiv(model, trace.Settings.SecondsPerDivision)
                : null;

            // Captured again, triggered in the middle of the swing - a pulse trigger as it is, its width no level says anything of.
            double? trigger = again is not null && ReplayView.Of(trace).Pulse is null ? AutomaticView.TriggerLevelOf(measured) : null;

            return AutomaticView.ViewOf(trace, model, measured, repeat) is { } picked && picked.View.PictureOf(trace, picked.Moment) is { Length: > 0 } text
                ? new AutomaticCapture(text, picked.View.Settings, again, trigger)
                : AutomaticCapture.AsCaptured with { CaptureAgainAt = again, TriggerAgainAt = trigger };
        }

        // ###########################################################################################
        // THE DETAIL TIME PER DIVISION: the longest of the model's steps at which `profile`'s pin depth still fills at its fastest sample
        // rate - the memory then holds more than the screen, the same points at any step shorter (measured on the owner's DS2202A,
        // 2026-12-10: 10, 20 and 50 us/div each 1.4M points at 2 GSa/s, 0.7 ms; 100 us/div 1 GSa/s, 1.4 ms - so 50 us/div there, and 20 us/div
        // on an oscilloscope sampling at 5 GSa/s). The shortest step there is where none is that short; null for a model with none.
        // ###########################################################################################
        internal static double? DetailTimeDiv(OscilloscopeEntry? model, DeepMemoryProfile profile)
        {
            ArgumentNullException.ThrowIfNull(profile);

            double[] steps = ScopeSteps.TimeSteps(model);

            if (steps.Length == 0 || !(profile.FastestSampleRate > 0) || profile.ScreenDivisions <= 0)
            {
                return null;
            }

            double longest = profile.PinDepth / (profile.ScreenDivisions * profile.FastestSampleRate);
            double[] full = [.. steps.Where(step => step <= longest * (1 + 1e-9))];

            return full.Length > 0 ? full.Max() : steps.Min();
        }

        // ###########################################################################################
        // FEWER RISING EDGES THAN THE SCREEN HAS DIVISIONS: the recording cannot show one repeat of anything they repeat in a division, all
        // across the screen - and what they say of the pattern is the longest stretch without one, between two of them or before the first
        // or after the last (owner report, 2026-12-08: a C64's paddle line, U28's pin 2 on the 250425, an RC ramp the SID empties every
        // half millisecond, captured at 10 us/div in 0.7 ms of memory - one edge, kept as captured, "it should much better use 500uS to
        // capture many more of those spikes"). A pattern repeating regularly is that long; one edge says it is longer still, none that it
        // is longer than the recording (infinity). Null for as many edges as there are divisions or more.
        // ###########################################################################################
        internal static FewEdges? FewEdgesPattern(DeepTrace trace, TraceMeasurements measured) =>
            AutomaticView.FewEdgesOf(trace, DeepReplay.CrossingsOf(trace, (measured.Top + measured.Base) / 2, TriggerEdges.Rising));

        // What `rising` - its edges' times, or when a pin goes away from where it sits - say of the pattern, as FewEdgesPattern.
        internal static FewEdges? FewEdgesOf(DeepTrace trace, IReadOnlyList<double> rising)
        {
            if (rising.Count >= trace.ScreenDivisions)
            {
                return null;
            }

            if (rising.Count == 0)
            {
                return new FewEdges(double.PositiveInfinity, 0);
            }

            double longest = Math.Max(rising[0] - trace.SecondsAt(0), trace.SecondsAt(trace.Count - 1) - rising[^1]);

            for (int i = 1; i < rising.Count; i++)
            {
                longest = Math.Max(longest, rising[i] - rising[i - 1]);
            }

            return new FewEdges(longest, rising.Count);
        }

        // ###########################################################################################
        // THE NARROWEST RUN THE TRACE STAYS ON ONE SIDE OF THE MIDDLE OF ITS SWING, between two crossings of it - where there are none
        // between two, the longer of the stretches before and after the one crossing, or the whole recording with none (what it held at
        // least). A capture again must still show it (LongestShowing).
        // ###########################################################################################
        internal static double NarrowestRun(DeepTrace trace, TraceMeasurements measured)
        {
            double[] crossings = DeepReplay.CrossingsOf(trace, (measured.Top + measured.Base) / 2, TriggerEdges.Either);
            double start = trace.SecondsAt(0);
            double end = trace.SecondsAt(trace.Count - 1);

            if (crossings.Length == 0)
            {
                return end - start;
            }

            if (crossings.Length == 1)
            {
                return Math.Max(crossings[0] - start, end - crossings[0]);
            }

            double narrowest = double.PositiveInfinity;

            for (int i = 1; i < crossings.Length; i++)
            {
                narrowest = Math.Min(narrowest, crossings[i] - crossings[i - 1]);
            }

            return narrowest;
        }

        // The longest time per division a run of `narrowest` seconds is still LeastPointsPerRun points at, captured into as many points.
        internal static double LongestShowing(DeepTrace trace, double narrowest) =>
            narrowest * trace.Count / (trace.ScreenDivisions * (double)LeastPointsPerRun);

        // ###########################################################################################
        // THE TIME PER DIVISION TO CAPTURE AGAIN AT A PATTERN TOLD BY FEW EDGES - null for none - never longer than LongestTimeDiv, nor than
        // its narrowest run is still LeastPointsPerRun points at (LongestShowing):
        //   - TOO FEW TO TELL IT BY, fewer than LeastEdges: THE LONGEST OF THOSE (owner request, 2026-12-09, of the 250425's U28 pin 6 - one dip
        //     of 39 us in 7 ms at 500 us/div - "this should have been done in 5mS T/DIV (or even one higher) ... I would rather start out in a
        //     higher T/DIV and then have less details in the lower T/DIVs but then being capable of viewing the overal trend"): what it repeats
        //     in may be anything longer than the recording shows, and the view zooms in to one repeat a division of what that capture finds;
        //   - ONE THE RECORDING CANNOT SHOW ONE REPEAT A DIVISION OF, all across the screen (owner request, 2026-12-08: the paddle line "should
        //     much better use 500uS to capture many more of those spikes"): the step nearest that repeat, as the view is shown by;
        // and only once it is longer than the recording's own division (the whole recording across the screen) and the one captured at, by
        // more than HoldsAlready.
        // ###########################################################################################
        internal static double? AgainAt(DeepTrace trace, OscilloscopeEntry? model, FewEdges few, double narrowest)
        {
            double captured = trace.Settings.SecondsPerDivision;
            double longest = Math.Min(LongestTimeDiv, AutomaticView.LongestShowing(trace, narrowest));
            double[] steps = [.. ScopeSteps.TimeSteps(model).Where(step => step <= longest * (1 + 1e-9))];

            if (steps.Length == 0 || !(few.Stretch > 0))
            {
                return null;
            }

            double wanted = few.Edges < LeastEdges || double.IsPositiveInfinity(few.Stretch)
                ? steps.Max()
                : steps.MinBy(step => Math.Abs(Math.Log(step / few.Stretch)));
            double held = Math.Max((trace.SecondsAt(trace.Count - 1) - trace.SecondsAt(0)) / trace.ScreenDivisions, captured);

            return wanted > held * HoldsAlready ? wanted : null;
        }

        // ###########################################################################################
        // A STEADY PIN - "High" or "Low" - as captured but for its volts and 0 V (VoltsFor) and its trigger level, where it sits
        // (SteadyTriggerLevel), on an edge trigger; a pulse trigger, whose width no steady pin has, as captured.
        // ###########################################################################################
        private static AutomaticCapture SteadyView(DeepTrace trace, OscilloscopeEntry? model, TraceMeasurements measured)
        {
            ReplayView captured = ReplayView.Of(trace);

            if (captured.Pulse is not null || AutomaticView.SteadyTriggerLevel(trace) is not double level)
            {
                return AutomaticCapture.AsCaptured;
            }

            ReplayView view = AutomaticView.WithVolts(captured, trace, model, measured) with { TriggerLevel = level };
            double moment = AutomaticView.TriggerNearestCapturesOwn(trace, view);
            ReplayView moved = view.MovedTo(0, trace, moment);

            return moved.PictureOf(trace, moment) is { Length: > 0 } text
                ? new AutomaticCapture(text, moved.Settings, null)
                : AutomaticCapture.AsCaptured;
        }

        // What the whole recording measures - null for a steady pin, which one going away from where it sits now and then is not.
        internal static TraceMeasurements? Measured(DeepTrace trace) =>
            trace.MeasureBetween(0, trace.Count, MostPointsMeasured) is not { } measured ? null
                : measured.IsSteady ? AutomaticView.ExcursionsOf(trace, measured)?.Measured
                : measured;

        // ###########################################################################################
        // A PIN SITTING AT ONE LEVEL THAT NOW AND THEN GOES AWAY FROM IT (owner reports, 2026-12-09, of the 250425's U28 - pin 6, a C64's CIA
        // line to its 4066, high and pulled low for 39 us at every keyboard scan, 60 times a second, one dip in 7 ms at 500 us/div, far under
        // a twentieth of the points, so its 5th and 95th percentiles both read 5 V and it was kept as steady; then pin 1, a switch's side
        // picking that up as humps to 0.6 V 130 to 275 us long: "How to detect spikes/dips better, and then make sure we have "enough" of them
        // shown?"): going ExcursionVolts or more from where it sits for ExcursionLeast and two points at least, it is measured as swinging
        // between the edge of its noise on that side and where it goes (the middle one of the points past that level), the farther way
        // first - so triggered halfway between, clear of its noise (U28's pin 4 sits at 0.16 V, its noise -0.08 to 0.4 V, and goes to some
        // -0.6 V: from the far edge of its noise, the middle was 0 V, which the noise crosses all the time). ONE GOING LASTS
        // UNTIL IT IS BACK, half that distance from where it sits - a hump wobbles across its middle many times, and counted by those
        // crossings the pattern was a wobble's - AND TAKES IN WHAT FOLLOWS IT SOONER THAN EITHER LASTED: pin 1's humps ring for some 400 us
        // after them, goings of 2 to 13 us. Measured on the owner's 64 deep captures of a C64 the same day: noise and ringing at most 0.48 V
        // from where a steady pin sat for two points or more, or 0.72 V for 8 ns; the lines that go, 0.6 V (U28's pin 1, its noise 0.32 V
        // from top to bottom) to 5.4 V (its pins 6 and 12). Null where it does not.
        // ###########################################################################################
        internal static Excursions? ExcursionsOf(DeepTrace trace, TraceMeasurements steady)
        {
            WaveformPreamble preamble = trace.Preamble;

            if (preamble.YIncrement <= 0 || trace.Count < 2)
            {
                return null;
            }

            double sits = (steady.Top + steady.Base) / 2;
            double distance = ExcursionVolts;
            long[] counts = AutomaticView.CodeCounts(trace);
            int lowest = Array.FindIndex(counts, count => count > 0);
            int highest = Array.FindLastIndex(counts, count => count > 0);
            bool downFirst = sits - AutomaticView.VoltsOf(preamble, lowest) >= AutomaticView.VoltsOf(preamble, highest) - sits;

            foreach (bool down in new[] { downFirst, !downFirst })
            {
                if (AutomaticView.GoingsAway(trace, counts, steady, sits, distance, down) is { } found)
                {
                    return found;
                }
            }

            return null;
        }

        // ###########################################################################################
        // Each time `trace` goes `distance` from where it `sits` - down, or up - for ExcursionLeast and two points in a row at least, until
        // it is back half that distance from where it sits (Joined: with what follows sooner than either lasted): when, and the narrowest
        // of those times it was gone. Null for none.
        // ###########################################################################################
        private static Excursions? GoingsAway(DeepTrace trace, long[] counts, TraceMeasurements steady, double sits, double distance, bool down)
        {
            WaveformPreamble preamble = trace.Preamble;
            double past = AutomaticView.CodeOf(preamble, down ? sits - distance : sits + distance);
            double back = AutomaticView.CodeOf(preamble, down ? sits - distance / 2 : sits + distance / 2);
            long leastPoints = preamble.XIncrement > 0 ? Math.Max(2, (long)Math.Ceiling(ExcursionLeast / preamble.XIncrement - 1e-9)) : 2;
            byte[] codes = trace.Codes;
            var goings = new List<(long First, long Last)>();
            bool away = false;
            long first = 0;
            long last = 0;
            long run = 0;
            long longest = 0;

            void Ended()
            {
                if (longest >= leastPoints)
                {
                    goings.Add((first, last));
                }
            }

            for (long i = 0; i < codes.Length; i++)
            {
                byte code = codes[i];

                if (down ? code <= past : code >= past)
                {
                    if (!away)
                    {
                        (away, first, longest, run) = (true, i, 0, 0);
                    }

                    last = i;
                    longest = Math.Max(longest, ++run);
                    continue;
                }

                run = 0;

                if (away && (down ? code >= back : code <= back))
                {
                    Ended();
                    away = false;
                }
            }

            if (away)
            {
                Ended();
            }

            List<(long First, long Last)> joined = AutomaticView.Joined(goings);

            if (joined.Count == 0)
            {
                return null;
            }

            double goes = AutomaticView.VoltsOf(preamble, AutomaticView.MiddleCodePast(counts, past, down));
            TraceMeasurements measured = down ? steady with { Top = steady.Base, Base = goes } : steady with { Base = steady.Top, Top = goes };
            return new Excursions(
                measured,
                [.. joined.Select(going => trace.SecondsAt(going.First))],
                joined.Min(going => going.Last - going.First + 1) * preamble.XIncrement);
        }

        // `goings` - each from its first point to its last, in order - each joined by the next where that starts sooner after it ends than
        // either lasted: ringing after a hump, a burst of spikes.
        internal static List<(long First, long Last)> Joined(IReadOnlyList<(long First, long Last)> goings)
        {
            var joined = new List<(long First, long Last)>();

            foreach ((long first, long last) in goings)
            {
                if (joined.Count > 0 && first - joined[^1].Last <= Math.Max(joined[^1].Last - joined[^1].First, last - first))
                {
                    joined[^1] = (joined[^1].First, last);
                }
                else
                {
                    joined.Add((first, last));
                }
            }

            return joined;
        }

        // The middle one of the codes at `threshold` or past it - below it, or above it - by `counts`, how many points have each.
        private static int MiddleCodePast(long[] counts, double threshold, bool below)
        {
            bool Past(int code) => below ? code <= threshold : code >= threshold;
            long total = 0;

            for (int code = 0; code < counts.Length; code++)
            {
                total += Past(code) ? counts[code] : 0;
            }

            long seen = 0;

            for (int code = 0; code < counts.Length; code++)
            {
                seen += Past(code) ? counts[code] : 0;

                if (Past(code) && seen * 2 >= total)
                {
                    return code;
                }
            }

            return (int)Math.Round(threshold);
        }

        // Volts as the points' codes, and back.
        private static double CodeOf(WaveformPreamble preamble, double volts) => volts / preamble.YIncrement + preamble.YOrigin + preamble.YReference;

        private static double VoltsOf(WaveformPreamble preamble, double code) => (code - preamble.YOrigin - preamble.YReference) * preamble.YIncrement;

        // ###########################################################################################
        // The view `trace` is shown by, and the trigger it is shown around.
        // ###########################################################################################
        private static (ReplayView View, double Moment)? ViewOf(DeepTrace trace, OscilloscopeEntry? model, TraceMeasurements measured, double repeat)
        {
            double whole = trace.SecondsAt(trace.Count - 1) - trace.SecondsAt(0);
            double least = ReplayView.LeastPointsAcross * trace.Preamble.XIncrement / trace.ScreenDivisions;
            double most = whole / trace.ScreenDivisions;

            // A pattern that does not repeat in the recording: the first step that shows it whole.
            double? step = double.IsPositiveInfinity(repeat)
                ? ScopeSteps.NearestTimeDiv(model, most, Math.Max(least, most), most)
                : ScopeSteps.NearestTimeDiv(model, repeat, least, most);

            if (step is not double seconds)
            {
                return null;
            }

            ReplayView captured = ReplayView.Of(trace);
            ReplayView view = AutomaticView.WithVolts(captured, trace, model, measured) with
            {
                SecondsPerDivision = AutomaticView.Same(seconds, captured.SecondsPerDivision),
                TriggerLevel = captured.Pulse is null ? AutomaticView.TriggerLevelOf(measured) : captured.TriggerLevel,
            };
            double moment = AutomaticView.TriggerNearestCapturesOwn(trace, view);

            return (view.MovedTo(0, trace, moment), moment);
        }

        // `view` at the volts a division and with the 0 V VoltsFor picks - its ZeroDivisions from where 0 V was captured.
        private static ReplayView WithVolts(ReplayView view, DeepTrace trace, OscilloscopeEntry? model, TraceMeasurements measured)
        {
            (double volts, double zero) = AutomaticView.VoltsFor(trace, model, measured);
            double captured = trace.Channel.VoltsPerDivision > 0 ? trace.Channel.Offset / trace.Channel.VoltsPerDivision : 0;
            double moved = zero - captured;

            return view with { VoltsPerDivision = volts, ZeroDivisions = Math.Abs(moved) < 1e-9 ? 0 : moved };
        }

        // ###########################################################################################
        // THE VOLTS PER DIVISION, AND WHERE 0 V STANDS - in divisions above the middle of the screen (owner request, 2026-12-09: "default
        // V/DIV must be 1V and the 0V position should be -3V, and then only in some cases where needed, this should be changed to 2V V/DIV -
        // e.g. where it uses 12V or has some 9V power"; the fewest volts that filled the screen until then, 200 mV for a paddle line's 0 to
        // 1.4 V, its 0 V left where it was captured): DefaultVolts, 0 V ZeroDivisions below the middle - 3 V at 1 V a division - and the
        // model's next step up, 2 V, then on, where the trace's levels - Top and Base - are not EdgeRoom inside the screen so, or more than
        // MostOffScreen of its points are off it; 0 V stays ZeroDivisions down at 2 V, so 12 V is on it. No finer than MostVoltsZoom times
        // the volts it was captured at. 0 V IN THE MIDDLE OF THE SCREEN only where that holds the trace at less than half the volts - a
        // signal swinging well below 0 V, a C64's 9 V AC (some 12.7 V either way: 20 V a division with 0 V three down, 5 V in the middle);
        // as captured where nothing holds it.
        //
        // A FEW SPIKES MAY GO OFF THE SCREEN (owner request, 2026-12-08: "Your 2V V/DIV auto-adjustment seems to be used too much ... 1V would
        // be sufficient. I understand that there could be a few spikes going below -1V ... this is okay, and it is also okay even if a few
        // spikes would surpass +7V, as long as the overal graph is within normal view") - the highest and lowest points had to be on it until
        // then, and an address line's ringing doubled the volts. Measured on the owner's C64 the same day: by the levels alone, SYNC/LUM's
        // brightest picture, under 5% of the time, went off the top - kept on it by the share of points.
        // ###########################################################################################
        internal static (double Volts, double Zero) VoltsFor(DeepTrace trace, OscilloscopeEntry? model, TraceMeasurements measured)
        {
            double capturedVolts = trace.Channel.VoltsPerDivision;

            if (!(capturedVolts > 0))
            {
                return (capturedVolts, 0);
            }

            // How far the screen and the levels' room reach either side of its middle, in divisions.
            double capturedZero = trace.Channel.Offset / capturedVolts;
            double screen = trace.DivisionsDown / 2.0;
            double levels = screen - EdgeRoom;
            long[] counts = AutomaticView.CodeCounts(trace);
            double least = Math.Max(DefaultVolts, capturedVolts / MostVoltsZoom) * (1 - 1e-9);
            double[] steps = [.. ScopeSteps.VoltsSteps(model).Where(volts => volts >= least)];

            double? Fits(double zero)
            {
                foreach (double volts in steps)
                {
                    if (Holds(volts, zero))
                    {
                        return volts;
                    }
                }

                return null;
            }

            bool Holds(double volts, double zero) =>
                measured.Top / volts + zero <= levels && measured.Base / volts + zero >= -levels &&
                AutomaticView.ShareOffScreen(trace, counts, (-screen - zero) * volts, (screen - zero) * volts) <= MostOffScreen;

            double? down = Fits(ZeroDivisions);
            double? middle = Fits(0);

            return down is double volts && !(middle is double fewer && fewer * 2 < volts * (1 - 1e-9))
                ? (AutomaticView.Same(volts, capturedVolts), ZeroDivisions)
                : middle is double centred ? (AutomaticView.Same(centred, capturedVolts), 0)
                : (capturedVolts, capturedZero);
        }

        // How many of the trace's points have each code.
        internal static long[] CodeCounts(DeepTrace trace)
        {
            var counts = new long[256];

            foreach (byte code in trace.Codes)
            {
                counts[code]++;
            }

            return counts;
        }

        // ###########################################################################################
        // The share of the trace's points below `bottom` volts or above `top` - by their codes, counted in `counts`.
        // ###########################################################################################
        internal static double ShareOffScreen(DeepTrace trace, long[] counts, double bottom, double top)
        {
            WaveformPreamble preamble = trace.Preamble;
            long total = 0;
            long off = 0;

            for (int code = 0; code < counts.Length; code++)
            {
                if (counts[code] == 0)
                {
                    continue;
                }

                double volts = (code - preamble.YOrigin - preamble.YReference) * preamble.YIncrement;
                total += counts[code];

                if (volts < bottom || volts > top)
                {
                    off += counts[code];
                }
            }

            return total == 0 ? 0 : (double)off / total;
        }

        // The middle of the swing, in the trigger level's steps.
        internal static double TriggerLevelOf(TraceMeasurements measured) => AutomaticView.InSteps((measured.Top + measured.Base) / 2);

        // `volts` in the trigger level's steps (ScopeFormatting.TriggerLevelStepVolts), without the binary fraction a tenth leaves - and
        // never -0, which a view and the oscilloscope's command would write as "-0" (U28's ground pin, 2026-12-09).
        internal static double InSteps(double volts)
        {
            double level = ScopeFormatting.TriggerSteps(Math.Round(volts / ScopeFormatting.TriggerLevelStepVolts, MidpointRounding.AwayFromZero));
            return level == 0 ? 0 : level;
        }

        // ###########################################################################################
        // A STEADY PIN'S TRIGGER LEVEL WHERE IT SITS (owner request, 2026-12-08: "When reading is either HIGH or LOW, then ideally the trigger
        // level is still set in a way so it will trigger something"): of the steps either side of where the trace stands most of the time,
        // the one its noise crosses most often on the captured edge - where it stands, should none be crossed. Null where nothing is
        // measured.
        // ###########################################################################################
        internal static double? SteadyTriggerLevel(DeepTrace trace)
        {
            if (trace.MeasureBetween(0, trace.Count, MostPointsMeasured) is not { } measured)
            {
                return null;
            }

            double middle = AutomaticView.InSteps((measured.Top + measured.Base) / 2);
            double step = ScopeFormatting.TriggerLevelStepVolts;
            string slope = ReplayView.Of(trace).TriggerSlope;
            double best = middle;
            int most = 0;

            foreach (double level in new[] { middle, AutomaticView.InSteps(middle - step), AutomaticView.InSteps(middle + step) })
            {
                int crossed = DeepReplay.CrossingsOf(trace, level, slope).Length;

                if (crossed > most)
                {
                    most = crossed;
                    best = level;
                }
            }

            return best;
        }

        // The trigger of `view` nearest the capture's own - the capture's own, 0, where it has none.
        private static double TriggerNearestCapturesOwn(DeepTrace trace, ReplayView view)
        {
            double[] triggers = new DeepReplay(trace).TriggersOf(view);

            return triggers.Length == 0 ? 0 : triggers.MinBy(trigger => Math.Abs(trigger));
        }

        // ###########################################################################################
        // THE TIME PER DIVISION A PATTERN LONGER THAN THE RECORDING IS CAPTURED AGAIN AT: the model's first step at or over LongerBy times
        // the `captured` one - at most LongestTimeDiv, the longest there is up to it where none reaches it. Null where none is longer.
        // ###########################################################################################
        internal static double? LongerTimeDiv(OscilloscopeEntry? model, double captured)
        {
            double[] steps = [.. ScopeSteps.TimeSteps(model).Where(step => step <= LongestTimeDiv * (1 + 1e-9))];
            double wanted = Math.Min(captured * LongerBy, LongestTimeDiv);
            int at = Array.FindIndex(steps, step => step >= wanted * (1 - 1e-9));
            double longer = at >= 0 ? steps[at] : steps.LastOrDefault();

            return longer > captured * (1 + 1e-9) ? longer : null;
        }

        // `value` - or `captured`, the very number, where it is that however it was worked out: as captured is no view of its own.
        private static double Same(double value, double captured) => Math.Abs(value - captured) <= 1e-9 * Math.Abs(captured) ? captured : value;

        // ###########################################################################################
        // The time one repeat of the slowest pattern takes - infinity for one that does not repeat in the recording - or null where there
        // are too few edges to tell.
        // ###########################################################################################
        internal static double? RepeatOf(DeepTrace trace, TraceMeasurements measured)
        {
            double middle = (measured.Top + measured.Base) / 2;
            double[] rising = DeepReplay.CrossingsOf(trace, middle, TriggerEdges.Rising);

            if (rising.Length < LeastEdges)
            {
                return null;
            }

            double edges = AutomaticView.EdgesPattern(trace, measured, middle, rising);

            if (!(edges > 0))
            {
                return null;
            }

            long perWindow = AutomaticView.PointsPerWindow(trace, EnvelopePeriods * edges);
            double[] shares = AutomaticView.HighShares(trace, middle, perWindow);

            if (shares.Length < LeastWindows ||
                AutomaticView.Swing(shares) < StructureSwing ||
                AutomaticView.Alike(shares, 1) is not { } alike ||
                alike[1] < SmoothlyAlike)
            {
                return edges;
            }

            return AutomaticView.Repeat(shares) is int windows
                ? windows * perWindow * trace.Preamble.XIncrement
                : double.PositiveInfinity;
        }

        // ###########################################################################################
        // THE EDGES' PATTERN: a regular clock's period - else what the trace repeats in, told window by window of a GapParts'th of the middle
        // time between two rising edges (VIDEO: its lines are alike, the characters on them no regular pattern, and the middle gap between
        // their edges a few microseconds, measured on the owner's C64's SYNC/LUM) - else that middle time.
        // ###########################################################################################
        internal static double EdgesPattern(DeepTrace trace, TraceMeasurements measured, double middle, IReadOnlyList<double> rising)
        {
            if (PinReadingWords.ClockOf(trace, measured) is double hertz)
            {
                return 1 / hertz;
            }

            double gap = AutomaticView.MiddleGap(rising);
            long perWindow = AutomaticView.PointsPerWindow(trace, gap / GapParts);
            double[] shares = AutomaticView.HighShares(trace, middle, perWindow);

            return shares.Length >= LeastWindows && AutomaticView.Repeat(shares) is int windows
                ? windows * perWindow * trace.Preamble.XIncrement
                : gap;
        }

        // A window of `seconds` in points - at least one, and no more of them in the recording than MostWindows.
        private static long PointsPerWindow(DeepTrace trace, double seconds) =>
            Math.Max(1, Math.Max((long)Math.Round(seconds / trace.Preamble.XIncrement), (trace.Count + MostWindows - 1) / MostWindows));

        // The middle one of the times between two edges in a row.
        internal static double MiddleGap(IReadOnlyList<double> edges)
        {
            double[] gaps = new double[edges.Count - 1];

            for (int i = 1; i < edges.Count; i++)
            {
                gaps[i - 1] = edges[i] - edges[i - 1];
            }

            Array.Sort(gaps);
            return gaps[gaps.Length / 2];
        }

        // ###########################################################################################
        // How much of each window of `perWindow` points the trace is over `level` - the whole windows there are.
        // ###########################################################################################
        internal static double[] HighShares(DeepTrace trace, double level, long perWindow)
        {
            WaveformPreamble preamble = trace.Preamble;
            double threshold = preamble.YIncrement > 0 ? level / preamble.YIncrement + preamble.YOrigin + preamble.YReference : double.MaxValue;
            byte[] codes = trace.Codes;
            long windows = codes.Length / perWindow;
            var shares = new double[windows];

            for (long window = 0; window < windows; window++)
            {
                long over = 0;
                long end = (window + 1) * perWindow;

                for (long i = window * perWindow; i < end; i++)
                {
                    if (codes[i] > threshold)
                    {
                        over++;
                    }
                }

                shares[window] = (double)over / perWindow;
            }

            return shares;
        }

        // Between the 5th and the 95th percentile of `values`.
        internal static double Swing(IReadOnlyList<double> values)
        {
            double[] sorted = [.. values.Order()];
            return sorted[(int)Math.Round(0.95 * (sorted.Length - 1))] - sorted[(int)Math.Round(0.05 * (sorted.Length - 1))];
        }

        // ###########################################################################################
        // How alike `shares` are to themselves so many windows on, from 1 to `lastLag` (their correlation; 1 the same, 0 nothing alike,
        // below it the other way) - null where they do not change at all.
        // ###########################################################################################
        internal static double[]? Alike(IReadOnlyList<double> shares, int lastLag)
        {
            int count = shares.Count;
            double mean = shares.Average();
            double[] from = [.. shares.Select(share => share - mean)];
            double power = from.Sum(value => value * value) / count;

            if (power <= 1e-12)
            {
                return null;
            }

            var alike = new double[lastLag + 1];

            for (int lag = 1; lag <= lastLag && lag < count; lag++)
            {
                double sum = 0;

                for (int i = 0; i + lag < count; i++)
                {
                    sum += from[i] * from[i + lag];
                }

                alike[lag] = sum / (count - lag) / power;
            }

            return alike;
        }

        // ###########################################################################################
        // How many windows apart the shares are most alike again - after being unalike - seen RepeatsLeast times in them: of the repeats
        // that clearly are, the most alike, or the first nearly as alike (a pattern repeats at twice its length too). Null where none is.
        // ###########################################################################################
        internal static int? Repeat(IReadOnlyList<double> shares)
        {
            int last = shares.Count / RepeatsLeast;

            if (AutomaticView.Alike(shares, last + 1) is not { } alike)
            {
                return null;
            }

            bool dipped = false;
            var repeats = new List<int>();

            for (int lag = 1; lag <= last; lag++)
            {
                dipped |= alike[lag] < RepeatDip;

                if (dipped && lag >= 2 && alike[lag] >= RepeatCorrelation && alike[lag] >= alike[lag - 1] && alike[lag] >= alike[lag + 1])
                {
                    repeats.Add(lag);
                }
            }

            if (repeats.Count == 0)
            {
                return null;
            }

            double most = repeats.Max(lag => alike[lag]);
            return repeats.First(lag => alike[lag] >= NearlyAsAlike * most);
        }
    }

    // ###########################################################################################
    // What CRT makes of a round's deep capture: the view its picture is shown by ("" as captured, no settings then) and the settings beside
    // it, the longer time per division to capture it again at - null where none is wanted, or the oscilloscope has none longer - and the
    // trigger level to capture it again at, null to leave it. `IsSteady`: a steady pin - captured again, longer, only to look for what it
    // does now and then; a capture again that is steady too leaves the capture before it kept.
    // ###########################################################################################
    public sealed record AutomaticCapture(
        string View, ScopeSettingsReading? Settings, double? CaptureAgainAt, double? TriggerAgainAt = null, bool IsSteady = false)
    {
        public static readonly AutomaticCapture AsCaptured = new(string.Empty, null, null);
    }

    // What fewer rising edges than the screen has divisions say of a pattern (AutomaticView.FewEdgesPattern): the longest stretch without
    // one - infinity with none - and how many there are.
    internal readonly record struct FewEdges(double Stretch, int Edges);

    // A steady pin going away from where it sits now and then (AutomaticView.ExcursionsOf): measured from where it sits to where it goes,
    // when each going starts, and the narrowest time it was gone.
    internal sealed record Excursions(TraceMeasurements Measured, double[] Starts, double Narrowest);
}
