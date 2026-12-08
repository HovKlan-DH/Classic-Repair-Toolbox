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
    //   - THE VOLTS PER DIVISION the trace fills the most of the screen at, ITS 0 V WHERE IT STANDS (VoltsFor).
    //   - THE TRIGGER LEVEL in the middle of its swing, in the trigger level's steps - drawn around the trigger nearest the capture's own;
    //     its edge as captured, and a pulse trigger's level as captured.
    //
    // CAPTURED AGAIN, LONGER (Judge's CaptureAgainAt): where the slowest pattern does not repeat RepeatsLeast times in the recording, the
    // time per division LongerBy times the one it was captured at - at most LongestTimeDiv, as a slower one is a screen the probe is
    // hardly felt on, and Rigol's slow sweep beyond it.
    //
    // A STEADY PIN - "High" or "Low" - is as captured but for its trigger level, where its noise crosses it (owner request, 2026-12-08:
    // "ideally the trigger level is still set in a way so it will trigger something"); one with too few edges to tell is as captured.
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

            if (AutomaticView.Measured(trace) is not { } measured)
            {
                return AutomaticView.SteadyView(trace);
            }

            if (AutomaticView.RepeatOf(trace, measured) is not double repeat)
            {
                return AutomaticCapture.AsCaptured;
            }

            double? again = double.IsPositiveInfinity(repeat) ? AutomaticView.LongerTimeDiv(model, trace.Settings.SecondsPerDivision) : null;

            return AutomaticView.ViewOf(trace, model, measured, repeat) is { } picked && picked.View.PictureOf(trace, picked.Moment) is { Length: > 0 } text
                ? new AutomaticCapture(text, picked.View.Settings, again)
                : AutomaticCapture.AsCaptured with { CaptureAgainAt = again };
        }

        // ###########################################################################################
        // A STEADY PIN - "High" or "Low" - as captured but for its trigger level, where it sits (SteadyTriggerLevel), on an edge trigger; a
        // pulse trigger, whose width no steady pin has, as captured.
        // ###########################################################################################
        private static AutomaticCapture SteadyView(DeepTrace trace)
        {
            ReplayView captured = ReplayView.Of(trace);

            if (captured.Pulse is not null || AutomaticView.SteadyTriggerLevel(trace) is not double level)
            {
                return AutomaticCapture.AsCaptured;
            }

            ReplayView view = captured with { TriggerLevel = level };
            double moment = AutomaticView.TriggerNearestCapturesOwn(trace, view);
            ReplayView moved = view.MovedTo(0, trace, moment);

            return moved.PictureOf(trace, moment) is { Length: > 0 } text
                ? new AutomaticCapture(text, moved.Settings, null)
                : AutomaticCapture.AsCaptured;
        }

        // What the whole recording measures - null for a steady pin.
        internal static TraceMeasurements? Measured(DeepTrace trace) =>
            trace.MeasureBetween(0, trace.Count, MostPointsMeasured) is { IsSteady: false } measured ? measured : null;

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
            ReplayView view = captured with
            {
                SecondsPerDivision = AutomaticView.Same(seconds, captured.SecondsPerDivision),
                VoltsPerDivision = AutomaticView.VoltsFor(trace, model, measured),
                TriggerLevel = captured.Pulse is null ? AutomaticView.TriggerLevelOf(measured) : captured.TriggerLevel,
            };
            double moment = AutomaticView.TriggerNearestCapturesOwn(trace, view);

            return (view.MovedTo(0, trace, moment), moment);
        }

        // ###########################################################################################
        // THE VOLTS PER DIVISION the trace fills the most of the screen at, its 0 V where it stands (ReplayView.OffsetFor keeps its place in
        // divisions as the volts change): the fewest that hold its levels - Top and Base - EdgeRoom inside the screen, with no more than
        // MostOffScreen of its points off it, no finer than MostVoltsZoom times the one it was captured at; as captured where none holds them.
        //
        // A FEW SPIKES MAY GO OFF THE SCREEN (owner request, 2026-12-08: "Your 2V V/DIV auto-adjustment seems to be used too much ... 1V would
        // be sufficient. I understand that there could be a few spikes going below -1V ... this is okay, and it is also okay even if a few
        // spikes would surpass +7V, as long as the overal graph is within normal view") - the highest and lowest points had to be on it until
        // then, and an address line's ringing doubled the volts. Measured on the owner's C64 the same day: by the levels alone, SYNC/LUM's
        // brightest picture, under 5% of the time, went off the top - kept on it by the share of points.
        // ###########################################################################################
        internal static double VoltsFor(DeepTrace trace, OscilloscopeEntry? model, TraceMeasurements measured)
        {
            double capturedVolts = trace.Channel.VoltsPerDivision;

            if (!(capturedVolts > 0))
            {
                return capturedVolts;
            }

            // 0 V's place, in divisions above the middle of the screen - and how far the screen and the levels' room reach either side.
            double zero = trace.Channel.Offset / capturedVolts;
            double screen = trace.DivisionsDown / 2.0;
            double levels = screen - EdgeRoom;
            long[] counts = AutomaticView.CodeCounts(trace);

            foreach (double volts in ScopeSteps.VoltsSteps(model))
            {
                if (volts >= capturedVolts / MostVoltsZoom * (1 - 1e-9) &&
                    measured.Top / volts + zero <= levels && measured.Base / volts + zero >= -levels &&
                    AutomaticView.ShareOffScreen(trace, counts, (-screen - zero) * volts, (screen - zero) * volts) <= MostOffScreen)
                {
                    return AutomaticView.Same(volts, capturedVolts);
                }
            }

            return capturedVolts;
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

        // `volts` in the trigger level's steps (ScopeFormatting.TriggerLevelStepVolts), without the binary fraction a tenth leaves.
        private static double InSteps(double volts) =>
            ScopeFormatting.TriggerSteps(Math.Round(volts / ScopeFormatting.TriggerLevelStepVolts, MidpointRounding.AwayFromZero));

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
    // it, and the longer time per division to capture it again at - null where none is wanted, or the oscilloscope has none longer.
    // ###########################################################################################
    public sealed record AutomaticCapture(string View, ScopeSettingsReading? Settings, double? CaptureAgainAt)
    {
        public static readonly AutomaticCapture AsCaptured = new(string.Empty, null, null);
    }
}
