using Handlers.DataHandling;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // THE TIME PER DIVISION A PIN'S DEEP CAPTURE IS TAKEN AT, TOLD FROM ITS LIVE SCREENS WHILE THE PROBE IS HELD ON IT, in a round going by
    // the probe alone (owner request, 2026-12-11, after three rounds of mixed results: "re-investigate if you can come with a solid method
    // for me holding down the probe on a pin, and then you evaluate via the incoming live-data what is the best T/DIV to capture this deep
    // capture in. The idea is to get the most details in the lowest possible T/DIV (50 us) - but if there are sporadic dips/spikes then a
    // higher T/DIV is needed to capture that it will have these sporadic dips/spikes, and not only show as either High or Low"). It took
    // the place of two rules of the same day, never released: the screen of the touch judged as its capture would be judged - a paddle
    // line's one edge then "too few to tell by", captured at 20 ms - and a look that could only prove a pin quiet.
    //
    // WHAT A LIVE SCREEN IS (measured on the owner's DS2202A): 1,400 points, the least and the most of each of 700 COLUMNS of the time it
    // shows - so it keeps every dip and spike, however narrow, and says nothing of how narrow. Two scales are looked at: the DETAIL
    // screens the probe is felt on (AutomaticView.DetailTimeDiv, 50 us a division there - 0.7 ms, a column 1 us), which cost no time, and,
    // for a pin they do not settle, a LOOK at the longest (20 ms a division - 280 ms, a column 400 us), a second or so on the same touch.
    //
    //   1. BUSY AT THE DETAIL - every detail screen swings a logic swing (BusyVolts between the 5th and 95th percentile of its points)
    //      with BusyEdges rising edges or more, counted past EdgeShare of the swing either side of its middle: a detail capture shows what
    //      the pin does. Captured at the detail, with no look (a clock, an address or data line, R/W). The swing tells it from a noisy
    //      steady pin, whose noise crosses its own middle hundreds of times a screen (measured: /RES and /CS on a SID 1.0 to 1.1 V of
    //      it, the bus lines 4.9 to 6.4 V).
    //   2. ELSE THE SLOWEST THING THE SCREENS SHOW THE PIN DO. On a screen the BULK is the median column - its least the median least,
    //      its most the median most. A column is AWAY, down or up, when its least or its most is further from the bulk's than a
    //      threshold that way - AwayVolts, AwayDivisions of a division, or AwayOfHeight of the bulk's own height, whichever is most (a
    //      bus line's ringing and a noisy pin's noise make a wide band's edges wander by a share of its height) - and stays so until it
    //      is back within BackShare of that (a slow ramp's noise would flicker at the band's edge). A screen is FLAT with fewer than
    //      LeastAway columns away and none Strong times the threshold away. Its columns are RUNS of home, down and up in turn; the state
    //      the longest run is of is the one read, and where its runs are of two kinds - their lengths, sorted, jumping Jump times or more
    //      with at least half of them under the jump (BA's bad lines a column apart, and the 18 columns of the vertical blank) - only the
    //      long ones. THE TIME BETWEEN THE STARTS OF TWO SUCH RUNS is the pattern's, the median over the scale's screens - one spike
    //      missed now and then does not double it - and with no two on any screen, the screen's own length.
    //      The look first: not flat, and its runs ResolvedColumns columns or more apart, it tells (a chip select's spikes and a switch's
    //      dips with the keyboard scan, every 16.8 ms; BA every frame). Not flat but closer than that, the pin is denser than the look
    //      tells and slower than a detail screen holds: a detail screen's length. Flat, the detail screens tell (a paddle line's ramp
    //      every 0.52 ms, flat at the look, where every column holds one) - only what two of them show, as one alone may be the touch
    //      settling. Flat at both: STEADY.
    //   3. THE CAPTURE IS TAKEN AT THE STEP NEAREST A PartOfPattern-TH OF THAT TIME - four or five repeats across the screen, as the
    //      owner's hand-set baselines show them - never under the detail nor over the look's.
    //   SURE where two screens or more of the scale showed it, or its only one: the capture is kept whatever it reads. Shown by one
    //   screen of several - a single dip in half a second, or the probe moving - it is captured long all the same, and that capture,
    //   reading steady, taken again at the detail.
    //
    // Measured 2026-12-11 against the T/DIVs the owner set by hand in the published baselines of the 250425 (PAL), on real screens of all
    // 28 pins of U18 (the SID) and of U28's pins 1, 2, 3 and 5, and on screens cut from U28's deep captures: steady pins, the clock, R/W
    // and the 13 bus lines at the detail (by hand 1 to 50 us); /CS 5 ms (5 ms); the paddle lines 200 us (200 and 500 us); U28's switch and
    // control lines 5 ms (5 and 10 ms). And on made-up screens of what nobody had screens of: BA 5 ms (5 ms by hand), a burst of chip
    // selects every 16.7 ms 5 ms, a 50 Hz line 5 ms, one dip in the look 20 ms and not sure.
    // ###########################################################################################
    public static class LiveScout
    {
        // A column this far from the bulk's - in volts, in divisions, and as a share of the bulk's own height, whichever is most - is away;
        // back within BackShare of it, home again; Strong times it, away enough to count alone.
        internal const double AwayVolts = 0.3;
        internal const double AwayDivisions = 0.3;
        internal const double AwayOfHeight = 0.5;
        internal const double BackShare = 0.5;
        internal const double Strong = 3;

        // Fewer columns away than this, none of them strong, is a flat screen.
        internal const int LeastAway = 3;

        // Runs this many times longer than those sorted just under them, with half of the runs or more under, are a kind of their own.
        internal const double Jump = 3;

        // The pattern's time over this is the time per division: 14 divisions then show four or five of it.
        internal const double PartOfPattern = 3;

        // A screen swinging this many volts with this many rising edges, counted past EdgeShare of the swing either way, is busy.
        internal const double BusyVolts = 1.5;
        internal const int BusyEdges = 14;
        internal const double EdgeShare = 0.25;

        // Runs starting fewer columns apart than this are more than the scale can tell apart.
        internal const int ResolvedColumns = 3;

        // Fewer points than this say too little of a pin.
        internal const int LeastPoints = 100;

        // The detail screens kept of a touch, at most - the latest.
        internal const int MostDetailScreens = 6;

        // The screens let go of after the look's time per division is set, as the oscilloscope may draw what it held at the new one
        // (measured: a whole screen 126 ms after the change, at 20 ms/div, before a sweep could fill it) - then the screens looked at, as
        // many screens' time.
        internal const int SettleScreens = 2;
        internal const int LookScreens = 2;

        private enum Column
        {
            Home,
            Down,
            Up,
        }

        // ###########################################################################################
        // Whether every one of `detail` - the screens the probe is felt on - is busy: a logic swing with many edges.
        // ###########################################################################################
        public static bool IsBusy(IReadOnlyList<ScoutScreen> detail)
        {
            ArgumentNullException.ThrowIfNull(detail);

            return detail.Count > 0 && detail.All(LiveScout.IsBusy);
        }

        internal static bool IsBusy(ScoutScreen screen)
        {
            if (screen.Volts.Count < LeastPoints)
            {
                return false;
            }

            double[] sorted = [.. screen.Volts];
            Array.Sort(sorted);

            double low = sorted[(int)(sorted.Length * 0.05)];
            double high = sorted[(int)(sorted.Length * 0.95)];
            double middle = (low + high) / 2;
            double band = (high - low) * EdgeShare;

            if (high - low < BusyVolts)
            {
                return false;
            }

            bool? isHigh = null;
            int rising = 0;

            foreach (double volts in screen.Volts)
            {
                if (volts >= middle + band)
                {
                    rising += isHigh == false ? 1 : 0;
                    isHigh = true;
                }
                else if (volts <= middle - band)
                {
                    isHigh = false;
                }
            }

            return rising >= BusyEdges;
        }

        // ###########################################################################################
        // What `detail` - the screens the probe was felt on, at `detailTimeDiv` - and `look` - those of the look at `lookTimeDiv`, none where
        // there was none - say of the pin's capture, by the steps `model` has.
        // ###########################################################################################
        public static ScoutChoice Of(
            IReadOnlyList<ScoutScreen> detail, IReadOnlyList<ScoutScreen> look, OscilloscopeEntry? model, double detailTimeDiv, double lookTimeDiv)
        {
            ArgumentNullException.ThrowIfNull(detail);
            ArgumentNullException.ThrowIfNull(look);

            if (LiveScout.IsBusy(detail))
            {
                return new ScoutChoice(ScoutKind.Busy, detailTimeDiv, null, true, null, "busy at the detail");
            }

            Scale fine = LiveScout.ScaleOf(detail);
            Scale coarse = LiveScout.ScaleOf(look);

            // What one detail screen alone shows may be the touch settling, not the pin.
            bool fineTells = !fine.IsFlat && fine.IsSure;

            double StepOf(double every) => ScopeSteps.NearestTimeDiv(model, every / PartOfPattern, detailTimeDiv, lookTimeDiv) ?? detailTimeDiv;

            if (!coarse.IsFlat)
            {
                double every = coarse.Every ?? coarse.Window;
                string seen = $"{coarse.Told} of {coarse.Screens} screens";

                if (every >= ResolvedColumns * coarse.Column)
                {
                    return new ScoutChoice(
                        ScoutKind.Pattern, StepOf(every), coarse.Trigger, coarse.IsSure, every,
                        coarse.Every is null ? $"the look: no two on a screen, {seen}" : $"the look: every {Words(every)}, {seen}");
                }

                return new ScoutChoice(
                    ScoutKind.Pattern, StepOf(fine.Window), fineTells ? fine.Trigger : coarse.Trigger, coarse.IsSure, fine.Window,
                    $"denser than the look tells, {seen}: a detail screen's length");
            }

            if (fineTells)
            {
                double every = fine.Every ?? fine.Window;

                return new ScoutChoice(
                    ScoutKind.Pattern, StepOf(every), fine.Trigger, true, every,
                    fine.Every is null
                        ? $"the look flat, the detail: no two on a screen, {fine.Told} of {fine.Screens} screens"
                        : $"the look flat, the detail: every {Words(every)}, {fine.Told} of {fine.Screens} screens");
            }

            return new ScoutChoice(ScoutKind.Steady, detailTimeDiv, null, true, null, "flat at the detail and at the look");
        }

        // The look's time per division: the longest of the model's steps a capture is taken at (AutomaticView.LongestTimeDiv).
        internal static double? LookTimeDivOf(OscilloscopeEntry? model)
        {
            double[] steps = [.. ScopeSteps.TimeSteps(model).Where(step => step <= AutomaticView.LongestTimeDiv * (1 + 1e-9))];

            return steps.Length == 0 ? null : steps.Max();
        }

        // How long a screen of `secondsPerDivision` takes across `divisions`.
        internal static TimeSpan ScreenTime(double secondsPerDivision, int divisions) =>
            TimeSpan.FromSeconds(Math.Max(0, secondsPerDivision) * Math.Max(1, divisions));

        private static string Words(double seconds) =>
            seconds >= 1e-3
                ? string.Create(CultureInfo.InvariantCulture, $"{seconds * 1e3:0.###} ms")
                : string.Create(CultureInfo.InvariantCulture, $"{seconds * 1e6:0.###} us");

        // ---- a scale: its screens together ---------------------------------------------------------

        // What a scale's screens say: flat with every one flat; how many told; the middle time between two runs' starts, null with no two
        // on any screen; a screen's length and a column's; and the level halfway to where the pin goes.
        private sealed record Scale(bool IsFlat, int Screens, int Told, double? Every, double Window, double Column, double? Trigger)
        {
            internal bool IsSure => this.Told >= Math.Min(2, this.Screens);
        }

        private static Scale ScaleOf(IReadOnlyList<ScoutScreen> screens)
        {
            var gaps = new List<double>();
            var triggers = new List<double>();
            int told = 0;

            foreach (ScoutScreen screen in screens)
            {
                if (LiveScout.Read(screen) is not { } read)
                {
                    continue;
                }

                told++;
                triggers.Add(read.Trigger);

                for (int i = 1; i < read.Starts.Count; i++)
                {
                    gaps.Add((read.Starts[i] - read.Starts[i - 1]) * screen.ColumnSeconds);
                }
            }

            ScoutScreen? first = screens.Count > 0 ? screens[0] : null;

            return new Scale(
                told == 0, screens.Count, told, gaps.Count == 0 ? null : Median(gaps), first?.Seconds ?? 0, first?.ColumnSeconds ?? 0,
                triggers.Count == 0 ? null : AutomaticView.InSteps(Median(triggers)));
        }

        // ---- a screen ------------------------------------------------------------------------------

        // A screen that is not flat: where its long runs start, in columns, and the level halfway to where the pin goes.
        private sealed record ScreenRead(IReadOnlyList<int> Starts, double Trigger);

        // Null for a flat screen, and for one of too few points.
        private static ScreenRead? Read(ScoutScreen screen)
        {
            int columns = screen.Volts.Count / 2;

            if (screen.Volts.Count < LeastPoints)
            {
                return null;
            }

            double[] least = new double[columns];
            double[] most = new double[columns];

            for (int i = 0; i < columns; i++)
            {
                double a = screen.Volts[2 * i];
                double b = screen.Volts[(2 * i) + 1];
                (least[i], most[i]) = a <= b ? (a, b) : (b, a);
            }

            // A column there is, never the mean of two: on a line low half the time and high the other half, that is no place it sits.
            double bulkLeast = Middle(least);
            double bulkMost = Middle(most);
            double threshold = Math.Max(Math.Max(AwayVolts, AwayDivisions * screen.VoltsPerDivision), AwayOfHeight * (bulkMost - bulkLeast));

            var states = new Column[columns];
            Column state = Column.Home;
            int away = 0;
            bool isStrong = false;

            for (int i = 0; i < columns; i++)
            {
                double down = Math.Max(bulkLeast - least[i], bulkMost - most[i]);
                double up = Math.Max(least[i] - bulkLeast, most[i] - bulkMost);

                if (down > threshold && down >= up)
                {
                    state = Column.Down;
                }
                else if (up > threshold)
                {
                    state = Column.Up;
                }
                else if ((state == Column.Down && down < threshold * BackShare) || (state == Column.Up && up < threshold * BackShare))
                {
                    state = Column.Home;
                }

                states[i] = state;
                away += state == Column.Home ? 0 : 1;
                isStrong |= Math.Max(down, up) > threshold * Strong;
            }

            if (away < LeastAway && !isStrong)
            {
                return null;
            }

            return new ScreenRead(LiveScout.LongRunStarts(states), LiveScout.TriggerOf(states, least, most, bulkLeast, bulkMost, threshold));
        }

        // ###########################################################################################
        // WHERE THE LONG RUNS OF THE STATE HOLDING THE LONGEST RUN START. Its runs are of two kinds where their lengths, sorted, jump Jump
        // times or more with at least half of them under the jump and two or more over it: the long ones are those over it. With no such
        // jump every one of them counts. A run cut by the screen's start has no start to tell; one cut by its end has. Only whole runs -
        // cut by neither - say how long runs are.
        // ###########################################################################################
        private static List<int> LongRunStarts(Column[] states)
        {
            var runs = new List<(Column State, int Start, int Length)>();
            int start = 0;

            for (int i = 1; i <= states.Length; i++)
            {
                if (i == states.Length || states[i] != states[start])
                {
                    runs.Add((states[start], start, i - start));
                    start = i;
                }
            }

            Column read = runs.MaxBy(run => run.Length).State;
            List<(Column State, int Start, int Length)> mine = runs.Where(run => run.State == read).ToList();
            int[] whole = [.. mine.Where(run => run.Start > 0 && run.Start + run.Length < states.Length).Select(run => run.Length).Order()];
            int least = 0;

            for (int i = 1; i < whole.Length; i++)
            {
                if (whole[i] >= Jump * whole[i - 1] && i * 2 >= whole.Length)
                {
                    int over = whole[i];
                    least = mine.Count(run => run.Start > 0 && run.Length >= over) >= 2 ? over : 0;
                    break;
                }
            }

            return mine.Where(run => run.Start > 0 && run.Length >= least).Select(run => run.Start).ToList();
        }

        // ###########################################################################################
        // The level halfway between where the pin sits and where it goes, the way most of its columns away go: down, between the bulk's
        // least and theirs - or, their least no lower, between the bulk's most and theirs (a line low for a while, its top gone) - and up
        // the same the other way.
        // ###########################################################################################
        private static double TriggerOf(Column[] states, double[] least, double[] most, double bulkLeast, double bulkMost, double threshold)
        {
            List<int> downs = Enumerable.Range(0, states.Length).Where(i => states[i] == Column.Down).ToList();
            List<int> ups = Enumerable.Range(0, states.Length).Where(i => states[i] == Column.Up).ToList();

            if (downs.Count >= ups.Count && downs.Count > 0)
            {
                double goesTo = Median(downs.Select(i => least[i]));

                return bulkLeast - goesTo > threshold
                    ? (bulkLeast + goesTo) / 2
                    : (bulkMost + Median(downs.Select(i => most[i]))) / 2;
            }

            if (ups.Count > 0)
            {
                double goesTo = Median(ups.Select(i => most[i]));

                return goesTo - bulkMost > threshold
                    ? (bulkMost + goesTo) / 2
                    : (bulkLeast + Median(ups.Select(i => least[i]))) / 2;
            }

            return (bulkLeast + bulkMost) / 2;
        }

        // The middle one of `values`, sorted - the upper of the two middle ones of an even number.
        private static double Middle(double[] values)
        {
            double[] sorted = [.. values];
            Array.Sort(sorted);

            return sorted.Length == 0 ? 0 : sorted[sorted.Length / 2];
        }

        private static double Median(IEnumerable<double> values)
        {
            double[] sorted = [.. values];
            Array.Sort(sorted);

            return sorted.Length == 0 ? 0 : sorted.Length % 2 == 1 ? sorted[sorted.Length / 2] : (sorted[(sorted.Length / 2) - 1] + sorted[sorted.Length / 2]) / 2;
        }
    }

    // ###########################################################################################
    // A live screen as LiveScout reads it: its points in volts - the least and the most of each column, two a column, in the order they
    // came - the seconds between two of them, and its volts a division.
    // ###########################################################################################
    public sealed record ScoutScreen(IReadOnlyList<double> Volts, double SecondsPerPoint, double VoltsPerDivision)
    {
        // ###########################################################################################
        // `channel`'s screen, read at `secondsPerDivision` across `divisions` - the time per division the oscilloscope SAID, never the
        // scale that came with the points, which follows a new time per division a moment later (VirtualScopeReader.ReadScaleAsync).
        // ###########################################################################################
        public static ScoutScreen Of(VirtualScopeChannel channel, double secondsPerDivision, int divisions)
        {
            ArgumentNullException.ThrowIfNull(channel);

            double seconds = Math.Max(0, secondsPerDivision) * Math.Max(1, divisions);

            return new ScoutScreen(channel.Volts, channel.Volts.Length == 0 ? 0 : seconds / channel.Volts.Length, channel.Settings.VoltsPerDivision);
        }

        // A column's time, and the whole screen's.
        internal double ColumnSeconds => this.SecondsPerPoint * 2;

        internal double Seconds => this.SecondsPerPoint * this.Volts.Count;
    }

    public enum ScoutKind
    {
        // Busy at the detail: captured there, with no look.
        Busy,

        // Flat at the detail and at the look: captured at the detail.
        Steady,

        // Something the pin does every `Every` seconds: captured at TimeDiv.
        Pattern,
    }

    // ###########################################################################################
    // What LiveScout makes of a pin: the time per division to capture it at, the trigger level halfway to where it goes (null: as set),
    // whether two screens or more showed it, the time of its pattern in seconds, and why, for the log.
    // ###########################################################################################
    public sealed record ScoutChoice(ScoutKind Kind, double TimeDiv, double? Trigger, bool IsSure, double? Every, string Why);
}
