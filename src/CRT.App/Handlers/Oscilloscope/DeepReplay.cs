using System;
using System.Collections.Generic;
using System.Linq;
using Handlers.DataHandling;

namespace Handlers.Oscilloscope
{
    // Why a deep capture's replay stands still: it plays, or nothing at the trigger level, or nothing crosses it, or no pulse is as long or as
    // short as asked, or the screen is as wide as the recording or wider, or every trigger is too near the recording's ends for a whole screen
    // round it.
    public enum DeepReplayStill
    {
        Plays,
        NoTriggerLevel,
        NothingCrosses,
        NoSuchPulse,
        WholeOnScreen,
        TooNearTheEnds,
    }

    // ###########################################################################################
    // The frames a deep capture is replayed by: each the moment of a trigger, in seconds from the capture's own and in the
    // order they came; `Start` the one nearest the capture's own trigger, `Triggers` how many triggers the screen could be
    // shown at before they were thinned out to Moments. With none, `Still` says why.
    // ###########################################################################################
    public sealed record DeepReplayFrames(IReadOnlyList<double> Moments, int Start, int Triggers, DeepReplayStill Still)
    {
        public static DeepReplayFrames StillFor(DeepReplayStill why) => new([], 0, 0, why);

        // The frame nearest `moment` - where a replay goes on from as its frames are worked out again.
        public int NearestTo(double moment)
        {
            int nearest = 0;
            for (int i = 1; i < this.Moments.Count; i++)
            {
                if (Math.Abs(this.Moments[i] - moment) < Math.Abs(this.Moments[nearest] - moment))
                {
                    nearest = i;
                }
            }

            return nearest;
        }
    }

    // ###########################################################################################
    // A DEEP CAPTURE REPLAYED AS IF IT WERE LIVE (owner requests, 2026-11-30: "what I want is a auto-replay of the
    // captured, and then I want to simulate the knobs and dials as-if I was doing the measurement now ... like an animated
    // GIF", and of "Snapshots": "I want to see more when I zoom out with T/DIV" - "Do it for deep memory"). The capture is
    // ONE continuous recording, so an oscilloscope triggering on it again and again is played back: every place the trace
    // crosses the trigger level in the trigger's direction is a trigger (CrossingsAt), and a frame is the screen around one
    // of them - in its middle, or as far from it as the view was zoomed where the pointer was (ReplayView.TimeOffset) - the replay's own
    // time and volts per division, trigger level and edge (ReplayView), so the dials act on it as on a
    // live oscilloscope: a longer time per division shows more of the recording, a trigger level turned triggers elsewhere.
    //
    //   - A crossing is a trigger only once the trace has been HysteresisDivisions on the other side of the level since the
    //     one before, as an oscilloscope's trigger ignores the noise on an edge; it is placed between the two points either
    //     side of the level, so a trace zoomed in to a few points a division jitters no more than the oscilloscope's own.
    //   - A PULSE'S TRIGGER (PulseTrigger; owner request, 2026-12-03) is its end: high pulses from a rising edge to the falling one after it,
    //     low ones the other way round, those as long or as short as asked.
    //   - A frame needs its whole screen inside the recording - so a screen as wide as the recording, or wider, stands still,
    //     the whole recording on it.
    //   - At most MostFrames frames, spread evenly over the triggers there are: played FramesPerSecond a second, the loop
    //     takes at most ten seconds, and samples the whole recording as an oscilloscope samples a signal at its update rate.
    //   - ONE TRACE AT A TIME, no trace left on the screen under it (owner decision, 2026-12-02: "I do not want any overlay like
    //     that" - a persistence of fading traces was tried from 2026-11-30 until then).
    //
    // The crossings of the whole trace are worked out once per trigger level and kept (a few levels): a block of points that
    // can change nothing - not reaching the side that arms the trigger, nor, armed, the level - is passed over by its least
    // and most (DeepTrace.TryMinMax), so a logic signal's 56 million points are mostly looked at a thousand at a time.
    // ###########################################################################################
    public sealed class DeepReplay
    {
        public const int FramesPerSecond = 25;
        public const int MostFrames = 250;
        public const double HysteresisDivisions = 0.3;
        private const int LevelsKept = 8;

        private readonly Dictionary<(double Level, string Edge), double[]> thisCrossings = new();
        private readonly Queue<(double Level, string Edge)> thisLevelsKept = new();
        private readonly Lazy<double?> thisFrequency;
        private readonly Lazy<double?> thisDuty;

        // The points measured for where the middle of its swing is.
        private const long PointsForLevels = 20_000;

        public DeepReplay(DeepTrace trace)
        {
            this.Trace = trace;
            this.thisFrequency = new Lazy<double?>(() =>
                trace.MeasureBetween(0, trace.Count, PointsForLevels) is { IsSteady: false } measured ? PinReadingWords.FrequencyOf(trace, measured) : null);
            this.thisDuty = new Lazy<double?>(() => CycleDuty.Of(trace));
        }

        public DeepTrace Trace { get; }

        // ###########################################################################################
        // The frequency of a regular clock, OF THE WHOLE RECORDING, or the oscilloscope's own counter's - so it is the same on every frame (owner report, 2026-12-03: "it is stable on
        // scope and always show same number, but when I have captured the data ... it can vary a little"; a screen's few periods, each
        // edge of them a point or two off, were measured frame by frame). Null for anything that is no clock.
        // ###########################################################################################
        public double? Frequency => this.thisFrequency.Value;

        // ###########################################################################################
        // Its duty cycle, OF THE WHOLE RECORDING as its frequency (CycleDuty; owner request, 2026-12-04: "Isn't "Duty" more for the general
        // picture, and not one-frame?") - the same on every frame. Null for a steady trace, or fewer than two rising edges.
        // ###########################################################################################
        public double? Duty => this.thisDuty.Value;

        public static TimeSpan FrameEvery => TimeSpan.FromSeconds(1.0 / FramesPerSecond);

        // ###########################################################################################
        // The frames for `view`: the triggers at its level whose screen - at its time per division and offset - lies inside the recording, thinned
        // out evenly to MostFrames.
        // ###########################################################################################
        public DeepReplayFrames FramesFor(ReplayView view)
        {
            if (view.TriggerLevel is not double level)
            {
                return DeepReplayFrames.StillFor(DeepReplayStill.NoTriggerLevel);
            }

            double[] crossings = this.TriggersOf(view);
            if (crossings.Length == 0)
            {
                return DeepReplayFrames.StillFor(
                    view.Pulse is not null && this.CrossingsAt(level, TriggerEdges.Rising).Length > 0 ? DeepReplayStill.NoSuchPulse : DeepReplayStill.NothingCrosses);
            }

            double half = view.SecondsPerDivision * this.Trace.ScreenDivisions / 2;
            double first = this.Trace.SecondsAt(0);
            double last = this.Trace.SecondsAt(this.Trace.Count - 1);
            if (2 * half >= last - first)
            {
                return DeepReplayFrames.StillFor(DeepReplayStill.WholeOnScreen);
            }

            // The screen's middle is the view's TimeOffset from its trigger.
            int from = DeepReplay.FirstAtOrAfter(crossings, first + half - view.TimeOffset);
            int to = DeepReplay.FirstAtOrAfter(crossings, Math.BitIncrement(last - half - view.TimeOffset));
            int triggers = to - from;
            if (triggers <= 0)
            {
                return DeepReplayFrames.StillFor(DeepReplayStill.TooNearTheEnds);
            }

            int count = Math.Min(triggers, MostFrames);
            var moments = new double[count];
            for (int k = 0; k < count; k++)
            {
                moments[k] = crossings[from + (int)((long)k * triggers / count)];
            }

            var frames = new DeepReplayFrames(moments, 0, triggers, DeepReplayStill.Plays);
            return frames with { Start = frames.NearestTo(0) };
        }

        // The triggers of `view`, in seconds from the capture's own: its edges, or the ends of the pulses it takes.
        public double[] TriggersOf(ReplayView view) =>
            view.TriggerLevel is not double level ? []
            : view.Pulse is not { } pulse ? this.CrossingsAt(level, view.TriggerSlope)
            : this.PulsesAt(level, pulse.High).Where(each => pulse.Takes(each.Width)).Select(each => each.End).ToArray();

        // The pulse a replay's pulse trigger begins as: the shortest high ones - the glitches, where there are any - or low ones.
        public PulseTrigger PulseToStartWith(double level, bool high) =>
            new(high, false, PulseTrigger.Over(this.PulsesAt(level, high).Select(each => each.Width).DefaultIfEmpty(1e-6).Min()));

        // Every pulse at `level`: its end and its width - from an edge to the next one back.
        private IEnumerable<(double End, double Width)> PulsesAt(double level, bool high)
        {
            double[] starts = this.CrossingsAt(level, high ? TriggerEdges.Rising : TriggerEdges.Falling);
            double[] ends = this.CrossingsAt(level, high ? TriggerEdges.Falling : TriggerEdges.Rising);
            int start = 0;

            for (int end = 0; end < ends.Length; end++)
            {
                // The last start before this end - there is none where the recording began inside the pulse, or it had no edge back.
                int latest = -1;

                while (start < starts.Length && starts[start] < ends[end])
                {
                    latest = start++;
                }

                if (latest >= 0)
                {
                    yield return (ends[end], ends[end] - starts[latest]);
                }
            }
        }

        // The crossings at `level` in `edge`'s direction, in seconds from the capture's trigger - worked out once.
        public double[] CrossingsAt(double level, string edge)
        {
            if (this.thisCrossings.TryGetValue((level, edge), out double[]? kept))
            {
                return kept;
            }

            double[] crossings = DeepReplay.CrossingsOf(this.Trace, level, edge);
            if (this.thisLevelsKept.Count == LevelsKept)
            {
                this.thisCrossings.Remove(this.thisLevelsKept.Dequeue());
            }

            this.thisCrossings[(level, edge)] = crossings;
            this.thisLevelsKept.Enqueue((level, edge));
            return crossings;
        }

        // ###########################################################################################
        // Every place `trace` crosses `level` in `slope`'s direction ("POS" rising, "NEG" falling, "RFAL" both), each once
        // the trace has been HysteresisDivisions - of its own volts per division - on the other side since; in seconds from
        // its trigger, placed between the two points either side of the level.
        // ###########################################################################################
        public static double[] CrossingsOf(DeepTrace trace, double level, string slope)
        {
            WaveformPreamble preamble = trace.Preamble;
            if (preamble.YIncrement <= 0 || trace.Count < 2)
            {
                return [];
            }

            string edge = TriggerEdges.Of(slope);
            bool rising = edge != TriggerEdges.Falling;
            bool falling = edge is TriggerEdges.Falling or TriggerEdges.Either;

            // The level and the hysteresis as codes, as the points are kept.
            double threshold = level / preamble.YIncrement + preamble.YOrigin + preamble.YReference;
            double codesPerDivision = trace.Channel.VoltsPerDivision > 0 ? trace.Channel.VoltsPerDivision / preamble.YIncrement : 25;
            double hysteresis = Math.Max(1, HysteresisDivisions * codesPerDivision);
            double low = threshold - hysteresis;
            double high = threshold + hysteresis;

            byte[] codes = trace.Codes;
            var found = new List<double>();
            bool armedRising = false;
            bool armedFalling = false;
            int i = 0;
            while (i < codes.Length)
            {
                if (i % DeepTrace.BlockPoints == 0 && i + DeepTrace.BlockPoints <= codes.Length
                    && trace.TryMinMax(i, i + DeepTrace.BlockPoints, out byte least, out byte most)
                    && (!rising || (armedRising ? most < threshold : least > low))
                    && (!falling || (armedFalling ? least > threshold : most < high)))
                {
                    i += DeepTrace.BlockPoints;
                    continue;
                }

                byte code = codes[i];
                if (rising)
                {
                    if (!armedRising)
                    {
                        armedRising = code <= low;
                    }
                    else if (code >= threshold)
                    {
                        found.Add(DeepReplay.SecondsOfCrossing(trace, i, threshold));
                        armedRising = false;
                    }
                }

                if (falling)
                {
                    if (!armedFalling)
                    {
                        armedFalling = code >= high;
                    }
                    else if (code <= threshold)
                    {
                        found.Add(DeepReplay.SecondsOfCrossing(trace, i, threshold));
                        armedFalling = false;
                    }
                }

                i++;
            }

            if (rising && falling)
            {
                found.Sort();
            }

            return [.. found];
        }

        // Between point `i` - at or past the level - and the one before it, on the other side: armed, it has been there.
        private static double SecondsOfCrossing(DeepTrace trace, int i, double threshold)
        {
            double before = trace.Codes[i - 1];
            double after = trace.Codes[i];
            double fraction = after == before ? 1 : (threshold - before) / (after - before);
            return trace.SecondsAt(i - 1) + fraction * trace.Preamble.XIncrement;
        }

        // The first of the sorted `values` at or after `at` - their count when none is.
        private static int FirstAtOrAfter(double[] values, double at)
        {
            int index = Array.BinarySearch(values, at);
            if (index < 0)
            {
                return ~index;
            }

            while (index > 0 && values[index - 1] == at)
            {
                index--;
            }

            return index;
        }
    }
}
