using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// A "Deep memory" capture replayed as if it were live (DeepReplay): every place the trace crosses the trigger level is a
// trigger - once past the hysteresis, placed between its two points - and the frames are the triggers whose screen lies
// inside the recording, thinned out evenly, starting at the capture's own. The trace's codes: 51 is 0 V, 25 codes a volt,
// 1 V a division - so the 0.75 V trigger level is code 69.75 and the hysteresis 7.5 codes.
public sealed class DeepReplayTests
{
    private const byte Low = 51;   // 0 V
    private const byte High = 126; // 3 V

    // 0.1 us a point from -250 us: 5,000 points, 500 us.
    private static readonly WaveformPreamble FiveThousand = WaveformPreamble.TryParse("0,2,5000,1,1e-07,-2.5e-04,0,4e-02,-76,127")!;

    // A square wave from 0 V to 3 V: `low` points low, then `high` points high, over and over.
    private static byte[] Square(int count, int low, int high)
    {
        var codes = new byte[count];
        for (int i = 0; i < count; i++)
        {
            codes[i] = i % (low + high) < low ? Low : High;
        }

        return codes;
    }

    private static ReplayView View(double secondsPerDivision, double? level = 0.75, double offset = 0) =>
        new(secondsPerDivision, 1, level, offset);

    // A rising edge from point i-1 (0 V) to point i (3 V) crosses 0.75 V a quarter of the way: 1/4 of a point after i-1.
    [Fact]
    public void A_rising_trigger_is_found_at_every_rising_edge_between_its_two_points()
    {
        DeepTrace trace = DeepTraceTests.Trace(Square(5000, 50, 50), FiveThousand);

        double[] crossings = DeepReplay.CrossingsOf(trace, 0.75, "POS");

        Assert.Equal(50, crossings.Length);
        Assert.Equal(trace.SecondsAt(49) + 0.25e-7, crossings[0], 15);
        Assert.Equal(trace.SecondsAt(4949) + 0.25e-7, crossings[^1], 15);
    }

    // Falling: the first falling edge counts only once the trace has been high first; both directions are both, in order.
    [Fact]
    public void A_falling_trigger_and_one_either_way_are_found_too()
    {
        DeepTrace trace = DeepTraceTests.Trace(Square(5000, 50, 50), FiveThousand);

        double[] falling = DeepReplay.CrossingsOf(trace, 0.75, "NEG");
        double[] either = DeepReplay.CrossingsOf(trace, 0.75, "RFAL");

        Assert.Equal(49, falling.Length);
        Assert.Equal(trace.SecondsAt(99) + 0.75e-7, falling[0], 15);
        Assert.Equal(99, either.Length);
        Assert.Equal(either.Order(), either);
    }

    // Noise around the level on an edge is no second trigger: the trace has to be 0.3 division below it again first.
    [Fact]
    public void Noise_on_an_edge_within_the_hysteresis_is_one_trigger()
    {
        byte[] edge = [Low, Low, Low, 70, 66, 71, 65, 72, High, High, High];
        byte[] codes = [.. edge, .. edge, .. edge];
        DeepTrace trace = DeepTraceTests.Trace(codes, FiveThousand with { Points = codes.Length });

        Assert.Equal(3, DeepReplay.CrossingsOf(trace, 0.75, "POS").Length);
    }

    // A level the trace never crosses has no triggers - nor one it only touches from one side.
    [Fact]
    public void A_level_the_trace_never_crosses_has_no_triggers()
    {
        DeepTrace trace = DeepTraceTests.Trace(Square(5000, 50, 50), FiveThousand);

        Assert.Empty(DeepReplay.CrossingsOf(trace, 5, "POS"));
        Assert.Empty(DeepReplay.CrossingsOf(trace, -1, "POS"));
    }

    // Blocks passed over by their least and most find exactly what a look at every point finds - over a long trace of
    // edges at odd places, slow ramps and noise, in each direction.
    [Theory]
    [InlineData("POS", 1)]
    [InlineData("NEG", 2)]
    [InlineData("RFAL", 3)]
    public void Blocks_passed_over_find_what_every_point_finds(string slope, int seed)
    {
        var random = new Random(seed);
        var codes = new byte[300_000];
        int i = 0;
        byte level = Low;
        while (i < codes.Length)
        {
            int run = random.Next(1, 5000);
            int kind = random.Next(4);
            for (int k = 0; k < run && i < codes.Length; k++, i++)
            {
                codes[i] = kind switch
                {
                    0 => level,
                    1 => (byte)(level + random.Next(-6, 7)),
                    2 => (byte)Math.Clamp(Low + (High - Low) * k / run, 0, 255),
                    _ => (byte)random.Next(40, 140),
                };
            }

            level = level == Low ? High : Low;
        }

        DeepTrace trace = DeepTraceTests.Trace(codes, FiveThousand with { Points = codes.Length });

        Assert.Equal(DeepReplayTests.EveryPoint(trace, 0.75, slope), DeepReplay.CrossingsOf(trace, 0.75, slope));
    }

    // The trigger's rule as a look at every point, for the test above.
    private static double[] EveryPoint(DeepTrace trace, double level, string slope)
    {
        bool rising = slope != "NEG";
        bool falling = slope is "NEG" or "RFAL";
        double threshold = level / trace.Preamble.YIncrement + trace.Preamble.YOrigin + trace.Preamble.YReference;
        double hysteresis = DeepReplay.HysteresisDivisions * (trace.Channel.VoltsPerDivision / trace.Preamble.YIncrement);
        var found = new List<double>();
        bool armedRising = false;
        bool armedFalling = false;
        for (int i = 0; i < trace.Count; i++)
        {
            byte code = trace.Codes[i];
            if (rising && armedRising && code >= threshold || falling && armedFalling && code <= threshold)
            {
                double fraction = (threshold - trace.Codes[i - 1]) / (code - trace.Codes[i - 1]);
                found.Add(trace.SecondsAt(i - 1) + fraction * trace.Preamble.XIncrement);
            }

            armedRising = rising && (armedRising ? code < threshold : code <= threshold - hysteresis);
            armedFalling = falling && (armedFalling ? code > threshold : code >= threshold + hysteresis);
        }

        return [.. found];
    }

    // At 10 us/div the screen is 140 us of the 500 us: the triggers 70 us or more from both ends - the 8th edge to the
    // 43rd - starting at the one nearest the capture's own trigger, 4.925 us after it.
    [Fact]
    public void The_frames_are_the_triggers_whose_screen_lies_inside_the_recording()
    {
        var replay = new DeepReplay(DeepTraceTests.Trace(Square(5000, 50, 50), FiveThousand));
        double[] crossings = replay.CrossingsAt(0.75);

        DeepReplayFrames frames = replay.FramesFor(DeepReplayTests.View(10e-6));

        Assert.Equal(DeepReplayStill.Plays, frames.Still);
        Assert.Equal(36, frames.Triggers);
        Assert.Equal(crossings[7..43], frames.Moments);
        Assert.Equal(4.925e-6, frames.Moments[frames.Start], 12);
    }

    // Moved from the trigger, the screen lies inside the recording at other triggers.
    [Fact]
    public void Moved_from_the_trigger_the_frames_are_other_triggers()
    {
        var replay = new DeepReplay(DeepTraceTests.Trace(Square(5000, 50, 50), FiveThousand));
        double[] crossings = replay.CrossingsAt(0.75);

        DeepReplayFrames frames = replay.FramesFor(DeepReplayTests.View(10e-6, offset: 50e-6));

        Assert.Equal(crossings[2..38], frames.Moments);
    }

    // More triggers than MostFrames: thinned out evenly, the first kept, in order, none twice.
    [Fact]
    public void Many_triggers_are_thinned_out_evenly()
    {
        WaveformPreamble long100k = FiveThousand with { Points = 100_000, XOrigin = -5e-3 };
        var replay = new DeepReplay(DeepTraceTests.Trace(Square(100_000, 10, 10), long100k));

        DeepReplayFrames frames = replay.FramesFor(DeepReplayTests.View(1e-6));

        Assert.Equal(DeepReplay.MostFrames, frames.Moments.Count);
        Assert.True(frames.Triggers > 4900);
        Assert.Equal(replay.CrossingsAt(0.75).First(moment => moment >= long100k.XOrigin + 7e-6), frames.Moments[0]);
        Assert.Equal(frames.Moments.Order().Distinct(), frames.Moments);
        double step = frames.Triggers * 2e-6 / DeepReplay.MostFrames;
        Assert.All(frames.Moments.Zip(frames.Moments.Skip(1)), pair => Assert.InRange(pair.Second - pair.First, step - 2e-6, step + 2e-6));
    }

    // Standing still: why, for each case the bar says.
    [Fact]
    public void A_replay_that_cannot_play_says_why()
    {
        var replay = new DeepReplay(DeepTraceTests.Trace(Square(5000, 50, 50), FiveThousand));

        Assert.Equal(DeepReplayStill.NoTriggerLevel, replay.FramesFor(DeepReplayTests.View(10e-6, level: null)).Still);
        Assert.Equal(DeepReplayStill.NothingCrosses, replay.FramesFor(DeepReplayTests.View(10e-6, level: 5)).Still);
        Assert.Equal(DeepReplayStill.WholeOnScreen, replay.FramesFor(DeepReplayTests.View(50e-6)).Still);
        Assert.Equal(DeepReplayStill.OutsideRecording, replay.FramesFor(DeepReplayTests.View(10e-6, offset: 1)).Still);
        Assert.Empty(replay.FramesFor(DeepReplayTests.View(50e-6)).Moments);
    }

    // A level's crossings are worked out once and kept.
    [Fact]
    public void A_levels_crossings_are_worked_out_once()
    {
        var replay = new DeepReplay(DeepTraceTests.Trace(Square(5000, 50, 50), FiveThousand));

        Assert.Same(replay.CrossingsAt(0.75), replay.CrossingsAt(0.75));
        Assert.NotSame(replay.CrossingsAt(0.75), replay.CrossingsAt(1));
    }

    // The replay goes on from the frame nearest the one on screen as its frames are worked out again.
    [Fact]
    public void The_frame_nearest_a_moment_is_found()
    {
        var frames = new DeepReplayFrames([-2e-6, 1e-6, 5e-6], 0, 3, DeepReplayStill.Plays);

        Assert.Equal(1, frames.NearestTo(0));
        Assert.Equal(2, frames.NearestTo(9));
        Assert.Equal(0, frames.NearestTo(-1));
    }
}
