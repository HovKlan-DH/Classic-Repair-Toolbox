using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// How a replay is shown while its dials turn (ReplayView; owner request, 2026-11-30: "set the knobs and dials, so I can
// "simulate" the data captured, but of course only for the data I have") - stepped by the rules the oscilloscope's are, and only to
// what can be set on one (owner request, 2026-12-03).
public sealed class ReplayViewTests
{
    private static readonly OscilloscopeEntry Ds2000a = new()
    {
        TimeDivList = "2nS,5nS,10nS,20nS,50nS,100nS,200nS,500nS,1uS,2uS,5uS,10uS,20uS,50uS,100uS,200uS,500uS,1mS,2mS,5mS,10mS,20mS,50mS,100mS,200mS,500mS,1S,2S,5S,10S,20S,50S,100S,200S,500S,1000S",
        VoltsDivList = "5mV,10mV,20mV,50mV,100mV,200mV,500mV,1V,2V,5V,10V,20V,50V,100V",
    };

    // As captured: 200 us/div, 2 V/div, an edge trigger at 1.75 V - the channel's 0 V in the middle.
    private static readonly ReplayView Captured = new(2e-4, 2, 1.75);
    private static readonly VirtualScopeChannelSettings Channel = ChannelAt(0);

    private static VirtualScopeChannelSettings ChannelAt(double offset) =>
        new(1, 2, offset, "DC", WaveformPreamble.TryParse("0,0,1400,1,2e-06,-1.4e-03,0,8e-02,-75,127")!);

    private static ReplayView Turned(ReplayView view, VirtualScopeControl control, int times = 1, VirtualScopeChannelSettings? channel = null, OscilloscopeEntry? model = null)
    {
        for (int i = 0; i < times; i++)
        {
            view = view.With(model ?? Ds2000a, control, channel ?? Channel);
        }

        return view;
    }

    [Fact]
    public void The_dials_step_it_as_they_step_the_oscilloscope()
    {
        Assert.Equal(5e-4, Turned(Captured, VirtualScopeControl.TimeDivLonger).SecondsPerDivision, 12);
        Assert.Equal(1e-4, Turned(Captured, VirtualScopeControl.TimeDivShorter).SecondsPerDivision, 12);
        Assert.Equal(5, Turned(Captured, VirtualScopeControl.VoltsDivUp).VoltsPerDivision, 12);
        Assert.Equal(1, Turned(Captured, VirtualScopeControl.VoltsDivDown).VoltsPerDivision, 12);
        Assert.Equal(1.8, Turned(Captured, VirtualScopeControl.TriggerLevelUp).TriggerLevel!.Value, 10);
        Assert.Equal(1.7, Turned(Captured, VirtualScopeControl.TriggerLevelDown).TriggerLevel!.Value, 10);
        Assert.Equal(1, Turned(Captured, VirtualScopeControl.VoltsDivOne).VoltsPerDivision, 12);
    }

    // "if I e.g. change it to 1 sec in T/DIV": the model's list goes there, one step at a time, and no further.
    [Fact]
    public void The_time_per_division_goes_as_far_as_the_models_list() =>
        Assert.Equal(1000, Turned(Captured, VirtualScopeControl.TimeDivLonger, 100).SecondsPerDivision, 9);

    // Set fine on the oscilloscope as it was captured, it goes on to the next step either way - volts too.
    [Theory]
    [InlineData(1.6e-4, VirtualScopeControl.TimeDivLonger, 2e-4)]
    [InlineData(1.6e-4, VirtualScopeControl.TimeDivShorter, 1e-4)]
    [InlineData(4e-10, VirtualScopeControl.TimeDivLonger, 2e-9)]
    [InlineData(4e-10, VirtualScopeControl.TimeDivShorter, 4e-10)]
    public void From_between_two_steps_the_dial_goes_on_to_the_next(double from, VirtualScopeControl control, double to)
    {
        Assert.Equal(to, Turned(Captured with { SecondsPerDivision = from }, control).SecondsPerDivision, 12);
        Assert.Equal(2, Turned(Captured with { VoltsPerDivision = 1.04 }, VirtualScopeControl.VoltsDivUp).VoltsPerDivision);
        Assert.Equal(1, Turned(Captured with { VoltsPerDivision = 1.04 }, VirtualScopeControl.VoltsDivDown).VoltsPerDivision);
    }

    // With the oscilloscope gone its recordings are still replayed, by the steps every oscilloscope has.
    [Fact]
    public void With_no_model_the_steps_are_1_2_5()
    {
        Assert.Equal(5e-4, Captured.With(null, VirtualScopeControl.TimeDivLonger, Channel).SecondsPerDivision, 12);
        Assert.Equal(5, Captured.With(null, VirtualScopeControl.VoltsDivUp, Channel).VoltsPerDivision, 12);
        Assert.Equal(1, Captured.With(null, VirtualScopeControl.VoltsDivOne, Channel).VoltsPerDivision);
    }

    // ###########################################################################################
    // The wheel (owner request, 2026-12-03: "The T/DIV must follow the pre-defined constant allowed timings"): a step of the model's a notch,
    // out to the first with the whole recording across the screen, in as far as a dozen points - and no further.
    // ###########################################################################################
    [Fact]
    public void A_zoom_goes_by_the_models_steps()
    {
        // 1 ms at a nanosecond a point.
        DeepTrace trace = Long();
        ReplayView view = new(1e-5, 1, 0.75);

        Assert.Equal(5e-6, view.Zoomed(Ds2000a, trace, -1).SecondsPerDivision, 12);
        Assert.Equal(1e-6, view.Zoomed(Ds2000a, trace, -3).SecondsPerDivision, 12);
        Assert.Equal(2e-5, view.Zoomed(Ds2000a, trace, 1).SecondsPerDivision, 12);
        Assert.Equal(view, view.Zoomed(Ds2000a, trace, 2).Zoomed(Ds2000a, trace, -2));
        Assert.Equal(view, view.Zoomed(Ds2000a, trace, 0));

        // 14 divisions of 100 us are the first to have 1 ms across; of 2 ns, 28 points.
        Assert.Equal(1e-4, view.Zoomed(Ds2000a, trace, 50).SecondsPerDivision, 12);
        Assert.Equal(2e-9, view.Zoomed(Ds2000a, trace, -50).SecondsPerDivision, 15);

        // A microsecond a point: 12 of them need more than 500 ns a division.
        DeepTrace coarse = DeepTraceTests.Trace(new byte[1000], new WaveformPreamble(1000, 1e-6, -5e-4, 0, 0.04, 100, 0));
        Assert.Equal(1e-6, view.Zoomed(Ds2000a, coarse, -50).SecondsPerDivision, 12);

        // Longer than the recording by the dial already: only in.
        Assert.Equal(1, (view with { SecondsPerDivision = 1 }).Zoomed(Ds2000a, trace, 3).SecondsPerDivision);
        Assert.Equal(0.5, (view with { SecondsPerDivision = 1 }).Zoomed(null, trace, -1).SecondsPerDivision, 12);
    }

    // ###########################################################################################
    // Owner request, 2026-12-04: "I think that I actually want the zoom to follow the mouse pointer, and then it is okay to move the horizontal
    // trigger outside of view". What is under the pointer stays under it, and the trigger moves with the rest.
    // ###########################################################################################
    [Fact]
    public void The_wheel_zooms_where_the_pointer_is()
    {
        DeepTrace trace = Long();
        ReplayView view = new(1e-5, 1, 0.75);

        // Four divisions right of the middle is 40 us after the trigger; at 5 us a division it is still four divisions right.
        ReplayView zoomed = view.Zoomed(Ds2000a, trace, -1, pointed: 4);
        Assert.Equal(5e-6, zoomed.SecondsPerDivision, 12);
        Assert.Equal(40e-6, zoomed.TimeOffset + 4 * zoomed.SecondsPerDivision, 12);
        Assert.Equal(20e-6, zoomed.TimeOffset, 12);

        // On in, and out again where it went in: back as it was, the trigger in the middle.
        ReplayView further = zoomed.Zoomed(Ds2000a, trace, -2, pointed: 4);
        Assert.Equal(40e-6, further.TimeOffset + 4 * further.SecondsPerDivision, 12);
        Assert.Equal(0, further.Zoomed(Ds2000a, trace, 3, pointed: 4).TimeOffset, 12);

        // Where the pointer is in the middle, the middle stays - a trigger off it too.
        Assert.Equal(20e-6, zoomed.Zoomed(Ds2000a, trace, -1).TimeOffset, 12);
        Assert.Equal(0, view.Zoomed(Ds2000a, trace, -1).TimeOffset);
    }

    // Snapped to a tenth of a division, as the crosshair is - so the axis and the crosshair say round times.
    [Fact]
    public void Off_the_middle_the_trigger_is_a_tenth_of_a_division_off()
    {
        ReplayView zoomed = new ReplayView(1e-5, 1, 0.75).Zoomed(Ds2000a, Long(), -1, pointed: 4.04);

        Assert.Equal(20e-6, zoomed.TimeOffset, 12);
    }

    // The screen shows as much of the recording as it can: nothing past the recording's ends where the recording is wider, all of it where
    // it is not - its 1 ms around the trigger in the middle of it.
    [Fact]
    public void A_zoom_shows_as_much_of_the_recording_as_it_can()
    {
        DeepTrace trace = Long();

        // At the right edge, out to 50 us a division: kept under the pointer, 140 us after the trigger would stand 210 us right of the
        // middle - and the screen, 350 us either side of it, 60 us before the recording starts. So the middle goes no earlier than 150 us before.
        ReplayView atEdge = new ReplayView(2e-5, 1, 0.75).Zoomed(Ds2000a, trace, 1, pointed: 7);
        Assert.Equal(5e-5, atEdge.SecondsPerDivision, 12);
        Assert.Equal(-150e-6, atEdge.TimeOffset, 12);

        // Out to 100 us a division the screen is wider than the recording, which it shows whole - its middle within 200 us of its own.
        ReplayView whole = atEdge.Zoomed(Ds2000a, trace, 1, pointed: 7);
        Assert.Equal(1e-4, whole.SecondsPerDivision, 12);
        Assert.Equal(-200e-6, whole.TimeOffset, 8);

        // Drawn around a later trigger, 400 us after the capture's own, the recording ends 100 us after it: the middle no later than 250 us
        // before. (Its last point is a nanosecond short of 500 us.)
        Assert.Equal(-250e-6, new ReplayView(2e-5, 1, 0.75).Zoomed(Ds2000a, trace, 1, pointed: 7, moment: 4e-4).TimeOffset, 8);
    }

    // A dial turned zooms about the middle of the screen, as an oscilloscope's: the trigger stays where its time puts it.
    [Fact]
    public void A_dial_keeps_the_middle_of_the_screen()
    {
        ReplayView view = new(1e-5, 1, 0.75, TimeOffset: 2e-5);

        Assert.Equal(2e-5, Turned(view, VirtualScopeControl.TimeDivShorter).TimeOffset);
        Assert.Equal(2e-5, Turned(view, VirtualScopeControl.TimeDivLonger).TimeOffset);
    }

    // A view off the middle is kept with its baseline's picture, and read back so.
    [Fact]
    public void A_trigger_off_the_middle_is_kept_with_the_picture()
    {
        DeepTrace trace = Long();
        ReplayView view = new ReplayView(1e-5, 1, 0.75).Zoomed(Ds2000a, trace, -1, pointed: 4);

        string kept = view.PictureOf(trace, 0);
        Assert.Contains("offset=", kept, StringComparison.Ordinal);
        Assert.Equal(view, ReplayView.OfPicture(trace, kept).View);
        Assert.Equal(20e-6, ReplayView.OfPicture(trace, kept).View.TimeOffset, 12);
    }

    // ###########################################################################################
    // A trigger level reaches five divisions from the middle of the screen, as an oscilloscope's does - by its 0.1 V (owner request,
    // 2026-12-08; 0.25 V until then), where its 0 V is. One
    // captured beyond that stays until it is brought back.
    // ###########################################################################################
    [Fact]
    public void A_trigger_level_goes_no_further_than_an_oscilloscopes()
    {
        Assert.Equal(10, Turned(Captured, VirtualScopeControl.TriggerLevelUp, 300).TriggerLevel);
        Assert.Equal(-10, Turned(Captured, VirtualScopeControl.TriggerLevelDown, 300).TriggerLevel);

        // Its 0 V three divisions down, -6 V: from -4 V to 16 V.
        Assert.Equal(16, Turned(Captured, VirtualScopeControl.TriggerLevelUp, 300, ChannelAt(-6)).TriggerLevel);
        Assert.Equal(-4, Turned(Captured, VirtualScopeControl.TriggerLevelDown, 300, ChannelAt(-6)).TriggerLevel);

        ReplayView beyond = Captured with { TriggerLevel = 12 };
        Assert.Equal(12, Turned(beyond, VirtualScopeControl.TriggerLevelUp).TriggerLevel);
        Assert.Equal(11.9, Turned(beyond, VirtualScopeControl.TriggerLevelDown).TriggerLevel!.Value, 10);
        Assert.Null(Turned(Captured with { TriggerLevel = null }, VirtualScopeControl.TriggerLevelUp).TriggerLevel);
    }

    // The 0 V position (owner requests, 2026-12-02, and 2026-12-04: "intervals of 0.5V"): half a volt a step, so far and no further - and the
    // trace with it, kept at that place of the screen whatever the volts per division.
    [Fact]
    public void The_zero_position_is_moved_by_half_a_volt()
    {
        // Captured two divisions under the middle, at 2 V a division: -4 V.
        VirtualScopeChannelSettings channel = ChannelAt(-4);

        ReplayView up = Turned(Captured, VirtualScopeControl.ZeroUp, 3, channel);
        Assert.Equal(-2.5, up.OffsetFor(channel), 12);
        Assert.Equal(0.75, up.ZeroDivisions, 12);
        Assert.Equal(0, Turned(up, VirtualScopeControl.ZeroDown, 3, channel).ZeroDivisions, 12);

        Assert.Equal(-ZeroPosition.MostDivisions * 2, Turned(Captured, VirtualScopeControl.ZeroDown, 200, channel).OffsetFor(channel), 12);

        // At 5 V a division the same place, 1.25 divisions under the middle, is -6.25 V, and a step up from there the next half volt.
        ReplayView coarser = up with { VoltsPerDivision = 5 };
        Assert.Equal(-6.25, coarser.OffsetFor(channel), 12);
        Assert.Equal(-6, Turned(coarser, VirtualScopeControl.ZeroUp, 1, channel).OffsetFor(channel), 12);
    }

    // "Set view as baseline": what the baseline's row says of the view and its trigger, and the same view back of it - nothing as captured.
    [Fact]
    public void A_view_and_its_trigger_come_back_from_what_the_row_says()
    {
        DeepTrace trace = DeepTraceTests.Trace(new byte[100]);
        var view = new ReplayView(5e-7, 2, 1.25, TriggerEdges.Falling, -0.4);

        Assert.Equal((view, 1.5e-5), ReplayView.OfPicture(trace, view.PictureOf(trace, 1.5e-5)));
        Assert.Contains("edge=falling", view.PictureOf(trace, 1.5e-5), StringComparison.Ordinal);

        // The captured edge is not said, and is read back as it.
        ReplayView captured = ReplayView.Of(trace);
        Assert.DoesNotContain("edge", captured.PictureOf(trace, 1e-6), StringComparison.Ordinal);
        Assert.Equal((captured, 1e-6), ReplayView.OfPicture(trace, captured.PictureOf(trace, 1e-6)));

        Assert.Empty(captured.PictureOf(trace, 0));
        Assert.Empty(captured.PictureOf(trace, 4e-8));
        Assert.NotEmpty(captured.PictureOf(trace, 1e-6));
        Assert.NotEmpty((captured with { ZeroDivisions = 0.2 }).PictureOf(trace, 0));
        Assert.NotEmpty((captured with { TriggerSlope = TriggerEdges.Either }).PictureOf(trace, 0));
        Assert.Equal((captured, 0.0), ReplayView.OfPicture(trace, ""));
        Assert.Equal((captured, 0.0), ReplayView.OfPicture(trace, "no view"));
    }

    // What a baseline shown by a view says it is set to.
    [Fact]
    public void A_views_settings_are_the_baselines()
    {
        Assert.Equal(new ScopeSettingsReading(5e-7, 2, 1.25), new ReplayView(5e-7, 2, 1.25).Settings);
        Assert.Null(new ReplayView(1, 2, null).Settings.TriggerLevelVolts);
    }

    // 1 ms at a nanosecond a point, the trigger in its middle.
    private static DeepTrace Long() =>
        DeepTraceTests.Trace(new byte[1_000_000], new WaveformPreamble(1_000_000, 1e-9, -5e-4, 0, 0.04, 100, 0));

    // A deep capture starts as the oscilloscope's screen was as it was taken.
    [Fact]
    public void A_deep_capture_starts_as_the_screen_was()
    {
        DeepTrace trace = DeepTraceTests.Trace(new byte[100]);

        Assert.Equal(new ReplayView(5e-5, 1, 0.75, TriggerEdges.Rising), ReplayView.Of(trace));
    }

    // A trace keeps its position in divisions as its scale turns, as the oscilloscope keeps a channel's: -6 V at 2 V/div is
    // three divisions down, -3 V at 1 V/div too.
    [Fact]
    public void A_trace_keeps_its_position_in_divisions()
    {
        Assert.Equal(-3, (Captured with { VoltsPerDivision = 1 }).OffsetFor(ChannelAt(-6)), 12);
        Assert.Equal(-6, Captured.OffsetFor(ChannelAt(-6)), 12);
    }
}
