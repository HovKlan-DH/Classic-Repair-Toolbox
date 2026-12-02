using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// How a replay is shown while its dials turn (ReplayView; owner request, 2026-11-30: "set the knobs and dials, so I can
// "simulate" the data captured, but of course only for the data I have") - stepped by the rules the oscilloscope's are.
public sealed class ReplayViewTests
{
    private static readonly OscilloscopeEntry Ds2000a = new()
    {
        TimeDivList = "2nS,5nS,10nS,20nS,50nS,100nS,200nS,500nS,1uS,2uS,5uS,10uS,20uS,50uS,100uS,200uS,500uS,1mS,2mS,5mS,10mS,20mS,50mS,100mS,200mS,500mS,1S,2S,5S,10S,20S,50S,100S,200S,500S,1000S",
        VoltsDivList = "5mV,10mV,20mV,50mV,100mV,200mV,500mV,1V,2V,5V,10V,20V,50V,100V",
    };

    // As captured: 200 us/div, 2 V/div, an edge trigger at 1.75 V.
    private static readonly ReplayView Captured = new(2e-4, 2, 1.75);

    [Fact]
    public void The_dials_step_it_as_they_step_the_oscilloscope()
    {
        Assert.Equal(5e-4, Captured.With(Ds2000a, VirtualScopeControl.TimeDivLonger).SecondsPerDivision, 12);
        Assert.Equal(1e-4, Captured.With(Ds2000a, VirtualScopeControl.TimeDivShorter).SecondsPerDivision, 12);
        Assert.Equal(5, Captured.With(Ds2000a, VirtualScopeControl.VoltsDivUp).VoltsPerDivision, 12);
        Assert.Equal(1, Captured.With(Ds2000a, VirtualScopeControl.VoltsDivDown).VoltsPerDivision, 12);
        Assert.Equal(2.0, Captured.With(Ds2000a, VirtualScopeControl.TriggerLevelUp).TriggerLevel);
        Assert.Equal(1.5, Captured.With(Ds2000a, VirtualScopeControl.TriggerLevelDown).TriggerLevel);
        Assert.Equal(1, Captured.With(Ds2000a, VirtualScopeControl.VoltsDivOne).VoltsPerDivision, 12);
    }

    // "if I e.g. change it to 1 sec in T/DIV": the model's list goes there, one step at a time.
    [Fact]
    public void The_time_per_division_goes_as_far_as_the_models_list()
    {
        ReplayView view = Captured;
        for (int i = 0; i < 100; i++)
        {
            view = view.With(Ds2000a, VirtualScopeControl.TimeDivLonger);
        }

        Assert.Equal(1000, view.SecondsPerDivision, 9);
    }

    // A drag of two divisions to the right brings earlier moments into view: the middle two divisions' time earlier.
    [Fact]
    public void A_drag_moves_the_view_through_time()
    {
        ReplayView moved = Captured.PannedBy(2);

        Assert.Equal(-4e-4, moved.TimeOffset, 12);
        Assert.Equal(0, moved.PannedBy(-2).TimeOffset, 12);
        Assert.Equal(Captured.SecondsPerDivision, moved.SecondsPerDivision);
    }

    // A deep capture starts as the oscilloscope's screen was as it was taken.
    [Fact]
    public void A_deep_capture_starts_as_the_screen_was()
    {
        DeepTrace trace = DeepTraceTests.Trace(new byte[100]);

        Assert.Equal(new ReplayView(5e-5, 1, 0.75, 0), ReplayView.Of(trace));
    }

    // A trace keeps its position in divisions as its scale turns, as the oscilloscope keeps a channel's: -6 V at 2 V/div is
    // three divisions down, -3 V at 1 V/div too.
    [Fact]
    public void A_trace_keeps_its_position_in_divisions()
    {
        var channel = new VirtualScopeChannelSettings(1, 2, -6, "DC", WaveformPreamble.TryParse("0,0,1400,1,2e-06,-1.4e-03,0,8e-02,-75,127")!);

        Assert.Equal(-3, (Captured with { VoltsPerDivision = 1 }).OffsetFor(channel), 12);
        Assert.Equal(-6, Captured.OffsetFor(channel), 12);
    }
}
