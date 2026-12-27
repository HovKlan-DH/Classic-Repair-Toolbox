using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// What a turn of a deep capture's replay in the component info window sets the oscilloscope to (ScopeViewChange; owner requests,
// 2026-12-08: "when I change a setting on the virtual scope, I want it to sync that change to my oscilloscope also", "only do sync the
// oscilloscope, for the "advanced deep capture" stuff, if it has passed the deep capture test", and "for the simple SCPI commands, then
// it should be synced - like T/DIV etc."): only what changed - T/DIV, V/DIV and the trigger level always, what it triggers on and 0 V
// only with "Test deep capture" passed.
// ###########################################################################################
public sealed class ScopeViewChangeTests
{
    // Captured at 1 V a division with its 0 V 2 V below the middle - an edge at 1.5 V, 20 us a division.
    private static readonly VirtualScopeChannelSettings Captured =
        new(1, 1, -2, "DC", new WaveformPreamble(1000, 1e-6, 0, 0, 0.04, 100, 0));

    private static readonly ReplayView AsCaptured = new(20e-6, 1, 1.5, TriggerEdges.Rising);

    private static ScopeViewState State(ReplayView view) => ScopeViewState.Of(view, Captured);

    private static ScopeViewChange? Between(ReplayView now, bool advanced) => ScopeViewChange.Between(State(AsCaptured), State(now), advanced);

    [Fact]
    public void Nothing_changed_sends_nothing_and_a_move_in_time_sends_nothing_either()
    {
        Assert.Null(Between(AsCaptured, advanced: true));

        // No model has a command for the horizontal position.
        Assert.Null(Between(AsCaptured with { TimeOffset = 40e-6 }, advanced: true));
    }

    // The simple settings go to every oscilloscope, whatever its deep capture - each alone, as it changed.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void The_time_per_division_and_an_edges_level_are_sent_to_every_oscilloscope(bool advanced)
    {
        Assert.Equal(new ScopeViewChange(50e-6, null, null, null, null), Between(AsCaptured with { SecondsPerDivision = 50e-6 }, advanced));
        Assert.Equal(new ScopeViewChange(null, null, 1.6, null, null), Between(AsCaptured with { TriggerLevel = 1.6 }, advanced));
    }

    // ###########################################################################################
    // V/DIV alone without the deep capture's commands; with them, 0 V after it, in volts - the replay keeps the trace's position in
    // divisions as the scale turns (ReplayView.OffsetFor), so at 2 V a division the captured -2 V offset is -4 V.
    // ###########################################################################################
    [Fact]
    public void The_volts_per_division_take_the_zero_along_only_with_the_deep_captures_commands()
    {
        Assert.Equal(new ScopeViewChange(null, 2, null, null, null), Between(AsCaptured with { VoltsPerDivision = 2 }, advanced: false));
        Assert.Equal(new ScopeViewChange(null, 2, null, null, -4), Between(AsCaptured with { VoltsPerDivision = 2 }, advanced: true));
    }

    [Fact]
    public void The_zero_moved_is_sent_only_with_the_deep_captures_commands()
    {
        ReplayView moved = AsCaptured with { ZeroDivisions = 1 };

        Assert.Null(Between(moved, advanced: false));
        Assert.Equal(new ScopeViewChange(null, null, null, null, -1), Between(moved, advanced: true));
    }

    // ###########################################################################################
    // What it triggers on - its commands the deep capture's - with its level; a pulse's level turned is the pulse's, sent with it.
    // Without those commands a level turned is sent as an edge's, and the kind not at all.
    // ###########################################################################################
    [Fact]
    public void What_it_triggers_on_is_sent_with_its_level_only_with_the_deep_captures_commands()
    {
        var pulse = new PulseTrigger(true, false, 1e-6);
        ReplayView falling = AsCaptured with { TriggerSlope = TriggerEdges.Falling };
        ReplayView onPulse = AsCaptured with { Pulse = pulse };

        Assert.Null(Between(falling, advanced: false));
        Assert.Equal(new ScopeViewChange(null, null, null, (TriggerEdges.Falling, null, 1.5), null), Between(falling, advanced: true));
        Assert.Equal(new ScopeViewChange(null, null, null, (TriggerEdges.Rising, pulse, 1.5), null), Between(onPulse, advanced: true));

        ScopeViewChange? pulseLevel = ScopeViewChange.Between(State(onPulse), State(onPulse with { TriggerLevel = 1.7 }), advanced: true);
        Assert.Equal(new ScopeViewChange(null, null, null, (TriggerEdges.Rising, pulse, 1.7), null), pulseLevel);

        ScopeViewChange? edgeLevel = ScopeViewChange.Between(State(onPulse), State(onPulse with { TriggerLevel = 1.7 }), advanced: false);
        Assert.Equal(new ScopeViewChange(null, null, 1.7, null, null), edgeLevel);
    }

    // A level no longer known (a pulse the recording has none of) sends no level.
    [Fact]
    public void A_level_gone_sends_no_level()
    {
        Assert.Null(Between(AsCaptured with { TriggerLevel = null }, advanced: false));
    }
}
