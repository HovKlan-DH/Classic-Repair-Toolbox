using System.Text.RegularExpressions;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// What a scope triggers on, by the model's own commands (ScopeTriggerTypes; owner request, 2026-12-04: "please populate them in the "Edit my
// model", so everyone can find it for their scope") - read from its answers, set by one value per type; Rigol's written into a model read as
// Rigol DS once (RigolDsCommands).
public sealed class ScopeTriggerTypesTests
{
    // ###########################################################################################
    // What the scope's answers say it triggers on - only what CRT can set again, as "Try it" and the suite put the trigger back by it.
    // ###########################################################################################
    [Theory]
    [InlineData("EDGE", "POS", TriggerEdges.Rising)]
    [InlineData(" edge ", "NEGative", TriggerEdges.Falling)]
    [InlineData("EDGE", "RISING", TriggerEdges.Rising)]
    public void An_edge_is_read_as_its_edge(string mode, string edge, string read) =>
        Assert.Equal(new ScopeTrigger(read, null), ScopeTriggerTypes.Read(mode, edge, null, null, null));

    [Theory]
    [InlineData("PULS", "PGR", "2.000000e-06", null, true, true, 2e-6)]
    [InlineData("PULSE", "PLES", null, "5e-7", true, false, 5e-7)]
    [InlineData("PULS", "NGReater", "1E-3", "9", false, true, 1e-3)]
    [InlineData("puls", "NLES", "9", "4.0e-06", false, false, 4e-6)]
    public void A_pulse_is_read_with_the_width_it_is_held_to(string mode, string pulse, string? longer, string? shorter, bool high, bool isLonger, double width)
    {
        ScopeTrigger? read = ScopeTriggerTypes.Read(mode, null, pulse, longer, shorter);

        Assert.Equal(new PulseTrigger(high, isLonger, width), read?.Pulse);

        // Its edge the pulse's end, where it triggers: a high pulse's is falling.
        Assert.Equal(high ? TriggerEdges.Falling : TriggerEdges.Rising, read?.Edge);
    }

    // What CRT could not set again is nothing: another kind of trigger, either edge, a pulse between two widths or of no width.
    [Theory]
    [InlineData("SLOP", "POS", null, null)]
    [InlineData("EDGE", "RFAL", null, null)]
    [InlineData("EDGE", "", null, null)]
    [InlineData("EDGE", null, null, null)]
    [InlineData("PULS", null, "PGL", "1e-6")]
    [InlineData("PULS", null, "PGR", null)]
    [InlineData("PULS", null, "PGR", "0")]
    [InlineData("PULS", null, "PGR", "soon")]
    [InlineData("PULS", null, "PGR", "Infinity")]
    [InlineData(null, "POS", "PGR", "1e-6")]
    public void A_trigger_CRT_could_not_set_again_is_none(string? mode, string? edge, string? pulse, string? width) =>
        Assert.Null(ScopeTriggerTypes.Read(mode, edge, pulse, width, width));

    // Each set by its own value, a pulse's width read by the reading its side is held to.
    [Theory]
    [InlineData(TriggerEdges.Rising, null, null, ScopeCommand.TriggerRisingEdge, null)]
    [InlineData(TriggerEdges.Falling, null, null, ScopeCommand.TriggerFallingEdge, null)]
    [InlineData(TriggerEdges.Falling, true, true, ScopeCommand.TriggerHighPulseLonger, ScopeCommand.QueryPulseWidthLonger)]
    [InlineData(TriggerEdges.Falling, true, false, ScopeCommand.TriggerHighPulseShorter, ScopeCommand.QueryPulseWidthShorter)]
    [InlineData(TriggerEdges.Rising, false, true, ScopeCommand.TriggerLowPulseLonger, ScopeCommand.QueryPulseWidthLonger)]
    [InlineData(TriggerEdges.Rising, false, false, ScopeCommand.TriggerLowPulseShorter, ScopeCommand.QueryPulseWidthShorter)]
    public void Each_is_set_by_its_own_command(string edge, bool? high, bool? longer, ScopeCommand command, ScopeCommand? width)
    {
        var trigger = new ScopeTrigger(edge, high is bool isHigh ? new PulseTrigger(isHigh, longer!.Value, 1e-6) : null);

        Assert.Equal(command, ScopeTriggerTypes.CommandOf(trigger));
        Assert.Equal(width, ScopeTriggerTypes.ReadFor(command));
    }

    [Fact]
    public void Its_words_say_what_it_triggers_on()
    {
        Assert.Equal("a rising edge", new ScopeTrigger(TriggerEdges.Rising, null).Words);
        Assert.Equal("a falling edge", new ScopeTrigger("NEG", null).Words);
        Assert.Equal("a high pulse longer than 2µs", new ScopeTrigger(TriggerEdges.Falling, new PulseTrigger(true, true, 2e-6)).Words);
    }

    // The six types and the reading of what each is set to - every one a value of its own, in the editor's order right after "Force trigger"
    // under a deep capture's "Trigger commands" (owner decision, 2026-12-05: "Into Deep capture" - after "Set trigger level" among the scope's
    // commands from 2026-12-04 until then, as only a deep capture's live screen sets them).
    [Fact]
    public void They_stand_among_a_deep_capture_s_trigger_commands_after_forcing_a_trigger()
    {
        List<ScopeCommand> commands = ScopeModelFields.All.Where(field => field.Command is not null).Select(field => field.Command!.Value).ToList();
        int force = commands.IndexOf(ScopeCommand.ForceTrigger);

        Assert.Equal(ScopeTriggerTypes.All, commands.Skip(force + 1).Take(ScopeTriggerTypes.All.Count));
        Assert.All(ScopeTriggerTypes.All, type => Assert.Equal(ScopeModelFieldKind.DeepCaptureTrigger, ScopeModelFields.Of(type).Kind));
        Assert.All(ScopeTriggerTypes.Setting, type => Assert.Contains(type, ScopeTriggerTypes.All));
    }

    // ###########################################################################################
    // RIGOL'S OWN, for each of them (DS2000A and DS1000Z programming guides): the words its commands set are the words its readings answer -
    // as CRT reads them back - and a pulse's width goes into the bound its reading reads.
    // ###########################################################################################
    [Fact]
    public void Rigols_commands_set_what_its_readings_read_back()
    {
        Assert.All(ScopeTriggerTypes.All, command => Assert.False(string.IsNullOrWhiteSpace(RigolDsCommands.Commands[command])));

        Assert.Equal(TriggerEdges.Rising, TriggerEdges.Of(Word(ScopeCommand.TriggerRisingEdge, "SLOPe")));
        Assert.Equal(TriggerEdges.Falling, TriggerEdges.Of(Word(ScopeCommand.TriggerFallingEdge, "SLOPe")));

        foreach (ScopeCommand pulse in ScopeTriggerTypes.Setting.Skip(2))
        {
            var trigger = new ScopeTrigger(string.Empty, null);
            (bool high, bool longer) = RigolPulseWhen.Read(Word(pulse, "WHEN")) ?? throw new InvalidOperationException($"{pulse} reads as no pulse");
            Assert.Equal(pulse, ScopeTriggerTypes.CommandOf(trigger with { Pulse = new PulseTrigger(high, longer, 1e-6) }));

            // ":TRIGger:PULSe:LWIDth {0}" is read by ":TRIGger:PULSe:LWIDth?".
            string bound = ScopeFormatting.SplitCommands(RigolDsCommands.Commands[pulse])[^1].Replace(" {0}", "?", StringComparison.Ordinal);
            Assert.Equal(RigolDsCommands.Commands[ScopeTriggerTypes.ReadFor(pulse)!.Value], bound);
        }

        // And the channel is no part of any: "Try it" and the suite put the trigger back without moving it to another.
        Assert.All(ScopeTriggerTypes.Setting, type => Assert.DoesNotContain("SOUR", RigolDsCommands.Commands[type], StringComparison.OrdinalIgnoreCase));
    }

    // The word after `header` in Rigol's command for `command` - "POSitive" of ":TRIGger:EDGe:SLOPe POSitive".
    private static string Word(ScopeCommand command, string header) =>
        Regex.Match(RigolDsCommands.Commands[command], header + @" (\w+)").Groups[1].Value;

    // "Run full test suite": each one a model may do without - passed over with no command, and a type or the pulse level with no reading to
    // take its value from too.
    [Fact]
    public void The_suite_passes_over_one_with_no_command_or_no_reading_for_its_value()
    {
        var model = new OscilloscopeEntry
        {
            TriggerRisingEdge = ":R",
            TriggerHighPulseLonger = ":HPL {0}",
            QueryPulseWidthLonger = ":LW?",
            TriggerLowPulseShorter = ":LPS {0}",
            SetPulseTriggerLevel = ":PL {0}",
        };

        bool PassedOver(ScopeCommand command) => ScopeCommandPaletteDefinitions.IsPassedOver(ScopeCommandPaletteDefinitions.PaletteOf(command), model);

        Assert.False(PassedOver(ScopeCommand.TriggerRisingEdge));
        Assert.True(PassedOver(ScopeCommand.TriggerFallingEdge));
        Assert.False(PassedOver(ScopeCommand.TriggerHighPulseLonger));
        Assert.True(PassedOver(ScopeCommand.TriggerLowPulseShorter));
        Assert.True(PassedOver(ScopeCommand.SetPulseTriggerLevel));
        Assert.False(PassedOver(ScopeCommand.QueryPulseWidthLonger));
    }
}
