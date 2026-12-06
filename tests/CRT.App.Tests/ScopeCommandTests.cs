using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// Characterisation tests for the scope command palette and resolver.
//
// The most useful thing this file does is COMPLETENESS checking: both classes switch over
// enums, and adding a new ScopeCommand or ScopeCommandPalette without wiring it up throws
// only when a user happens to click that button with a scope connected. These tests turn
// that into a build-time failure instead.
public class ScopeCommandTests
{
    private static IEnumerable<ScopeCommand> AllCommands =>
        Enum.GetValues<ScopeCommand>();

    private static IEnumerable<ScopeCommandPalette> AllPalettes =>
        Enum.GetValues<ScopeCommandPalette>();

    // -------------------------------------------------------- ScopeCommandResolver

    [Fact]
    public void GetCommandText_handles_every_ScopeCommand_value()
    {
        // If this throws, a new ScopeCommand was added without a case in the resolver.
        var entry = new OscilloscopeEntry();

        foreach (ScopeCommand command in AllCommands)
        {
            Exception? thrown = Record.Exception(() => ScopeCommandResolver.GetCommandText(entry, command));
            Assert.True(thrown is null, $"ScopeCommandResolver.GetCommandText has no case for {command}");
        }
    }

    [Fact]
    public void GetCommandText_returns_the_text_defined_by_the_scope_entry()
    {
        var entry = new OscilloscopeEntry
        {
            Identify = "*IDN?",
            Stop = ":STOP",
            SetTimeDiv = ":TIM:SCAL {0}"
        };

        Assert.Equal("*IDN?", ScopeCommandResolver.GetCommandText(entry, ScopeCommand.Identify));
        Assert.Equal(":STOP", ScopeCommandResolver.GetCommandText(entry, ScopeCommand.Stop));
        Assert.Equal(":TIM:SCAL {0}", ScopeCommandResolver.GetCommandText(entry, ScopeCommand.SetTimeDiv));
    }

    // ###########################################################################################
    // EVERY command sends the value named after it (code review, 2026-10-29). Which value a command
    // sends is ScopeModelFields' key for it, read off the entry by that name - a key paired with the
    // wrong command (queryTimeDiv for QueryVoltsDiv) would send every T/DIV step as a volts command,
    // and three commands tested by hand would never see it. Every value told apart from the others.
    // ###########################################################################################
    [Fact]
    public void Every_command_sends_the_value_of_the_model_named_after_it()
    {
        var row = new MainDocument.OscilloscopeRow { Brand = "Rigol", SeriesOrModel = "DS1054Z" };

        foreach (string name in OscilloscopeModelValues.Names)
            OscilloscopeModelValues.Set(row, name, $"{name} value");

        OscilloscopeEntry entry = OscilloscopeEntry.From(row);

        foreach (ScopeCommand command in AllCommands)
        {
            string expected = (string)typeof(MainDocument.OscilloscopeRow).GetProperty(command.ToString())!.GetValue(row)!;
            Assert.Equal(expected, ScopeCommandResolver.GetCommandText(entry, command));
        }
    }

    [Fact]
    public void GetCommandText_returns_empty_for_a_command_the_scope_does_not_define()
    {
        // Scope entries come from the master workbook and are frequently partial.
        Assert.Equal(string.Empty, ScopeCommandResolver.GetCommandText(new OscilloscopeEntry(), ScopeCommand.DumpImage));
    }

    [Fact]
    public void GetCommandText_throws_for_an_undefined_enum_value()
    {
        Assert.Throws<ArgumentOutOfRangeException>(
            () => ScopeCommandResolver.GetCommandText(new OscilloscopeEntry(), (ScopeCommand)9999));
    }

    [Theory]
    [InlineData(ScopeCommand.Identify)]
    [InlineData(ScopeCommand.DrainErrorQueue)]
    [InlineData(ScopeCommand.OperationComplete)]
    [InlineData(ScopeCommand.QueryActiveTrigger)]
    [InlineData(ScopeCommand.QueryTriggerMode)]
    [InlineData(ScopeCommand.QueryTriggerLevel)]
    [InlineData(ScopeCommand.QueryTimeDiv)]
    [InlineData(ScopeCommand.QueryVoltsDiv)]
    [InlineData(ScopeCommand.QueryTriggerEdge)]
    [InlineData(ScopeCommand.QueryPulseTrigger)]
    [InlineData(ScopeCommand.QueryPulseWidthLonger)]
    [InlineData(ScopeCommand.QueryPulseWidthShorter)]
    [InlineData(ScopeCommand.QueryPulseTriggerLevel)]
    [InlineData(ScopeCommand.QueryEdgeTriggerSource)]
    [InlineData(ScopeCommand.QueryPulseTriggerSource)]
    [InlineData(ScopeCommand.QueryMemoryDepth)]
    [InlineData(ScopeCommand.QuerySampleRate)]
    [InlineData(ScopeCommand.QueryTriggerSweep)]
    [InlineData(ScopeCommand.QueryTimeOffset)]
    [InlineData(ScopeCommand.QueryChannelShown)]
    [InlineData(ScopeCommand.QueryChannelOffset)]
    [InlineData(ScopeCommand.QueryChannelCoupling)]
    [InlineData(ScopeCommand.QueryWaveformSource)]
    [InlineData(ScopeCommand.QueryWaveformMode)]
    [InlineData(ScopeCommand.QueryWaveformFormat)]
    [InlineData(ScopeCommand.QueryWaveformStart)]
    [InlineData(ScopeCommand.QueryWaveformStop)]
    [InlineData(ScopeCommand.QueryWaveformPreamble)]
    [InlineData(ScopeCommand.QueryCounterSource)]
    [InlineData(ScopeCommand.QueryCounterValue)]
    public void Query_style_commands_expect_a_text_response(ScopeCommand command)
    {
        Assert.True(ScopeCommandResolver.ExpectsTextResponse(command));
    }

    [Theory]
    [InlineData(ScopeCommand.ClearStatistics)]
    [InlineData(ScopeCommand.Stop)]
    [InlineData(ScopeCommand.Single)]
    [InlineData(ScopeCommand.ForceTrigger)]
    [InlineData(ScopeCommand.Run)]
    [InlineData(ScopeCommand.SetTriggerLevel)]
    [InlineData(ScopeCommand.TriggerRisingEdge)]
    [InlineData(ScopeCommand.TriggerFallingEdge)]
    [InlineData(ScopeCommand.TriggerHighPulseLonger)]
    [InlineData(ScopeCommand.TriggerHighPulseShorter)]
    [InlineData(ScopeCommand.TriggerLowPulseLonger)]
    [InlineData(ScopeCommand.TriggerLowPulseShorter)]
    [InlineData(ScopeCommand.SetPulseTriggerLevel)]
    [InlineData(ScopeCommand.SetTimeDiv)]
    [InlineData(ScopeCommand.SetVoltsDiv)]
    [InlineData(ScopeCommand.DumpImage)]
    [InlineData(ScopeCommand.EdgeTriggerOnChannel1)]
    [InlineData(ScopeCommand.PulseTriggerOnChannel1)]
    [InlineData(ScopeCommand.SetMemoryDepth)]
    [InlineData(ScopeCommand.SetTriggerSweep)]
    [InlineData(ScopeCommand.SetChannelOffset)]
    [InlineData(ScopeCommand.SetWaveformSource)]
    [InlineData(ScopeCommand.WaveformFromChannel1)]
    [InlineData(ScopeCommand.SetWaveformMode)]
    [InlineData(ScopeCommand.WaveformFromScreen)]
    [InlineData(ScopeCommand.WaveformFromMemory)]
    [InlineData(ScopeCommand.SetWaveformFormat)]
    [InlineData(ScopeCommand.WaveformAsBytes)]
    [InlineData(ScopeCommand.SetWaveformStart)]
    [InlineData(ScopeCommand.SetWaveformStop)]
    [InlineData(ScopeCommand.QueryWaveformData)]
    public void Action_style_commands_do_not_expect_a_text_response(ScopeCommand command)
    {
        // Waiting for a reply that never comes is how the scope client hangs.
        Assert.False(ScopeCommandResolver.ExpectsTextResponse(command));
    }

    [Fact]
    public void Every_ScopeCommand_is_classified_by_one_of_the_two_response_tests_above()
    {
        // Guard against a new command being added and silently defaulting to "no response".
        var covered = new HashSet<ScopeCommand>
        {
            ScopeCommand.Identify, ScopeCommand.DrainErrorQueue, ScopeCommand.OperationComplete,
            ScopeCommand.QueryActiveTrigger, ScopeCommand.QueryTriggerMode, ScopeCommand.QueryTriggerLevel,
            ScopeCommand.QueryTimeDiv, ScopeCommand.QueryVoltsDiv,
            ScopeCommand.QueryTriggerEdge, ScopeCommand.QueryPulseTrigger, ScopeCommand.QueryPulseWidthLonger,
            ScopeCommand.QueryPulseWidthShorter, ScopeCommand.QueryPulseTriggerLevel,
            ScopeCommand.ClearStatistics, ScopeCommand.Stop, ScopeCommand.Single, ScopeCommand.ForceTrigger, ScopeCommand.Run,
            ScopeCommand.SetTriggerLevel, ScopeCommand.SetTimeDiv, ScopeCommand.SetVoltsDiv,
            ScopeCommand.TriggerRisingEdge, ScopeCommand.TriggerFallingEdge, ScopeCommand.TriggerHighPulseLonger,
            ScopeCommand.TriggerHighPulseShorter, ScopeCommand.TriggerLowPulseLonger, ScopeCommand.TriggerLowPulseShorter,
            ScopeCommand.SetPulseTriggerLevel,
            ScopeCommand.DumpImage,
            ScopeCommand.QueryEdgeTriggerSource,
            ScopeCommand.QueryPulseTriggerSource,
            ScopeCommand.QueryMemoryDepth,
            ScopeCommand.QuerySampleRate,
            ScopeCommand.QueryTriggerSweep,
            ScopeCommand.QueryTimeOffset,
            ScopeCommand.QueryChannelShown,
            ScopeCommand.QueryChannelOffset,
            ScopeCommand.QueryChannelCoupling,
            ScopeCommand.QueryWaveformSource,
            ScopeCommand.QueryWaveformMode,
            ScopeCommand.QueryWaveformFormat,
            ScopeCommand.QueryWaveformStart,
            ScopeCommand.QueryWaveformStop,
            ScopeCommand.QueryWaveformPreamble,
            ScopeCommand.QueryCounterSource,
            ScopeCommand.QueryCounterValue,
            ScopeCommand.EdgeTriggerOnChannel1,
            ScopeCommand.PulseTriggerOnChannel1,
            ScopeCommand.SetMemoryDepth,
            ScopeCommand.SetTriggerSweep,
            ScopeCommand.SetChannelOffset,
            ScopeCommand.SetWaveformSource,
            ScopeCommand.WaveformFromChannel1,
            ScopeCommand.SetWaveformMode,
            ScopeCommand.WaveformFromScreen,
            ScopeCommand.WaveformFromMemory,
            ScopeCommand.SetWaveformFormat,
            ScopeCommand.WaveformAsBytes,
            ScopeCommand.SetWaveformStart,
            ScopeCommand.SetWaveformStop,
            ScopeCommand.QueryWaveformData,
        };

        var missing = AllCommands.Where(c => !covered.Contains(c)).ToList();

        Assert.True(missing.Count == 0,
            "New ScopeCommand value(s) not covered by the response-expectation tests: " +
            string.Join(", ", missing));
    }

    // ------------------------------------------------- ScopeCommandPaletteDefinitions

    [Fact]
    public void GetCommands_is_defined_for_every_palette()
    {
        // If this throws, a new ScopeCommandPalette was added without a definition.
        foreach (ScopeCommandPalette palette in AllPalettes)
        {
            Exception? thrown = Record.Exception(() => ScopeCommandPaletteDefinitions.GetCommands(palette));
            Assert.True(thrown is null, $"ScopeCommandPaletteDefinitions has no entry for {palette}");
        }
    }

    [Fact]
    public void Every_palette_resolves_to_at_least_one_command()
    {
        foreach (ScopeCommandPalette palette in AllPalettes)
        {
            Assert.NotEmpty(ScopeCommandPaletteDefinitions.GetCommands(palette));
        }
    }

    [Fact]
    public void GetCommands_throws_for_an_undefined_palette_value()
    {
        Assert.Throws<ArgumentOutOfRangeException>(
            () => ScopeCommandPaletteDefinitions.GetCommands((ScopeCommandPalette)9999));
    }

    [Fact]
    public void A_state_changing_palette_settles_the_scope_before_returning()
    {
        // Every palette that changes scope state ends with OperationComplete + DrainErrorQueue,
        // so the next command is not issued while the scope is still busy or in an error state.
        var stateChanging = new[]
        {
            ScopeCommandPalette.ClearStatistics, ScopeCommandPalette.Stop, ScopeCommandPalette.Single,
            ScopeCommandPalette.ForceTrigger, ScopeCommandPalette.Run, ScopeCommandPalette.SetTriggerLevel, ScopeCommandPalette.SetTimeDiv,
            ScopeCommandPalette.SetVoltsDiv, ScopeCommandPalette.TriggerRisingEdge, ScopeCommandPalette.TriggerFallingEdge,
            ScopeCommandPalette.TriggerHighPulseLonger, ScopeCommandPalette.TriggerHighPulseShorter, ScopeCommandPalette.TriggerLowPulseLonger,
            ScopeCommandPalette.TriggerLowPulseShorter, ScopeCommandPalette.SetPulseTriggerLevel,
            ScopeCommandPalette.EdgeTriggerOnChannel1,
            ScopeCommandPalette.PulseTriggerOnChannel1,
            ScopeCommandPalette.SetMemoryDepth,
            ScopeCommandPalette.SetTriggerSweep,
            ScopeCommandPalette.SetChannelOffset,
            ScopeCommandPalette.SetWaveformSource,
            ScopeCommandPalette.WaveformFromChannel1,
            ScopeCommandPalette.SetWaveformMode,
            ScopeCommandPalette.WaveformFromScreen,
            ScopeCommandPalette.WaveformFromMemory,
            ScopeCommandPalette.SetWaveformFormat,
            ScopeCommandPalette.WaveformAsBytes,
            ScopeCommandPalette.SetWaveformStart,
            ScopeCommandPalette.SetWaveformStop,
        };

        foreach (ScopeCommandPalette palette in stateChanging)
        {
            var commands = ScopeCommandPaletteDefinitions.GetCommands(palette);

            Assert.True(commands.Count >= 3, $"{palette} should issue its command then settle the scope");
            Assert.Equal(ScopeCommand.OperationComplete, commands[^2]);
            Assert.Equal(ScopeCommand.DrainErrorQueue, commands[^1]);
        }
    }

    [Fact]
    public void A_query_only_palette_issues_exactly_one_command()
    {
        var queryOnly = new[]
        {
            ScopeCommandPalette.Identify, ScopeCommandPalette.DrainErrorQueue,
            ScopeCommandPalette.OperationComplete, ScopeCommandPalette.QueryActiveTrigger,
            ScopeCommandPalette.QueryTriggerMode, ScopeCommandPalette.QueryTriggerLevel,
            ScopeCommandPalette.QueryTimeDiv, ScopeCommandPalette.QueryVoltsDiv,
            ScopeCommandPalette.QueryTriggerEdge, ScopeCommandPalette.QueryPulseTrigger, ScopeCommandPalette.QueryPulseWidthLonger,
            ScopeCommandPalette.QueryPulseWidthShorter, ScopeCommandPalette.QueryPulseTriggerLevel,
            ScopeCommandPalette.DumpImage,
            ScopeCommandPalette.QueryEdgeTriggerSource,
            ScopeCommandPalette.QueryPulseTriggerSource,
            ScopeCommandPalette.QueryMemoryDepth,
            ScopeCommandPalette.QuerySampleRate,
            ScopeCommandPalette.QueryTriggerSweep,
            ScopeCommandPalette.QueryTimeOffset,
            ScopeCommandPalette.QueryChannelShown,
            ScopeCommandPalette.QueryChannelOffset,
            ScopeCommandPalette.QueryChannelCoupling,
            ScopeCommandPalette.QueryWaveformSource,
            ScopeCommandPalette.QueryWaveformMode,
            ScopeCommandPalette.QueryWaveformFormat,
            ScopeCommandPalette.QueryWaveformStart,
            ScopeCommandPalette.QueryWaveformStop,
            ScopeCommandPalette.QueryWaveformPreamble,
            ScopeCommandPalette.QueryCounterSource,
            ScopeCommandPalette.QueryCounterValue,
            ScopeCommandPalette.QueryWaveformData,
        };

        foreach (ScopeCommandPalette palette in queryOnly)
        {
            Assert.Single(ScopeCommandPaletteDefinitions.GetCommands(palette));
        }
    }

    // "Run full test suite" runs every palette once - but a deep capture's own commands, which move the waveform reader and the memory
    // that only a whole capture puts back in order: "Test deep capture" and their own "Try it" are theirs.
    [Fact]
    public void The_full_execution_order_contains_every_palette_but_a_deep_capture_s_exactly_once()
    {
        var order = ScopeCommandPaletteDefinitions.GetFullCommandPaletteExecutionOrder();
        ScopeCommandPalette[] expected = AllPalettes
            .Where(palette => !DeepCaptureCommands.All.Contains(ScopeCommandPaletteDefinitions.GetCommands(palette)[0]))
            .ToArray();

        Assert.Equal(expected.OrderBy(p => p), order.OrderBy(p => p));
        Assert.Equal(order.Count, order.Distinct().Count());
    }

    // "Run full test suite" stops at a command with no text: the ones a model may do without are passed over - forcing a trigger and what it
    // triggers on (ScopeTriggerTypes, 2026-12-04), which no model published before CRT 4.1 has - every other is needed.
    [Fact]
    public void Only_a_forced_trigger_and_what_it_triggers_on_may_be_left_out()
    {
        Assert.Equal(
            [ScopeCommandPalette.ForceTrigger, .. ScopeTriggerTypes.All.Select(ScopeCommandPaletteDefinitions.PaletteOf)],
            AllPalettes.Where(ScopeCommandPaletteDefinitions.IsOptional).OrderBy(palette => palette == ScopeCommandPalette.ForceTrigger ? 0 : 1).ThenBy(palette => palette));
    }

    [Theory]
    [InlineData("", true)]
    [InlineData("  ", true)]
    [InlineData(":TFORce", false)]
    public void A_forced_trigger_is_passed_over_on_a_model_with_no_command_for_it(string command, bool passedOver)
    {
        var model = new OscilloscopeEntry { ForceTrigger = command };

        Assert.Equal(
            passedOver,
            AllPalettes.Where(palette => ScopeCommandPaletteDefinitions.IsPassedOver(palette, model)).Contains(ScopeCommandPalette.ForceTrigger));
        Assert.All(
            AllPalettes.Where(palette => ScopeCommandPaletteDefinitions.IsPassedOver(palette, model)),
            palette => Assert.True(ScopeCommandPaletteDefinitions.IsOptional(palette)));
    }

    // In the suite what it triggers on is read before any type is set, so that it can be put back as found.
    [Fact]
    public void The_suite_reads_what_it_triggers_on_before_it_sets_a_type()
    {
        List<ScopeCommandPalette> order = [.. ScopeCommandPaletteDefinitions.GetFullCommandPaletteExecutionOrder()];
        int firstType = ScopeTriggerTypes.Setting.Select(type => order.IndexOf(ScopeCommandPaletteDefinitions.PaletteOf(type))).Min();

        foreach (ScopeCommand read in ScopeTriggerTypes.All.Except(ScopeTriggerTypes.Setting).Append(ScopeCommand.QueryTriggerMode))
        {
            Assert.True(order.IndexOf(ScopeCommandPaletteDefinitions.PaletteOf(read)) < firstType, $"{read} comes after a type is set");
        }
    }

    [Fact]
    public void The_full_execution_order_identifies_the_scope_first()
    {
        var order = ScopeCommandPaletteDefinitions.GetFullCommandPaletteExecutionOrder();
        Assert.Equal(ScopeCommandPalette.Identify, order[0]);
    }

    // --------------------------------------------------------------- enum agreement

    [Fact]
    public void ScopeCommand_and_ScopeCommandPalette_declare_the_same_names()
    {
        // The two enums mirror each other by design. Adding to one and not the other is the
        // mistake this catches.
        var commandNames = Enum.GetNames<ScopeCommand>().OrderBy(n => n, StringComparer.Ordinal);
        var paletteNames = Enum.GetNames<ScopeCommandPalette>().OrderBy(n => n, StringComparer.Ordinal);

        Assert.Equal(commandNames, paletteNames);
    }
}
