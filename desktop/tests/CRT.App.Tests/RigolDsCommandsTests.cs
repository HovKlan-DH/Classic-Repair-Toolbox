using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// Rigol's commands written into a model (RigolDsCommands) - never sent from CRT itself (owner request, 2026-12-04: "do not use any builtin
// commands"): into a model of the user's own read as Rigol DS once at launch, and into the empty boxes as "Rigol DS" is chosen.
public sealed class RigolDsCommandsTests
{
    private static MainDocument.OscilloscopeRow Mine(string? family = WaveformFamilies.RigolDs) => new()
    {
        Brand = "Rigol",
        SeriesOrModel = "DS2202A",
        WaveformReading = family,
        DrainErrorQueue = ":SYST:ERR?",
    };

    // Rigol has a command for every one CRT sends, so a Rigol model filled sends nothing CRT made up.
    [Fact]
    public void Rigol_has_a_command_for_every_command_CRT_sends()
    {
        Assert.Equal(Enum.GetValues<ScopeCommand>().Order(), RigolDsCommands.Commands.Keys.Order());
        Assert.All(RigolDsCommands.Commands.Values, text => Assert.NotEqual(string.Empty, text.Trim()));
    }

    // A command that sets a value says where it goes, as the editor asks ("{0} where the volts go"); one that sets a fixed value has none.
    [Fact]
    public void Every_command_setting_a_value_says_where_the_value_goes()
    {
        foreach ((ScopeCommand command, string text) in RigolDsCommands.Commands)
        {
            bool takesValue = ScopeModelFields.Of(command).Help.Contains("{0}", StringComparison.Ordinal);
            Assert.True(takesValue == text.Contains("{0}", StringComparison.Ordinal), $"{command}: {text}");
        }
    }

    // A value typed is kept; every empty one - blank counts - takes Rigol's. The model handed in is not changed.
    [Fact]
    public void Filling_writes_Rigols_into_every_empty_value_and_keeps_what_was_typed()
    {
        MainDocument.OscilloscopeRow model = Mine();
        model.QueryMemoryDepth = "  ";

        MainDocument.OscilloscopeRow filled = RigolDsCommands.Filled(model);

        Assert.Equal(":SYST:ERR?", filled.DrainErrorQueue);
        Assert.Equal(":ACQuire:MDEPth?", filled.QueryMemoryDepth);
        Assert.Equal(":TRIGger:MODE PULSe;:TRIGger:PULSe:WHEN PGReater;:TRIGger:PULSe:LWIDth {0}", filled.TriggerHighPulseLonger);
        Assert.Equal("DS2202A", filled.SeriesOrModel);
        Assert.Equal("  ", model.QueryMemoryDepth);
        Assert.Null(model.QuerySampleRate);
    }

    // Once: a model read as Rigol DS with none of the commands CRT 4.1 added is filled ...
    [Fact]
    public void A_model_read_as_Rigol_DS_with_none_of_the_new_commands_is_filled_once()
    {
        MainDocument.OscilloscopeRow model = Mine("rigol ds");

        MainDocument.OscilloscopeRow filled = RigolDsCommands.FilledOnce(model);

        Assert.NotSame(model, filled);
        Assert.Equal(":WAVeform:DATA?", filled.QueryWaveformData);
        Assert.Same(filled, RigolDsCommands.FilledOnce(filled));
    }

    // ... and every other is the very same row: read another way, or holding any of those commands - one emptied since stays empty.
    [Theory]
    [InlineData(null, null)]
    [InlineData("", null)]
    [InlineData("Tektronix", null)]
    [InlineData(WaveformFamilies.RigolDs, ScopeCommand.TriggerRisingEdge)]
    [InlineData(WaveformFamilies.RigolDs, ScopeCommand.QueryCounterValue)]
    public void Any_other_model_is_left_as_it_is(string? family, ScopeCommand? typed)
    {
        MainDocument.OscilloscopeRow model = Mine(family);
        if (typed is ScopeCommand command)
        {
            ScopeModelFields.Of(command).Set(model, ":MINE");
        }

        Assert.Same(model, RigolDsCommands.FilledOnce(model));
    }
}
