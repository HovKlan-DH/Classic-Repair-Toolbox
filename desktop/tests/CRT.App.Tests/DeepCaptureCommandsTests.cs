using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// The commands a deep capture sends, and the ones it cannot do without (DeepCaptureCommands) - every one a value of the model, said by
// the name the editor shows it under when it is missing.
public sealed class DeepCaptureCommandsTests
{
    private static ScopeCommands Rigol(params ScopeCommand[] left) => SimulatedRigol.CommandsWithout(left);

    [Fact]
    public void A_model_with_every_command_lacks_nothing()
    {
        Assert.Empty(DeepCaptureCommands.MissingIn(SimulatedRigol.Commands));
        Assert.Null(DeepCaptureCommands.Problem(SimulatedRigol.Commands));
    }

    // Said by the editor's names, in the order of Required - one, two, or more.
    [Fact]
    public void What_is_missing_is_named_as_the_editor_names_it()
    {
        Assert.Equal("Fill in the command \"Read sample rate\".", DeepCaptureCommands.Problem(Rigol(ScopeCommand.QuerySampleRate)));
        Assert.Equal(
            "Fill in the commands \"Read memory depth\" and \"Read sample rate\".",
            DeepCaptureCommands.Problem(Rigol(ScopeCommand.QuerySampleRate, ScopeCommand.QueryMemoryDepth)));
        Assert.Equal(
            "Fill in the commands \"Stop\", \"Read memory depth\" and \"Read waveform points\".",
            DeepCaptureCommands.Problem(Rigol(ScopeCommand.QueryWaveformData, ScopeCommand.Stop, ScopeCommand.QueryMemoryDepth)));
    }

    // Done without, quietly: forcing a trigger, the pulse, setting what it triggers on and its channel, channel 1's offset set and its
    // coupling, the counter - each of those has another way, or is left out.
    [Fact]
    public void What_a_deep_capture_does_without_is_not_required()
    {
        ScopeCommand[] doneWithout =
        [
            ScopeCommand.ForceTrigger, ScopeCommand.QueryPulseTrigger, ScopeCommand.QueryPulseTriggerSource, ScopeCommand.PulseTriggerOnChannel1,
            ScopeCommand.EdgeTriggerOnChannel1, ScopeCommand.SetTriggerLevel, ScopeCommand.SetChannelOffset, ScopeCommand.QueryChannelCoupling,
            ScopeCommand.QueryCounterSource, ScopeCommand.QueryCounterValue, .. ScopeTriggerTypes.Setting,
        ];

        Assert.Empty(doneWithout.Intersect(DeepCaptureCommands.Required));
        Assert.Null(DeepCaptureCommands.Problem(Rigol(doneWithout)));
    }

    // Asked of a part only, what that part needs.
    [Fact]
    public void A_part_is_asked_only_what_it_needs()
    {
        ScopeCommands commands = Rigol(ScopeCommand.QueryWaveformData, ScopeCommand.QueryMemoryDepth);

        Assert.Null(DeepCaptureCommands.Problem(commands, [ScopeCommand.QuerySampleRate]));
        Assert.Equal([ScopeCommand.QueryMemoryDepth], DeepCaptureCommands.MissingIn(commands, [ScopeCommand.QuerySampleRate, ScopeCommand.QueryMemoryDepth]));
    }

    // A blank value is no command.
    [Fact]
    public void A_blank_value_is_no_command()
    {
        MainDocument.OscilloscopeRow model = RigolDsCommands.Filled(new MainDocument.OscilloscopeRow());
        model.QuerySampleRate = "   ";

        Assert.False(ScopeCommands.Of(model).Has(ScopeCommand.QuerySampleRate));
        Assert.Equal(string.Empty, ScopeCommands.Of(model)[ScopeCommand.QuerySampleRate]);
        Assert.Equal([ScopeCommand.QuerySampleRate], DeepCaptureCommands.MissingIn(ScopeCommands.Of(model)));
    }

    // ###########################################################################################
    // WHICH OF THE MODEL'S COMMANDS A TEXT SENT IS (ScopeCommands.CommandOf; 2026-12-05): what "Test deep capture" names as the box
    // to look at when the scope did not answer it - a command sent as it stands, a value sent in its "{0}", or one part of a value of
    // several commands; nothing for a text no command of the model sends.
    // ###########################################################################################
    [Theory]
    [InlineData(":ACQuire:MDEPth?", ScopeCommand.QueryMemoryDepth)]
    [InlineData(":ACQuire:MDEPth 1400000", ScopeCommand.SetMemoryDepth)]
    [InlineData(":WAVeform:STARt 20001", ScopeCommand.SetWaveformStart)]
    [InlineData(":TRIGger:PULSe:WHEN PGReater", ScopeCommand.TriggerHighPulseLonger)]
    public void A_text_sent_is_found_as_the_command_that_sends_it(string sent, ScopeCommand command)
    {
        Assert.Equal(command, SimulatedRigol.Commands.CommandOf(sent));
    }

    [Theory]
    [InlineData(":NOTHing:LIKE?")]
    [InlineData("")]
    public void A_text_no_command_sends_is_none(string sent)
    {
        Assert.Null(SimulatedRigol.Commands.CommandOf(sent));
    }
}
