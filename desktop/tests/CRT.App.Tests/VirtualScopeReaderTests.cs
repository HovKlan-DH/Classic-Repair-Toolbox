using System.Text;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// One reading of a Rigol for the live screen (VirtualScopeReader), against a fake oscilloscope that answers
// from a table - the answers a DS2202A gave on 2026-11-30 - and records what it was sent. What goes down the wire matters:
// only the waveform reader may be changed, and a reading as fast as can be asks for nothing it already knows.
public sealed class VirtualScopeReaderTests
{
    private const string Preamble = "0,0,1400,1,2.000000e-06,-1.400000e-03,0,8.000000e-02,-75,127";

    // ###########################################################################################
    // The 0 V position of channel 1 (owner requests, 2026-12-02, and 2026-12-04: "intervals of 0.5V"), by half a volt.
    // ###########################################################################################
    [Theory]
    [InlineData("-6.000000e+00", 1, ":CHANnel1:OFFSet -5.5")]
    [InlineData("-6.000000e+00", -3, ":CHANnel1:OFFSet -7.5")]
    [InlineData("-5.900000e+00", 1, ":CHANnel1:OFFSet -5.5")]
    [InlineData("-4.000000e-01", 1, ":CHANnel1:OFFSet 0")]
    [InlineData("0.000000e+00", 500, ":CHANnel1:OFFSet 32")]
    public async Task The_zero_position_is_moved_by_half_a_volt(string offset, int steps, string sent)
    {
        var scope = new FakeRigol();
        scope.Answers[":CHANnel1:OFFSet?"] = offset;

        Assert.True(await scope.MoveZeroAsync(steps));
        Assert.Equal([":CHANnel1:SCALe?", ":CHANnel1:OFFSet?", sent], scope.Sent);
    }

    // Set as a run starts (owner request, 2026-12-04), within its reach.
    [Theory]
    [InlineData("2.000000e+00", -3, ":CHANnel1:OFFSet -3")]
    [InlineData("2.000000e+00", -100, ":CHANnel1:OFFSet -32")]
    [InlineData("1.000000e-01", -3, ":CHANnel1:OFFSet -1.6")]
    public async Task The_zero_position_is_set(string scale, double volts, string sent)
    {
        var scope = new FakeRigol();
        scope.Answers[":CHANnel1:SCALe?"] = scale;

        Assert.True(await scope.SetZeroAsync(volts));
        Assert.Equal([":CHANnel1:SCALe?", sent], scope.Sent);
    }

    // A channel switched off answers 0 V a division: nothing is worked out from that, nor sent (the owner's oscilloscope hung on it).
    [Fact]
    public async Task Nothing_is_sent_for_a_channel_with_no_scale()
    {
        var scope = new FakeRigol();
        scope.Answers[":CHANnel1:SCALe?"] = "0.000000e+00";

        Assert.False(await scope.MoveZeroAsync(1));
        Assert.False(await scope.SetZeroAsync(-3));
        Assert.All(scope.Sent, command => Assert.EndsWith("?", command, StringComparison.Ordinal));
    }

    private sealed class FakeRigol : IScopeClient
    {
        public Dictionary<string, string> Answers { get; } = new()
        {
            [":TIMebase:SCALe?"] = "2.000000e-04",
            [":TIMebase:OFFSet?"] = "0.000000e+00",
            [":ACQuire:SRATe?"] = "2.000000e+09",
            [":TRIGger:MODE?"] = "EDGE",
            [":TRIGger:EDGe:SOURce?"] = "CHAN1",
            [":TRIGger:EDGe:LEVel?"] = "1.750000e+00",
            [":TRIGger:EDGe:SLOPe?"] = "POS",
            [":TRIGger:STATus?"] = "TD",
            [":CHANnel1:DISPlay?"] = "1",
            [":CHANnel1:SCALe?"] = "2.000000e+00",
            [":CHANnel1:OFFSet?"] = "-6.000000e+00",
            [":CHANnel1:COUPling?"] = "DC",
            [":WAVeform:PREamble?"] = Preamble,
        };

        public List<string> Sent { get; } = new();

        // Answers given before the table's, one each time asked, for a query whose answer changes as it is asked.
        public Dictionary<string, Queue<string>> First { get; } = new();

        public Task<bool> MoveZeroAsync(int steps) => new VirtualScopeReader(this, SimulatedRigol.Commands).MoveZeroAsync(steps, CancellationToken.None);

        public Task<bool> SetZeroAsync(double volts) => new VirtualScopeReader(this, SimulatedRigol.Commands).SetZeroAsync(volts, CancellationToken.None);

        public byte[] Points { get; set; } = [52, 127];

        public async Task SendAsync(string commandText, CancellationToken cancellationToken)
        {
            this.Sent.Add(commandText);
            await Task.Yield();
        }

        // A query the table does not hold fails the test: a real one would never be answered.
        public async Task<string> QueryLineAsync(string commandText, CancellationToken cancellationToken)
        {
            this.Sent.Add(commandText);
            await Task.Yield();

            if (this.First.TryGetValue(commandText, out Queue<string>? first) && first.Count > 0)
            {
                return first.Dequeue();
            }

            return this.Answers.TryGetValue(commandText, out string? answer)
                ? answer
                : throw new InvalidOperationException($"Not asked of a Rigol: {commandText}");
        }

        public async Task<byte[]> QueryBinaryBlockAsync(string commandText, CancellationToken cancellationToken)
        {
            this.Sent.Add(commandText);
            await Task.Yield();
            string length = this.Points.Length.ToString("D9");
            return [.. Encoding.ASCII.GetBytes("#9" + length), .. this.Points];
        }
    }

    [Fact]
    public async Task A_first_reading_has_the_settings_and_the_volts_of_each_channel_shown()
    {
        var rigol = new FakeRigol();

        VirtualScopeFrame frame = await new VirtualScopeReader(rigol, SimulatedRigol.Commands).ReadFrameAsync(readSettings: false, CancellationToken.None);

        VirtualScopeSettings settings = frame.Settings;
        Assert.Equal(2e-4, settings.SecondsPerDivision, 12);
        Assert.Equal(2e9, settings.SampleRate);
        Assert.Equal("CHAN1", settings.TriggerSource);
        Assert.Equal(1.75, settings.TriggerLevel);
        Assert.Equal("POS", settings.TriggerSlope);
        Assert.Equal("TD", settings.TriggerStatus);

        VirtualScopeChannel channel = Assert.Single(frame.Channels);
        Assert.Equal(1, channel.Settings.Number);
        Assert.Equal(2, channel.Settings.VoltsPerDivision);
        Assert.Equal(-6, channel.Settings.Offset);
        Assert.Equal("DC", channel.Settings.Coupling);
        Assert.Equal(0, channel.Volts[0], 9);
        Assert.Equal(6.0, channel.Volts[1], 9);
    }

    // ###########################################################################################
    // A SCALE THAT HAS NOT FOLLOWED THE TIME PER DIVISION YET IS ASKED FOR AGAIN (measured on the owner's DS2202A, 2026-12-11: set from
    // 20 ms back to 50 us a division, it answered 50 us at once and, one time in two, the 20 ms screen's time step for some 0.1 s more -
    // a round judged U28's pin 3 by such a screen as 280 ms long, and captured it at the detail where it wanted 20 ms at once).
    // ###########################################################################################
    private const string PreambleAt50us = "0,0,1400,1,5.000000e-07,-3.500000e-04,0,8.000000e-02,-75,127";

    [Fact]
    public async Task A_scale_that_has_not_followed_a_new_time_per_division_is_asked_for_again()
    {
        var rigol = new FakeRigol();

        // Given a minute to follow: however busy the machine, the two stale answers are not the last asked for.
        var reader = new VirtualScopeReader(rigol, SimulatedRigol.Commands) { ScaleSettlesWithin = TimeSpan.FromMinutes(1) };
        await reader.ReadFrameAsync(readSettings: true, CancellationToken.None);
        Assert.Single(rigol.Sent, command => command == ":WAVeform:PREamble?");

        // 200 us a division to 50 us: the scale says the 200 us screen's time step twice more.
        rigol.Answers[":TIMebase:SCALe?"] = "5.000000e-05";
        rigol.Answers[":WAVeform:PREamble?"] = PreambleAt50us;
        rigol.First[":WAVeform:PREamble?"] = new([Preamble, Preamble]);
        rigol.Sent.Clear();

        VirtualScopeFrame frame = await reader.ReadFrameAsync(readSettings: true, CancellationToken.None);

        Assert.Equal(5e-5, frame.Settings.SecondsPerDivision, 12);
        Assert.Equal(5e-7, Assert.Single(frame.Channels).Settings.Preamble.XIncrement, 15);
        Assert.Equal(3, rigol.Sent.Count(command => command == ":WAVeform:PREamble?"));
    }

    // One that never follows - an oscilloscope whose screen truly is another width now - is taken after a while, and its width from then on.
    // Asked for again at least once: how many times more in that while is the machine's to say (the flake hunt, 2026-12-11 - two cores and
    // a full suite beside it, one pause between two asks outlasted the half second this test then waited, and "more than twice" failed).
    [Fact]
    public async Task A_scale_that_never_follows_is_taken_after_a_while_and_its_width_from_then_on()
    {
        var rigol = new FakeRigol();
        var reader = new VirtualScopeReader(rigol, SimulatedRigol.Commands) { ScaleSettlesWithin = TimeSpan.FromMilliseconds(150) };
        await reader.ReadFrameAsync(readSettings: true, CancellationToken.None);

        rigol.Answers[":TIMebase:SCALe?"] = "5.000000e-05";
        rigol.Sent.Clear();
        var clock = System.Diagnostics.Stopwatch.StartNew();

        VirtualScopeFrame frame = await reader.ReadFrameAsync(readSettings: true, CancellationToken.None);

        Assert.True(clock.Elapsed >= reader.ScaleSettlesWithin, $"Taken after {clock.Elapsed.TotalMilliseconds} ms");
        Assert.Equal(2e-6, Assert.Single(frame.Channels).Settings.Preamble.XIncrement, 15);
        Assert.True(rigol.Sent.Count(command => command == ":WAVeform:PREamble?") >= 2);

        rigol.Sent.Clear();
        await reader.ReadFrameAsync(readSettings: true, CancellationToken.None);
        Assert.Single(rigol.Sent, command => command == ":WAVeform:PREamble?");
    }

    // As fast as can be: once the settings are known, a reading of one channel is one query.
    [Fact]
    public async Task A_reading_without_the_settings_asks_only_for_the_points()
    {
        var rigol = new FakeRigol();
        var reader = new VirtualScopeReader(rigol, SimulatedRigol.Commands);
        await reader.ReadFrameAsync(readSettings: true, CancellationToken.None);
        rigol.Sent.Clear();

        await reader.ReadFrameAsync(readSettings: false, CancellationToken.None);

        Assert.Equal([":WAVeform:DATA?"], rigol.Sent);
    }

    // Channel 1 only (owner decision, 2026-11-30: "Do not use channel 2 - I do not use that"): nothing is asked of another
    // channel - the DS2202A, its channel 2 switched off, answered 0 V/div for its scale, and its network port hung on that
    // value sent back.
    [Fact]
    public async Task Nothing_is_asked_of_any_channel_but_channel_1()
    {
        var rigol = new FakeRigol();
        var reader = new VirtualScopeReader(rigol, SimulatedRigol.Commands);

        VirtualScopeFrame frame = await reader.ReadFrameAsync(readSettings: true, CancellationToken.None);
        await reader.ReadFrameAsync(readSettings: true, CancellationToken.None);

        Assert.Equal([1], frame.Channels.Select(channel => channel.Settings.Number));
        Assert.DoesNotContain(rigol.Sent, sent => sent.Contains("CHANnel2", StringComparison.OrdinalIgnoreCase)
            || sent.Contains("CHAN2", StringComparison.OrdinalIgnoreCase));
    }

    // Only the waveform reader is set, and what it was is handed back to be put back.
    [Fact]
    public async Task Preparing_sets_the_waveform_reader_and_hands_back_how_it_was()
    {
        var rigol = new FakeRigol();
        rigol.Answers[":WAVeform:SOURce?"] = "CHAN2";
        rigol.Answers[":WAVeform:MODE?"] = "RAW";
        rigol.Answers[":WAVeform:FORMat?"] = "WORD";

        IReadOnlyList<ScopeSetting> putBack = await new VirtualScopeReader(rigol, SimulatedRigol.Commands).PrepareAsync(CancellationToken.None);

        Assert.Equal(
            [
                new ScopeSetting(":WAVeform:SOURce CHAN2", ":WAVeform:SOURce?", "CHAN2", ScopeCommand.QueryWaveformSource),
                new ScopeSetting(":WAVeform:MODE RAW", ":WAVeform:MODE?", "RAW", ScopeCommand.QueryWaveformMode),
                new ScopeSetting(":WAVeform:FORMat WORD", ":WAVeform:FORMat?", "WORD", ScopeCommand.QueryWaveformFormat),
            ],
            putBack);
        Assert.Equal(
            [":WAVeform:SOURce?", ":WAVeform:MODE?", ":WAVeform:FORMat?", ":WAVeform:MODE NORMal", ":WAVeform:FORMat BYTE"],
            rigol.Sent);
    }

    // A trigger that is neither an edge nor a pulse has no edge's source, level or slope to ask - and asks none.
    [Fact]
    public async Task A_trigger_other_than_an_edge_or_a_pulse_is_read_as_its_mode_alone()
    {
        var rigol = new FakeRigol();
        rigol.Answers[":TRIGger:MODE?"] = "SLOP";

        VirtualScopeFrame frame = await new VirtualScopeReader(rigol, SimulatedRigol.Commands).ReadFrameAsync(readSettings: true, CancellationToken.None);

        Assert.Equal("SLOP", frame.Settings.TriggerMode);
        Assert.Null(frame.Settings.TriggerLevel);
        Assert.Null(frame.Settings.Pulse);
        Assert.DoesNotContain(rigol.Sent, sent => sent.StartsWith(":TRIGger:EDGe", StringComparison.Ordinal));
        Assert.DoesNotContain(rigol.Sent, sent => sent.StartsWith(":TRIGger:PULSe", StringComparison.Ordinal));
    }

    // ###########################################################################################
    // A pulse trigger (owner request, 2026-12-04: "also be something that can be set by the scope"), read as the DS2000's programming guide
    // has it answer: its level, and the one width it is held to - the lower for a pulse longer than it, the upper for one shorter - its slope
    // the edge it triggers on, the pulse's end.
    // ###########################################################################################
    [Theory]
    [InlineData("PGR", ":TRIGger:PULSe:LWIDth?", true, true, "NEG")]
    [InlineData("PLES", ":TRIGger:PULSe:UWIDth?", true, false, "NEG")]
    [InlineData("NGR", ":TRIGger:PULSe:LWIDth?", false, true, "POS")]
    [InlineData("NLES", ":TRIGger:PULSe:UWIDth?", false, false, "POS")]
    public async Task A_pulse_trigger_is_read_with_its_width(string when, string widthQuery, bool high, bool longer, string slope)
    {
        var rigol = new FakeRigol();
        rigol.Answers[":TRIGger:MODE?"] = "PULS";
        rigol.Answers[":TRIGger:PULSe:WHEN?"] = when;
        rigol.Answers[":TRIGger:PULSe:SOURce?"] = "CHAN1";
        rigol.Answers[":TRIGger:PULSe:LEVel?"] = "1.250000e+00";
        rigol.Answers[widthQuery] = "2.000000e-06";

        VirtualScopeFrame frame = await new VirtualScopeReader(rigol, SimulatedRigol.Commands).ReadFrameAsync(readSettings: true, CancellationToken.None);

        Assert.Equal(new PulseTrigger(high, longer, 2e-6), frame.Settings.Pulse);
        Assert.Equal(1.25, frame.Settings.TriggerLevel);
        Assert.Equal(slope, frame.Settings.TriggerSlope);
        Assert.Equal("CHAN1", frame.Settings.TriggerSource);
        Assert.DoesNotContain(rigol.Sent, sent => sent.StartsWith(":TRIGger:EDGe", StringComparison.Ordinal));
    }

    // One between two widths is none CRT sets: its mode alone.
    [Fact]
    public async Task A_pulse_between_two_widths_is_read_as_its_mode_alone()
    {
        var rigol = new FakeRigol();
        rigol.Answers[":TRIGger:MODE?"] = "PULS";
        rigol.Answers[":TRIGger:PULSe:WHEN?"] = "PGL";

        VirtualScopeFrame frame = await new VirtualScopeReader(rigol, SimulatedRigol.Commands).ReadFrameAsync(readSettings: true, CancellationToken.None);

        Assert.Equal("PULS", frame.Settings.TriggerMode);
        Assert.Null(frame.Settings.Pulse);
        Assert.Null(frame.Settings.TriggerLevel);
    }

    // ###########################################################################################
    // What it triggers on, set - by a model with Rigol's commands (RigolDsCommands), each on its own, then channel 1 the source, the level
    // along where it is known, every word as the programming guide spells it.
    // ###########################################################################################
    [Fact]
    public async Task An_edge_trigger_is_set_on_channel_1()
    {
        var rigol = new FakeRigol();

        Assert.True(await new VirtualScopeReader(rigol, SimulatedRigol.Commands).SetTriggerAsync(TriggerEdges.Falling, null, 1.5, CancellationToken.None));
        Assert.Equal([":TRIGger:MODE EDGE", ":TRIGger:EDGe:SLOPe NEGative", ":TRIGger:EDGe:SOURce CHANnel1", ":TRIGger:EDGe:LEVel 1.5"], rigol.Sent);

        rigol.Sent.Clear();
        await new VirtualScopeReader(rigol, SimulatedRigol.Commands).SetTriggerAsync(TriggerEdges.Rising, null, null, CancellationToken.None);
        Assert.Equal([":TRIGger:MODE EDGE", ":TRIGger:EDGe:SLOPe POSitive", ":TRIGger:EDGe:SOURce CHANnel1"], rigol.Sent);
    }

    [Theory]
    [InlineData(true, true, ":TRIGger:PULSe:WHEN PGReater", ":TRIGger:PULSe:LWIDth 2.5e-07")]
    [InlineData(true, false, ":TRIGger:PULSe:WHEN PLESs", ":TRIGger:PULSe:UWIDth 2.5e-07")]
    [InlineData(false, true, ":TRIGger:PULSe:WHEN NGReater", ":TRIGger:PULSe:LWIDth 2.5e-07")]
    [InlineData(false, false, ":TRIGger:PULSe:WHEN NLESs", ":TRIGger:PULSe:UWIDth 2.5e-07")]
    public async Task A_pulse_trigger_is_set_by_its_width(bool high, bool longer, string when, string width)
    {
        var rigol = new FakeRigol();

        await new VirtualScopeReader(rigol, SimulatedRigol.Commands).SetTriggerAsync(TriggerEdges.Rising, new PulseTrigger(high, longer, 2.5e-7), -0.5, CancellationToken.None);

        Assert.Equal([":TRIGger:MODE PULSe", when, width, ":TRIGger:PULSe:SOURce CHANnel1", ":TRIGger:PULSe:LEVel -0.5"], rigol.Sent);
    }

    // Rigol's commands with `changed` in place of theirs - an empty one a command the model does not have.
    private static ScopeCommands ModelWith(params (ScopeCommand Command, string Text)[] changed) =>
        ScopeCommands.Of(OscilloscopeModelRules.With(SimulatedRigol.Model, copy =>
        {
            foreach ((ScopeCommand command, string text) in changed)
            {
                ScopeModelFields.Of(command).Set(copy, text);
            }
        }));

    // ###########################################################################################
    // BY THE MODEL'S OWN COMMANDS AND NOTHING ELSE (owner requests, 2026-12-04: "populate them in the "Edit my model", so everyone can find it
    // for their scope", then "do not use any builtin commands"): what it triggers on read and set as the model says, channel 1 too - and a
    // command the model does not have is not sent.
    // ###########################################################################################
    [Fact]
    public async Task What_it_triggers_on_is_set_by_the_models_commands()
    {
        var rigol = new FakeRigol();
        ScopeCommands model = ModelWith(
            (ScopeCommand.TriggerFallingEdge, ":TRIG:MODE EDGE; :TRIG:EDGE:SLOP FALL"),
            (ScopeCommand.EdgeTriggerOnChannel1, ":TRIG:EDGE:SOUR CHAN1"),
            (ScopeCommand.TriggerLowPulseShorter, ":TRIG:MODE PULS;:TRIG:PULS:WHEN NLES;:TRIG:PULS:UWID {0}"),
            (ScopeCommand.SetTriggerLevel, ":TRIG:EDGE:LEV"),
            (ScopeCommand.SetPulseTriggerLevel, string.Empty));

        await new VirtualScopeReader(rigol, model).SetTriggerAsync(TriggerEdges.Falling, null, 0.75, CancellationToken.None);
        Assert.Equal([":TRIG:MODE EDGE", ":TRIG:EDGE:SLOP FALL", ":TRIG:EDGE:SOUR CHAN1", ":TRIG:EDGE:LEV 0.75"], rigol.Sent);

        // Its pulse level left empty: none is sent.
        rigol.Sent.Clear();
        await new VirtualScopeReader(rigol, model).SetTriggerAsync(TriggerEdges.Rising, new PulseTrigger(false, false, 1e-6), 1, CancellationToken.None);
        Assert.Equal([":TRIG:MODE PULS", ":TRIG:PULS:WHEN NLES", ":TRIG:PULS:UWID 1e-06", ":TRIGger:PULSe:SOURce CHANnel1"], rigol.Sent);
    }

    // A trigger type the model has no command for is not set at all - its channel and level neither, and it says so.
    [Fact]
    public async Task A_trigger_type_the_model_lacks_sends_nothing()
    {
        var rigol = new FakeRigol();

        Assert.False(await new VirtualScopeReader(rigol, ModelWith((ScopeCommand.TriggerFallingEdge, string.Empty)))
            .SetTriggerAsync(TriggerEdges.Falling, null, 0.75, CancellationToken.None));

        Assert.Empty(rigol.Sent);
    }

    [Fact]
    public async Task What_it_triggers_on_is_read_by_the_models_commands()
    {
        var rigol = new FakeRigol();
        rigol.Answers[":TRIG:MODE?"] = "EDGE";
        rigol.Answers[":TRIG:EDGE:LEV?"] = "2.5";
        rigol.Answers[":TRIG:EDGE:SLOP?"] = "NEG";
        ScopeCommands model = ModelWith(
            (ScopeCommand.QueryTriggerMode, ":TRIG:MODE?"),
            (ScopeCommand.QueryTriggerLevel, ":TRIG:EDGE:LEV?"),
            (ScopeCommand.QueryTriggerEdge, ":TRIG:EDGE:SLOP?"));

        VirtualScopeFrame frame = await new VirtualScopeReader(rigol, model).ReadFrameAsync(readSettings: true, CancellationToken.None);

        Assert.Equal((2.5, TriggerEdges.Falling), (frame.Settings.TriggerLevel, TriggerEdges.Of(frame.Settings.TriggerSlope)));
        Assert.DoesNotContain(rigol.Sent, sent => sent is ":TRIGger:MODE?" or ":TRIGger:EDGe:LEVel?" or ":TRIGger:EDGe:SLOPe?");
    }

    // ###########################################################################################
    // NO COMMAND OF CRT'S OWN (owner request, 2026-12-04): a model whose every command is Rigol's in lower case has nothing but lower case
    // sent - reading, preparing, setting the trigger and moving the 0 V - so not one command came from anywhere but the model.
    // ###########################################################################################
    [Fact]
    public async Task Every_command_sent_is_the_models_own()
    {
        var rigol = new FakeRigol();
        foreach ((string query, string answer) in rigol.Answers.ToList())
        {
            rigol.Answers[query.ToLowerInvariant()] = answer;
        }

        rigol.Answers[":waveform:source?"] = "CHAN1";
        rigol.Answers[":waveform:mode?"] = "NORM";
        rigol.Answers[":waveform:format?"] = "BYTE";
        ScopeCommands lower = ModelWith(RigolDsCommands.Commands.Select(pair => (pair.Key, pair.Value.ToLowerInvariant())).ToArray());
        var reader = new VirtualScopeReader(rigol, lower);

        await reader.PrepareAsync(CancellationToken.None);
        await reader.ReadFrameAsync(readSettings: true, CancellationToken.None);
        await reader.ReadTriggerStatusAsync(CancellationToken.None);
        await reader.SetTriggerAsync(TriggerEdges.Rising, new PulseTrigger(true, true, 1e-6), 1, CancellationToken.None);
        await reader.SetTriggerAsync(TriggerEdges.Falling, null, 1, CancellationToken.None);
        await reader.MoveZeroAsync(1, CancellationToken.None);

        Assert.NotEmpty(rigol.Sent);
        Assert.All(rigol.Sent, sent => Assert.Equal(sent.ToLowerInvariant(), sent));
    }

    // A width of nothing is no pulse to set: nothing is sent.
    [Theory]
    [InlineData(0)]
    [InlineData(double.NaN)]
    [InlineData(double.PositiveInfinity)]
    public async Task Nothing_is_sent_for_a_pulse_of_no_width(double seconds)
    {
        var rigol = new FakeRigol();

        Assert.False(await new VirtualScopeReader(rigol, SimulatedRigol.Commands).SetTriggerAsync(TriggerEdges.Rising, new PulseTrigger(true, true, seconds), 1, CancellationToken.None));

        Assert.Empty(rigol.Sent);
    }

    // The words of ":TRIGger:PULSe:WHEN" - the short form a Rigol answers with, and the long one its commands set (ScopeTriggerTypesTests).
    [Theory]
    [InlineData("PGR", true, true)]
    [InlineData("pgreater", true, true)]
    [InlineData(" PLES ", true, false)]
    [InlineData("NGReater", false, true)]
    [InlineData("NLESs", false, false)]
    public void A_pulse_condition_is_read(string answer, bool high, bool longer) =>
        Assert.Equal((high, longer), RigolPulseWhen.Read(answer));

    [Theory]
    [InlineData("PGL")]
    [InlineData("NGL")]
    [InlineData("")]
    [InlineData("EDGE")]
    public void A_pulse_condition_CRT_does_not_set_is_none(string answer) => Assert.Null(RigolPulseWhen.Read(answer));

    // Read more often than it takes new traces, a DS2202A sends the same points again (2026-11-30): those are no new trace.
    [Fact]
    public async Task A_reading_with_the_points_of_the_one_before_has_the_same_points()
    {
        var rigol = new FakeRigol();
        var reader = new VirtualScopeReader(rigol, SimulatedRigol.Commands);
        VirtualScopeFrame first = await reader.ReadFrameAsync(readSettings: true, CancellationToken.None);

        VirtualScopeFrame again = await reader.ReadFrameAsync(readSettings: false, CancellationToken.None);
        rigol.Points = [52, 128];
        VirtualScopeFrame changed = await reader.ReadFrameAsync(readSettings: false, CancellationToken.None);

        Assert.True(again.HasSamePointsAs(first));
        Assert.False(changed.HasSamePointsAs(again));
        Assert.False(first.HasSamePointsAs(null));
    }

    // Channel 1 switched off leaves no trace to draw: that is no longer the same points.
    [Fact]
    public async Task Channel_1_switched_off_is_no_longer_the_same_points()
    {
        var rigol = new FakeRigol();
        var reader = new VirtualScopeReader(rigol, SimulatedRigol.Commands);
        VirtualScopeFrame shown = await reader.ReadFrameAsync(readSettings: true, CancellationToken.None);

        rigol.Answers[":CHANnel1:DISPlay?"] = "0";
        VirtualScopeFrame off = await reader.ReadFrameAsync(readSettings: true, CancellationToken.None);

        Assert.Empty(off.Channels);
        Assert.False(off.HasSamePointsAs(shown));
    }

    // Asked at every reading while a capture waits for the probe.
    [Fact]
    public async Task The_trigger_status_is_read_as_the_oscilloscope_says_it()
    {
        var rigol = new FakeRigol();
        rigol.Answers[":TRIGger:STATus?"] = "AUTO";

        Assert.Equal("AUTO", await new VirtualScopeReader(rigol, SimulatedRigol.Commands).ReadTriggerStatusAsync(CancellationToken.None));
        Assert.Equal([":TRIGger:STATus?"], rigol.Sent);
    }

    [Theory]
    [InlineData(":TIMebase:SCALe?", "not a number")]
    [InlineData(":WAVeform:PREamble?", "0,0,1400")]
    public async Task An_answer_that_cannot_be_read_ends_the_reading(string query, string answer)
    {
        var rigol = new FakeRigol();
        rigol.Answers[query] = answer;

        await Assert.ThrowsAsync<InvalidOperationException>(
            () => new VirtualScopeReader(rigol, SimulatedRigol.Commands).ReadFrameAsync(readSettings: true, CancellationToken.None));
    }
}
