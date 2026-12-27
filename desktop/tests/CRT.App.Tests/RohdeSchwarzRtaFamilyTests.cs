using System.Globalization;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// ROHDE & SCHWARZ'S RTA4000 READ AS ITS USER MANUAL SAYS (RohdeSchwarzRtaFamily) - nobody here has one, so what is held is what the
// manual says, against a simulated scope typed from it (SimulatedRohdeSchwarzRta): its answers turned into the words and numbers CRT
// reads, "Test deep capture" passed on it with the family's own commands, its memory read whole in one answer, and everything put
// back as it was found - its automatic record length too, which setting a depth turns off.
// ###########################################################################################
public sealed class RohdeSchwarzRtaFamilyTests
{
    private static readonly RohdeSchwarzRtaFamily Family = RohdeSchwarzRtaFamily.Instance;

    private static Task NoPause(TimeSpan pause, CancellationToken cancellationToken) => Task.CompletedTask;

    // The acquisition's state, the operation register's "waiting for trigger" bit (8) and the trigger mode.
    [Theory]
    [InlineData("STOP;0;AUTO", "STOP")]
    [InlineData("COMP;0;NORM", "STOP")]
    [InlineData("COMPlete;8;NORM", "STOP")]
    [InlineData("BRE;0;AUTO", "STOP")]
    [InlineData("RUN;0;AUTO", "TD")]
    [InlineData("RUN;0;NORM", "TD")]
    [InlineData("RUN;8;AUTO", "AUTO")]
    [InlineData("RUN;8;NORM", "WAIT")]
    [InlineData("RUN;12;NORMal", "WAIT")]
    [InlineData("RUN", "RUN")]
    public void The_trigger_status_is_read_off_the_state_the_waiting_bit_and_the_mode(string answer, string status)
    {
        Assert.Equal(status, Family.Read(ScopeCommand.QueryActiveTrigger, answer));
    }

    [Fact]
    public void A_state_the_manual_does_not_name_stays_as_the_scope_said_it()
    {
        Assert.Equal("BUSY;0;AUTO", Family.Read(ScopeCommand.QueryActiveTrigger, "BUSY;0;AUTO"));
    }

    [Theory]
    [InlineData("POS;LONG", "PGR")]
    [InlineData("POS;SHOR", "PLES")]
    [InlineData("NEGative;LONGer", "NGR")]
    [InlineData("NEG;SHOR", "NLES")]
    public void A_width_triggers_polarity_and_range_are_one_pulse(string answer, string pulse)
    {
        Assert.Equal(pulse, Family.Read(ScopeCommand.QueryPulseTrigger, answer));
    }

    [Theory]
    [InlineData("POS;WITH")]
    [InlineData("NEG;OUTS")]
    public void A_width_within_or_outside_a_range_is_no_pulse_crt_reads(string answer)
    {
        Assert.Null(RigolPulseWhen.Read(Family.Read(ScopeCommand.QueryPulseTrigger, answer)));
    }

    [Theory]
    [InlineData(ScopeCommand.QueryTriggerMode, "WIDT", "PULS")]
    [InlineData(ScopeCommand.QueryTriggerMode, "EDGE", "EDGE")]
    [InlineData(ScopeCommand.QueryTriggerMode, "RUNT", "RUNT")]
    [InlineData(ScopeCommand.QueryEdgeTriggerSource, "CH1", "CHAN1")]
    [InlineData(ScopeCommand.QueryPulseTriggerSource, "CH3", "CHAN3")]
    [InlineData(ScopeCommand.QueryEdgeTriggerSource, "LINE", "LINE")]
    [InlineData(ScopeCommand.QueryChannelCoupling, "DCL", "DC")]
    [InlineData(ScopeCommand.QueryChannelCoupling, "ACL", "AC")]
    [InlineData(ScopeCommand.QueryChannelCoupling, "GND", "GND")]
    [InlineData(ScopeCommand.QueryMemoryDepth, "1;20000000", "AUTO")]
    [InlineData(ScopeCommand.QueryMemoryDepth, "0;100000", "100000")]
    [InlineData(ScopeCommand.QueryMemoryDepth, "200000", "200000")]
    [InlineData(ScopeCommand.QueryChannelOffset, "3;0.02;1", "-2.98")]
    [InlineData(ScopeCommand.QueryChannelOffset, "0;0;1", "0")]
    [InlineData(ScopeCommand.QueryChannelOffset, "-0.4", "0.4")]
    public void An_answer_is_read_as_crt_means_it(ScopeCommand query, string answer, string read)
    {
        Assert.Equal(read, Family.Read(query, answer));
    }

    // "ACQuire:POINts <n>" turns the automatic record length off - so what is written is the number, or the command that turns it on.
    [Fact]
    public void A_depth_is_written_as_a_number_of_points_or_as_automatic()
    {
        Assert.Equal("ACQuire:POINts 100000", SimulatedRohdeSchwarzRta.Commands.Fill(ScopeCommand.SetMemoryDepth, "100000"));
        Assert.Equal("ACQuire:POINts:AUTomatic ON", SimulatedRohdeSchwarzRta.Commands.Fill(ScopeCommand.SetMemoryDepth, "AUTO"));
    }

    // 0 V as far from the middle as CRT says it: the position to 0, and the offset - the volts in the middle - the other way round.
    [Fact]
    public void An_offset_is_written_as_the_volts_in_the_middle_of_the_screen()
    {
        Assert.Equal("CHANnel1:POSition 0;:CHANnel1:OFFSet 2.5", SimulatedRohdeSchwarzRta.Commands.Fill(ScopeCommand.SetChannelOffset, "-2.5"));
    }

    // The manual's own example: 5000 points 0.2 ns apart from -499.8 ns, byte 0 at -25.5 mV and 0.2 mV a code - byte 128 is 0.1 mV.
    [Fact]
    public void The_header_and_its_four_answers_are_one_scale()
    {
        const string Answer = "-4.998E-07,5E-07,5000,1;-4.998E-07;2E-10;-2.55E-2;2E-4";

        WaveformPreamble scale = WaveformPreamble.TryParse(Family.Read(ScopeCommand.QueryWaveformPreamble, Answer))!;

        Assert.Equal(5000, scale.Points);
        Assert.Equal(-4.998e-7, scale.SecondsAt(0), 15);
        Assert.Equal(5e-7, scale.SecondsAt(4999), 12);
        Assert.Equal(0.0001, scale.VoltsOf([128])[0], 9);
        Assert.Equal(0, (scale.VoltsOf([127])[0] + scale.VoltsOf([128])[0]) / 2, 9);
    }

    [Theory]
    [InlineData("-4.998E-07,5E-07,5000,1;-4.998E-07;2E-10;-2.55E-2")]
    [InlineData("-4.998E-07,5E-07,5000,2;-4.998E-07;2E-10;-2.55E-2;2E-4")]
    [InlineData("-4.998E-07,5E-07,5000,1;-4.998E-07;0;-2.55E-2;2E-4")]
    [InlineData("nothing")]
    public void Anything_else_is_no_scale(string answer)
    {
        Assert.Null(WaveformPreamble.TryParse(Family.Read(ScopeCommand.QueryWaveformPreamble, answer)));
    }

    [Fact]
    public void A_model_filled_with_the_familys_commands_lacks_nothing_a_deep_capture_needs()
    {
        Assert.Null(DeepCaptureCommands.Problem(SimulatedRohdeSchwarzRta.Commands));
        Assert.False(SimulatedRohdeSchwarzRta.Commands.Has(ScopeCommand.SetWaveformMode));
        Assert.False(SimulatedRohdeSchwarzRta.Commands.Has(ScopeCommand.SetWaveformStart));
        Assert.NotNull(ScopeModelFields.DeepMemoryOf(OscilloscopeEntry.From(SimulatedRohdeSchwarzRta.Model), new DeepCaptureMeasured(12, 2e6), out _));
    }

    private static async Task<DeepTestResult> Test(SimulatedRohdeSchwarzRta scope) =>
        await new DeepCaptureTest(scope, OscilloscopeEntry.From(SimulatedRohdeSchwarzRta.Model), () => scope.Now, NoPause)
            .RunAsync(_ => { }, CancellationToken.None);

    private static TestStep Step(DeepTestResult result, string name) => result.Steps.Single(step => step.Name == name);

    [Fact]
    public async Task Test_deep_capture_passes_on_a_scope_answering_as_the_manual_says_and_leaves_it_as_found()
    {
        var scope = new SimulatedRohdeSchwarzRta();
        var before = new Dictionary<string, string>(scope.State);

        DeepTestResult result = await Test(scope);

        Assert.True(result.Passed, string.Join(Environment.NewLine, result.Steps));
        Assert.Equal("1,200 points at 1V/div and 5us/div.", Step(result, DeepCaptureTest.PointsStep).Detail);
        Assert.Equal("25 codes a division; 12 divisions across.", Step(result, DeepCaptureTest.ScaleStep).Detail);
        Assert.Equal("Every depth set and read back: 100k, 200k, 500k, 1M.", Step(result, DeepCaptureTest.DepthsStep).Detail);
        Assert.Equal("100,000 points read from a memory of 100k points.", Step(result, DeepCaptureTest.CaptureStep).Detail);
        Assert.Equal(12, result.Measured!.ScreenDivisions);
        Assert.Equal(2_000_000, result.Measured.ReadBytesPerSecond, 3);
        Assert.Empty(result.ProblemKeys);

        // As found: running, its record length automatic again, its points asked for as ASCII, and the screen's points chosen.
        Assert.True(scope.Running);
        Assert.Equal(before, scope.State);
        Assert.Equal("DEF", scope.PointsChosen);
    }

    // A depth that is none of its record lengths is set to the closest - and said, as the capture would not be of the depth asked.
    [Fact]
    public async Task A_depth_it_does_not_have_fails_the_depths_step()
    {
        var scope = new SimulatedRohdeSchwarzRta();
        OscilloscopeEntry model = OscilloscopeEntry.From(
            OscilloscopeModelRules.With(SimulatedRohdeSchwarzRta.Model, copy => copy.MemoryDepths = "100k,140k"));

        DeepTestResult result = await new DeepCaptureTest(scope, model, () => scope.Now, NoPause).RunAsync(_ => { }, CancellationToken.None);

        Assert.Equal(TestOutcome.Failed, Step(result, DeepCaptureTest.DepthsStep).Outcome);
        Assert.Contains(ScopeModelFields.DepthsKey, result.ProblemKeys);
        Assert.Equal("1", scope.State["ACQuire:POINts:AUTomatic?"]);
    }

    private static async Task<(VirtualScopeReader Reader, VirtualScopeFrame Frame)> Frame(SimulatedRohdeSchwarzRta scope)
    {
        var reader = new VirtualScopeReader(scope, SimulatedRohdeSchwarzRta.Commands);
        await reader.PrepareAsync(CancellationToken.None);
        return (reader, await reader.ReadFrameAsync(readSettings: true, CancellationToken.None));
    }

    [Fact]
    public async Task The_live_screen_reads_its_points_in_volts_and_its_settings_as_crt_means_them()
    {
        (_, VirtualScopeFrame frame) = await Frame(new SimulatedRohdeSchwarzRta());
        VirtualScopeChannel channel = Assert.Single(frame.Channels);

        Assert.Equal(1200, channel.Codes.Length);
        Assert.Equal(SimulatedScope.LowVolts, channel.Volts[0], 6);
        Assert.Equal(SimulatedScope.HighVolts, channel.Volts[50], 6);
        Assert.Equal(-2.98, channel.Settings.Offset, 9);
        Assert.Equal("DC", channel.Settings.Coupling);
        Assert.Equal(5e-6, frame.Settings.SecondsPerDivision);
        Assert.Equal(0.75, frame.Settings.TriggerLevel);
        Assert.Equal("POS", frame.Settings.TriggerSlope);
        Assert.Equal("CHAN1", frame.Settings.TriggerSource);
        Assert.Equal("TD", frame.Settings.TriggerStatus);
        Assert.Equal(-3e-5, channel.Settings.Preamble.SecondsAt(0), 12);
    }

    [Fact]
    public async Task A_running_scope_waiting_in_its_automatic_mode_reads_as_running_on_its_own()
    {
        (_, VirtualScopeFrame frame) = await Frame(new SimulatedRohdeSchwarzRta { NeverTriggers = true });

        Assert.Equal("AUTO", frame.Settings.TriggerStatus);
    }

    [Fact]
    public async Task A_width_trigger_is_read_as_a_pulse_and_set_by_its_commands()
    {
        var scope = new SimulatedRohdeSchwarzRta();
        scope.State["TRIGger:A:TYPE?"] = "WIDT";
        scope.State["TRIGger:A:WIDTh:POLarity?"] = "NEG";
        scope.State["TRIGger:A:WIDTh:RANGe?"] = "SHOR";

        (VirtualScopeReader reader, VirtualScopeFrame frame) = await Frame(scope);

        Assert.Equal(new PulseTrigger(false, false, 1e-6), frame.Settings.Pulse);

        Assert.True(await reader.SetTriggerAsync(TriggerEdges.Rising, new PulseTrigger(true, true, 5e-6), 1.5, CancellationToken.None));

        Assert.Equal("WIDT", scope.State["TRIGger:A:TYPE?"]);
        Assert.Equal("POS", scope.State["TRIGger:A:WIDTh:POLarity?"]);
        Assert.Equal("LONG", scope.State["TRIGger:A:WIDTh:RANGe?"]);
        Assert.Equal(5e-6, double.Parse(scope.State["TRIGger:A:WIDTh:WIDTh?"], CultureInfo.InvariantCulture), 12);
        Assert.Equal(1.5, double.Parse(scope.State["TRIGger:A:LEVel1?"], CultureInfo.InvariantCulture), 9);
    }

    // 0 V one step up the screen: the position to 0 and half a volt less in the middle than the 2.98 V it showed.
    [Fact]
    public async Task Moving_0_volts_up_sets_the_position_to_0_and_the_offset_to_the_volts_in_the_middle()
    {
        var scope = new SimulatedRohdeSchwarzRta();
        var reader = new VirtualScopeReader(scope, SimulatedRohdeSchwarzRta.Commands);

        Assert.True(await reader.MoveZeroAsync(1, CancellationToken.None));

        Assert.Equal("0", scope.State["CHANnel1:POSition?"]);
        Assert.Equal(-ZeroPosition.Moved(-2.98, 1, 1), double.Parse(scope.State["CHANnel1:OFFSet?"], CultureInfo.InvariantCulture), 9);
    }

    private static async Task<(DeepTrace Trace, List<DeepCaptureStage> Stages)> Capture(SimulatedRohdeSchwarzRta scope, long depth, long? around)
    {
        (VirtualScopeReader reader, VirtualScopeFrame frame) = await Frame(scope);
        var stages = new List<DeepCaptureStage>();
        DeepTrace trace = await new DeepMemoryReader(scope, SimulatedRohdeSchwarzRta.Profile, SimulatedRohdeSchwarzRta.Commands, NoPause).CaptureAsync(
            depth, around, reader.Settings!, frame.Channels[0].Settings, progress => stages.Add(progress.Stage), CancellationToken.None);
        return (trace, stages);
    }

    [Fact]
    public async Task A_capture_sets_the_depth_reads_the_memory_in_one_answer_and_puts_the_automatic_depth_back()
    {
        var scope = new SimulatedRohdeSchwarzRta();

        (DeepTrace trace, List<DeepCaptureStage> stages) = await Capture(scope, 200_000, null);

        Assert.Equal(200_000, trace.Count);
        Assert.Equal([DeepCaptureStage.Waiting, DeepCaptureStage.Triggered, DeepCaptureStage.Full], stages.Take(3));
        Assert.Single(scope.Sent.Skip(scope.Sent.IndexOf("SINGle")), sent => sent == "CHANnel1:DATA?");
        Assert.Contains("ACQuire:POINts 200000", scope.Sent);
        Assert.Equal(SimulatedScope.LowVolts, trace.VoltsOf(trace.Codes[0]), 6);
        Assert.Equal(SimulatedScope.HighVolts, trace.VoltsOf(trace.Codes[50]), 6);
        Assert.Equal(6e-5, trace.SecondsAt(trace.Count) - trace.SecondsAt(0), 9);
        int edge = Enumerable.Range(1, trace.Count - 1).First(i => trace.SecondsAt(i) >= 0);
        Assert.True(trace.VoltsOf(trace.Codes[edge - 1]) < 0.75 && trace.VoltsOf(trace.Codes[edge]) > 0.75);

        // Put back: the screen's points chosen while still stopped, then running, its record length automatic again.
        Assert.Equal("DEF", scope.PointsChosen);
        Assert.True(scope.Running);
        Assert.Equal("1", scope.State["ACQuire:POINts:AUTomatic?"]);
        Assert.Equal("20000", scope.State["ACQuire:POINts?"]);
    }

    // In its normal trigger mode a pin that never triggers leaves the acquisition waiting: "*TRG" ends it.
    [Fact]
    public async Task A_pin_that_never_triggers_has_its_trigger_forced()
    {
        var scope = new SimulatedRohdeSchwarzRta { NeverTriggers = true };
        scope.State["TRIGger:A:MODE?"] = "NORM";

        (DeepTrace trace, _) = await Capture(scope, 100_000, null);

        Assert.Equal(100_000, trace.Count);
        Assert.Single(scope.Sent, sent => sent == "*TRG");
        Assert.Equal("NORM", scope.State["TRIGger:A:MODE?"]);
    }

    [Fact]
    public async Task Try_it_on_the_scale_asks_its_five_questions_and_reads_them_as_one()
    {
        var scope = new SimulatedRohdeSchwarzRta();

        ScopeTrialOutcome outcome = await ScopeCommandTrial.TryAsync(
            scope, SimulatedRohdeSchwarzRta.Model, ScopeCommand.QueryWaveformPreamble, _ => { }, CancellationToken.None);

        Assert.True(outcome.Worked, outcome.Reply);
        Assert.Equal(5, scope.Sent.Count);
        Assert.Contains("read as 1,200 points", outcome.Reply, StringComparison.Ordinal);
    }

    // ###########################################################################################
    // "Waveform from the screen" and "from the memory" can be tried though the RTA4000 has no mode to ask and set back (code review,
    // 2026-12-20: "Try it" asked for "Read waveform mode", which no box of its model can be filled in with): sent, then the screen's
    // points chosen again, and said so.
    // ###########################################################################################
    [Fact]
    public async Task Try_it_on_which_points_to_send_goes_back_to_the_screens()
    {
        var scope = new SimulatedRohdeSchwarzRta();

        ScopeTrialOutcome memory = await ScopeCommandTrial.TryAsync(
            scope, SimulatedRohdeSchwarzRta.Model, ScopeCommand.WaveformFromMemory, _ => { }, CancellationToken.None);

        Assert.True(memory.Worked, memory.Reply);
        Assert.Equal(
            ["CHANnel1:DATA:POINts MAXimum", "CHANnel1:DATA:POINts DEFault"],
            scope.Sent.Where(sent => sent.StartsWith("CHANnel1:DATA:POINts", StringComparison.Ordinal)));
        Assert.Contains("Set to the screen's points again", memory.Reply, StringComparison.Ordinal);

        scope.Sent.Clear();
        ScopeTrialOutcome screen = await ScopeCommandTrial.TryAsync(
            scope, SimulatedRohdeSchwarzRta.Model, ScopeCommand.WaveformFromScreen, _ => { }, CancellationToken.None);

        Assert.True(screen.Worked, screen.Reply);
        Assert.Single(scope.Sent, sent => sent == "CHANnel1:DATA:POINts DEFault");

        // Nothing is sent without the command going back.
        scope.Sent.Clear();
        ScopeTrialOutcome refused = await ScopeCommandTrial.TryAsync(
            scope,
            OscilloscopeModelRules.With(SimulatedRohdeSchwarzRta.Model, copy => copy.WaveformFromScreen = string.Empty),
            ScopeCommand.WaveformFromMemory,
            _ => { },
            CancellationToken.None);

        Assert.False(refused.Worked);
        Assert.StartsWith("Fill in \"Waveform from the screen\" first", refused.Reply, StringComparison.Ordinal);
        Assert.Empty(scope.Sent);
    }

    [Fact]
    public void The_family_is_found_by_its_name()
    {
        Assert.Same(Family, WaveformFamilies.Of(RohdeSchwarzRtaFamily.FamilyName));
        Assert.Contains(RohdeSchwarzRtaFamily.FamilyName, WaveformFamilies.All);
    }
}
