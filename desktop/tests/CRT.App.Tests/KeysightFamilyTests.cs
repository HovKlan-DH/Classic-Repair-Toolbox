using System.Globalization;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// KEYSIGHT'S INFINIIVISION SERIES READ AS THEIR PROGRAMMER'S GUIDES SAY (KeysightFamily) - nobody here has one, so what is held is
// what the guides say, against a simulated scope typed from them (SimulatedKeysight): its answers turned into the words and numbers
// CRT reads, "Test deep capture" passed on it with the family's own commands, its memory read whole in one answer, and everything
// put back as it was found.
// ###########################################################################################
public sealed class KeysightFamilyTests
{
    private static readonly KeysightFamily Family = KeysightFamily.Instance;

    private static Task NoPause(TimeSpan pause, CancellationToken cancellationToken) => Task.CompletedTask;

    // The operation register's Run bit, the trigger event register and the sweep, in the order the model's value asks them.
    [Theory]
    [InlineData("+0;+0;AUTO", "STOP")]
    [InlineData("+2048;+1;NORM", "STOP")]
    [InlineData("+8;+1;AUTO", "TD")]
    [InlineData("+2056;+1;NORM", "TD")]
    [InlineData("+8;+0;AUTO", "AUTO")]
    [InlineData("+40;+0;NORM", "WAIT")]
    [InlineData("+8;+0;NORM", "WAIT")]
    [InlineData("+8", "RUN")]
    [InlineData("+0", "STOP")]
    public void The_trigger_status_is_read_off_the_run_bit_the_trigger_event_and_the_sweep(string answer, string status)
    {
        Assert.Equal(status, Family.Read(ScopeCommand.QueryActiveTrigger, answer));
    }

    // An answer that is no register's number is left for whoever reads it to refuse.
    [Fact]
    public void A_status_that_is_no_number_stays_as_the_scope_said_it()
    {
        Assert.Equal("RUN;what", Family.Read(ScopeCommand.QueryActiveTrigger, " RUN;what "));
    }

    [Theory]
    [InlineData("POS;GRE", "PGR")]
    [InlineData("POS;LESS", "PLES")]
    [InlineData("NEG;GRE", "NGR")]
    [InlineData("NEG;LESS", "NLES")]
    public void A_glitch_triggers_polarity_and_qualifier_are_one_pulse(string answer, string pulse)
    {
        Assert.Equal(pulse, Family.Read(ScopeCommand.QueryPulseTrigger, answer));
        Assert.NotNull(RigolPulseWhen.Read(Family.Read(ScopeCommand.QueryPulseTrigger, answer)));
    }

    // A pulse between two widths is none CRT sets - it reads as no pulse CRT knows.
    [Fact]
    public void A_pulse_in_a_range_of_widths_is_none_crt_reads()
    {
        Assert.Null(RigolPulseWhen.Read(Family.Read(ScopeCommand.QueryPulseTrigger, "POS;RANG")));
    }

    [Theory]
    [InlineData("GLIT", "PULS")]
    [InlineData("EDGE", "EDGE")]
    [InlineData("TV", "TV")]
    public void A_glitch_trigger_is_a_pulse_trigger(string answer, string type)
    {
        Assert.Equal(type, Family.Read(ScopeCommand.QueryTriggerMode, answer));
    }

    // Keysight's offset is the volts in the middle of the screen; CRT's, as Rigol's, how far 0 V stands from the middle.
    [Theory]
    [InlineData("+3.00000E+00", "-3")]
    [InlineData("-4.0E-01", "0.4")]
    [InlineData("+0.0E+00", "0")]
    public void Channel_1s_offset_is_read_with_its_sign_turned_and_written_back_the_same_way(string answer, string read)
    {
        Assert.Equal(read, Family.Read(ScopeCommand.QueryChannelOffset, answer));
        Assert.Equal(
            double.Parse(answer, CultureInfo.InvariantCulture),
            double.Parse(Family.Write(ScopeCommand.SetChannelOffset, read), CultureInfo.InvariantCulture),
            9);
    }

    // The guide: voltage = [(data value - yreference) * yincrement] + yorigin.
    [Fact]
    public void The_preambles_y_origin_in_volts_becomes_a_number_of_codes()
    {
        const string Answer = "+0,+0,+1000,+1,+5.00000000E-08,-2.50000000E-05,+0,+3.12500000E-02,+3.00000000E+00,+128";

        WaveformPreamble scale = WaveformPreamble.TryParse(Family.Read(ScopeCommand.QueryWaveformPreamble, Answer))!;

        Assert.Equal(1000, scale.Points);
        Assert.Equal(5e-8, scale.XIncrement, 12);
        Assert.Equal(-2.5e-5, scale.SecondsAt(0), 12);
        Assert.Equal([((32 - 128) * 0.03125) + 3, ((192 - 128) * 0.03125) + 3, 3], scale.VoltsOf([32, 192, 128]));
        Assert.Equal([0d, 5d, 3d], scale.VoltsOf([32, 192, 128]));
    }

    [Fact]
    public void A_preamble_that_is_not_ten_numbers_is_no_scale()
    {
        Assert.Null(WaveformPreamble.TryParse(Family.Read(ScopeCommand.QueryWaveformPreamble, "+0,+0,+1000")));
        Assert.Null(WaveformPreamble.TryParse(Family.Read(ScopeCommand.QueryWaveformPreamble, "0,0,1000,1,5e-8,0,0,0,3,128")));
    }

    // What these scopes have no command for is not asked of a model read as theirs: the depth set, and where a read starts.
    [Fact]
    public void A_model_filled_with_the_familys_commands_lacks_nothing_a_deep_capture_needs()
    {
        Assert.Null(DeepCaptureCommands.Problem(SimulatedKeysight.Commands));
        Assert.False(SimulatedKeysight.Commands.Has(ScopeCommand.SetMemoryDepth));
        Assert.False(SimulatedKeysight.Commands.Has(ScopeCommand.SetWaveformStart));
        Assert.NotNull(ScopeModelFields.DeepMemoryOf(OscilloscopeEntry.From(SimulatedKeysight.Model), new DeepCaptureMeasured(10, 1e6), out _));
    }

    private static async Task<(DeepTestResult Result, SimulatedKeysight Scope)> Test(SimulatedKeysight scope)
    {
        DeepTestResult result = await new DeepCaptureTest(scope, OscilloscopeEntry.From(SimulatedKeysight.Model), () => scope.Now, NoPause)
            .RunAsync(_ => { }, CancellationToken.None);
        return (result, scope);
    }

    private static TestStep Step(DeepTestResult result, string name) => result.Steps.Single(step => step.Name == name);

    [Fact]
    public async Task Test_deep_capture_passes_on_a_scope_answering_as_the_guide_says_and_leaves_it_as_found()
    {
        var scope = new SimulatedKeysight();
        var before = new Dictionary<string, string>(scope.State);

        (DeepTestResult result, _) = await Test(scope);

        Assert.True(result.Passed, string.Join(Environment.NewLine, result.Steps));
        Assert.Equal("1,000 points at 1V/div and 5us/div.", Step(result, DeepCaptureTest.PointsStep).Detail);
        Assert.Equal("32 codes a division; 10 divisions across.", Step(result, DeepCaptureTest.ScaleStep).Detail);
        Assert.Equal(DeepCaptureTestWording.NoDepthToSet, Step(result, DeepCaptureTest.DepthsStep).Detail);
        Assert.Equal("100,000 points read from a memory of 100k points.", Step(result, DeepCaptureTest.CaptureStep).Detail);
        Assert.Equal(10, result.Measured!.ScreenDivisions);
        Assert.Equal(1_000_000, result.Measured.ReadBytesPerSecond, 3);
        Assert.Empty(result.ProblemKeys);
        Assert.True(scope.Running);

        // Its bytes unsigned from then on - the one thing left as set, as its answers are Rigol's unsigned ones only so.
        before[":WAVeform:UNSigned?"] = "1";
        Assert.Equal(before, scope.State);

        // No depth is set, no read range's start - there is no command for either - and the memory asked for once.
        Assert.DoesNotContain(scope.Sent, sent => sent.StartsWith(":ACQuire:POINts ", StringComparison.Ordinal));
        Assert.Single(scope.Sent, sent => sent == ":WAVeform:POINts 100000");
    }

    // The older 6000 Series' ":SINGle" leaves the sweep alone; the test passes on it all the same.
    [Fact]
    public async Task Test_deep_capture_passes_on_the_older_series_too()
    {
        (DeepTestResult result, SimulatedKeysight scope) = await Test(new SimulatedKeysight { IsNotXSeries = true });

        Assert.True(result.Passed, string.Join(Environment.NewLine, result.Steps));
        Assert.Equal("AUTO", scope.State[":TRIGger:SWEep?"]);
    }

    private static async Task<(VirtualScopeReader Reader, VirtualScopeFrame Frame)> Frame(SimulatedKeysight scope)
    {
        var reader = new VirtualScopeReader(scope, SimulatedKeysight.Commands);
        await reader.PrepareAsync(CancellationToken.None);
        return (reader, await reader.ReadFrameAsync(readSettings: true, CancellationToken.None));
    }

    [Fact]
    public async Task The_live_screen_reads_its_points_in_volts_and_its_settings_as_crt_means_them()
    {
        (_, VirtualScopeFrame frame) = await Frame(new SimulatedKeysight());
        VirtualScopeChannel channel = Assert.Single(frame.Channels);

        Assert.Equal(1000, channel.Codes.Length);
        Assert.Equal(SimulatedScope.LowVolts, channel.Volts[0], 6);
        Assert.Equal(SimulatedScope.HighVolts, channel.Volts[50], 6);
        Assert.Equal(1, channel.Settings.VoltsPerDivision);
        Assert.Equal(-3, channel.Settings.Offset);
        Assert.Equal("DC", channel.Settings.Coupling);
        Assert.Equal(5e-6, frame.Settings.SecondsPerDivision);
        Assert.Equal(0.75, frame.Settings.TriggerLevel);
        Assert.Equal("POS", frame.Settings.TriggerSlope);
        Assert.Equal("CHAN1", frame.Settings.TriggerSource);
        Assert.Equal("TD", frame.Settings.TriggerStatus);
    }

    // A pin at one level, the sweep automatic: no trigger event, and the scope runs on its own.
    [Fact]
    public async Task A_running_scope_with_no_trigger_reads_as_running_on_its_own()
    {
        (_, VirtualScopeFrame frame) = await Frame(new SimulatedKeysight { NeverTriggers = true });

        Assert.Equal("AUTO", frame.Settings.TriggerStatus);
    }

    [Fact]
    public async Task A_glitch_trigger_is_read_as_a_pulse_with_its_width_and_level()
    {
        var scope = new SimulatedKeysight();
        scope.State[":TRIGger:MODE?"] = "GLIT";
        scope.State[":TRIGger:GLITch:POLarity?"] = "NEG";
        scope.State[":TRIGger:GLITch:QUALifier?"] = "LESS";

        (_, VirtualScopeFrame frame) = await Frame(scope);

        Assert.Equal(new PulseTrigger(false, false, 2e-6), frame.Settings.Pulse);
        Assert.Equal(0.75, frame.Settings.TriggerLevel);
    }

    [Fact]
    public async Task A_pulse_trigger_is_set_by_the_glitch_commands_on_channel_1()
    {
        var scope = new SimulatedKeysight();
        (VirtualScopeReader reader, _) = await Frame(scope);

        Assert.True(await reader.SetTriggerAsync(TriggerEdges.Rising, new PulseTrigger(true, true, 5e-6), 1.5, CancellationToken.None));

        Assert.Equal("GLIT", scope.State[":TRIGger:MODE?"]);
        Assert.Equal("POS", scope.State[":TRIGger:GLITch:POLarity?"]);
        Assert.Equal("GRE", scope.State[":TRIGger:GLITch:QUALifier?"]);
        Assert.Equal(5e-6, double.Parse(scope.State[":TRIGger:GLITch:GREaterthan?"], CultureInfo.InvariantCulture), 12);
        Assert.Equal(1.5, double.Parse(scope.State[":TRIGger:GLITch:LEVel?"], CultureInfo.InvariantCulture), 9);
        Assert.Equal("CHAN1", scope.State[":TRIGger:GLITch:SOURce?"]);
    }

    // 0 V one step up the screen is half a volt less in the middle of it.
    [Fact]
    public async Task Moving_0_volts_up_lowers_the_volts_in_the_middle_of_the_screen()
    {
        var scope = new SimulatedKeysight();
        var reader = new VirtualScopeReader(scope, SimulatedKeysight.Commands);

        Assert.True(await reader.MoveZeroAsync(1, CancellationToken.None));

        double moved = ZeroPosition.Moved(-3, 1, 1);
        Assert.True(moved > -3);
        Assert.Equal(-moved, double.Parse(scope.State[":CHANnel1:OFFSet?"], CultureInfo.InvariantCulture), 9);
    }

    private static async Task<(DeepTrace Trace, List<DeepCaptureStage> Stages)> Capture(SimulatedKeysight scope, long depth, long? around)
    {
        (VirtualScopeReader reader, VirtualScopeFrame frame) = await Frame(scope);
        var stages = new List<DeepCaptureStage>();
        DeepTrace trace = await new DeepMemoryReader(scope, SimulatedKeysight.Profile, SimulatedKeysight.Commands, NoPause).CaptureAsync(
            depth, around, reader.Settings!, frame.Channels[0].Settings, progress => stages.Add(progress.Stage), CancellationToken.None);
        return (trace, stages);
    }

    [Fact]
    public async Task A_capture_reads_the_whole_record_in_one_answer_in_volts_and_seconds()
    {
        var scope = new SimulatedKeysight();

        (DeepTrace trace, _) = await Capture(scope, 100_000, null);

        Assert.Equal(SimulatedKeysight.Record, trace.Count);
        Assert.Single(scope.Sent.Skip(scope.Sent.IndexOf(":SINGle")), sent => sent == ":WAVeform:DATA?");
        Assert.Equal(SimulatedScope.LowVolts, trace.VoltsOf(trace.Codes[0]), 6);
        Assert.Equal(SimulatedScope.HighVolts, trace.VoltsOf(trace.Codes[50]), 6);

        // Ten divisions of 5 us in 100,000 points, the trigger - a rising edge - at 0 s in their middle.
        Assert.Equal(5e-10, trace.Preamble.XIncrement, 15);
        Assert.Equal(5e-5, trace.SecondsAt(trace.Count) - trace.SecondsAt(0), 9);
        int edge = Enumerable.Range(1, trace.Count - 1).First(i => trace.SecondsAt(i) >= 0);
        Assert.True(trace.VoltsOf(trace.Codes[edge - 1]) < 0.75 && trace.VoltsOf(trace.Codes[edge]) > 0.75);
    }

    // ###########################################################################################
    // *** A SCREEN CUT OFF AT ITS FOOT IS SEEN AS ONE (second opinion on the commands, 2026-12-23). *** Keysight's lowest code is 1, "clipped
    // low" - 0 is a hole in the data - where CRT tells a screen cut off at its foot by code 0 (ScreenClipping), and so raised no volts
    // for one.
    // ###########################################################################################
    [Fact]
    public async Task A_point_clipped_at_the_foot_of_the_screen_is_read_as_the_lowest_code()
    {
        (_, VirtualScopeFrame frame) = await Frame(new SimulatedKeysight { IsClippedLow = true });

        Assert.Equal(ScreenClipping.BottomCode, frame.Channels[0].Codes.Min());
        Assert.True(ScreenClipping.Of(frame.Channels[0].Codes).Bottom);
        Assert.False(ScreenClipping.Of(frame.Channels[0].Codes).Top);
    }

    // ###########################################################################################
    // *** A HOLE IS NO LOW POINT (code review, 2026-12-23). *** "0x00: Hole" is a point nothing was measured at - read as the lowest code, a few
    // of them were a trace falling off the screen's foot, and the volts were raised for a pin that was fine. It is the point before it.
    // ###########################################################################################
    [Fact]
    public async Task A_point_nothing_was_measured_at_is_the_point_before_it()
    {
        var scope = new SimulatedKeysight { HasHoles = true };

        (DeepTrace trace, _) = await Capture(scope, 100_000, null);
        (_, VirtualScopeFrame frame) = await Frame(new SimulatedKeysight { HasHoles = true });

        Assert.Equal(new byte[] { 32, 192 }, trace.Codes.Distinct().Order());
        Assert.Equal(new byte[] { 32, 192 }, frame.Channels[0].Codes.Distinct().Order());
        Assert.False(ScreenClipping.Of(frame.Channels[0].Codes).Bottom);
    }

    // ###########################################################################################
    // *** NOTHING MEASURED YET IS SAID AS THAT (code review, 2026-12-23). *** A block of nothing but holes is no point at all: the capture failed
    // with "The memory came back with 0 of its 100,000 points", and the test with a read range this scope does not have.
    // ###########################################################################################
    [Fact]
    public async Task A_memory_nothing_was_measured_in_is_said_as_that()
    {
        var scope = new SimulatedKeysight { HasMeasuredNothing = true };

        (_, VirtualScopeFrame frame) = await Frame(scope);
        Assert.Empty(frame.Channels[0].Codes);

        InvalidOperationException error = await Assert.ThrowsAsync<InvalidOperationException>(() => Capture(scope, 100_000, null));
        Assert.Equal(
            "The oscilloscope has no points in its memory yet - nothing was measured on channel 1. Let it run with the probe on a signal, and capture again.",
            error.Message);

        var tested = new SimulatedKeysight { HasMeasuredNothing = true };
        DeepTestResult result = await new DeepCaptureTest(tested, OscilloscopeEntry.From(SimulatedKeysight.Model), () => tested.Now, NoPause)
            .RunAsync(_ => { }, CancellationToken.None);
        TestStep points = result.Steps.Single(step => step.Name == DeepCaptureTest.PointsStep);
        Assert.Equal(TestOutcome.Failed, points.Outcome);
        Assert.Equal(DeepCaptureTestWording.NothingMeasuredYet, points.Detail);
        Assert.Empty(result.ProblemKeys);
    }

    // Asked for fewer points than the record holds, every so many of them come - and the part round the trigger is taken from that.
    [Fact]
    public async Task A_part_round_the_trigger_is_taken_from_the_one_answer()
    {
        var scope = new SimulatedKeysight();

        (DeepTrace trace, _) = await Capture(scope, 100_000, 20_000);

        Assert.Equal(20_000, trace.Count);
        Assert.Equal(100_000, trace.MemoryPoints);
        Assert.InRange(trace.SecondsAt(0), -5.2e-6, -4.8e-6);
        Assert.DoesNotContain(scope.Sent, sent => sent.StartsWith(":WAVeform:STARt", StringComparison.OrdinalIgnoreCase));
    }

    // The trigger event register says "triggered" once and is cleared by that look: the rest of the fill is no trigger taken back.
    [Fact]
    public async Task A_trigger_said_at_one_look_only_stays_a_trigger()
    {
        (_, List<DeepCaptureStage> stages) = await Capture(new SimulatedKeysight(), 100_000, null);

        Assert.Equal([DeepCaptureStage.Waiting, DeepCaptureStage.Triggered, DeepCaptureStage.Full], stages.Take(3));
        Assert.Single(stages, stage => stage == DeepCaptureStage.Triggered);
    }

    [Fact]
    public async Task A_pin_that_never_triggers_has_its_trigger_forced()
    {
        var scope = new SimulatedKeysight { NeverTriggers = true };

        (DeepTrace trace, _) = await Capture(scope, 100_000, null);

        Assert.Equal(SimulatedKeysight.Record, trace.Count);
        Assert.Single(scope.Sent, sent => sent == ":TRIGger:FORCe");
        Assert.Equal("AUTO", scope.State[":TRIGger:SWEep?"]);
        Assert.True(scope.Running);
    }

    // ###########################################################################################
    // *** A TRIGGER FROM BEFORE THE ACQUISITION IS NOT THIS ONE'S (code review, 2026-12-20). *** The running screen's own triggers stay in the
    // event register as the acquisition is armed: read as its trigger at the first look, none was forced on a pin that never triggers,
    // and the capture waited for ever - here, until it is called off.
    // ###########################################################################################
    [Fact]
    public async Task A_trigger_from_before_the_acquisition_was_armed_does_not_stop_one_from_being_forced()
    {
        var scope = new SimulatedKeysight { NeverTriggers = true, AutoTriggersAreEvents = true };
        (VirtualScopeReader reader, VirtualScopeFrame frame) = await Frame(scope);
        using var within = new CancellationTokenSource(TimeSpan.FromSeconds(20));

        DeepTrace trace = await new DeepMemoryReader(scope, SimulatedKeysight.Profile, SimulatedKeysight.Commands, NoPause).CaptureAsync(
            100_000, null, reader.Settings!, frame.Channels[0].Settings, _ => { }, within.Token);

        Assert.Equal(SimulatedKeysight.Record, trace.Count);
        Assert.Single(scope.Sent, sent => sent == ":TRIGger:FORCe");
        Assert.True(scope.Running);

        // Stopped, so that no more triggers come, and asked once - then armed.
        int armed = scope.Sent.IndexOf(":SINGle");
        Assert.Equal([":STOP", ":OPERegister:CONDition?", ":TER?", ":TRIGger:SWEep?"], scope.Sent[(armed - 4)..armed]);
    }

    // A scope still sending signed bytes - ":WAVeform:UNSigned 1" not taken - would read 128 codes off: the family's own command sets it.
    [Fact]
    public void Its_bytes_are_asked_for_unsigned()
    {
        Assert.Contains(":WAVeform:UNSigned 1", ScopeFormatting.SplitCommands(SimulatedKeysight.Commands[ScopeCommand.WaveformAsBytes]));
    }

    [Fact]
    public async Task Try_it_on_the_status_asks_each_question_on_its_own_and_says_what_crt_reads()
    {
        var scope = new SimulatedKeysight();
        var log = new List<string>();

        ScopeTrialOutcome outcome = await ScopeCommandTrial.TryAsync(scope, SimulatedKeysight.Model, ScopeCommand.QueryActiveTrigger, log.Add, CancellationToken.None);

        Assert.True(outcome.Worked, outcome.Reply);
        Assert.Equal([":OPERegister:CONDition?", ":TER?", ":TRIGger:SWEep?"], scope.Sent);
        Assert.Contains("+8; +1; AUTO", outcome.Reply, StringComparison.Ordinal);
    }

    [Fact]
    public void The_family_is_found_by_its_name_whatever_its_capitals()
    {
        Assert.Same(Family, WaveformFamilies.Of("keysight infiniivision"));
        Assert.Same(Family, ScopeCommands.Of(new MainDocument.OscilloscopeRow { WaveformReading = KeysightFamily.FamilyName }).Family);
        Assert.Contains(KeysightFamily.FamilyName, WaveformFamilies.All);
    }
}
