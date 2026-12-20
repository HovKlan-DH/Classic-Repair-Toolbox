using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// SIGLENT'S OLDER SERIES READ AS THEIR PROGRAMMING GUIDE SAYS (SiglentOlderFamily) - nobody here has one, so what is held is what the
// guide says, against a simulated scope typed from it (SimulatedSiglentOlder): answers that echo their command and write their unit
// read as plain values, the trigger's one line read for its kind, channel and pulse, the scale put together from six ordinary answers,
// the signed points, the record thinned for the live screen - by the scope, or here for one that sends every point - and read whole
// for a capture, "Test deep capture" passed on it, and everything put back as it was found.
// ###########################################################################################
public sealed class SiglentOlderFamilyTests
{
    private static readonly SiglentOlderFamily Family = SiglentOlderFamily.Instance;

    private static Task NoPause(TimeSpan pause, CancellationToken cancellationToken) => Task.CompletedTask;

    [Theory]
    [InlineData("SAST Trig'd", "TD")]
    [InlineData("SAST Auto", "AUTO")]
    [InlineData("SAST Ready", "WAIT")]
    [InlineData("SAST Arm", "WAIT")]
    [InlineData("SAST Stop", "STOP")]

    // With the scope told to leave its headers out ("CHDR OFF"), which CRT does not send.
    [InlineData("Stop", "STOP")]
    [InlineData("", "")]
    public void The_screens_word_for_its_state_is_read_as_a_trigger_status(string answer, string status)
    {
        Assert.Equal(status, Family.Read(ScopeCommand.QueryActiveTrigger, answer));
    }

    [Theory]
    [InlineData(ScopeCommand.QueryTriggerMode, "TRSE EDGE,SR,C1,HT,OFF", "EDGE")]
    [InlineData(ScopeCommand.QueryTriggerMode, "TRSE GLIT,SR,C1,HT,PS,HV,5.00E-06S", "PULS")]
    [InlineData(ScopeCommand.QueryTriggerMode, "TRSE SLEW,SR,C1,HT,TI,HV,1.00E-07S", "SLEW")]
    [InlineData(ScopeCommand.QueryEdgeTriggerSource, "TRSE EDGE,SR,C1,HT,OFF", "CHAN1")]
    [InlineData(ScopeCommand.QueryPulseTriggerSource, "TRSE GLIT,SR,C2,HT,PS,HV,5.00E-06S", "CHAN2")]
    [InlineData(ScopeCommand.QueryEdgeTriggerSource, "TRSE EDGE,SR,EX,HT,OFF", "EX")]
    [InlineData(ScopeCommand.QueryCounterSource, "TRSE EDGE,SR,C1,HT,OFF", "CHAN1")]
    [InlineData(ScopeCommand.QueryTriggerEdge, "C1:TRSL POS", "POS")]
    [InlineData(ScopeCommand.QueryTriggerEdge, "C1:TRSL NEG", "NEG")]
    [InlineData(ScopeCommand.QueryTriggerEdge, "C1:TRSL WINDOW", "WINDOW")]
    [InlineData(ScopeCommand.QueryPulseTrigger, "TRSE GLIT,SR,C1,HT,PL,HV,1.00E-03S;C1:TRSL POS", "PGR")]
    [InlineData(ScopeCommand.QueryPulseTrigger, "TRSE GLIT,SR,C1,HT,PS,HV,1.00E-03S;C1:TRSL POS", "PLES")]
    [InlineData(ScopeCommand.QueryPulseTrigger, "TRSE GLIT,SR,C1,HT,PL,HV,1.00E-03S;C1:TRSL NEG", "NGR")]
    [InlineData(ScopeCommand.QueryPulseTrigger, "TRSE GLIT,SR,C1,HT,PS,HV,1.00E-03S;C1:TRSL NEG", "NLES")]

    // A pulse between two widths is none CRT sets: left as the scope says it.
    [InlineData(
        ScopeCommand.QueryPulseTrigger,
        "TRSE GLIT,SR,C1,HT,P2,HV,1.00E-03S,HV2,2.00E-03S;C1:TRSL POS",
        "TRSE GLIT,SR,C1,HT,P2,HV,1.00E-03S,HV2,2.00E-03S;C1:TRSL POS")]
    [InlineData(ScopeCommand.QueryPulseWidthLonger, "TRSE GLIT,SR,C1,HT,PL,HV,1.00E-03S", "0.001")]
    [InlineData(ScopeCommand.QueryPulseWidthShorter, "TRSE GLIT,SR,C1,HT,PS,HV,5.00E-06S", "5E-06")]

    // An edge's "HV" is its holdoff time, no pulse's width.
    [InlineData(ScopeCommand.QueryPulseWidthLonger, "TRSE EDGE,SR,C1,HT,TI,HV,1.43uS", "EDGE,SR,C1,HT,TI,HV,1.43uS")]
    [InlineData(ScopeCommand.QueryPulseWidthShorter, "TRSE EDGE,SR,C1,HT,OFF", "EDGE,SR,C1,HT,OFF")]
    [InlineData(ScopeCommand.QueryMemoryDepth, "MSIZ 14M", "14000000")]
    [InlineData(ScopeCommand.QueryMemoryDepth, "MSIZ 1.4M", "1400000")]
    [InlineData(ScopeCommand.QueryMemoryDepth, "MSIZ 140K", "140000")]
    [InlineData(ScopeCommand.QueryMemoryDepth, "MSIZ 7K", "7000")]
    [InlineData(ScopeCommand.QueryChannelShown, "C1:TRA ON", "1")]
    [InlineData(ScopeCommand.QueryChannelShown, "C1:TRA OFF", "0")]
    [InlineData(ScopeCommand.QueryChannelCoupling, "C1:CPL D1M", "DC")]
    [InlineData(ScopeCommand.QueryChannelCoupling, "C1:CPL A50", "AC")]
    [InlineData(ScopeCommand.QueryChannelCoupling, "C1:CPL GND", "GND")]
    [InlineData(ScopeCommand.QueryVoltsDiv, "C1:VDIV 5.00E-01V", "0.5")]

    // As one of the guide's examples prints it: a space after the channel, and millivolts in capitals.
    [InlineData(ScopeCommand.QueryVoltsDiv, "C1: VDIV 50MV", "0.05")]
    [InlineData(ScopeCommand.QueryVoltsDiv, "5.00E-01", "0.5")]
    [InlineData(ScopeCommand.QueryTimeDiv, "TDIV 5.00E-06S", "5E-06")]
    [InlineData(ScopeCommand.QuerySampleRate, "SARA 1.00E+09Sa/s", "1000000000")]
    [InlineData(ScopeCommand.QuerySampleRate, "SARA 1.00 GSa/s", "1000000000")]
    [InlineData(ScopeCommand.QuerySampleRate, "SARA  500.0kSa", "500000")]
    [InlineData(ScopeCommand.QueryTimeOffset, "TRDL -4.60E-04s", "-0.00046")]
    [InlineData(ScopeCommand.QueryTimeOffset, "TRDL 0.00 ns", "0")]
    [InlineData(ScopeCommand.QueryChannelOffset, "C1:OFST -3.00E+00V", "-3")]
    [InlineData(ScopeCommand.QueryTriggerLevel, "C1:TRLV 7.50E-01V", "0.75")]
    [InlineData(ScopeCommand.QueryCounterValue, "CYMT 1.00E+07Hz", "10000000")]
    [InlineData(ScopeCommand.QueryWaveformMode, "WFSU SP, 4, NP, 1000, FP, 0", "SP,4,NP,1000,FP,0")]

    // Put back as it was found, so left as the scope says it.
    [InlineData(ScopeCommand.QueryTriggerSweep, "TRMD NORM", "NORM")]
    public void An_answer_is_read_less_its_header_and_unit_as_crt_means_it(ScopeCommand query, string answer, string read)
    {
        Assert.Equal(read, Family.Read(query, answer));
    }

    [Theory]
    [InlineData(ScopeCommand.SetMemoryDepth, "14000", "MEMORY_SIZE 14K")]
    [InlineData(ScopeCommand.SetMemoryDepth, "140000", "MEMORY_SIZE 140K")]
    [InlineData(ScopeCommand.SetMemoryDepth, "1400000", "MEMORY_SIZE 1.4M")]
    [InlineData(ScopeCommand.SetMemoryDepth, "14000000", "MEMORY_SIZE 14M")]
    [InlineData(ScopeCommand.SetTriggerLevel, "1.5", "C1:TRIG_LEVEL 1.5V")]
    [InlineData(ScopeCommand.SetPulseTriggerLevel, "-0.25", "C1:TRIG_LEVEL -0.25V")]
    [InlineData(ScopeCommand.SetChannelOffset, "-3", "C1:OFFSET -3V")]
    [InlineData(ScopeCommand.TriggerHighPulseShorter, "5E-06", "TRIG_SELECT GLIT,SR,C1,HT,PS,HV,5uS;C1:TRIG_SLOPE POS")]
    [InlineData(ScopeCommand.TriggerHighPulseLonger, "1.43E-06", "TRIG_SELECT GLIT,SR,C1,HT,PL,HV,1.43uS;C1:TRIG_SLOPE POS")]
    [InlineData(ScopeCommand.TriggerLowPulseLonger, "0.0028", "TRIG_SELECT GLIT,SR,C1,HT,PL,HV,2.8mS;C1:TRIG_SLOPE NEG")]
    [InlineData(ScopeCommand.TriggerLowPulseShorter, "2E-08", "TRIG_SELECT GLIT,SR,C1,HT,PS,HV,20nS;C1:TRIG_SLOPE NEG")]
    [InlineData(ScopeCommand.TriggerLowPulseShorter, "2", "TRIG_SELECT GLIT,SR,C1,HT,PS,HV,2S;C1:TRIG_SLOPE NEG")]

    // The reader's setup goes back as it was read.
    [InlineData(ScopeCommand.SetWaveformMode, "SP,4,NP,1000,FP,0", "WAVEFORM_SETUP SP,4,NP,1000,FP,0")]
    [InlineData(ScopeCommand.SetTriggerSweep, "NORM", "TRIG_MODE NORM")]
    public void A_value_is_written_as_the_guides_examples_write_one(ScopeCommand set, string value, string sent)
    {
        Assert.Equal(sent, SimulatedSiglentOlder.Commands.Fill(set, value));
    }

    // A trigger type's two commands start with no colon, so they go as one line - as the guide's own examples join commands.
    [Fact]
    public void A_trigger_types_commands_are_sent_as_one_line()
    {
        Assert.Equal(
            ["TRIG_SELECT EDGE,SR,C1;C1:TRIG_SLOPE POS"],
            ScopeFormatting.SplitCommands(SimulatedSiglentOlder.Commands[ScopeCommand.TriggerRisingEdge]));
    }

    private static string[] Parts(
        string points = "1.00E+05pts", string rate = "1.00E+09Sa/s", string volts = "1.00E+00V", string offset = "-3.00E+00V",
        string delay = "0.00E+00s", string setup = "SP,1,NP,0,FP,0") =>
        [points, rate, volts, offset, delay, setup];

    // The guide's formula: volts = code x (volts a division / 25) - offset, the code a signed byte.
    [Fact]
    public void Six_answers_are_a_scale_with_the_middle_of_the_screen_at_code_128()
    {
        WaveformPreamble scale = WaveformPreamble.TryParse(SiglentOlderFamily.PreambleOf(Parts()))!;

        Assert.Equal(100_000, scale.Points);
        Assert.Equal(1e-9, scale.XIncrement, 15);

        // The record lies across the screen: its first point half its time before the middle.
        Assert.Equal(-5e-5, scale.SecondsAt(0), 12);

        // A signed -75 is 0 V and a signed 50 is 5 V at 1 V a division and an offset of -3 V.
        Assert.Equal([0, 5, 3], scale.VoltsOf([128 - 75, 128 + 50, 128]).Select(volts => Math.Round(volts, 6)));
    }

    [Fact]
    public void The_trigger_delay_moves_the_records_time()
    {
        WaveformPreamble scale = WaveformPreamble.TryParse(SiglentOlderFamily.PreambleOf(Parts(delay: "1.00E-05s")))!;

        Assert.Equal(-4e-5, scale.SecondsAt(0), 12);
    }

    // Every SP-th point, NP of them at most, from FP on.
    [Theory]
    [InlineData("7.00E+04pts", "SP,50,NP,0,FP,0", 1_400, 5e-8, -3.5e-5)]
    [InlineData("7.00E+04pts", "SP,0,NP,0,FP,0", 70_000, 1e-9, -3.5e-5)]
    [InlineData("70kpts", "SP,72,NP,0,FP,0", 973, 7.2e-8, -3.5e-5)]
    [InlineData("7.00E+04pts", "SP,1,NP,1000,FP,200", 1_000, 1e-9, -3.48e-5)]
    [InlineData("7.00E+04pts", "SP,4,NP,100000,FP,0", 17_500, 4e-9, -3.5e-5)]
    public void The_readers_setup_says_which_points_of_the_record_are_sent(string points, string setup, int sent, double between, double first)
    {
        WaveformPreamble scale = WaveformPreamble.TryParse(SiglentOlderFamily.PreambleOf(Parts(points: points, setup: setup)))!;

        Assert.Equal(sent, scale.Points);
        Assert.Equal(between, scale.XIncrement, 15);
        Assert.Equal(first, scale.SecondsAt(0), 12);
    }

    [Fact]
    public void Answers_that_are_no_scale_are_none()
    {
        Assert.Null(SiglentOlderFamily.PreambleOf(Parts()[..5]));
        Assert.Null(SiglentOlderFamily.PreambleOf(Parts(rate: "0.00E+00Sa/s")));
        Assert.Null(SiglentOlderFamily.PreambleOf(Parts(volts: "ON")));
        Assert.Null(SiglentOlderFamily.PreambleOf(Parts(setup: "SP,x,NP,0,FP,0")));
        Assert.Null(SiglentOlderFamily.PreambleOf(Parts(points: string.Empty)));
    }

    [Fact]
    public void A_setup_that_names_only_some_of_its_numbers_has_0_for_the_others()
    {
        Assert.Equal<(long, long, long)?>((4, 1000, 0), SiglentOlderFamily.SetupNumbers("SP,4,NP,1000,FP,0"));
        Assert.Equal<(long, long, long)?>((0, 1000, 0), SiglentOlderFamily.SetupNumbers("NP,1000"));
        Assert.Null(SiglentOlderFamily.SetupNumbers("SP,-1,NP,0,FP,0"));
    }

    [Fact]
    public void Every_nth_point_is_taken_from_the_first_on()
    {
        Assert.Equal(new byte[] { 0, 3, 6, 9 }, SiglentOlderFamily.EveryNth([0, 1, 2, 3, 4, 5, 6, 7, 8, 9], 3, 100));
        Assert.Equal(new byte[] { 0, 3 }, SiglentOlderFamily.EveryNth([0, 1, 2, 3, 4, 5, 6, 7, 8, 9], 3, 2));
    }

    [Fact]
    public void A_model_filled_with_the_familys_commands_lacks_nothing_a_deep_capture_needs()
    {
        Assert.Null(DeepCaptureCommands.Problem(SimulatedSiglentOlder.Commands));
        Assert.True(SimulatedSiglentOlder.Commands.SetsDepth);
        Assert.NotNull(ScopeModelFields.DeepMemoryOf(OscilloscopeEntry.From(SimulatedSiglentOlder.Model), new DeepCaptureMeasured(14, 2e6), out _));
    }

    // The SDS1000CML+, CNL+ and DL+ have no command for their memory depth: their model has none, and lacks nothing for it.
    [Fact]
    public void A_model_with_no_depth_command_takes_what_the_scope_holds()
    {
        ScopeCommands commands = ScopeCommands.Of(SimulatedSiglentOlder.CmlModel);

        Assert.Null(DeepCaptureCommands.Problem(commands));
        Assert.False(commands.SetsDepth);
        Assert.NotNull(ScopeModelFields.DeepMemoryOf(OscilloscopeEntry.From(SimulatedSiglentOlder.CmlModel), new DeepCaptureMeasured(18, 2e6), out _));
    }

    private static TestStep Step(DeepTestResult result, string name) => result.Steps.Single(step => step.Name == name);

    private static async Task<DeepTestResult> Test(SimulatedSiglentOlder scope, MainDocument.OscilloscopeRow? model = null) =>
        await new DeepCaptureTest(scope, OscilloscopeEntry.From(model ?? SimulatedSiglentOlder.Model), () => scope.Now, NoPause).RunAsync(_ => { }, CancellationToken.None);

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Test_deep_capture_passes_on_a_scope_answering_as_the_guide_says_and_leaves_it_as_found(bool writesScaledUnits)
    {
        var scope = new SimulatedSiglentOlder { WritesScaledUnits = writesScaledUnits };
        string before = scope.Settings;

        DeepTestResult result = await Test(scope);

        Assert.True(result.Passed, string.Join(Environment.NewLine, result.Steps));

        // 70,000 points lie across its fourteen divisions at 5 us a division: every 50th of them is sent.
        Assert.Equal("1,400 points at 1V/div and 5us/div.", Step(result, DeepCaptureTest.PointsStep).Detail);
        Assert.Equal("25 codes a division; 14 divisions across.", Step(result, DeepCaptureTest.ScaleStep).Detail);
        Assert.Equal("Every depth set and read back: 14k, 140k, 1.4M.", Step(result, DeepCaptureTest.DepthsStep).Detail);
        Assert.Equal("70,000 points read from a memory of 140k points.", Step(result, DeepCaptureTest.CaptureStep).Detail);
        Assert.Equal(14, result.Measured!.ScreenDivisions);
        Assert.Equal(SimulatedSiglentOlder.BytesPerSecond, result.Measured.ReadBytesPerSecond, 3);
        Assert.Empty(result.ProblemKeys);
        Assert.True(scope.Running);
        Assert.Equal(before, scope.Settings);
    }

    // Stopped, it says "STOP" for its trigger mode too: it is run for the depths and the live screen, and stopped again.
    [Fact]
    public async Task A_scope_found_stopped_is_left_stopped()
    {
        var scope = new SimulatedSiglentOlder();
        await scope.SendAsync("STOP", CancellationToken.None);
        string before = scope.Settings;

        DeepTestResult result = await Test(scope);

        Assert.True(result.Passed, string.Join(Environment.NewLine, result.Steps));
        Assert.False(scope.Running);
        Assert.Equal(before, scope.Settings);
    }

    // "Run" names the automatic mode on these scopes: one found in its normal mode is in it afterwards.
    [Fact]
    public async Task A_scope_found_in_its_normal_mode_is_left_in_it()
    {
        var scope = new SimulatedSiglentOlder();
        await scope.SendAsync("TRIG_MODE NORM", CancellationToken.None);
        string before = scope.Settings;

        DeepTestResult result = await Test(scope);

        Assert.True(result.Passed, string.Join(Environment.NewLine, result.Steps));
        Assert.Equal("NORM", scope.Mode);
        Assert.Equal(before, scope.Settings);
    }

    // The SDS1000CML+: no depth to set, eighteen divisions, and every point sent whatever the reader's setup says.
    [Fact]
    public async Task Test_deep_capture_passes_on_a_scope_with_no_depth_command_that_sends_every_point()
    {
        var scope = new SimulatedSiglentOlder { IsCml = true };
        string before = scope.Settings;

        DeepTestResult result = await Test(scope, SimulatedSiglentOlder.CmlModel);

        Assert.True(result.Passed, string.Join(Environment.NewLine, result.Steps));

        // 40,000 points is all it holds: every 29th of them, thinned here.
        Assert.Equal("1,380 points at 1V/div and 5us/div.", Step(result, DeepCaptureTest.PointsStep).Detail);
        Assert.Equal("25 codes a division; 18 divisions across.", Step(result, DeepCaptureTest.ScaleStep).Detail);
        Assert.Equal(DeepCaptureTestWording.NoDepthToSet, Step(result, DeepCaptureTest.DepthsStep).Detail);
        Assert.Equal("40,000 points read from a memory of 40k points.", Step(result, DeepCaptureTest.CaptureStep).Detail);
        Assert.Equal(18, result.Measured!.ScreenDivisions);
        Assert.DoesNotContain(scope.Sent, sent => sent.Contains("MEMORY_SIZE", StringComparison.OrdinalIgnoreCase) || sent.Contains("MSIZ", StringComparison.OrdinalIgnoreCase));
        Assert.Equal(before, scope.Settings);
    }

    // A depth its list does not have is kept as it was - said by the depths' step.
    [Fact]
    public async Task A_depth_it_does_not_have_fails_the_depths_step()
    {
        MainDocument.OscilloscopeRow model = OscilloscopeModelRules.With(SimulatedSiglentOlder.Model, copy => copy.MemoryDepths = "14k,100k,140k");
        var scope = new SimulatedSiglentOlder();

        DeepTestResult result = await Test(scope, model);

        Assert.False(result.Passed);
        Assert.Equal(TestOutcome.Failed, Step(result, DeepCaptureTest.DepthsStep).Outcome);
        Assert.Contains(ScopeModelFields.DepthsKey, result.ProblemKeys);
        Assert.Equal("14M", scope.Depth);
    }

    private static async Task<(VirtualScopeReader Reader, VirtualScopeFrame Frame, IReadOnlyList<ScopeSetting> Back)> Frame(
        SimulatedSiglentOlder scope, ScopeCommands? commands = null)
    {
        var reader = new VirtualScopeReader(scope, commands ?? SimulatedSiglentOlder.Commands);
        IReadOnlyList<ScopeSetting> back = await reader.PrepareAsync(CancellationToken.None);
        return (reader, await reader.ReadFrameAsync(readSettings: true, CancellationToken.None), back);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task The_live_screen_reads_a_thinned_record_in_volts_and_puts_the_waveform_reader_back(bool writesScaledUnits)
    {
        var scope = new SimulatedSiglentOlder { WritesScaledUnits = writesScaledUnits };
        string before = scope.Settings;

        (_, VirtualScopeFrame frame, IReadOnlyList<ScopeSetting> back) = await Frame(scope);
        VirtualScopeChannel channel = Assert.Single(frame.Channels);

        Assert.Equal(1_400, channel.Codes.Length);
        Assert.Equal(1_400, channel.Settings.Preamble.Points);
        Assert.Equal((50L, 0L, 0L), scope.Setup);
        Assert.Equal(SimulatedScope.LowVolts, channel.Volts[0], 6);
        Assert.Equal(SimulatedScope.HighVolts, channel.Volts[1], 6);
        Assert.Equal(-3, channel.Settings.Offset, 9);
        Assert.Equal(1, channel.Settings.VoltsPerDivision, 9);
        Assert.Equal("DC", channel.Settings.Coupling);
        Assert.Equal("EDGE", frame.Settings.TriggerMode);
        Assert.Equal("CHAN1", frame.Settings.TriggerSource);
        Assert.Equal("POS", frame.Settings.TriggerSlope);
        Assert.Equal(0.75, frame.Settings.TriggerLevel!.Value, 9);
        Assert.Equal("TD", frame.Settings.TriggerStatus);
        Assert.Equal(1e9, frame.Settings.SampleRate, 0);
        Assert.Equal(-3.5e-5, channel.Settings.Preamble.SecondsAt(0), 9);
        Assert.Equal(14, DeepCaptureTest.DivisionsAcross(frame, channel), 1);

        // One question a line: none of them joined with ";".
        Assert.DoesNotContain(scope.Sent, sent => sent.Contains('?') && sent.Contains(';'));

        await ScopePutBack.QuietlyAsync(scope, SimulatedSiglentOlder.Commands, back);

        Assert.Equal(before, scope.Settings);
    }

    // A slower time per division is a longer record, thinned by more: asked again with every reading of the settings.
    [Fact]
    public async Task The_thinning_follows_the_records_length()
    {
        var scope = new SimulatedSiglentOlder();
        (VirtualScopeReader reader, _, _) = await Frame(scope);

        await scope.SendAsync("TIME_DIV 50US", CancellationToken.None);
        VirtualScopeFrame frame = await reader.ReadFrameAsync(readSettings: true, CancellationToken.None);

        // 700,000 points across the screen now, within its depth of 14M: every 500th.
        Assert.Equal((500L, 0L, 0L), scope.Setup);
        Assert.Equal(1_400, frame.Channels[0].Codes.Length);
        Assert.Equal(14, DeepCaptureTest.DivisionsAcross(frame, frame.Channels[0]), 1);
    }

    // "This command currently only support NP": every point comes whatever was asked, and CRT takes every n-th of them itself, so
    // the points are those the scale is of.
    [Fact]
    public async Task A_scope_that_sends_every_point_has_its_screen_thinned_here()
    {
        var scope = new SimulatedSiglentOlder { IsCml = true };
        ScopeCommands commands = ScopeCommands.Of(SimulatedSiglentOlder.CmlModel);

        (VirtualScopeReader reader, VirtualScopeFrame frame, _) = await Frame(scope, commands);
        VirtualScopeChannel channel = Assert.Single(frame.Channels);

        Assert.Equal(1_380, channel.Codes.Length);
        Assert.Equal(1_380, channel.Settings.Preamble.Points);
        Assert.Equal(29 / scope.SampleRate, channel.Settings.Preamble.XIncrement, 12);
        Assert.Equal(18, DeepCaptureTest.DivisionsAcross(frame, channel), 1);

        // Point 29 of the record is the second it keeps: low until point 50, high from there.
        Assert.Equal(SimulatedScope.LowVolts, channel.Volts[1], 6);
        Assert.Equal(SimulatedScope.HighVolts, channel.Volts[2], 6);

        // And the next frame the same, its settings not read again.
        VirtualScopeFrame next = await reader.ReadFrameAsync(readSettings: false, CancellationToken.None);
        Assert.Equal(1_380, next.Channels[0].Codes.Length);
    }

    [Fact]
    public async Task A_pulse_trigger_is_set_in_one_line_and_read_from_the_triggers_line_and_its_slope()
    {
        var scope = new SimulatedSiglentOlder();
        (VirtualScopeReader reader, _, _) = await Frame(scope);

        // A high pulse shorter than a width.
        Assert.True(await reader.SetTriggerAsync(TriggerEdges.Rising, new PulseTrigger(true, false, 5e-6), 1.5, CancellationToken.None));

        Assert.Contains("TRIG_SELECT GLIT,SR,C1,HT,PS,HV,5uS;C1:TRIG_SLOPE POS", scope.Sent);
        Assert.Contains("C1:TRIG_LEVEL 1.5V", scope.Sent);
        Assert.Equal(("GLIT", "C1", "PS", "POS"), (scope.TriggerKind, scope.TriggerSource, scope.PulseKind, scope.Slope));
        Assert.Equal(5e-6, scope.PulseSeconds, 12);
        Assert.Equal(1.5, scope.Level, 9);

        VirtualScopeFrame frame = await reader.ReadFrameAsync(readSettings: true, CancellationToken.None);

        Assert.Equal(new PulseTrigger(true, false, 5e-6), frame.Settings.Pulse);
        Assert.Equal(1.5, frame.Settings.TriggerLevel!.Value, 9);
        Assert.Equal("CHAN1", frame.Settings.TriggerSource);

        // A low pulse longer than a width.
        Assert.True(await reader.SetTriggerAsync(TriggerEdges.Rising, new PulseTrigger(false, true, 2e-4), null, CancellationToken.None));

        Assert.Equal(("GLIT", "PL", "NEG"), (scope.TriggerKind, scope.PulseKind, scope.Slope));
        Assert.Equal(2e-4, scope.PulseSeconds, 12);

        // And back to a falling edge.
        Assert.True(await reader.SetTriggerAsync(TriggerEdges.Falling, null, 0.5, CancellationToken.None));

        Assert.Equal(("EDGE", "C1", "NEG"), (scope.TriggerKind, scope.TriggerSource, scope.Slope));
        Assert.Equal(0.5, scope.Level, 9);
        frame = await reader.ReadFrameAsync(readSettings: true, CancellationToken.None);
        Assert.Equal("NEG", frame.Settings.TriggerSlope);
        Assert.Null(frame.Settings.Pulse);
    }

    [Fact]
    public async Task Moving_0_volts_sets_the_offset_in_volts()
    {
        var scope = new SimulatedSiglentOlder();
        (VirtualScopeReader reader, _, _) = await Frame(scope);

        Assert.True(await reader.SetZeroAsync(-2, CancellationToken.None));

        Assert.Contains("C1:OFFSET -2V", scope.Sent);
        Assert.Equal(-2, scope.Offset, 9);
    }

    private static async Task<DeepTrace> Capture(SimulatedSiglentOlder scope, long depth, ScopeCommands? commands = null, DeepMemoryProfile? profile = null)
    {
        (VirtualScopeReader reader, VirtualScopeFrame frame, _) = await Frame(scope, commands);
        return await new DeepMemoryReader(scope, profile ?? SimulatedSiglentOlder.Profile, commands ?? SimulatedSiglentOlder.Commands, NoPause).CaptureAsync(
            depth, null, reader.Settings!, frame.Channels[0].Settings, _ => { }, CancellationToken.None);
    }

    [Fact]
    public async Task A_capture_sets_the_depth_by_its_word_reads_the_record_whole_and_puts_everything_back()
    {
        var scope = new SimulatedSiglentOlder();

        DeepTrace trace = await Capture(scope, 140_000);

        // The depth is the most it takes: the record is the screen's 70,000 points at its fastest.
        Assert.Equal(70_000, trace.Count);
        Assert.Contains("MEMORY_SIZE 140K", scope.Sent);

        // Every point of it, asked for once.
        int armed = scope.Sent.IndexOf("TRIG_MODE SINGLE");
        Assert.Contains("WAVEFORM_SETUP SP,1,NP,0,FP,0", scope.Sent.Skip(armed));
        Assert.Single(scope.Sent.Skip(armed), sent => sent == "C1:WAVEFORM? DAT2");

        Assert.Equal(SimulatedScope.LowVolts, trace.VoltsOf(trace.Codes[0]), 6);
        Assert.Equal(SimulatedScope.HighVolts, trace.VoltsOf(trace.Codes[50]), 6);
        Assert.Equal(7e-5, trace.SecondsAt(trace.Count) - trace.SecondsAt(0), 9);
        int edge = Enumerable.Range(1, trace.Count - 1).First(i => trace.SecondsAt(i) >= 0);
        Assert.True(trace.VoltsOf(trace.Codes[edge - 1]) < 0.75 && trace.VoltsOf(trace.Codes[edge]) > 0.75);

        // As the live screen had it: thinned; running again in its automatic mode, at the depth it was found with.
        Assert.Equal((50L, 0L, 0L), scope.Setup);
        Assert.Equal("14M", scope.Depth);
        Assert.Equal("AUTO", scope.Mode);
        Assert.True(scope.Running);
    }

    // No command to force a trigger is in the newest guide - a model without one still captures what triggers.
    [Fact]
    public async Task A_pin_that_never_triggers_has_its_trigger_forced_and_the_mode_put_back()
    {
        var scope = new SimulatedSiglentOlder { NeverTriggers = true };
        await scope.SendAsync("TRIG_MODE NORM", CancellationToken.None);

        DeepTrace trace = await Capture(scope, 140_000);

        Assert.Equal(70_000, trace.Count);
        Assert.Single(scope.Sent, sent => sent == "FORCE_TRIGGER");
        Assert.Equal("NORM", scope.Mode);
        Assert.True(scope.Running);
    }

    [Fact]
    public async Task A_scope_with_no_depth_command_is_captured_at_the_depth_it_has()
    {
        var scope = new SimulatedSiglentOlder { IsCml = true };
        ScopeCommands commands = ScopeCommands.Of(SimulatedSiglentOlder.CmlModel);
        var profile = new DeepMemoryProfile(SiglentOlderFamily.FamilyName, [20_000, 40_000], 18, 1e9, 250_000, SimulatedSiglentOlder.BytesPerSecond);

        DeepTrace trace = await Capture(scope, 40_000, commands, profile);

        Assert.Equal(40_000, trace.Count);
        Assert.Equal(SimulatedScope.HighVolts, trace.VoltsOf(trace.Codes[50]), 6);
        Assert.Equal((29L, 0L, 0L), scope.Setup);
        Assert.True(scope.Running);
    }

    [Fact]
    public async Task Try_it_on_the_scale_asks_its_six_questions_and_on_the_points_counts_them()
    {
        var scope = new SimulatedSiglentOlder();

        ScopeTrialOutcome scale = await DeepValueTrial.TryAsync(scope, SimulatedSiglentOlder.Model, ScopeModelFields.FamilyKey, CancellationToken.None);
        ScopeTrialOutcome points = await ScopeCommandTrial.TryAsync(
            scope, SimulatedSiglentOlder.Model, ScopeCommand.QueryWaveformData, _ => { }, CancellationToken.None);

        Assert.True(scale.Worked, scale.Reply);
        Assert.True(points.Worked, points.Reply);
    }

    // ###########################################################################################
    // These scopes' trigger types name their channel, "SR,C1": tried with the trigger on another, it was "put back as found" on channel
    // 1 (code review, 2026-12-20). So nothing is sent then - and on channel 1 the type is tried, and the trigger put back, as ever.
    // ###########################################################################################
    [Fact]
    public async Task A_trigger_type_that_names_its_channel_is_tried_only_with_the_trigger_on_channel_1()
    {
        var elsewhere = new SimulatedSiglentOlder();
        await elsewhere.SendAsync("TRIG_SELECT EDGE,SR,C2", CancellationToken.None);
        string before = elsewhere.Settings;

        ScopeTrialOutcome refused = await ScopeCommandTrial.TryAsync(
            elsewhere, SimulatedSiglentOlder.Model, ScopeCommand.TriggerFallingEdge, _ => { }, CancellationToken.None);

        Assert.False(refused.Worked);
        Assert.Contains("CRT would move it to channel 1 and could not put it back", refused.Reply, StringComparison.Ordinal);
        Assert.Equal("C2", elsewhere.TriggerSource);
        Assert.Equal(before, elsewhere.Settings);

        var onChannel1 = new SimulatedSiglentOlder();
        before = onChannel1.Settings;

        ScopeTrialOutcome tried = await ScopeCommandTrial.TryAsync(
            onChannel1, SimulatedSiglentOlder.Model, ScopeCommand.TriggerFallingEdge, _ => { }, CancellationToken.None);

        Assert.True(tried.Worked, tried.Reply);
        Assert.Contains("TRIG_SELECT EDGE,SR,C1;C1:TRIG_SLOPE NEG", onChannel1.Sent);
        Assert.Equal(before, onChannel1.Settings);

        // Without the reading telling the channel, nothing is sent either.
        ScopeTrialOutcome unread = await ScopeCommandTrial.TryAsync(
            elsewhere,
            OscilloscopeModelRules.With(SimulatedSiglentOlder.Model, copy => copy.QueryEdgeTriggerSource = string.Empty),
            ScopeCommand.TriggerFallingEdge,
            _ => { },
            CancellationToken.None);

        Assert.False(unread.Worked);
        Assert.StartsWith("Fill in \"", unread.Reply, StringComparison.Ordinal);
        Assert.Equal("C2", elsewhere.TriggerSource);
    }

    // The type's own line tells whether it names a channel - a model's own command that leaves it out moves nothing.
    [Theory]
    [InlineData("TRIG_SELECT EDGE,SR,C1;C1:TRIG_SLOPE POS", true)]
    [InlineData("TRSE GLIT,SR,C1,HT,PL,HV,{0};C1:TRSL NEG", true)]
    [InlineData("TRSE EDGE;C1:TRSL POS", false)]
    [InlineData("", false)]
    public void Whether_a_trigger_type_names_its_channel_is_told_by_its_command(string command, bool names)
    {
        Assert.Equal(names, Family.SetsTriggerChannel(command));
        Assert.False(RigolDsFamily.Instance.SetsTriggerChannel(command));
    }

    // The family names no counter - its three digits are coarser than what CRT works out - but a model that names it has it read,
    // while the trigger, whose channel it counts, looks at channel 1.
    [Fact]
    public async Task A_counter_is_read_only_for_a_model_that_names_it()
    {
        var scope = new SimulatedSiglentOlder();
        ScopeCommands named = ScopeCommands.Of(OscilloscopeModelRules.With(SimulatedSiglentOlder.Model, copy =>
        {
            copy.QueryCounterSource = "TRIG_SELECT?";
            copy.QueryCounterValue = "CYMOMETER?";
        }));

        Assert.Null(await new ScopeCounter().ReadAsync(scope, SimulatedSiglentOlder.Commands, CancellationToken.None));
        Assert.Equal(1e7, (await new ScopeCounter().ReadAsync(scope, named, CancellationToken.None))!.Value, 0);
    }

    [Fact]
    public void The_family_is_found_by_its_name()
    {
        Assert.Same(Family, WaveformFamilies.Of(SiglentOlderFamily.FamilyName));
        Assert.Equal(1, WaveformFamilies.BytesPerPointOf(SiglentOlderFamily.FamilyName));
        Assert.True(Family.SweepSetsRunning);
        Assert.False(Family.ReadsInParts);
        Assert.DoesNotContain(ScopeCommand.SetMemoryDepth, Family.Required);
    }
}
