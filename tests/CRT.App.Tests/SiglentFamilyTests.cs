using System.Globalization;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// SIGLENT'S SERIES WITH THE NEWER COMMAND SET READ AS THEIR PROGRAMMING GUIDE SAYS (SiglentFamily) - nobody here has one, so what is
// held is what the guide says, against a simulated scope typed from it (SimulatedSiglent): its screen's words and its depth's words
// turned into what CRT reads, its scale read off the 346 bytes of its descriptor, its signed points, its record thinned for the live
// screen and read in parts for a capture, "Test deep capture" passed on it, and everything put back as it was found - its trigger
// mode too, which a single acquisition IS on these scopes.
// ###########################################################################################
public sealed class SiglentFamilyTests
{
    private static readonly SiglentFamily Family = SiglentFamily.Instance;

    private static Task NoPause(TimeSpan pause, CancellationToken cancellationToken) => Task.CompletedTask;

    [Theory]
    [InlineData("Trig'd", "TD")]
    [InlineData("Auto", "AUTO")]
    [InlineData("Ready", "WAIT")]
    [InlineData("Arm", "WAIT")]
    [InlineData("Stop", "STOP")]
    [InlineData("FStop", "STOP")]
    [InlineData("Roll", "RUN")]
    [InlineData("", "")]
    public void The_screens_word_for_its_state_is_read_as_a_trigger_status(string answer, string status)
    {
        Assert.Equal(status, Family.Read(ScopeCommand.QueryActiveTrigger, answer));
    }

    [Theory]
    [InlineData(ScopeCommand.QueryTriggerMode, "EDGE", "EDGE")]
    [InlineData(ScopeCommand.QueryTriggerMode, "PULSE", "PULS")]
    [InlineData(ScopeCommand.QueryTriggerMode, "SLOPe", "SLOPe")]
    [InlineData(ScopeCommand.QueryTriggerEdge, "RISing", "POS")]
    [InlineData(ScopeCommand.QueryTriggerEdge, "FALLing", "NEG")]
    [InlineData(ScopeCommand.QueryTriggerEdge, "ALTernate", "ALTernate")]
    [InlineData(ScopeCommand.QueryPulseTrigger, "POSitive;GREATerthan", "PGR")]
    [InlineData(ScopeCommand.QueryPulseTrigger, "POSitive;LESSthan", "PLES")]
    [InlineData(ScopeCommand.QueryPulseTrigger, "NEGative;GREATerthan", "NGR")]
    [InlineData(ScopeCommand.QueryPulseTrigger, "NEGative;LESSthan", "NLES")]
    [InlineData(ScopeCommand.QueryPulseTrigger, "POSitive;INNer", "POSitive;INNer")]
    [InlineData(ScopeCommand.QueryEdgeTriggerSource, "C1", "CHAN1")]
    [InlineData(ScopeCommand.QueryPulseTriggerSource, "C3", "CHAN3")]
    [InlineData(ScopeCommand.QueryEdgeTriggerSource, "EX", "EX")]
    [InlineData(ScopeCommand.QueryMemoryDepth, "125M", "125000000")]
    [InlineData(ScopeCommand.QueryMemoryDepth, "1.25M", "1250000")]
    [InlineData(ScopeCommand.QueryMemoryDepth, "20k", "20000")]
    [InlineData(ScopeCommand.QueryMemoryDepth, "1G", "1000000000")]
    [InlineData(ScopeCommand.QueryChannelShown, "ON", "1")]
    [InlineData(ScopeCommand.QueryChannelShown, "OFF", "0")]
    [InlineData(ScopeCommand.QueryVoltsDiv, "5.00E-02", "0.05")]
    [InlineData(ScopeCommand.QueryTimeDiv, "1.00E-07", "1E-07")]
    [InlineData(ScopeCommand.QueryChannelOffset, "-3.8E+00", "-3.8")]

    // Put back as it was found, so left as the scope says it.
    [InlineData(ScopeCommand.QueryWaveformSource, "C2", "C2")]
    [InlineData(ScopeCommand.QueryTriggerSweep, "NORMal", "NORMal")]
    public void An_answer_is_read_as_crt_means_it(ScopeCommand query, string answer, string read)
    {
        Assert.Equal(read, Family.Read(query, answer));
    }

    [Theory]
    [InlineData("200000", ":ACQuire:MDEPth 200k")]
    [InlineData("1250000", ":ACQuire:MDEPth 1.25M")]
    [InlineData("20000000", ":ACQuire:MDEPth 20M")]
    [InlineData("1000000000", ":ACQuire:MDEPth 1G")]
    [InlineData("500", ":ACQuire:MDEPth 500")]
    public void A_depth_is_written_as_the_word_of_its_points(string points, string sent)
    {
        Assert.Equal(sent, SimulatedSiglent.Commands.Fill(ScopeCommand.SetMemoryDepth, points));
    }

    // A part of the memory is its first point, 0 the first, and how many.
    [Fact]
    public void A_read_range_is_a_first_point_counted_from_0_and_a_number_of_points()
    {
        Assert.Equal(("50000", "25000"), Family.RangeOf(50_001, 25_000));
    }

    private static SiglentDescriptor Descriptor(long points = 100_000, long interval = 1, double codes = 30, double after = 0, double probe = 1, double delay = 0) =>
        new(points, 0, interval, 1, -3, codes, after, 5e-10, delay, probe);

    // The guide's formula: volts = code x (volts a division / codes a division) - offset, the code a signed byte.
    [Fact]
    public void A_descriptor_is_a_scale_with_the_middle_of_the_screen_at_code_128()
    {
        WaveformPreamble scale = WaveformPreamble.TryParse(SiglentFamily.PreambleOf(Descriptor(), null))!;

        Assert.Equal(100_000, scale.Points);
        Assert.Equal(5e-10, scale.XIncrement, 15);

        // The record lies across the screen: its first point half its time before the middle.
        Assert.Equal(-2.5e-5, scale.SecondsAt(0), 12);

        // A signed -90 is 0 V and a signed 60 is 5 V at 1 V a division and an offset of -3 V.
        Assert.Equal([0, 5, 3], scale.VoltsOf([128 - 90, 128 + 60, 128]).Select(volts => Math.Round(volts, 6)));
    }

    // The guide's newest revisions: time = delay - half the screen + index x interval.
    [Fact]
    public void The_trigger_delay_moves_the_records_time()
    {
        WaveformPreamble scale = WaveformPreamble.TryParse(SiglentFamily.PreambleOf(Descriptor(delay: 1e-5), null))!;

        Assert.Equal(-1.5e-5, scale.SecondsAt(0), 12);
    }

    [Fact]
    public void The_probes_factor_is_in_the_volts_of_a_code()
    {
        WaveformPreamble with10 = WaveformPreamble.TryParse(SiglentFamily.PreambleOf(Descriptor(probe: 10), null))!;

        Assert.Equal(10.0 / 30, with10.YIncrement, 9);
        Assert.Equal(30, Math.Round(with10.VoltsOf([128])[0], 6));
    }

    // A 12-bit model read a byte a point says the codes a division of its wider code; the first firmware said the largest code there.
    [Theory]
    [InlineData(30, 0, 30)]
    [InlineData(480, 0, 30)]
    [InlineData(7680, 0, 30)]
    [InlineData(425, 0, 26.5625)]
    [InlineData(170, 0, 10.625)]
    [InlineData(127, -128, 30)]
    [InlineData(0, 0, 30)]
    public void The_codes_a_division_are_those_of_a_byte(double said, double after, double taken)
    {
        Assert.Equal(taken, SiglentFamily.CodesADivision(Descriptor(codes: said, after: after)), 6);
    }

    // The descriptor names the interval, but not whether its count is the record's or of what is sent: both are read alike.
    [Theory]
    [InlineData(100_000)]
    [InlineData(1_389)]
    public void A_thinned_record_is_as_many_points_as_are_sent_whichever_way_the_descriptor_counts(long counted)
    {
        var thinned = new ThinnedRecord(100_000, 72);

        WaveformPreamble scale = WaveformPreamble.TryParse(SiglentFamily.PreambleOf(Descriptor(points: counted, interval: 72), thinned))!;

        Assert.Equal(1_389, scale.Points);
        Assert.Equal(72 * 5e-10, scale.XIncrement, 15);
        Assert.Equal(-2.5e-5, scale.SecondsAt(0), 9);
    }

    [Fact]
    public void A_descriptor_with_no_scale_in_it_is_none()
    {
        Assert.Null(SiglentFamily.PreambleOf(Descriptor() with { SampleInterval = 0 }, null));
        Assert.Null(SiglentFamily.PreambleOf(Descriptor() with { VoltsPerDivision = 0 }, null));
        Assert.Null(SiglentDescriptor.TryRead(new byte[346]));
        Assert.Null(SiglentDescriptor.TryRead("WAVEDESC"u8));
    }

    [Fact]
    public void A_model_filled_with_the_familys_commands_lacks_nothing_a_deep_capture_needs()
    {
        Assert.Null(DeepCaptureCommands.Problem(SimulatedSiglent.Commands));
        Assert.True(SimulatedSiglent.Commands.SetsDepth);
        Assert.NotNull(ScopeModelFields.DeepMemoryOf(OscilloscopeEntry.From(SimulatedSiglent.Model), new DeepCaptureMeasured(10, 5e6), out _));
    }

    private static TestStep Step(DeepTestResult result, string name) => result.Steps.Single(step => step.Name == name);

    private static async Task<DeepTestResult> Test(SimulatedSiglent scope, MainDocument.OscilloscopeRow? model = null) =>
        await new DeepCaptureTest(scope, OscilloscopeEntry.From(model ?? SimulatedSiglent.Model), () => scope.Now, NoPause).RunAsync(_ => { }, CancellationToken.None);

    [Fact]
    public async Task Test_deep_capture_passes_on_a_scope_answering_as_the_guide_says_and_leaves_it_as_found()
    {
        var scope = new SimulatedSiglent();
        var before = new Dictionary<string, string>(scope.State);

        DeepTestResult result = await Test(scope);

        Assert.True(result.Passed, string.Join(Environment.NewLine, result.Steps));

        // 100,000 points lie across its screen at 5 us a division: every 72nd of them is sent.
        Assert.Equal("1,389 points at 1V/div and 5us/div.", Step(result, DeepCaptureTest.PointsStep).Detail);
        Assert.Equal("30 codes a division; 10 divisions across.", Step(result, DeepCaptureTest.ScaleStep).Detail);
        Assert.Equal("Every depth set and read back: 20k, 200k, 2M.", Step(result, DeepCaptureTest.DepthsStep).Detail);
        Assert.Equal("100,000 points read from a memory of 200k points.", Step(result, DeepCaptureTest.CaptureStep).Detail);
        Assert.Equal(10, result.Measured!.ScreenDivisions);
        Assert.Equal(SimulatedSiglent.BytesPerSecond, result.Measured.ReadBytesPerSecond, 3);
        Assert.Empty(result.ProblemKeys);
        Assert.True(scope.Running);
        Assert.Equal(before, scope.State);
    }

    // Found stopped in its normal mode: it is run for the depths and the live screen, and stopped again - in the mode it had.
    [Fact]
    public async Task A_scope_found_stopped_is_left_stopped_in_the_trigger_mode_it_had()
    {
        var scope = new SimulatedSiglent();
        await scope.SendAsync(":TRIGger:MODE NORMal", CancellationToken.None);
        await scope.SendAsync(":TRIGger:STOP", CancellationToken.None);
        var before = new Dictionary<string, string>(scope.State);

        DeepTestResult result = await Test(scope);

        Assert.True(result.Passed, string.Join(Environment.NewLine, result.Steps));
        Assert.False(scope.Running);
        Assert.Equal(before, scope.State);
    }

    // The published Siglent models stop, arm and run by the older series' commands, where "run" names the automatic mode: a scope
    // found in its normal mode is still in it afterwards.
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task With_the_older_commands_for_stop_single_and_run_the_trigger_mode_still_goes_back_as_found(bool foundRunning)
    {
        MainDocument.OscilloscopeRow model = OscilloscopeModelRules.With(SimulatedSiglent.Model, copy =>
        {
            copy.Stop = "STOP";
            copy.Single = "TRIG_MODE SINGLE";
            copy.Run = "TRIG_MODE AUTO";
        });
        var scope = new SimulatedSiglent();
        await scope.SendAsync(":TRIGger:MODE NORMal", CancellationToken.None);
        if (!foundRunning)
        {
            await scope.SendAsync(":TRIGger:STOP", CancellationToken.None);
        }

        var before = new Dictionary<string, string>(scope.State);

        DeepTestResult result = await Test(scope, model);

        Assert.True(result.Passed, string.Join(Environment.NewLine, result.Steps));
        Assert.Equal(foundRunning, scope.Running);
        Assert.Equal(before, scope.State);
    }

    // ###########################################################################################
    // *** SLOW TO RUN AGAIN, IT IS STILL LEFT IN THE MODE IT HAD (code review, 2026-12-20). *** A scope that says "Stop" for a second after
    // its mode was put back is sent what makes it run once more - and these models' "Run" is the automatic mode, which left a scope
    // found in its normal one in that. Slow for as long as a capture waits, and for as long as the test's own check after it does too.
    // ###########################################################################################
    [Theory]
    [InlineData(25)]
    [InlineData(66)]
    public async Task Slow_to_run_again_it_is_still_left_in_the_trigger_mode_it_had(int stoppedLooks)
    {
        MainDocument.OscilloscopeRow model = OscilloscopeModelRules.With(SimulatedSiglent.Model, copy => copy.Run = "TRIG_MODE AUTO");
        var scope = new SimulatedSiglent();
        await scope.SendAsync(":TRIGger:MODE NORMal", CancellationToken.None);
        var before = new Dictionary<string, string>(scope.State);
        var slow = new SlowToRunAgain(scope, stoppedLooks);

        DeepTestResult result = await new DeepCaptureTest(slow, OscilloscopeEntry.From(model), () => scope.Now, NoPause)
            .RunAsync(_ => { }, CancellationToken.None);

        Assert.Equal(0, slow.StoppedLooksLeft);
        Assert.True(result.Passed, string.Join(Environment.NewLine, result.Steps));
        Assert.Equal("NORMal", scope.State[":TRIGger:MODE?"]);
        Assert.Equal(before, scope.State);
        Assert.True(scope.Running);
    }

    // The scope, saying "Stop" at so many looks after its normal mode was first put back behind a single acquisition.
    private sealed class SlowToRunAgain(SimulatedSiglent scope, int stoppedLooks) : IScopeClient
    {
        private bool thisArmed;
        private bool thisPutBack;

        public int StoppedLooksLeft { get; private set; } = stoppedLooks;

        public Task SendAsync(string commandText, CancellationToken cancellationToken)
        {
            this.thisArmed |= commandText == ":TRIGger:MODE SINGle";
            this.thisPutBack |= this.thisArmed && commandText == ":TRIGger:MODE NORMal";
            return scope.SendAsync(commandText, cancellationToken);
        }

        public async Task<string> QueryLineAsync(string commandText, CancellationToken cancellationToken)
        {
            string answer = await scope.QueryLineAsync(commandText, cancellationToken);

            if (!this.thisPutBack || this.StoppedLooksLeft == 0 || commandText != ":TRIGger:STATus?")
            {
                return answer;
            }

            this.StoppedLooksLeft--;
            return "Stop";
        }

        public Task<byte[]> QueryBinaryBlockAsync(string commandText, CancellationToken cancellationToken) =>
            scope.QueryBinaryBlockAsync(commandText, cancellationToken);
    }

    // A depth its list does not have is kept as it was - said by the depths' step.
    [Fact]
    public async Task A_depth_it_does_not_have_fails_the_depths_step()
    {
        MainDocument.OscilloscopeRow model = OscilloscopeModelRules.With(SimulatedSiglent.Model, copy => copy.MemoryDepths = "20k,100k,200k");
        var scope = new SimulatedSiglent();

        DeepTestResult result = await Test(scope, model);

        Assert.False(result.Passed);
        Assert.Equal(TestOutcome.Failed, Step(result, DeepCaptureTest.DepthsStep).Outcome);
        Assert.Contains(ScopeModelFields.DepthsKey, result.ProblemKeys);
        Assert.Equal("20M", scope.State[":ACQuire:MDEPth?"]);
    }

    private static async Task<(VirtualScopeReader Reader, VirtualScopeFrame Frame, IReadOnlyList<ScopeSetting> Back)> Frame(SimulatedSiglent scope)
    {
        var reader = new VirtualScopeReader(scope, SimulatedSiglent.Commands);
        IReadOnlyList<ScopeSetting> back = await reader.PrepareAsync(CancellationToken.None);
        return (reader, await reader.ReadFrameAsync(readSettings: true, CancellationToken.None), back);
    }

    [Theory]
    [InlineData(false, 1)]
    [InlineData(true, 1)]
    [InlineData(false, 10)]
    public async Task The_live_screen_reads_a_thinned_record_in_volts_and_puts_the_waveform_reader_back(bool countsThinnedPoints, double probe)
    {
        var scope = new SimulatedSiglent { CountsThinnedPoints = countsThinnedPoints, Probe = probe };
        var before = new Dictionary<string, string>(scope.State);

        (_, VirtualScopeFrame frame, IReadOnlyList<ScopeSetting> back) = await Frame(scope);
        VirtualScopeChannel channel = Assert.Single(frame.Channels);

        Assert.Equal(1_389, channel.Codes.Length);
        Assert.Equal(1_389, channel.Settings.Preamble.Points);
        Assert.Equal("72", scope.State[":WAVeform:INTerval?"]);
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
        Assert.Equal(2e9, frame.Settings.SampleRate, 0);
        Assert.Equal(-2.5e-5, channel.Settings.Preamble.SecondsAt(0), 9);
        Assert.Equal(10, DeepCaptureTest.DivisionsAcross(frame, channel), 1);

        await ScopePutBack.QuietlyAsync(scope, SimulatedSiglent.Commands, back);

        Assert.Equal(before, scope.State);
    }

    // A slower time per division is a longer record, thinned by more: asked again with every reading of the settings.
    [Fact]
    public async Task The_thinning_follows_the_records_length()
    {
        var scope = new SimulatedSiglent();
        (VirtualScopeReader reader, _, _) = await Frame(scope);

        await scope.SendAsync(":TIMebase:SCALe 5.00E-05", CancellationToken.None);
        VirtualScopeFrame frame = await reader.ReadFrameAsync(readSettings: true, CancellationToken.None);

        // 1,000,000 points across the screen now, within its depth of 20M: every 715th.
        Assert.Equal("715", scope.State[":WAVeform:INTerval?"]);
        Assert.Equal(1_399, frame.Channels[0].Codes.Length);
        Assert.Equal(10, DeepCaptureTest.DivisionsAcross(frame, frame.Channels[0]), 1);
    }

    // A descriptor of a 12-bit model: 480 codes a division of its wider code are the byte's 30.
    [Fact]
    public async Task A_wider_codes_a_division_in_the_descriptor_still_reads_the_bytes_volts()
    {
        var scope = new SimulatedSiglent { DescriptorCodesPerDivision = 480 };

        (_, VirtualScopeFrame frame, _) = await Frame(scope);

        Assert.Equal(SimulatedScope.HighVolts, frame.Channels[0].Volts[1], 6);
        Assert.True(DeepCaptureTest.CheckScale(frame, frame.Channels[0], Family.CodesPerDivision).Right);
    }

    [Fact]
    public async Task A_pulse_trigger_is_read_and_set_the_limit_before_its_width()
    {
        var scope = new SimulatedSiglent();
        (VirtualScopeReader reader, _, _) = await Frame(scope);

        // A high pulse shorter than a width: by the upper width, which the scope takes only once the limit is "less than".
        Assert.True(await reader.SetTriggerAsync(TriggerEdges.Rising, new PulseTrigger(true, false, 5e-6), 1.5, CancellationToken.None));

        Assert.Equal("PULSE", scope.State[":TRIGger:TYPE?"]);
        Assert.Equal("POSitive", scope.State[":TRIGger:PULSe:POLarity?"]);
        Assert.Equal("LESSthan", scope.State[":TRIGger:PULSe:LIMit?"]);
        Assert.Equal("5.00E-06", scope.State[":TRIGger:PULSe:TUPPer?"]);
        Assert.Equal("1.50E+00", scope.State[":TRIGger:PULSe:LEVel?"]);

        VirtualScopeFrame frame = await reader.ReadFrameAsync(readSettings: true, CancellationToken.None);

        Assert.Equal(new PulseTrigger(true, false, 5e-6), frame.Settings.Pulse);
        Assert.Equal(1.5, frame.Settings.TriggerLevel!.Value, 9);
        Assert.Equal("CHAN1", frame.Settings.TriggerSource);

        // And a low pulse longer than a width, by the lower one.
        Assert.True(await reader.SetTriggerAsync(TriggerEdges.Rising, new PulseTrigger(false, true, 2e-4), null, CancellationToken.None));

        Assert.Equal("NEGative", scope.State[":TRIGger:PULSe:POLarity?"]);
        Assert.Equal("GREATerthan", scope.State[":TRIGger:PULSe:LIMit?"]);
        Assert.Equal("2.00E-04", scope.State[":TRIGger:PULSe:TLOWer?"]);
    }

    [Fact]
    public async Task Moving_0_volts_sets_the_offset_as_the_scope_counts_it()
    {
        var scope = new SimulatedSiglent();
        (VirtualScopeReader reader, _, _) = await Frame(scope);

        Assert.True(await reader.SetZeroAsync(-2, CancellationToken.None));

        Assert.Equal("-2.00E+00", scope.State[":CHANnel1:OFFSet?"]);
    }

    private static async Task<DeepTrace> Capture(SimulatedSiglent scope, long depth, long? around)
    {
        (VirtualScopeReader reader, VirtualScopeFrame frame, _) = await Frame(scope);
        return await new DeepMemoryReader(scope, SimulatedSiglent.Profile, SimulatedSiglent.Commands, NoPause).CaptureAsync(
            depth, around, reader.Settings!, frame.Channels[0].Settings, _ => { }, CancellationToken.None);
    }

    [Fact]
    public async Task A_capture_sets_the_depth_by_its_word_reads_the_record_in_parts_and_puts_everything_back()
    {
        var scope = new SimulatedSiglent();

        DeepTrace trace = await Capture(scope, 200_000, null);

        // The depth is the most it takes: the record is the screen's 100,000 points at its fastest.
        Assert.Equal(100_000, trace.Count);
        Assert.Contains(":ACQuire:MDEPth 200k", scope.Sent);

        int armed = scope.Sent.IndexOf(":TRIGger:MODE SINGle");
        Assert.Equal(
            [":WAVeform:STARt 0", ":WAVeform:POINt 50000", ":WAVeform:DATA?", ":WAVeform:STARt 50000", ":WAVeform:POINt 50000", ":WAVeform:DATA?"],
            scope.Sent.Skip(armed).SkipWhile(sent => sent != ":WAVeform:PREamble?").Skip(1).Take(6));

        Assert.Equal(SimulatedScope.LowVolts, trace.VoltsOf(trace.Codes[0]), 6);
        Assert.Equal(SimulatedScope.HighVolts, trace.VoltsOf(trace.Codes[50]), 6);
        Assert.Equal(5e-5, trace.SecondsAt(trace.Count) - trace.SecondsAt(0), 9);
        int edge = Enumerable.Range(1, trace.Count - 1).First(i => trace.SecondsAt(i) >= 0);
        Assert.True(trace.VoltsOf(trace.Codes[edge - 1]) < 0.75 && trace.VoltsOf(trace.Codes[edge]) > 0.75);

        // As the live screen had it: thinned, from the first point, every point it has; running again in its automatic mode, at
        // the depth it was found with.
        Assert.Equal("72", scope.State[":WAVeform:INTerval?"]);
        Assert.Equal("0", scope.State[":WAVeform:STARt?"]);
        Assert.Equal("0", scope.State[":WAVeform:POINt?"]);
        Assert.Equal("20M", scope.State[":ACQuire:MDEPth?"]);
        Assert.Equal("AUTO", scope.State[":TRIGger:MODE?"]);
        Assert.True(scope.Running);
    }

    [Fact]
    public async Task A_part_round_the_trigger_is_read_from_its_first_point()
    {
        var scope = new SimulatedSiglent();

        DeepTrace trace = await Capture(scope, 200_000, 20_000);

        Assert.Equal(20_000, trace.Count);
        Assert.Contains(":WAVeform:STARt 40000", scope.Sent);
        Assert.Contains(":WAVeform:POINt 20000", scope.Sent);
    }

    // The forced acquisition is a trigger mode of its own: the mode found goes back after it.
    [Fact]
    public async Task A_pin_that_never_triggers_has_its_trigger_forced_and_the_mode_put_back()
    {
        var scope = new SimulatedSiglent { NeverTriggers = true };
        await scope.SendAsync(":TRIGger:MODE NORMal", CancellationToken.None);

        DeepTrace trace = await Capture(scope, 200_000, null);

        Assert.Equal(100_000, trace.Count);
        Assert.Single(scope.Sent, sent => sent == ":TRIGger:MODE FTRIG");
        Assert.Equal("NORMal", scope.State[":TRIGger:MODE?"]);
        Assert.True(scope.Running);
    }

    [Fact]
    public async Task Try_it_on_the_scale_reads_the_descriptor_and_on_the_points_counts_them()
    {
        var scope = new SimulatedSiglent();
        scope.State[":WAVeform:SOURce?"] = "C1";

        ScopeTrialOutcome scale = await DeepValueTrial.TryAsync(scope, SimulatedSiglent.Model, ScopeModelFields.FamilyKey, CancellationToken.None);
        ScopeTrialOutcome points = await ScopeCommandTrial.TryAsync(
            scope, SimulatedSiglent.Model, ScopeCommand.QueryWaveformData, _ => { }, CancellationToken.None);

        Assert.True(scale.Worked, scale.Reply);
        Assert.True(points.Worked, points.Reply);
        Assert.Equal("100,000 points came back.", points.Reply);
    }

    [Fact]
    public void The_family_is_found_by_its_name()
    {
        Assert.Same(Family, WaveformFamilies.Of(SiglentFamily.FamilyName));
        Assert.Equal(1, WaveformFamilies.BytesPerPointOf(SiglentFamily.FamilyName));
        Assert.True(Family.SweepSetsRunning);
    }
}
