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
    [InlineData(2047, -2048, 30)]
    [InlineData(32767, -32768, 30)]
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

    // CRT 4.0's Siglent models stop, arm and run by the older series' commands, where "run" names the automatic mode - and so does a
    // copy of the user's own made from one: a scope found in its normal mode is still in it afterwards.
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

        public Task<byte[]> QueryBinaryBlockAsync(string commandText, Func<int, long> bytesOf, CancellationToken cancellationToken) =>
            scope.QueryBinaryBlockAsync(commandText, bytesOf, cancellationToken);
    }

    // ###########################################################################################
    // *** "RUN" LEAVES THE SINGLE MODE (code review, 2026-12-23). *** A single acquisition is a trigger mode on these scopes, and ":TRIGger:RUN"
    // runs in the mode there is: "Run" after "Single" armed one more acquisition and stopped.
    // ###########################################################################################
    [Fact]
    public async Task Run_after_a_single_acquisition_runs_on()
    {
        var scope = new SimulatedSiglent();

        await scope.SendAsync(SimulatedSiglent.Commands[ScopeCommand.Single], CancellationToken.None);
        Assert.False(scope.Running);
        await scope.SendAsync(SimulatedSiglent.Commands[ScopeCommand.Run], CancellationToken.None);

        Assert.True(scope.Running);
        Assert.Equal("AUTO", scope.State[":TRIGger:MODE?"]);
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

    // A model of more than 8 bits, as its guide has it read: by words.
    private static MainDocument.OscilloscopeRow InWords => OscilloscopeModelRules.With(
        SimulatedSiglent.Model, copy => copy.WaveformAsBytes = ":WAVeform:WIDTh WORD");

    // ###########################################################################################
    // *** MORE THAN 8 BITS, TWO BYTES A POINT (second opinion on the commands, 2026-12-23). *** "When ... the ADC bit is more than 8bit, it
    // must to use the command to set to WORD before transferring waveform data" (EN11H p1031) - and CRT asked every Siglent for bytes
    // and read a byte a point. Words come low byte first, the converter's bits at their top (p1037), and are read by it - whichever
    // code the descriptor counts a division in, the converter's or the word's.
    // ###########################################################################################
    [Theory]
    [InlineData(12, 480)]
    [InlineData(12, 7680)]
    [InlineData(10, 480)]
    public async Task Points_of_two_bytes_are_read_in_volts_on_the_live_screen_and_from_the_memory(int bits, double codesPerDivision)
    {
        var scope = new SimulatedSiglent { AdcBits = bits, DescriptorCodesPerDivision = codesPerDivision };
        ScopeCommands commands = ScopeCommands.Of(InWords);
        var reader = new VirtualScopeReader(scope, commands);
        await reader.PrepareAsync(CancellationToken.None);

        VirtualScopeFrame frame = await reader.ReadFrameAsync(readSettings: true, CancellationToken.None);
        VirtualScopeChannel channel = Assert.Single(frame.Channels);

        Assert.Equal(1_389, channel.Codes.Length);
        Assert.Equal(SimulatedScope.LowVolts, channel.Volts[0], 6);
        Assert.Equal(SimulatedScope.HighVolts, channel.Volts[1], 6);

        DeepTrace trace = await new DeepMemoryReader(scope, SimulatedSiglent.Profile, commands, NoPause).CaptureAsync(
            200_000, null, reader.Settings!, channel.Settings, _ => { }, CancellationToken.None);

        Assert.Equal(100_000, trace.Count);
        Assert.Equal(SimulatedScope.LowVolts, trace.VoltsOf(trace.Codes[0]), 6);
        Assert.Equal(SimulatedScope.HighVolts, trace.VoltsOf(trace.Codes[50]), 6);
    }

    // ###########################################################################################
    // *** WORDS AS SOME SIGLENTS SEND THEM (code review, 2026-12-23) ***: under a length that counts points and not bytes (the SDS7000A, and a
    // few firmwares of the SDS2000X HD and the SDS2000X Plus - an 8-bit one, asked for words too), with the high byte first, as another
    // program may have left it, and from the first firmware, whose descriptor has the ends of its code where the codes a division
    // now stand. Each read in volts, on the live screen and from the memory, a block after the other.
    // ###########################################################################################
    [Theory]
    [InlineData(12, 480, 0, true, "LSB")]
    [InlineData(8, 30, 0, true, "LSB")]
    [InlineData(8, 30, 0, false, "LSB")]
    [InlineData(12, 480, 0, false, "MSB")]
    [InlineData(12, 480, 0, true, "MSB")]
    [InlineData(8, 32767, -32768, false, "LSB")]
    public async Task Words_are_read_in_volts_however_they_are_announced_ordered_and_described(
        int bits, double codesPerDivision, double after, bool announcesPoints, string order)
    {
        var scope = new SimulatedSiglent
        {
            AdcBits = bits,
            DescriptorCodesPerDivision = codesPerDivision,
            DescriptorAfterCodesPerDivision = after,
            AnnouncesPoints = announcesPoints,
        };
        scope.State[":WAVeform:BYTeorder?"] = order;

        await AssertVolts(scope);
        Assert.Equal(order, scope.State[":WAVeform:BYTeorder?"]);
    }

    private static async Task<(VirtualScopeFrame Frame, DeepTrace Trace)> AssertVolts(SimulatedSiglent scope)
    {
        ScopeCommands commands = ScopeCommands.Of(InWords);
        var reader = new VirtualScopeReader(scope, commands);
        await reader.PrepareAsync(CancellationToken.None);

        VirtualScopeFrame frame = await reader.ReadFrameAsync(readSettings: true, CancellationToken.None);
        VirtualScopeChannel channel = Assert.Single(frame.Channels);

        Assert.Equal(1_389, channel.Codes.Length);
        Assert.Equal(SimulatedScope.LowVolts, channel.Volts[0], 6);
        Assert.Equal(SimulatedScope.HighVolts, channel.Volts[1], 6);

        DeepTrace trace = await new DeepMemoryReader(scope, SimulatedSiglent.Profile, commands, NoPause).CaptureAsync(
            200_000, null, reader.Settings!, channel.Settings, _ => { }, CancellationToken.None);

        Assert.Equal(100_000, trace.Count);
        Assert.Equal(SimulatedScope.LowVolts, trace.VoltsOf(trace.Codes[0]), 6);
        Assert.Equal(SimulatedScope.HighVolts, trace.VoltsOf(trace.Codes[50]), 6);
        return (frame, trace);
    }

    // ###########################################################################################
    // *** A CODE FINER THAN THE WORD'S TOP BYTE (code review, 2026-12-23). *** An SDS6000A has 10.6 of a byte's codes a division: read by the
    // top byte alone, 1 V a division came in steps of 94 mV, though the word held it 16 times finer. Read at 25 a division.
    // ###########################################################################################
    [Fact]
    public async Task Words_of_few_codes_a_division_are_read_finer_than_their_top_byte()
    {
        var scope = new SimulatedSiglent { AdcBits = 12, ByteCodesPerDivision = 10.625, DescriptorCodesPerDivision = 170 };

        (VirtualScopeFrame frame, DeepTrace trace) = await AssertVolts(scope);

        Assert.Equal(1.0 / 25, frame.Channels[0].Settings.Preamble.YIncrement, 9);
        Assert.Equal(1.0 / 25, trace.Preamble.YIncrement, 9);
        Assert.True(DeepCaptureTest.CheckScale(frame, frame.Channels[0], Family.CodesPerDivision).Right);
    }

    // ###########################################################################################
    // *** HOW MANY POINTS ANOTHER PROGRAM ASKED FOR IS NOT WHAT CRT ASKS FOR (code review, 2026-12-23). *** ":WAVeform:POINt" stays as it was set:
    // left at 1,000 the live screen's first block was shorter than its scale said - its length then took for the bytes of half as many
    // points, and the connection was lost. 0 is all of them, as the guide's own programs send it - and it goes back as it was found.
    // ###########################################################################################
    [Theory]
    [InlineData(8, 30, false, ":WAVeform:WIDTh BYTE")]
    [InlineData(12, 480, false, ":WAVeform:WIDTh WORD")]
    [InlineData(12, 480, true, ":WAVeform:WIDTh WORD")]
    public async Task A_number_of_points_left_by_another_program_does_not_cut_the_screen_and_goes_back(
        int bits, double codesPerDivision, bool announcesPoints, string asBytes)
    {
        var scope = new SimulatedSiglent { AdcBits = bits, DescriptorCodesPerDivision = codesPerDivision, AnnouncesPoints = announcesPoints };
        scope.State[":WAVeform:POINt?"] = "1000";
        scope.State[":WAVeform:STARt?"] = "250";
        var before = new Dictionary<string, string>(scope.State);
        ScopeCommands commands = ScopeCommands.Of(OscilloscopeModelRules.With(SimulatedSiglent.Model, copy => copy.WaveformAsBytes = asBytes));
        var reader = new VirtualScopeReader(scope, commands);

        IReadOnlyList<ScopeSetting> back = await reader.PrepareAsync(CancellationToken.None);
        VirtualScopeFrame frame = await reader.ReadFrameAsync(readSettings: true, CancellationToken.None);

        Assert.Equal(1_389, frame.Channels[0].Codes.Length);
        Assert.Equal(10, DeepCaptureTest.DivisionsAcross(frame, frame.Channels[0]), 1);

        DeepTrace trace = await new DeepMemoryReader(scope, SimulatedSiglent.Profile, commands, NoPause).CaptureAsync(
            200_000, null, reader.Settings!, frame.Channels[0].Settings, _ => { }, CancellationToken.None);
        Assert.Equal(100_000, trace.Count);

        await ScopePutBack.QuietlyAsync(scope, commands, back);
        Assert.Equal(before, scope.State);
    }

    // What a block announces is told by the points asked for - and, once told, holds for a block that is another length.
    [Fact]
    public void Whether_a_length_counts_points_or_bytes_is_told_by_the_points_asked_for()
    {
        var bytes = new SiglentFamily.PointsToCome();
        Assert.Equal(2_000, bytes.BytesOf(2_000, 1_000));
        Assert.Equal(1_000, bytes.BytesOf(1_000, 1_000));

        var points = new SiglentFamily.PointsToCome();
        Assert.Equal(2_000, points.BytesOf(1_000, 1_000));
        Assert.Equal(1_200, points.BytesOf(600, 1_000));

        // An odd number is no number of words' bytes, and with nothing asked for a length is taken for what it should be.
        Assert.Equal(1_998, new SiglentFamily.PointsToCome().BytesOf(999, 2_000));
        Assert.Equal(1_000, new SiglentFamily.PointsToCome().BytesOf(1_000, 0));
    }

    // An empty "Waveform as bytes" is filled in for every series, those over 8 bits too - which send no bytes at all.
    [Theory]
    [InlineData(8, 30)]
    [InlineData(12, 480)]
    public async Task The_familys_own_waveform_as_bytes_reads_a_scope_of_any_width(int bits, double codesPerDivision)
    {
        MainDocument.OscilloscopeRow model = Family.Filled(OscilloscopeModelRules.With(SimulatedSiglent.Model, copy => copy.WaveformAsBytes = string.Empty));
        var scope = new SimulatedSiglent { AdcBits = bits, DescriptorCodesPerDivision = codesPerDivision };

        DeepTestResult result = await Test(scope, model);

        Assert.True(result.Passed, string.Join(Environment.NewLine, result.Steps));
    }

    // "Waveform from the memory" starts at the record's first point, and so moves the first point somebody had set.
    [Theory]
    [InlineData(ScopeCommand.WaveformFromMemory)]
    [InlineData(ScopeCommand.WaveformFromScreen)]
    public async Task Try_it_on_what_the_waveform_reader_sends_puts_its_first_point_back_too(ScopeCommand command)
    {
        var scope = new SimulatedSiglent();
        scope.State[":WAVeform:STARt?"] = "500";
        scope.State[":WAVeform:INTerval?"] = "4";
        var before = new Dictionary<string, string>(scope.State);

        ScopeTrialOutcome outcome = await ScopeCommandTrial.TryAsync(scope, SimulatedSiglent.Model, command, _ => { }, CancellationToken.None);

        Assert.True(outcome.Worked, outcome.Reply);
        Assert.Contains(":WAVeform:STARt 0", scope.Sent);
        Assert.Contains("with :WAVeform:STARt 500", outcome.Reply, StringComparison.Ordinal);
        Assert.Equal(before, scope.State);
    }

    [Fact]
    public async Task Test_deep_capture_passes_on_a_scope_of_12_bits_and_its_width_goes_back_as_found()
    {
        var scope = new SimulatedSiglent { AdcBits = 12, DescriptorCodesPerDivision = 480 };
        var before = new Dictionary<string, string>(scope.State);

        DeepTestResult result = await Test(scope, InWords);

        Assert.True(result.Passed, string.Join(Environment.NewLine, result.Steps));
        Assert.Equal("1,389 points at 1V/div and 5us/div.", Step(result, DeepCaptureTest.PointsStep).Detail);
        Assert.Equal("100,000 points read from a memory of 200k points.", Step(result, DeepCaptureTest.CaptureStep).Detail);
        Assert.Equal("BYTE", before[":WAVeform:WIDTh?"]);
        Assert.Equal(before, scope.State);
    }

    // How many bytes a point is, is the scope's to say - "Try it" sends the points' question alone, whatever width the scope stands in.
    [Fact]
    public async Task Try_it_on_the_points_counts_points_and_not_bytes_on_a_scope_of_12_bits()
    {
        var scope = new SimulatedSiglent { AdcBits = 12, DescriptorCodesPerDivision = 480 };
        scope.State[":WAVeform:SOURce?"] = "C1";
        scope.State[":WAVeform:WIDTh?"] = "WORD";

        ScopeTrialOutcome points = await ScopeCommandTrial.TryAsync(scope, InWords, ScopeCommand.QueryWaveformData, _ => { }, CancellationToken.None);

        Assert.True(points.Worked, points.Reply);
        Assert.Equal("100,000 points came back.", points.Reply);
    }

    // A word is taken to the nearest byte, and the converter's ends stay the byte's - which a screen cut off is told by.
    [Fact]
    public void A_word_is_read_as_the_nearest_byte_and_its_ends_as_the_ends()
    {
        byte[] words = [0xF0, 0x7F, 0x00, 0x80, 0x00, 0x00, 0x70, 0x00, 0x80, 0x00, 0x90, 0xFF, 0x70, 0xFF];

        Assert.Equal([255, 0, 128, 128, 129, 128, 127], Siglent.UnsignedOfWords(words)!);
        Assert.Null(Siglent.UnsignedOfWords([0x00, 0x10, 0x20]));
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
