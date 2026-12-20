using System.Buffers.Binary;
using System.Globalization;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// ROHDE & SCHWARZ'S MXO 4 READ AS ITS USER MANUAL SAYS (RohdeSchwarzMxoFamily) - nobody here has one, so what is held is what the
// manual says, against a simulated scope typed from it (SimulatedRohdeSchwarzMxo): its points, which come as volts, turned into the
// 8-bit codes CRT keeps and back into the same volts; its record kept short while the live screen is read, and set back; a part of
// its memory asked for with the question; "Test deep capture" passed on it with the family's own commands; and everything put
// back as it was found.
// ###########################################################################################
public sealed class RohdeSchwarzMxoFamilyTests
{
    private static readonly RohdeSchwarzMxoFamily Family = RohdeSchwarzMxoFamily.Instance;

    private static Task NoPause(TimeSpan pause, CancellationToken cancellationToken) => Task.CompletedTask;

    // The manual's own example of a single acquisition: 16, 48, 112, 96 - and what the trigger mode makes of waiting.
    [Theory]
    [InlineData("16;NORM", "RUN")]
    [InlineData("48;NORM", "WAIT")]
    [InlineData("48;AUTO", "AUTO")]
    [InlineData("48;FRE", "AUTO")]
    [InlineData("112;NORM", "TD")]
    [InlineData("96;NORM", "STOP")]
    [InlineData("0;AUTO", "STOP")]
    [InlineData("48", "WAIT")]
    public void The_trigger_status_is_read_off_the_operation_registers_bits_and_the_mode(string answer, string status)
    {
        Assert.Equal(status, Family.Read(ScopeCommand.QueryActiveTrigger, answer));
    }

    [Theory]
    [InlineData(ScopeCommand.QueryTriggerMode, "WIDT", "PULS")]
    [InlineData(ScopeCommand.QueryTriggerMode, "GLIT", "GLIT")]
    [InlineData(ScopeCommand.QueryEdgeTriggerSource, "C1", "CHAN1")]
    [InlineData(ScopeCommand.QueryPulseTriggerSource, "C2", "CHAN2")]
    [InlineData(ScopeCommand.QueryEdgeTriggerSource, "EXT", "EXT")]
    [InlineData(ScopeCommand.QueryPulseTrigger, "POS;LONG", "PGR")]
    [InlineData(ScopeCommand.QueryPulseTrigger, "NEG;SHOR", "NLES")]
    [InlineData(ScopeCommand.QueryChannelCoupling, "DCL", "DC")]
    [InlineData(ScopeCommand.QueryChannelCoupling, "AC", "AC")]
    [InlineData(ScopeCommand.QueryMemoryDepth, "AUTO;10000000", "AUTO")]
    [InlineData(ScopeCommand.QueryMemoryDepth, "MAN;100000", "100000")]
    [InlineData(ScopeCommand.QueryChannelOffset, "3.04;0.04;1", "-3")]
    public void An_answer_is_read_as_crt_means_it(ScopeCommand query, string answer, string read)
    {
        Assert.Equal(read, Family.Read(query, answer));
    }

    // "ACQuire:POINts <n>" has an effect only in the manual mode - so a number switches to it first, and "AUTO" back.
    [Fact]
    public void A_depth_is_written_as_the_manual_mode_and_a_number_or_as_the_automatic_mode()
    {
        Assert.Equal(
            "ACQuire:POINts:MODE MANual;:ACQuire:POINts 100000", SimulatedRohdeSchwarzMxo.Commands.Fill(ScopeCommand.SetMemoryDepth, "100000"));
        Assert.Equal("ACQuire:POINts:MODE AUTO", SimulatedRohdeSchwarzMxo.Commands.Fill(ScopeCommand.SetMemoryDepth, "AUTO"));
    }

    // The manual's example header: 1000 points from -100 ns to 99.8 ns are 200 ps apart.
    [Fact]
    public void The_header_and_the_channels_settings_are_one_scale()
    {
        (string preamble, RohdeSchwarzMxoFamily.VoltsScale volts) =
            RohdeSchwarzMxoFamily.ScaleOf("-1E-07,9.980000000000001E-08,1000,1", "0.5", "-1.5")!.Value;
        WaveformPreamble scale = WaveformPreamble.TryParse(preamble)!;

        Assert.Equal(1000, scale.Points);
        Assert.Equal(2e-10, scale.XIncrement, 15);
        Assert.Equal(-1e-7, scale.SecondsAt(0), 15);
        Assert.Equal(9.98e-8, scale.SecondsAt(999), 12);

        // 25 codes a division: 0.02 V a code at 0.5 V a division, the middle of the screen - 1.5 V - at code 128.
        Assert.Equal(0.02, volts.VoltsACode, 12);
        Assert.Equal(1.5, volts.MiddleVolts, 12);
        Assert.Equal([1.5, 1.52, 0], scale.VoltsOf([128, 129, 53]).Select(value => Math.Round(value, 9)));
    }

    [Theory]
    [InlineData("-1E-07,9.98E-08,1000,2", "0.5", "0")]
    [InlineData("-1E-07,9.98E-08,1000", "0.5", "0")]
    [InlineData("-1E-07,9.98E-08,1000,1", "0", "0")]
    [InlineData("-1E-07,9.98E-08,1000,1", "0.5", "")]
    public void Anything_else_is_no_scale(string header, string voltsDivision, string offset)
    {
        Assert.Null(RohdeSchwarzMxoFamily.ScaleOf(header, voltsDivision, offset));
    }

    // Volts into codes and back: within half a code's worth, and cut off past the screen's edges - never wrapped round.
    [Fact]
    public void Volts_become_codes_that_read_back_as_the_same_volts()
    {
        var scale = new RohdeSchwarzMxoFamily.VoltsScale(0.04, 3);
        float[] volts = [0f, 5f, 3f, 3.019f, 100f, -100f, float.NaN];
        var bytes = new byte[volts.Length * 4];
        for (int i = 0; i < volts.Length; i++)
        {
            BinaryPrimitives.WriteSingleLittleEndian(bytes.AsSpan(i * 4, 4), volts[i]);
        }

        byte[] codes = RohdeSchwarzMxoFamily.CodesOf(bytes, scale);

        Assert.Equal([53, 178, 128, 128, 255, 0, 128], codes.Select(code => (int)code));
    }

    [Fact]
    public void A_model_filled_with_the_familys_commands_lacks_nothing_a_deep_capture_needs()
    {
        Assert.Null(DeepCaptureCommands.Problem(SimulatedRohdeSchwarzMxo.Commands));
        Assert.False(SimulatedRohdeSchwarzMxo.Commands.Has(ScopeCommand.SetWaveformStart));
        Assert.NotNull(ScopeModelFields.DeepMemoryOf(OscilloscopeEntry.From(SimulatedRohdeSchwarzMxo.Model), new DeepCaptureMeasured(10, 4e6), out _));
    }

    private static TestStep Step(DeepTestResult result, string name) => result.Steps.Single(step => step.Name == name);

    [Fact]
    public async Task Test_deep_capture_passes_on_a_scope_answering_as_the_manual_says_and_leaves_it_as_found()
    {
        var scope = new SimulatedRohdeSchwarzMxo();
        var before = new Dictionary<string, string>(scope.State);

        DeepTestResult result = await new DeepCaptureTest(scope, OscilloscopeEntry.From(SimulatedRohdeSchwarzMxo.Model), () => scope.Now, NoPause)
            .RunAsync(_ => { }, CancellationToken.None);

        Assert.True(result.Passed, string.Join(Environment.NewLine, result.Steps));
        Assert.Equal("10,000 points at 1V/div and 5us/div.", Step(result, DeepCaptureTest.PointsStep).Detail);
        Assert.Equal("25 codes a division; 10 divisions across.", Step(result, DeepCaptureTest.ScaleStep).Detail);
        Assert.Equal("100,000 points read from a memory of 100k points.", Step(result, DeepCaptureTest.CaptureStep).Detail);
        Assert.Equal(10, result.Measured!.ScreenDivisions);

        // Four bytes a point at 4 MB/s of its clock.
        Assert.Equal(4_000_000, result.Measured.ReadBytesPerSecond, 3);
        Assert.Empty(result.ProblemKeys);
        Assert.True(scope.Running);
        Assert.Equal(before, scope.State);
    }

    private static async Task<(VirtualScopeReader Reader, VirtualScopeFrame Frame, IReadOnlyList<ScopeSetting> Back)> Frame(SimulatedRohdeSchwarzMxo scope)
    {
        var reader = new VirtualScopeReader(scope, SimulatedRohdeSchwarzMxo.Commands);
        IReadOnlyList<ScopeSetting> back = await reader.PrepareAsync(CancellationToken.None);
        return (reader, await reader.ReadFrameAsync(readSettings: true, CancellationToken.None), back);
    }

    // The record is all the screen's points there are: kept short while the live screen is read, and set back after.
    [Fact]
    public async Task The_live_screen_reads_a_short_record_in_volts_and_puts_the_automatic_record_back()
    {
        var scope = new SimulatedRohdeSchwarzMxo();

        (_, VirtualScopeFrame frame, IReadOnlyList<ScopeSetting> back) = await Frame(scope);
        VirtualScopeChannel channel = Assert.Single(frame.Channels);

        Assert.Equal(RohdeSchwarzMxoFamily.ScreenPoints, channel.Codes.Length);
        Assert.Equal("MAN", scope.State["ACQuire:POINts:MODE?"]);
        Assert.Equal(SimulatedScope.LowVolts, channel.Volts[0], 6);
        Assert.Equal(SimulatedScope.HighVolts, channel.Volts[50], 6);
        Assert.Equal(-3, channel.Settings.Offset, 9);
        Assert.Equal("DC", channel.Settings.Coupling);
        Assert.Equal("CHAN1", frame.Settings.TriggerSource);
        Assert.Equal("TD", frame.Settings.TriggerStatus);
        Assert.Equal(-2.5e-5, channel.Settings.Preamble.SecondsAt(0), 12);

        await ScopePutBack.QuietlyAsync(scope, SimulatedRohdeSchwarzMxo.Commands, back);

        Assert.Equal("AUTO", scope.State["ACQuire:POINts:MODE?"]);
        Assert.Equal("ASC,0", scope.State["FORMat:DATA?"]);
    }

    // The volts a division changed on the scope between two readings of its settings: the points are still turned into codes by
    // the scale CRT holds, so what is drawn is the volts they are.
    [Fact]
    public async Task Points_read_after_the_scale_changed_on_the_scope_still_read_as_their_volts()
    {
        var scope = new SimulatedRohdeSchwarzMxo();
        (VirtualScopeReader reader, _, _) = await Frame(scope);

        scope.State["CHANnel1:SCALe?"] = "2";
        VirtualScopeFrame frame = await reader.ReadFrameAsync(readSettings: false, CancellationToken.None);

        Assert.Equal(SimulatedScope.HighVolts, frame.Channels[0].Volts[50], 6);
    }

    [Fact]
    public async Task A_width_trigger_is_set_by_its_commands_on_channel_1()
    {
        var scope = new SimulatedRohdeSchwarzMxo();
        (VirtualScopeReader reader, _, _) = await Frame(scope);

        Assert.True(await reader.SetTriggerAsync(TriggerEdges.Rising, new PulseTrigger(false, true, 5e-6), 1.5, CancellationToken.None));

        Assert.Equal("WIDT", scope.State["TRIGger:EVENt1:TYPE?"]);
        Assert.Equal("NEG", scope.State["TRIGger:EVENt1:WIDTh:POLarity?"]);
        Assert.Equal("LONG", scope.State["TRIGger:EVENt1:WIDTh:RANGe?"]);
        Assert.Equal(5e-6, double.Parse(scope.State["TRIGger:EVENt1:WIDTh:WIDTh?"], CultureInfo.InvariantCulture), 12);
        Assert.Equal(1.5, double.Parse(scope.State["TRIGger:EVENt1:LEVel1?"], CultureInfo.InvariantCulture), 9);
        Assert.Equal("C1", scope.State["TRIGger:EVENt1:SOURce?"]);
    }

    private static async Task<(DeepTrace Trace, SimulatedRohdeSchwarzMxo Scope)> Capture(SimulatedRohdeSchwarzMxo scope, long depth, long? around)
    {
        (VirtualScopeReader reader, VirtualScopeFrame frame, _) = await Frame(scope);
        DeepTrace trace = await new DeepMemoryReader(scope, SimulatedRohdeSchwarzMxo.Profile, SimulatedRohdeSchwarzMxo.Commands, NoPause).CaptureAsync(
            depth, around, reader.Settings!, frame.Channels[0].Settings, _ => { }, CancellationToken.None);
        return (trace, scope);
    }

    [Fact]
    public async Task A_capture_reads_its_memory_in_parts_asked_for_with_the_question()
    {
        (DeepTrace trace, SimulatedRohdeSchwarzMxo scope) = await Capture(new SimulatedRohdeSchwarzMxo(), 100_000, null);

        Assert.Equal(100_000, trace.Count);
        Assert.Equal(
            ["CHANnel1:DATA:VALues? 0,50000", "CHANnel1:DATA:VALues? 50000,50000"],
            scope.Sent.Skip(scope.Sent.IndexOf("SINGle")).Where(sent => sent.StartsWith("CHANnel1:DATA:VALues?", StringComparison.Ordinal)));
        Assert.Equal(SimulatedScope.LowVolts, trace.VoltsOf(trace.Codes[0]), 6);
        Assert.Equal(SimulatedScope.HighVolts, trace.VoltsOf(trace.Codes[50]), 6);
        Assert.Equal(5e-5, trace.SecondsAt(trace.Count) - trace.SecondsAt(0), 9);
        int edge = Enumerable.Range(1, trace.Count - 1).First(i => trace.SecondsAt(i) >= 0);
        Assert.True(trace.VoltsOf(trace.Codes[edge - 1]) < 0.75 && trace.VoltsOf(trace.Codes[edge]) > 0.75);

        // Back to the live screen's short record, as the capture found it.
        Assert.Equal("MAN", scope.State["ACQuire:POINts:MODE?"]);
        Assert.Equal("10000", scope.State["ACQuire:POINts?"]);
        Assert.Equal("DISP", scope.State["EXPort:WAVeform:SCOPe?"]);
        Assert.True(scope.Running);
    }

    [Fact]
    public async Task A_part_round_the_trigger_is_asked_for_by_the_points_to_skip()
    {
        (DeepTrace trace, SimulatedRohdeSchwarzMxo scope) = await Capture(new SimulatedRohdeSchwarzMxo(), 200_000, 20_000);

        Assert.Equal(20_000, trace.Count);
        Assert.Contains("CHANnel1:DATA:VALues? 90000,20000", scope.Sent);
    }

    // In a round the live screen is read between two captures: each capture sets its depth, and the short record comes back after it.
    [Fact]
    public async Task A_round_sets_the_depth_for_every_capture_and_the_short_record_between_them()
    {
        var scope = new SimulatedRohdeSchwarzMxo();
        (VirtualScopeReader reader, VirtualScopeFrame frame, _) = await Frame(scope);
        var deep = new DeepMemoryReader(scope, SimulatedRohdeSchwarzMxo.Profile, SimulatedRohdeSchwarzMxo.Commands, NoPause);
        var run = new DeepMemoryRun();

        for (int pin = 0; pin < 2; pin++)
        {
            DeepTrace? trace = await deep.CaptureInRunAsync(
                run, 100_000, reader.Settings!, frame.Channels[0].Settings, _ => true, _ => { }, _ => { }, CancellationToken.None);

            Assert.Equal(100_000, trace!.Count);
            Assert.Equal("10000", scope.State["ACQuire:POINts?"]);
            Assert.True(scope.Running);
        }

        // The second command of a value is sent as it stands there, after its ";" - with the colon.
        Assert.Equal(2, scope.Sent.Count(sent => sent == ":ACQuire:POINts 100000"));

        await deep.EndRunAsync(run);

        Assert.Equal("10000", scope.State["ACQuire:POINts?"]);
    }

    [Fact]
    public async Task A_pin_that_never_triggers_has_its_trigger_forced()
    {
        var scope = new SimulatedRohdeSchwarzMxo { NeverTriggers = true };
        scope.State["TRIGger:MODE?"] = "NORM";

        (DeepTrace trace, _) = await Capture(scope, 100_000, null);

        Assert.Equal(100_000, trace.Count);
        Assert.Single(scope.Sent, sent => sent == "TRIGger:FORCe");
    }

    [Fact]
    public async Task Try_it_on_the_points_asks_the_scale_first_and_counts_them()
    {
        var scope = new SimulatedRohdeSchwarzMxo();
        scope.State["FORMat:DATA?"] = "REAL,32";

        ScopeTrialOutcome outcome = await ScopeCommandTrial.TryAsync(
            scope, SimulatedRohdeSchwarzMxo.Model, ScopeCommand.QueryWaveformData, _ => { }, CancellationToken.None);

        Assert.True(outcome.Worked, outcome.Reply);
        Assert.Equal("20,000 points came back.", outcome.Reply);
    }

    [Fact]
    public void The_family_is_found_by_its_name()
    {
        Assert.Same(Family, WaveformFamilies.Of(RohdeSchwarzMxoFamily.FamilyName));
        Assert.Equal(4, WaveformFamilies.BytesPerPointOf(RohdeSchwarzMxoFamily.FamilyName));
    }
}
