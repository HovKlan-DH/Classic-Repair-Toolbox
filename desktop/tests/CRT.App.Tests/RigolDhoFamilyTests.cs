using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// RIGOL'S DHO AND MHO SERIES READ AS THEIR PROGRAMMING GUIDES SAY, AND AS A DHO814 WAS MEASURED TO ANSWER (RigolDhoFamily; second opinion
// on the commands, 2026-12-23) - nobody here has one, so what is held is that, against a simulated scope typed from both
// (SimulatedRigolDho). Read as the DS series until then: its depth was put back in the very spelling it answers, which it refuses -
// so "Test deep capture" could not pass, and a deep capture was never offered - and its memory's scale, asked before the read range
// was set, could count the screen's 1,000 points for the whole memory.
// ###########################################################################################
public sealed class RigolDhoFamilyTests
{
    private static readonly RigolDhoFamily Family = RigolDhoFamily.Instance;

    private static Task NoPause(TimeSpan pause, CancellationToken cancellationToken) => Task.CompletedTask;

    [Theory]
    [InlineData("1.0000E+05", "100000")]
    [InlineData("1.000E+6", "1000000")]
    [InlineData("6.2500E+05", "625000")]
    [InlineData("10000", "10000")]
    [InlineData("AUTO", "AUTO")]
    [InlineData("", "")]
    public void The_depths_scientific_notation_is_read_as_plain_digits(string answer, string read)
    {
        Assert.Equal(read, Family.Read(ScopeCommand.QueryMemoryDepth, answer));
    }

    // ###########################################################################################
    // Set: plain digits, whatever the depth - one somebody typed that no guide lists too (code review, 2026-12-23: it was sent as "AUTO", and
    // said to be a depth the scope did not keep). PUT BACK: one on no list, the guides' or the model's own, is what it picked by
    // itself, and "AUTO" is what puts it back.
    // ###########################################################################################
    [Theory]
    [InlineData("100000", "100000", "100000")]
    [InlineData("1.0000E+05", "100000", "100000")]
    [InlineData("500000000", "500000000", "500000000")]
    [InlineData("2000000", "2000000", "2000000")]
    [InlineData("625000", "625000", "AUTO")]
    [InlineData("AUTO", "AUTO", "AUTO")]
    public void A_depth_is_set_in_digits_and_one_of_no_list_put_back_as_automatic(string value, string set, string putBack)
    {
        ScopeCommands commands = ScopeCommands.Of(OscilloscopeModelRules.With(SimulatedRigolDho.Model, copy => copy.MemoryDepths = "100k,2M"));

        Assert.Equal(":ACQuire:MDEPth " + set, commands.Fill(ScopeCommand.SetMemoryDepth, value));
        Assert.Equal(
            ":ACQuire:MDEPth " + putBack, commands.Setting(ScopeCommand.SetMemoryDepth, ScopeCommand.QueryMemoryDepth, value).Command);
    }

    // A depth of no guide's list that the scope has: "Test deep capture" sets it, captures at it - and leaves a scope found at it there.
    [Theory]
    [InlineData(10_000L)]
    [InlineData(500_000L)]
    public async Task A_depth_typed_that_no_guide_lists_is_taken_and_goes_back(long found)
    {
        var scope = new SimulatedRigolDho { DepthSet = found, Depths = [10_000, 500_000, 1_000_000] };
        MainDocument.OscilloscopeRow model = OscilloscopeModelRules.With(SimulatedRigolDho.Model, copy => copy.MemoryDepths = "10k,500k,1M");

        DeepTestResult result = await new DeepCaptureTest(scope, OscilloscopeEntry.From(model), () => scope.Now, NoPause)
            .RunAsync(_ => { }, CancellationToken.None);

        Assert.True(result.Passed, string.Join(Environment.NewLine, result.Steps));
        Assert.Equal("100,000 points read from a memory of 500k points.", Step(result, DeepCaptureTest.CaptureStep).Detail);
        Assert.Equal(found, scope.DepthSet);
    }

    // "Try it" on "Set memory depth" sets the one it has: its own list's by its digits, what it picked by itself as that.
    [Theory]
    [InlineData(500_000L, ":ACQuire:MDEPth 500000")]
    [InlineData(null, ":ACQuire:MDEPth AUTO")]
    public async Task Try_it_on_the_depth_leaves_the_one_it_has(long? found, string sent)
    {
        var scope = new SimulatedRigolDho { DepthSet = found, Depths = [10_000, 500_000, 1_000_000] };
        MainDocument.OscilloscopeRow model = OscilloscopeModelRules.With(SimulatedRigolDho.Model, copy => copy.MemoryDepths = "10k,500k,1M");

        ScopeTrialOutcome outcome = await ScopeCommandTrial.TryAsync(scope, model, ScopeCommand.SetMemoryDepth, _ => { }, CancellationToken.None);

        Assert.True(outcome.Worked, outcome.Reply);
        Assert.Contains(sent, scope.Sent);
        Assert.Equal(found, scope.DepthSet);
    }

    [Fact]
    public void Everything_else_is_read_and_written_as_the_ds_series()
    {
        Assert.Equal("TD", Family.Read(ScopeCommand.QueryActiveTrigger, "TD\n"));
        Assert.Equal("1.000000E+00", Family.Read(ScopeCommand.QueryVoltsDiv, "1.000000E+00"));
        Assert.Equal("0.5", Family.Write(ScopeCommand.SetVoltsDiv, "0.5"));
        Assert.Equal(RigolDsFamily.Instance.CodesPerDivision, Family.CodesPerDivision);
    }

    [Fact]
    public void A_model_filled_with_the_familys_commands_lacks_nothing_a_deep_capture_needs_and_has_no_pulse_trigger()
    {
        Assert.Null(DeepCaptureCommands.Problem(SimulatedRigolDho.Commands));
        Assert.NotNull(ScopeModelFields.DeepMemoryOf(OscilloscopeEntry.From(SimulatedRigolDho.Model), new DeepCaptureMeasured(10, 2e6), out _));
        Assert.False(SimulatedRigolDho.Commands.Has(ScopeCommand.QueryPulseTrigger));
        Assert.False(SimulatedRigolDho.Commands.Has(ScopeCommand.TriggerHighPulseLonger));
        Assert.Same(Family, WaveformFamilies.Of("Rigol DHO"));
    }

    private static TestStep Step(DeepTestResult result, string name) => result.Steps.Single(step => step.Name == name);

    private static async Task<DeepTestResult> Test(SimulatedRigolDho scope) =>
        await new DeepCaptureTest(scope, OscilloscopeEntry.From(SimulatedRigolDho.Model), () => scope.Now, NoPause).RunAsync(_ => { }, CancellationToken.None);

    // Found at a depth of its own list, or on AUTO - which it never says: either way it is as it was afterwards.
    [Theory]
    [InlineData(10_000L)]
    [InlineData(null)]
    public async Task Test_deep_capture_passes_and_the_depth_goes_back_as_found(long? depthFound)
    {
        var scope = new SimulatedRigolDho { DepthSet = depthFound };
        var before = new Dictionary<string, string>(scope.State);

        DeepTestResult result = await Test(scope);

        Assert.True(result.Passed, string.Join(Environment.NewLine, result.Steps));
        Assert.Equal("Every depth set and read back: 1k, 10k, 100k, 1M.", Step(result, DeepCaptureTest.DepthsStep).Detail);
        Assert.Equal(depthFound, scope.DepthSet);
        Assert.True(scope.Running);
        Assert.Equal(before, scope.State);

        // What nothing tells is said: a depth on its list may have been its own pick, and is a fixed one now.
        Assert.Equal(
            "Every setting the test touched is as it was found. " + (depthFound is null
                ? "Its memory depth is on \"Auto\" again, which picks 62.5k points now."
                : "Its memory depth is 10k points again - if the scope was on \"Auto\", set it to \"Auto\" there: it answers the same either way."),
            Step(result, DeepCaptureTest.PutBackStep).Detail);
    }

    // The scale counts the read range, 1 to 1,000 as the capture begins: all of the memory is read all the same.
    [Fact]
    public async Task A_capture_reads_the_whole_memory_though_the_scale_counts_the_read_range()
    {
        var scope = new SimulatedRigolDho();
        var reader = new VirtualScopeReader(scope, SimulatedRigolDho.Commands);
        await reader.PrepareAsync(CancellationToken.None);
        VirtualScopeFrame frame = await reader.ReadFrameAsync(readSettings: true, CancellationToken.None);

        DeepTrace trace = await new DeepMemoryReader(scope, SimulatedRigolDho.Profile, SimulatedRigolDho.Commands, NoPause).CaptureAsync(
            1_000_000, null, reader.Settings!, frame.Channels[0].Settings, _ => { }, CancellationToken.None);

        Assert.Equal(1_000_000, trace.Count);
        Assert.Equal(SimulatedScope.LowVolts, trace.VoltsOf(trace.Codes[0]), 6);
        Assert.Equal(SimulatedScope.HighVolts, trace.VoltsOf(trace.Codes[50]), 6);
        Assert.Equal(10_000, scope.DepthSet);
        Assert.Equal("1000", scope.State[":WAVeform:STOP?"]);
        Assert.Equal("NORM", scope.State[":WAVeform:MODE?"]);
    }

    // ###########################################################################################
    // A DEPTH ANSWERED MAY BE THE SCOPE'S OWN PICK (code review, 2026-12-23). On "AUTO" it never says so, and picks another depth as its time
    // per division is turned: so the depth wanted is set though it is the one answered, and one that changed while it was the
    // scope's own is no depth that could not be put back - which CRT said in red, over a scope that was fine.
    // ###########################################################################################
    private static async Task<(DeepMemoryReader Reader, VirtualScopeReader Live, List<string> Said)> InARun(SimulatedRigolDho scope)
    {
        var live = new VirtualScopeReader(scope, SimulatedRigolDho.Commands);
        await live.PrepareAsync(CancellationToken.None);
        var said = new List<string>();
        return (new DeepMemoryReader(scope, SimulatedRigolDho.Profile, SimulatedRigolDho.Commands, NoPause, counter: null, said.Add), live, said);
    }

    private static async Task<DeepTrace> CaptureInRun(DeepMemoryReader reader, VirtualScopeReader live, DeepMemoryRun run, long depth)
    {
        VirtualScopeFrame frame = await live.ReadFrameAsync(readSettings: true, CancellationToken.None);
        return (await reader.CaptureInRunAsync(
            run, depth, live.Settings!, frame.Channels[0].Settings, _ => true, _ => { }, _ => { }, CancellationToken.None))!;
    }

    [Fact]
    public async Task A_depth_it_picked_by_itself_is_set_all_the_same_and_holds_at_another_time_per_division()
    {
        // 80 us a division: 1.25 GSa/s over ten of them are 1,000,000 points - the very depth a pin is captured with.
        var scope = new SimulatedRigolDho { DepthSet = null };
        scope.State[":TIMebase:SCALe?"] = "8.000000E-05";
        (DeepMemoryReader reader, VirtualScopeReader live, _) = await InARun(scope);
        var run = new DeepMemoryRun();

        DeepTrace first = await CaptureInRun(reader, live, run, 1_000_000);
        await scope.SendAsync(":TIMebase:SCALe 1.000000E-05", CancellationToken.None);
        DeepTrace second = await CaptureInRun(reader, live, run, 1_000_000);

        Assert.Equal(1_000_000, first.MemoryPoints);
        Assert.Equal(1_000_000, second.MemoryPoints);
    }

    [Fact]
    public async Task A_depth_that_followed_the_time_per_division_is_none_that_could_not_be_put_back()
    {
        using LoggedLines logged = LoggedLines.Watch();

        // 5 us a division picks 62,500 points, 10 us 125,000.
        var scope = new SimulatedRigolDho { DepthSet = null };
        (DeepMemoryReader reader, VirtualScopeReader live, List<string> said) = await InARun(scope);
        var run = new DeepMemoryRun();

        await CaptureInRun(reader, live, run, 100_000);
        Assert.Equal(100_000, scope.DepthSet);
        await scope.SendAsync(":TIMebase:SCALe 1.000000E-05", CancellationToken.None);
        await reader.EndRunAsync(run);

        Assert.Null(scope.DepthSet);
        Assert.Equal(125_000, scope.Depth);
        Assert.Equal("Put back as found. Its memory depth is on \"Auto\" again, which picks 125k points now.", said[^1]);
        Assert.Equal(0, logged.Count(LogCategory.CRIT, "memory depth"));
    }

    // ###########################################################################################
    // *** ON "AUTO" AGAIN IT MAY PICK THE VERY DEPTH OF THE CAPTURE (code review, 2026-12-23). *** Turned to another time per division between two
    // pins it can - and that was said, in red, to be a depth that could not be put back, over a scope that was fine.
    // ###########################################################################################
    [Fact]
    public async Task The_captures_depth_picked_by_itself_afterwards_is_no_error()
    {
        using LoggedLines logged = LoggedLines.Watch();

        // 5 us a division picks 62,500 points, 80 us the 1,000,000 a pin was captured with.
        var scope = new SimulatedRigolDho { DepthSet = null };
        (DeepMemoryReader reader, VirtualScopeReader live, List<string> said) = await InARun(scope);
        var run = new DeepMemoryRun();

        await CaptureInRun(reader, live, run, 1_000_000);
        await scope.SendAsync(":TIMebase:SCALe 8.000000E-05", CancellationToken.None);
        await reader.EndRunAsync(run);

        Assert.Null(scope.DepthSet);
        Assert.Equal(1_000_000, scope.Depth);
        Assert.Equal("Put back as found. Its memory depth is on \"Auto\" again, which picks 1M points now.", said[^1]);
        Assert.Equal(0, logged.Count(LogCategory.CRIT, "memory depth"));
    }

    // Found on "Auto" at a depth that is on its list - 80 us a division picks 1,000,000 points - it is left fixed there: nothing tells the
    // two apart, and "Put back as found" alone said that all was as it was.
    [Fact]
    public async Task A_depth_on_its_list_is_said_to_be_fixed_now_if_it_was_its_own_pick()
    {
        var scope = new SimulatedRigolDho { DepthSet = null };
        scope.State[":TIMebase:SCALe?"] = "8.000000E-05";
        (DeepMemoryReader reader, VirtualScopeReader live, List<string> said) = await InARun(scope);
        VirtualScopeFrame frame = await live.ReadFrameAsync(readSettings: true, CancellationToken.None);

        await reader.CaptureAsync(100_000, null, live.Settings!, frame.Channels[0].Settings, _ => { }, CancellationToken.None);

        Assert.Equal(1_000_000, scope.DepthSet);
        Assert.Equal(
            "Put back as found. Its memory depth is 1M points again - if the scope was on \"Auto\", set it to \"Auto\" there: it answers the same either way.",
            said[^1]);
    }

    // 5,000,000 points are a depth of the DHO1000's list and none of the MHO900's, which picks them by itself all the same.
    [Fact]
    public async Task A_depth_of_another_series_list_goes_back_as_automatic()
    {
        var scope = new SimulatedRigolDho { DepthSet = null, Depths = [1_000, 10_000, 100_000, 1_000_000, 10_000_000] };
        scope.State[":TIMebase:SCALe?"] = "4.000000E-04";
        Assert.Equal(5_000_000, scope.Depth);
        (DeepMemoryReader reader, VirtualScopeReader live, List<string> said) = await InARun(scope);
        VirtualScopeFrame frame = await live.ReadFrameAsync(readSettings: true, CancellationToken.None);

        await reader.CaptureAsync(100_000, null, live.Settings!, frame.Channels[0].Settings, _ => { }, CancellationToken.None);

        Assert.Contains(":ACQuire:MDEPth 5000000", scope.Sent);
        Assert.Null(scope.DepthSet);
        Assert.StartsWith("Put back as found. Its memory depth is 5M points again", said[^1], StringComparison.Ordinal);
    }

    // Found at a depth of its list and left at the capture's, it is not back; at any other it is on its own again. Found at one of no list
    // it was on "Auto", and is again - whatever that picks now.
    [Theory]
    [InlineData("625000", "1000000", "1000000", true)]
    [InlineData("625000", "1000000", "625000", true)]
    [InlineData("625000", "1000000", "1250000", true)]
    [InlineData("1000000", "100000", "1000000", true)]
    [InlineData("1000000", "100000", "100000", false)]
    public void A_depth_is_back_once_it_is_no_longer_the_captures(string found, string given, string now, bool isBack)
    {
        Assert.Equal(isBack, Family.IsDepthBack(found, given, now, []));
    }

    // Any other scope's is back only as it was found.
    [Theory]
    [InlineData("1400000", "1400000", true)]
    [InlineData("AUTO", "auto", true)]
    [InlineData("1400000", "14000000", false)]
    public void Another_makers_depth_is_back_only_as_it_was_found(string found, string now, bool isBack)
    {
        Assert.Equal(isBack, RigolDsFamily.Instance.IsDepthBack(found, "140000", now, []));
    }

    // ###########################################################################################
    // *** A DEPTH IT DID NOT TAKE IS READ WHOLE ALL THE SAME (code review, 2026-12-23). *** The range of the depth asked for lies past the memory
    // there is, and was refused: the screen's 1,000 points were read for all of it.
    // ###########################################################################################
    [Fact]
    public async Task A_memory_of_another_depth_than_was_asked_for_is_read_whole()
    {
        var scope = new SimulatedRigolDho { Depths = [10_000] };
        (DeepMemoryReader reader, VirtualScopeReader live, _) = await InARun(scope);
        VirtualScopeFrame frame = await live.ReadFrameAsync(readSettings: true, CancellationToken.None);

        DeepTrace trace = await reader.CaptureAsync(100_000, null, live.Settings!, frame.Channels[0].Settings, _ => { }, CancellationToken.None);

        Assert.Equal(10_000, trace.Count);
        Assert.Contains(":WAVeform:STOP 10000", scope.Sent);
    }

    // ###########################################################################################
    // *** THE SCREEN'S POINTS FOR THE MEMORY'S FAIL THE TEST (code review, 2026-12-23). *** Read as the DS series, these scopes' memory came back
    // with the screen's 1,000 points, and "Test deep capture" passed - as it would for a copy of a model with that command still in it.
    // ###########################################################################################
    [Fact]
    public async Task Test_deep_capture_fails_when_the_memory_comes_back_with_the_screens_points()
    {
        var scope = new SimulatedRigolDho();
        MainDocument.OscilloscopeRow model = OscilloscopeModelRules.With(SimulatedRigolDho.Model, copy => copy.WaveformFromMemory = ":WAVeform:MODE RAW");

        DeepTestResult result = await new DeepCaptureTest(scope, OscilloscopeEntry.From(model), () => scope.Now, NoPause)
            .RunAsync(_ => { }, CancellationToken.None);

        TestStep capture = Step(result, DeepCaptureTest.CaptureStep);
        Assert.Equal(TestOutcome.Failed, capture.Outcome);
        Assert.Equal(
            "The memory came back with 1,000 points, where it was set to 100k points: CRT read something else than the whole memory.", capture.Detail);
        Assert.Equal([ScopeModelFields.Of(ScopeCommand.WaveformFromMemory).Key], result.ProblemKeys);
        Assert.Null(result.Measured);
    }

    // "Try it" sends a range of its own with it: one somebody had set goes back as it was, not only the mode.
    [Fact]
    public async Task Try_it_on_waveform_from_the_memory_puts_a_read_range_back_as_found()
    {
        var scope = new SimulatedRigolDho();
        scope.State[":WAVeform:STARt?"] = "101";
        scope.State[":WAVeform:STOP?"] = "600";
        var before = new Dictionary<string, string>(scope.State);

        ScopeTrialOutcome outcome = await ScopeCommandTrial.TryAsync(
            scope, SimulatedRigolDho.Model, ScopeCommand.WaveformFromMemory, _ => { }, CancellationToken.None);

        Assert.True(outcome.Worked, outcome.Reply);
        Assert.Contains(":WAVeform:STARt 1", scope.Sent);
        Assert.Contains("with :WAVeform:STARt 101 and :WAVeform:STOP 600", outcome.Reply, StringComparison.Ordinal);
        Assert.Equal(before, scope.State);
    }

    // ###########################################################################################
    // *** NOTHING IS SENT WITHOUT THE COMMANDS PUTTING THE READ RANGE BACK (code review, 2026-12-23). *** "Waveform from the memory" sets the
    // range too: with one of its commands still to be filled in, "Try it" moved the range, left it so - and said "Put back as found".
    // ###########################################################################################
    [Theory]
    [InlineData(ScopeCommand.QueryWaveformStart)]
    [InlineData(ScopeCommand.SetWaveformStart)]
    [InlineData(ScopeCommand.SetWaveformStop)]
    public async Task Try_it_on_waveform_from_the_memory_asks_for_the_ranges_own_commands_first(ScopeCommand missing)
    {
        var scope = new SimulatedRigolDho();
        scope.State[":WAVeform:STARt?"] = "101";
        scope.State[":WAVeform:STOP?"] = "600";
        var before = new Dictionary<string, string>(scope.State);

        ScopeTrialOutcome outcome = await ScopeCommandTrial.TryAsync(
            scope,
            OscilloscopeModelRules.With(SimulatedRigolDho.Model, copy => ScopeModelFields.Of(missing).Set(copy, string.Empty)),
            ScopeCommand.WaveformFromMemory,
            _ => { },
            CancellationToken.None);

        Assert.False(outcome.Worked);
        Assert.StartsWith($"Fill in \"{ScopeModelFields.Of(missing).Label}\" first", outcome.Reply, StringComparison.Ordinal);
        Assert.DoesNotContain(scope.Sent, sent => !sent.EndsWith('?'));
        Assert.Equal(before, scope.State);
    }

    // Its three commands are tried as they are sent: with as many points as the scope sends now, so its range stays as it is.
    [Fact]
    public async Task Try_it_on_waveform_from_the_memory_leaves_the_mode_and_the_range_as_found()
    {
        var scope = new SimulatedRigolDho();
        var before = new Dictionary<string, string>(scope.State);

        ScopeTrialOutcome outcome = await ScopeCommandTrial.TryAsync(
            scope, SimulatedRigolDho.Model, ScopeCommand.WaveformFromMemory, _ => { }, CancellationToken.None);

        Assert.Contains(":WAVeform:STOP 1000", scope.Sent);
        Assert.Contains("RAW", outcome.Reply, StringComparison.Ordinal);
        Assert.Equal(before, scope.State);
    }
}
