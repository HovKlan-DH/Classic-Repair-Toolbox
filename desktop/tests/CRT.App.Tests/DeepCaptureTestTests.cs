using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// "Test deep capture" (DeepCaptureTest) against a simulated Rigol DS2202A: its settings answered as queries, set by their
// commands - a memory depth only while it runs, as the real one - its screen of 1,400 points 14 divisions across and its
// memory read in blocks at 200 KB/s of its own clock. Every step said; nothing sent without the model's values; whatever the
// test touched checked back as it was found; the divisions across the screen and the read speed MEASURED, no values of the
// model (owner request, 2026-12-05: "it can be measured, and then it will use that"); and the boxes of the values a failed step
// is about named (ProblemKeys), for "Edit my model" to frame red.
public sealed class DeepCaptureTestTests
{
    private static OscilloscopeEntry Model() => OscilloscopeEntry.From(RigolDsCommands.Filled(new MainDocument.OscilloscopeRow
    {
        Brand = "Rigol",
        SeriesOrModel = "DS2000A",
        WaveformReading = "Rigol DS",
        MemoryDepths = "14k,140k,1.4M,14M,56M",
        FastestSampleRate = "2GSa/s",
        PointsPerRead = "250k",
    }));

    private static Task NoPause(TimeSpan pause, CancellationToken cancellationToken) => Task.CompletedTask;

    private static async Task<(DeepTestResult Result, List<TestStep> Said)> Run(SimulatedRigol rigol, OscilloscopeEntry model)
    {
        var said = new List<TestStep>();
        DeepTestResult result = await new DeepCaptureTest(rigol, model, () => rigol.Now, NoPause).RunAsync(said.Add, CancellationToken.None);
        return (result, said);
    }

    private static TestStep Step(DeepTestResult result, string name) => result.Steps.Single(step => step.Name == name);

    [Fact]
    public async Task A_good_scope_passes_every_step_and_is_left_as_it_was_found()
    {
        var rigol = new SimulatedRigol();
        var before = new Dictionary<string, string>(rigol.State);

        (DeepTestResult result, List<TestStep> said) = await Run(rigol, Model());

        Assert.Equal(DeepCaptureTest.Steps, result.Steps.Select(step => step.Name));
        Assert.True(result.Passed, string.Join(Environment.NewLine, result.Steps));
        Assert.Equal(result.Steps, said);
        Assert.Equal("1,400 points at 1V/div and 5us/div.", Step(result, DeepCaptureTest.PointsStep).Detail);
        Assert.Equal("25 codes a division; 14 divisions across.", Step(result, DeepCaptureTest.ScaleStep).Detail);
        Assert.Equal("100,000 points read from a memory of 140k points.", Step(result, DeepCaptureTest.CaptureStep).Detail);
        Assert.Equal("200KB/s - a pin's capture reads 1.4M points, some 7 seconds.", Step(result, DeepCaptureTest.SpeedStep).Detail);
        Assert.Empty(result.ProblemKeys);
        Assert.Equal(before, rigol.State);
        Assert.True(rigol.Running);
    }

    // What a deep capture uses afterwards is what the test measured: the divisions across its screen and how fast it reads.
    [Fact]
    public async Task What_it_measured_is_what_a_deep_capture_uses()
    {
        (DeepTestResult result, _) = await Run(new SimulatedRigol(), Model());

        Assert.Equal(14, result.Measured!.ScreenDivisions);
        Assert.Equal(200_000, result.Measured.ReadBytesPerSecond, 6);
    }

    // A DS1000Z's screen is 12 divisions across, a DS2000A's 14 - measured off its points' own time, nothing typed.
    [Fact]
    public async Task A_screen_of_other_divisions_is_measured_as_that()
    {
        (DeepTestResult result, _) = await Run(new SimulatedRigol { ScreenTimeStep = "4.2857142857e-08" }, Model());

        Assert.True(result.Passed, string.Join(Environment.NewLine, result.Steps));
        Assert.Equal("25 codes a division; 12 divisions across.", Step(result, DeepCaptureTest.ScaleStep).Detail);
        Assert.Equal(12, result.Measured!.ScreenDivisions);
    }

    // Points spanning no whole number of divisions are read wrong - not passed, nothing measured, and the way of reading is the box to look at.
    [Fact]
    public async Task A_screen_spanning_no_whole_number_of_divisions_fails_the_scale()
    {
        (DeepTestResult result, _) = await Run(new SimulatedRigol { ScreenTimeStep = "4.6e-08" }, Model());

        TestStep scale = Step(result, DeepCaptureTest.ScaleStep);
        Assert.Equal(TestOutcome.Failed, scale.Outcome);
        Assert.Equal(
            "25 codes a division; its screen's points span 12.9 divisions - not the whole number of divisions of a screen.",
            scale.Detail);
        Assert.Null(result.Measured);
        Assert.Contains(ScopeModelFields.FamilyKey, result.ProblemKeys);
    }

    // Without the model's values nothing goes to the scope - what is missing is said, and each box named.
    [Fact]
    public async Task Without_the_model_s_values_nothing_is_sent()
    {
        var rigol = new SimulatedRigol();

        (DeepTestResult result, _) = await Run(rigol, OscilloscopeEntry.From(new MainDocument.OscilloscopeRow { Brand = "Rigol", SeriesOrModel = "DS2000A" }));

        Assert.Equal(TestOutcome.Failed, result.Steps[0].Outcome);
        Assert.Contains("No way of reading its trace is chosen.", result.Steps[0].Detail);
        Assert.All(result.Steps.Skip(1), step => Assert.Equal(TestOutcome.Skipped, step.Outcome));
        Assert.Equal(DeepCaptureTest.Steps.Count, result.Steps.Count);
        Assert.Empty(rigol.Sent);
        Assert.Null(result.Measured);

        Assert.Subset(
            new HashSet<string>(
            [
                ScopeModelFields.FamilyKey, ScopeModelFields.DepthsKey, ScopeModelFields.SampleRateKey, ScopeModelFields.PointsPerReadKey,
                .. DeepCaptureCommands.Required.Select(command => ScopeModelFields.Of(command).Key),
            ]),
            result.ProblemKeys.ToHashSet());
    }

    // A depth the scope does not take - a DS2202A without its memory option and 56M - is named with what it kept, its box too.
    [Fact]
    public async Task A_depth_the_scope_does_not_keep_is_named()
    {
        var rigol = new SimulatedRigol { Depths = [14_000, 140_000, 1_400_000, 14_000_000] };
        rigol.State[":ACQuire:MDEPth?"] = "14000000";

        (DeepTestResult result, _) = await Run(rigol, Model());

        TestStep depths = Step(result, DeepCaptureTest.DepthsStep);
        Assert.Equal(TestOutcome.Failed, depths.Outcome);
        Assert.Equal("56M points: the scope kept 14M points.", depths.Detail);
        Assert.Equal(TestOutcome.Passed, Step(result, DeepCaptureTest.PutBackStep).Outcome);
        Assert.Equal([ScopeModelFields.DepthsKey], result.ProblemKeys);
        Assert.Null(result.Measured);
    }

    // A setting not put back is named, as found and as now - the check that would have caught the DS2202A's read range - and the
    // commands that set it back are the boxes to look at.
    [Fact]
    public async Task A_setting_not_put_back_is_named()
    {
        var rigol = new SimulatedRigol { KeepsReadRange = true };

        (DeepTestResult result, _) = await Run(rigol, Model());

        TestStep putBack = Step(result, DeepCaptureTest.PutBackStep);
        Assert.Equal(TestOutcome.Failed, putBack.Outcome);
        // The 100k points read around the trigger of a 140k memory - point 70,000 - begin at point 20,001.
        Assert.Contains("Read range start: 1 when found, 20001 now.", putBack.Detail);
        Assert.Contains(ScopeModelFields.Of(ScopeCommand.SetWaveformStart).Key, result.ProblemKeys);
    }

    // The real DS2202A's ways (2026-12-01): the screen's read range refused after a deep read, and "STOP" for a while after
    // ":RUN".
    [Fact]
    public async Task A_scope_that_loses_a_burst_and_is_slow_to_run_is_still_put_back()
    {
        var rigol = new SimulatedRigol { RefusesScreensReadRangeAfterADeepRead = true, LooksStoppedAfterRun = 5 };
        var before = new Dictionary<string, string>(rigol.State);

        (DeepTestResult result, _) = await Run(rigol, Model());

        Assert.True(result.Passed, string.Join(Environment.NewLine, result.Steps));
        Assert.Equal(before, rigol.State);
    }

    // A scope found stopped runs to have its depths set - only then does it take them - and is stopped again.
    [Fact]
    public async Task A_scope_found_stopped_is_stopped_again()
    {
        var rigol = new SimulatedRigol { Running = false };

        (DeepTestResult result, _) = await Run(rigol, Model());

        Assert.True(result.Passed, string.Join(Environment.NewLine, result.Steps));
        Assert.False(rigol.Running);
    }

    // ###########################################################################################
    // *** FOUND STOPPED AT ANOTHER DEPTH THAN THE CAPTURE'S, IT PASSES TOO (code review, 2026-12-23). *** A depth set while it is stopped is not
    // taken: the capture had the memory it was found with, and the test failed a scope that was fine - blaming "Waveform from the
    // memory".
    // ###########################################################################################
    [Fact]
    public async Task A_scope_found_stopped_at_another_depth_passes_and_is_left_so()
    {
        var rigol = new SimulatedRigol { Running = false };
        rigol.State[":ACQuire:MDEPth?"] = "14000";
        var before = new Dictionary<string, string>(rigol.State);

        (DeepTestResult result, _) = await Run(rigol, Model());

        Assert.True(result.Passed, string.Join(Environment.NewLine, result.Steps));
        Assert.False(rigol.Running);
        Assert.Equal(before, rigol.State);
    }

    // A depth it does not take - with a second channel on it has half of each - is what the capture's step says, and the depths are the
    // box to look at: its memory was read whole, however few points that was.
    [Fact]
    public async Task A_depth_the_capture_could_not_have_is_said_as_that()
    {
        var rigol = new SimulatedRigol { Depths = [14_000] };
        rigol.State[":ACQuire:MDEPth?"] = "14000";

        (DeepTestResult result, _) = await Run(rigol, Model());

        TestStep capture = Step(result, DeepCaptureTest.CaptureStep);
        Assert.Equal(TestOutcome.Failed, capture.Outcome);
        Assert.Equal(
            "The scope kept a memory depth of 14k points, where 140k points was set - see whether another channel is on.", capture.Detail);
        Assert.Equal([ScopeModelFields.DepthsKey], result.ProblemKeys);
        Assert.Null(result.Measured);
    }

    // Channel 1 off: no points, the steps needing them skipped - and what was touched still checked.
    [Fact]
    public async Task With_channel_1_off_the_rest_waits_but_the_put_back_is_checked()
    {
        var rigol = new SimulatedRigol();
        rigol.State[":CHANnel1:DISPlay?"] = "0";

        (DeepTestResult result, _) = await Run(rigol, Model());

        Assert.Equal(TestOutcome.Failed, Step(result, DeepCaptureTest.PointsStep).Outcome);
        Assert.Contains("Channel 1 is switched off", Step(result, DeepCaptureTest.PointsStep).Detail);
        Assert.Equal(TestOutcome.Skipped, Step(result, DeepCaptureTest.DepthsStep).Outcome);
        Assert.Equal(TestOutcome.Passed, Step(result, DeepCaptureTest.PutBackStep).Outcome);
        Assert.Equal(DeepCaptureTest.Steps, result.Steps.Select(step => step.Name));
        Assert.Null(result.MeasuredBytesPerSecond);
        Assert.Null(result.Measured);
    }

    // A screen of no points - its read range left past them - fails the points step, said, and the rest waits for it; the read
    // range's commands are the boxes to look at.
    [Fact]
    public async Task A_screen_of_no_points_fails_the_points_step()
    {
        (DeepTestResult result, _) = await Run(new SimulatedRigol { SendsNoScreenPoints = true }, Model());

        Assert.Equal(TestOutcome.Failed, Step(result, DeepCaptureTest.PointsStep).Outcome);
        Assert.Equal(DeepCaptureTestWording.NoScreenPoints, Step(result, DeepCaptureTest.PointsStep).Detail);
        Assert.Equal(TestOutcome.Skipped, Step(result, DeepCaptureTest.CaptureStep).Outcome);
        Assert.Equal(TestOutcome.Passed, Step(result, DeepCaptureTest.PutBackStep).Outcome);
        Assert.Subset(result.ProblemKeys.ToHashSet(), new HashSet<string>
        {
            ScopeModelFields.Of(ScopeCommand.SetWaveformStart).Key,
            ScopeModelFields.Of(ScopeCommand.SetWaveformStop).Key,
        });
    }

    // Copied for the "Feedback" tab: which test, on what, when, by which CRT, and each step - "Run full test suite"'s as "Test deep
    // capture"'s.
    [Fact]
    public void The_results_say_what_was_tested_and_each_step()
    {
        TestStep[] steps =
        [
            new TestStep(DeepCaptureTest.ValuesStep, TestOutcome.Passed, "fine"),
            new TestStep(DeepCaptureTest.PointsStep, TestOutcome.Failed, ""),
            new TestStep("Read trigger edge", TestOutcome.Skipped, "Passed over - this model has no command for it."),
        ];

        Assert.Equal(
            string.Join(
                Environment.NewLine,
                "\"Test deep capture\" on Rigol DS2000A, 2026-12-01 18:40, CRT 4.1.0: not passed",
                "- The model's values: passed - fine",
                "- The screen's points: failed",
                "- Read trigger edge: skipped - Passed over - this model has no command for it."),
            DeepCaptureTestWording.ResultsText("Test deep capture", "Rigol DS2000A", "4.1.0", new DateTime(2026, 12, 1, 18, 40, 0), steps, passed: false));

        Assert.StartsWith(
            "\"Run full test suite\" on Rigol DS2000A, 2026-12-01 18:40, CRT 4.1.0: passed",
            DeepCaptureTestWording.ResultsText("Run full test suite", "Rigol DS2000A", "4.1.0", new DateTime(2026, 12, 1, 18, 40, 0), [], passed: true),
            StringComparison.Ordinal);
    }
}
