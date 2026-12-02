using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// "Test deep capture" (DeepCaptureTest) against a simulated Rigol DS2202A: its settings answered as queries, set by their
// commands - a memory depth only while it runs, as the real one - its screen of 1,400 points 14 divisions across and its
// memory read in blocks at 200 KB/s of its own clock. Every step said; nothing sent without the model's values; and
// whatever the test touched checked back as it was found.
public sealed class DeepCaptureTestTests
{
    private static OscilloscopeEntry Model(string divisions = "14") => OscilloscopeEntry.From(new MainDocument.OscilloscopeRow
    {
        Brand = "Rigol",
        SeriesOrModel = "DS2000A",
        WaveformReading = "Rigol DS",
        MemoryDepths = "14k,140k,1.4M,14M,56M",
        ScreenDivisions = divisions,
        FastestSampleRate = "2GSa/s",
        PointsPerRead = "250k",
        ReadSpeed = "200KB/s",
        ForceTrigger = ":TFORce",
    });

    private static Task NoPause(TimeSpan pause, CancellationToken cancellationToken) => Task.CompletedTask;

    private static async Task<(DeepTestResult Result, List<DeepTestStep> Said)> Run(SimulatedRigol rigol, OscilloscopeEntry model)
    {
        var said = new List<DeepTestStep>();
        DeepTestResult result = await new DeepCaptureTest(rigol, model, () => rigol.Now, NoPause).RunAsync(said.Add, CancellationToken.None);
        return (result, said);
    }

    private static DeepTestStep Step(DeepTestResult result, string name) => result.Steps.Single(step => step.Name == name);

    [Fact]
    public async Task A_good_scope_passes_every_step_and_is_left_as_it_was_found()
    {
        var rigol = new SimulatedRigol();
        var before = new Dictionary<string, string>(rigol.State);

        (DeepTestResult result, List<DeepTestStep> said) = await Run(rigol, Model());

        Assert.Equal(DeepCaptureTest.Steps, result.Steps.Select(step => step.Name));
        Assert.True(result.Passed, string.Join(Environment.NewLine, result.Steps));
        Assert.Equal(result.Steps, said);
        Assert.Equal(200_000, result.MeasuredBytesPerSecond!.Value, 6);
        Assert.Equal("1,400 points at 1V/div and 5us/div.", Step(result, DeepCaptureTest.PointsStep).Detail);
        Assert.Equal("25 codes a division; 14 divisions across, as the model says.", Step(result, DeepCaptureTest.ScaleStep).Detail);
        Assert.Equal("100,000 points read from a memory of 140k points.", Step(result, DeepCaptureTest.CaptureStep).Detail);
        Assert.Equal("200KB/s - the model says 200KB/s.", Step(result, DeepCaptureTest.SpeedStep).Detail);
        Assert.Equal(before, rigol.State);
        Assert.True(rigol.Running);
    }

    // Without the model's values nothing goes to the scope - what is missing is said.
    [Fact]
    public async Task Without_the_model_s_values_nothing_is_sent()
    {
        var rigol = new SimulatedRigol();

        (DeepTestResult result, _) = await Run(rigol, OscilloscopeEntry.From(new MainDocument.OscilloscopeRow { Brand = "Rigol", SeriesOrModel = "DS2000A" }));

        Assert.Equal(DeepTestOutcome.Failed, result.Steps[0].Outcome);
        Assert.Contains("No way of reading its trace is chosen.", result.Steps[0].Detail);
        Assert.All(result.Steps.Skip(1), step => Assert.Equal(DeepTestOutcome.Skipped, step.Outcome));
        Assert.Equal(DeepCaptureTest.Steps.Count, result.Steps.Count);
        Assert.Empty(rigol.Sent);
    }

    // A depth the scope does not take - a DS2202A without its memory option and 56M - is named with what it kept.
    [Fact]
    public async Task A_depth_the_scope_does_not_keep_is_named()
    {
        var rigol = new SimulatedRigol { Depths = [14_000, 140_000, 1_400_000, 14_000_000] };
        rigol.State[":ACQuire:MDEPth?"] = "14000000";

        (DeepTestResult result, _) = await Run(rigol, Model());

        DeepTestStep depths = Step(result, DeepCaptureTest.DepthsStep);
        Assert.Equal(DeepTestOutcome.Failed, depths.Outcome);
        Assert.Equal("56M points: the scope kept 14000000.", depths.Detail);
        Assert.Equal(DeepTestOutcome.Passed, Step(result, DeepCaptureTest.PutBackStep).Outcome);
    }

    // The model's divisions across the screen checked against the points' own time: a DS1000Z's 12 are not a DS2000A's 14.
    [Fact]
    public async Task A_screen_of_other_divisions_fails_the_scale()
    {
        (DeepTestResult result, _) = await Run(new SimulatedRigol(), Model(divisions: "12"));

        DeepTestStep scale = Step(result, DeepCaptureTest.ScaleStep);
        Assert.Equal(DeepTestOutcome.Failed, scale.Outcome);
        Assert.Equal("25 codes a division; 14 divisions across - the model says 12.", scale.Detail);
    }

    // A setting not put back is named, as found and as now - the check that would have caught the DS2202A's read range.
    [Fact]
    public async Task A_setting_not_put_back_is_named()
    {
        var rigol = new SimulatedRigol { KeepsReadRange = true };

        (DeepTestResult result, _) = await Run(rigol, Model());

        DeepTestStep putBack = Step(result, DeepCaptureTest.PutBackStep);
        Assert.Equal(DeepTestOutcome.Failed, putBack.Outcome);
        // The 100k points read around the trigger of a 140k memory - point 70,000 - begin at point 20,001.
        Assert.Contains("Read range start: 1 when found, 20001 now.", putBack.Detail);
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

    // Channel 1 off: no points, the steps needing them skipped - and what was touched still checked.
    [Fact]
    public async Task With_channel_1_off_the_rest_waits_but_the_put_back_is_checked()
    {
        var rigol = new SimulatedRigol();
        rigol.State[":CHANnel1:DISPlay?"] = "0";

        (DeepTestResult result, _) = await Run(rigol, Model());

        Assert.Equal(DeepTestOutcome.Failed, Step(result, DeepCaptureTest.PointsStep).Outcome);
        Assert.Contains("Channel 1 is switched off", Step(result, DeepCaptureTest.PointsStep).Detail);
        Assert.Equal(DeepTestOutcome.Skipped, Step(result, DeepCaptureTest.DepthsStep).Outcome);
        Assert.Equal(DeepTestOutcome.Passed, Step(result, DeepCaptureTest.PutBackStep).Outcome);
        Assert.Equal(DeepCaptureTest.Steps, result.Steps.Select(step => step.Name));
        Assert.Null(result.MeasuredBytesPerSecond);
    }

    // A screen of no points - its read range left past them - fails the points step, said, and the rest waits for it.
    [Fact]
    public async Task A_screen_of_no_points_fails_the_points_step()
    {
        (DeepTestResult result, _) = await Run(new SimulatedRigol { SendsNoScreenPoints = true }, Model());

        Assert.Equal(DeepTestOutcome.Failed, Step(result, DeepCaptureTest.PointsStep).Outcome);
        Assert.Equal(DeepCaptureTestWording.NoScreenPoints, Step(result, DeepCaptureTest.PointsStep).Detail);
        Assert.Equal(DeepTestOutcome.Skipped, Step(result, DeepCaptureTest.CaptureStep).Outcome);
        Assert.Equal(DeepTestOutcome.Passed, Step(result, DeepCaptureTest.PutBackStep).Outcome);
    }

    // Copied for the "Feedback" tab: what was tested, when, by which CRT, and each step.
    [Fact]
    public void The_results_say_what_was_tested_and_each_step()
    {
        var result = new DeepTestResult(
            [new DeepTestStep(DeepCaptureTest.ValuesStep, DeepTestOutcome.Passed, "fine"), new DeepTestStep(DeepCaptureTest.PointsStep, DeepTestOutcome.Failed, "")],
            null);

        Assert.Equal(
            string.Join(
                Environment.NewLine,
                "\"Test deep capture\" on Rigol DS2000A, 2026-12-01 18:40, CRT 4.1.0: not passed",
                "- The model's values: passed - fine",
                "- The screen's points: failed"),
            DeepCaptureTestWording.ResultsText("Rigol DS2000A", "4.1.0", new DateTime(2026, 12, 1, 18, 40, 0), result));
    }
}
