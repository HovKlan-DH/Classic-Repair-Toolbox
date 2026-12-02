using Avalonia.Controls;
using Avalonia.Headless;
using Avalonia.Input;
using Avalonia.Threading;
using CRT;
using Handlers.DataHandling;
using Handlers.Oscilloscope;
using static ClassicRepairToolbox.Tests.Ui.BaselineCaptureTesting;

namespace ClassicRepairToolbox.Tests.Ui;

// ###########################################################################################
// The AUTOMATIC RUN of "Capture from oscilloscope pin-by-pin" (BaselineCaptureWindow.AutomaticRun.cs; the deep capture plan,
// phase 4): the picked pins gone round with the probe alone. Where the probe is, is the fake oscilloscope's (FakeBaselineScope)
// - in the air at 0 V, or on a pin at 3 V.
// ###########################################################################################
[Collection("HeadlessUi")]
public sealed class BaselineCaptureWindowRunTests : IDisposable
{
    private readonly Draft thisDraft = new();

    public void Dispose() => this.thisDraft.Dispose();

    private static readonly WaveformPreamble ScreenScale = WaveformPreamble.TryParse("0,0,1400,1,1e-08,-7e-06,0,4e-02,-76,127")!;

    private static readonly VirtualScopeFrame Air = Level(51);
    private static readonly VirtualScopeFrame OnPin = Level(126);

    // Swinging 0.4 V either way round 0 V: its level is the air's.
    private static readonly VirtualScopeFrame Swinging = Screen(i => (byte)(i % 2 == 0 ? 41 : 61));

    private static VirtualScopeFrame Level(byte level) => Screen(_ => level);

    private static VirtualScopeFrame Screen(Func<int, byte> codeAt)
    {
        var channel = new VirtualScopeChannelSettings(1, 1, 0, "DC", ScreenScale);
        var settings = new VirtualScopeSettings(1e-6, 0, 1e9, "EDGE", "CHAN1", 1.5, "POS", "AUTO", [channel]);
        byte[] codes = [.. Enumerable.Range(0, 1400).Select(codeAt)];
        return new VirtualScopeFrame(settings, [new VirtualScopeChannel(channel, codes, ScreenScale.VoltsOf(codes))]);
    }

    // A pin at 3 V, as it is captured.
    private static DeepTrace Captured()
    {
        var preamble = new WaveformPreamble(50_000, 1e-9, -25e-6, 0, 0.04, 100, 0);
        var channel = new VirtualScopeChannelSettings(1, 1, 0, "DC", preamble);
        var settings = new VirtualScopeSettings(2e-6, 0, 1e9, "EDGE", "CHAN1", 1.5, "POS", "AUTO", [channel]);
        return new DeepTrace(Enumerable.Repeat((byte)175, 50_000).ToArray(), preamble, settings, channel, 50_000, 14);
    }

    private static FakeBaselineScope InTheAir() => new()
    {
        DeepCapture = SimulatedRigol.Ds2202A,
        Model = new OscilloscopeEntry { TimeDivList = "500nS,1uS,2uS,5uS,10uS", VoltsDivList = "500mV,1V,2V" },
        Now = Air,
        DeepResult = new DeepCaptureResult(Captured(), null),
    };

    private static async Task CloseAsync(ComponentPane pane, BaselineCaptureWindow window, Window host)
    {
        await Settled(pane, window);
        pane.CloseBaselineCaptureWindow();
        await window.LiveLoopForTests;
        host.Close();
    }

    private static Task SaidUntil(BaselineCaptureWindow window, string words) => Until(
        () => window.RunSaidForTests.Contains(words, StringComparison.Ordinal), $"The run does not say \"{words}\" - it says \"{window.RunSaidForTests}\".");

    // The probe put on the pin shown, which is captured, and lifted again - accepted.
    private static async Task TouchAndLift(BaselineCaptureWindow window, FakeBaselineScope scope)
    {
        BaselineCaptureTarget shown = window.CurrentForTests!;
        int captured = scope.DeepCaptures;

        scope.Now = OnPin;
        await SaidUntil(window, "lift the probe");
        await window.RunWorkForTests;
        Assert.Equal(captured + 1, scope.DeepCaptures);
        Assert.True(shown.IsWaiting);

        scope.Now = Air;
        await Until(() => shown.IsAccepted, "The capture is not accepted as the probe is lifted.");
        await window.RunWorkForTests;
    }

    // ###########################################################################################
    // The whole of it: pins 1 and 3 - the ones with a baseline - captured by a touch and accepted by the lift, the oscilloscope set
    // for each, one step of the draft each; pin 3's baseline given the reading it had none of; and done, said and heard.
    // ###########################################################################################
    [Fact]
    public async Task The_picked_pins_are_captured_by_a_touch_and_accepted_by_the_lift()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            Button run = In<Button>(window, "RunButton");
            Assert.Equal("Start automatic run", run.Content);
            Assert.Equal(["1", "3"], Picked(window));
            await Until(() => scope.LiveReads >= 2, "The live screen is not read.");
            Assert.Equal(0, scope.StatusReads);

            Click(run);
            Assert.True(window.IsRunningForTests);
            Assert.Equal("Stop automatic run", run.Content);
            Assert.Equal(VirtualScopeWording.RunAirFirst, window.RunSaidForTests);
            Assert.False(In<Button>(window, "CancelDeepButton").IsVisible);

            await SaidUntil(window, "Automatic run: touch pin 1 - 1A");
            Assert.Equal([CaptureBeep.Ready], scope.Beeps);
            Assert.True(scope.StatusReads > 0);

            await TouchAndLift(window, scope);

            Assert.Equal("3", window.CurrentForTests!.Step.PinText);
            Assert.Equal(["1", "3"], scope.Applied.Select(applied => applied.Pin));
            await SaidUntil(window, "Automatic run: touch pin 3 - 1Y");

            await TouchAndLift(window, scope);

            Assert.False(window.IsRunningForTests);
            Assert.Equal("Start automatic run", run.Content);
            Assert.Equal(VirtualScopeWording.RunDone, window.RunSaidForTests);
            Assert.Equal([CaptureBeep.Ready, CaptureBeep.Ready, CaptureBeep.Finished], scope.Beeps);

            IReadOnlyList<ComponentImageEntry> baselines = Baselines(session);
            Assert.All(baselines, baseline => Assert.Equal((string.Empty, "High"), (baseline.File, baseline.ExpectedOscilloscopeReading)));
            Assert.All(baselines, baseline => Assert.EndsWith(".crtrec", baseline.Recording, StringComparison.Ordinal));

            // A step each.
            session.Undo();
            Dispatcher.UIThread.RunJobs();
            Assert.Equal(["1"], window.TargetsForTests.Where(target => target.IsAccepted).Select(target => target.Step.PinText));

            // Another pin shown, and what the run said goes.
            window.GoTo(0, setScope: false);
            Assert.Empty(window.RunSaidForTests);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // THE PROBE ON A PIN ALREADY is no touch, as the run starts and as the next pin is shown: in the air first (owner's plan) - so
    // no pin is captured as the next one.
    // ###########################################################################################
    [Fact]
    public async Task A_pin_is_captured_only_once_the_probe_was_seen_in_the_air()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();
        scope.Now = OnPin;

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();

            int reads = scope.LiveReads;
            await Until(() => scope.LiveReads > reads + 12, "The live screen is not read on.");
            Assert.Equal(VirtualScopeWording.RunAirFirst, window.RunSaidForTests);
            Assert.Equal(0, scope.DeepCaptures);

            scope.Now = Air;
            await SaidUntil(window, "touch pin 1");
            await TouchAndLift(window, scope);
            Assert.Equal(1, scope.DeepCaptures);

            await CloseAsync(pane, window, host);
        });
    }

    // A reading swinging over the trigger level is a touch as well as a moved level is - and "Right" accepts in a run as ever.
    [Fact]
    public async Task A_triggering_signal_is_a_touch_and_Right_accepts_and_goes_on()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            scope.Now = Swinging;
            scope.TriggerStatus = "TD";
            await SaidUntil(window, "lift the probe");

            window.KeyPress(Key.Right, RawInputModifiers.None, PhysicalKey.ArrowRight, null);
            await Until(() => window.CurrentForTests!.Step.PinText == "3", "Right does not go on.");
            Assert.True(window.IsRunningForTests);
            Assert.Equal(VirtualScopeWording.RunAirFirst, window.RunSaidForTests);
            Assert.Equal(1, scope.DeepCaptures);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // Ground reads as the air does: the run says to press Enter there - and Enter captures it, at once accepted, as its probe
    // already reads as one lifted.
    // ###########################################################################################
    [Fact]
    public async Task A_ground_pin_is_captured_with_Enter()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.PickPins(_ => []);
            window.GoToPin("7", pickIt: true);
            window.StartRun();
            await SaidUntil(window, "touch pin 7 - GND and press Enter");

            window.KeyPress(Key.Enter, RawInputModifiers.None, PhysicalKey.Enter, null);
            await Until(() => !window.IsRunningForTests, "The run does not end with its only pin.");

            Assert.Equal(1, scope.DeepCaptures);
            Assert.Equal(VirtualScopeWording.RunDone, window.RunSaidForTests);
            Assert.Contains(Baselines(session), baseline => baseline.Pin == "7" && baseline.Name == "GND");

            await CloseAsync(pane, window, host);
        });
    }

    // A new pin with no signal name cannot be accepted: the run stops there, saying why, its capture kept waiting.
    [Fact]
    public async Task A_pin_that_cannot_be_accepted_stops_the_run_and_says_why()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.PickPins(_ => []);
            window.GoToPin("4", pickIt: true);
            In<TextBox>(window, "NameBox").Text = "";
            window.StartRun();
            await SaidUntil(window, "touch pin 4");

            scope.Now = OnPin;
            await SaidUntil(window, "lift the probe");
            scope.Now = Air;
            await Until(() => !window.IsRunningForTests, "The run does not stop.");

            Assert.Equal(ComponentPaneWording.RunNeedsName, Said(window, "ProblemText"));
            Assert.True(window.CurrentForTests!.IsWaiting);
            Assert.Equal(CaptureBeep.Stopped, scope.Beeps[^1]);
            Assert.Empty(window.RunSaidForTests);

            await CloseAsync(pane, window, host);
        });
    }

    // Nothing came of a capture: why said, and the run stopped - the probe is still on the pin, and would be captured for ever.
    [Fact]
    public async Task A_capture_that_fails_stops_the_run()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();
        scope.DeepResult = new DeepCaptureResult(null, VirtualScopeWording.ChannelOff);

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            scope.Now = OnPin;
            await Until(() => !window.IsRunningForTests, "The run does not stop.");

            Assert.Equal(1, scope.DeepCaptures);
            Assert.Equal(ComponentPaneWording.DeepCaptureFailed(VirtualScopeWording.ChannelOff), Said(window, "ProblemText"));
            Assert.Equal(CaptureBeep.Stopped, scope.Beeps[^1]);

            await CloseAsync(pane, window, host);
        });
    }

    // Escape stops the run, and the window stays; a capture under way is called off by it, and the run with it.
    [Fact]
    public async Task Escape_stops_the_run_and_the_window_stays()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);

            window.StartRun();
            window.KeyPress(Key.Escape, RawInputModifiers.None, PhysicalKey.Escape, null);
            Assert.False(window.IsRunningForTests);
            Assert.Empty(window.RunSaidForTests);
            Assert.True(window.IsVisible);

            window.StartRun();
            await SaidUntil(window, "touch pin 1");
            scope.DeepGate = new TaskCompletionSource();
            scope.Now = OnPin;
            await Until(() => scope.DeepCaptures == 1, "No capture began.");
            window.KeyPress(Key.Escape, RawInputModifiers.None, PhysicalKey.Escape, null);
            await Until(() => !window.IsRunningForTests, "The run does not stop.");

            Assert.False(window.CurrentForTests!.IsWaiting);
            Assert.True(window.IsVisible);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // The oscilloscope gone, "Deep capture" unchecked, or closing asked about what waits: the run ends with each.
    // ###########################################################################################
    [Fact]
    public async Task The_run_ends_with_the_oscilloscope_with_Deep_capture_and_as_closing_asks()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);

            window.StartRun();
            pane.ShowScopeConnected(false);
            Assert.False(window.IsRunningForTests);
            Assert.Equal(ComponentPaneWording.ScopeNotConnected, Said(window, "ProblemText"));
            Assert.Equal(CaptureBeep.Stopped, scope.Beeps[^1]);
            Assert.False(In<Button>(window, "RunButton").IsEnabled);
            pane.ShowScopeConnected(true);

            window.StartRun();
            In<CheckBox>(window, "DeepCaptureCheckBox").IsChecked = false;
            Assert.False(window.IsRunningForTests);
            In<CheckBox>(window, "DeepCaptureCheckBox").IsChecked = true;

            // The session gone in the middle of a reading.
            window.StartRun();
            scope.Now = null;
            await Until(() => !window.IsRunningForTests, "The run goes on with no oscilloscope.");
            scope.Now = Air;
            pane.ShowScopeConnected(false);
            pane.ShowScopeConnected(true);

            window.StartRun();
            await SaidUntil(window, "touch pin 1");
            scope.Now = OnPin;
            await SaidUntil(window, "lift the probe");
            window.Close();
            Assert.True(window.IsAskingAboutWaitingForTests);
            Assert.False(window.IsRunningForTests);

            // Lifted, nothing is accepted behind the question.
            scope.Now = Air;
            int reads = scope.LiveReads;
            await Task.Delay(500, TestContext.Current.CancellationToken);
            Dispatcher.UIThread.RunJobs();
            Assert.True(window.CurrentForTests!.IsWaiting);
            Assert.InRange(scope.LiveReads, reads, reads + 1);

            await CloseAsync(pane, window, host);
        });
    }

    // A stopped oscilloscope shows an old screen, which tells nothing of the probe: said, and on as it runs again.
    [Fact]
    public async Task A_stopped_oscilloscope_is_said_and_captured_from_once_it_runs_again()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();
        scope.TriggerStatus = "STOP";

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            await SaidUntil(window, VirtualScopeWording.RunScopeStopped);
            Assert.True(window.IsRunningForTests);

            scope.TriggerStatus = "AUTO";
            await SaidUntil(window, "touch pin 1");

            await CloseAsync(pane, window, host);
        });
    }

    // Started on a pin accepted already, it goes to the next that is not; with none, it says so and nothing starts.
    [Fact]
    public async Task With_nothing_left_to_capture_the_run_does_not_start()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);

            await window.CaptureCurrentAsync();
            await window.AcceptAndContinueAsync();
            window.GoTo(0, setScope: false);
            window.StartRun();
            Assert.Equal("3", window.CurrentForTests!.Step.PinText);
            Click(In<Button>(window, "RunButton"));

            await window.CaptureCurrentAsync();
            await window.AcceptAndContinueAsync();
            window.StartRun();

            Assert.False(window.IsRunningForTests);
            Assert.Equal(VirtualScopeWording.RunNothingToDo, Said(window, "ProblemText"));

            await CloseAsync(pane, window, host);
        });
    }
}
