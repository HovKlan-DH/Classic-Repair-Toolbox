using Avalonia;
using Avalonia.Controls;
using Avalonia.Headless;
using Avalonia.Input;
using Avalonia.Reactive;
using Avalonia.Threading;
using CRT;
using Handlers.DataHandling;
using Handlers.Geometry;
using Handlers.Oscilloscope;
using Handlers.Theming;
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

    private static VirtualScopeFrame Level(byte level, double secondsPerDivision = 1e-6) => Screen(_ => level, secondsPerDivision);

    // Every screen says 1 us/div unless given another - never the round's detail time per division, so no pin is looked at quickly
    // first (LiveScout) but where a test asks for it.
    private static VirtualScopeFrame Screen(Func<int, byte> codeAt, double secondsPerDivision = 1e-6)
    {
        var channel = new VirtualScopeChannelSettings(1, 1, 0, "DC", ScreenScale);
        var settings = new VirtualScopeSettings(secondsPerDivision, 0, 1e9, "EDGE", "CHAN1", 1.5, "POS", "AUTO", [channel]);
        byte[] codes = [.. Enumerable.Range(0, 1400).Select(codeAt)];
        return new VirtualScopeFrame(settings, [new VirtualScopeChannel(channel, codes, ScreenScale.VoltsOf(codes))]);
    }

    // A pin at 3 V, as it is captured - and what is captured once the probe has slipped off it. Captured at 10 us/div, the longest
    // InTheAir's model has, so a steady pin's long look (AutomaticView: a steady pin is looked at again at the longest) has nothing
    // longer to go to, and each pin is captured once.
    private static DeepTrace Captured() => Steady(175);

    private static DeepTrace InTheAirCaptured() => Steady(100);

    private static DeepTrace Steady(byte code, double offset = 0, double secondsPerDivision = 1e-5)
    {
        var preamble = new WaveformPreamble(50_000, 1e-9, -25e-6, 0, 0.04, 100, 0);
        var channel = new VirtualScopeChannelSettings(1, 1, offset, "DC", preamble);
        var settings = new VirtualScopeSettings(secondsPerDivision, 0, 1e9, "EDGE", "CHAN1", 1.5, "POS", "AUTO", [channel]);
        return new DeepTrace(Enumerable.Repeat(code, 50_000).ToArray(), preamble, settings, channel, 50_000, 14);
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

    // What the round says, its capitals aside ("Touch pin 1" begins a sentence, "touch pin 1" is said of it).
    private static Task SaidUntil(BaselineCaptureWindow window, string words) => Until(
        () => window.RunSaidForTests.Contains(words, StringComparison.OrdinalIgnoreCase), $"The run does not say \"{words}\" - it says \"{window.RunSaidForTests}\".");

    // What the round has said at some moment - a sentence said for a moment only, as the probe still on the pin is felt again at once
    // and "Hold the probe still" takes its place (the flake hunt, 2026-12-11: waited for as what it says NOW, under load it was missed).
    private static Task HasSaid(BaselineCaptureWindow window, string words) => Until(
        () => window.RunSaidLogForTests!.Any(said => said.Contains(words, StringComparison.OrdinalIgnoreCase)), $"The run never says \"{words}\".");

    // The probe put on the pin shown, which is captured - waiting to be set as its baseline - and lifted.
    private static async Task TouchAndLift(BaselineCaptureWindow window, FakeBaselineScope scope)
    {
        BaselineCaptureTarget shown = window.CurrentForTests!;
        int captured = scope.DeepCaptures;

        // Touched only once the round has seen the probe in the air - it sets the oscilloscope as it starts, and judges nothing until
        // that is read back (under load, "touch pin 1" was said and the pin touched first; the full suite, 2026-12-10).
        await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
        scope.Now = OnPin;
        await Until(() => shown.IsCapturedHere && !window.IsBusy, "The pin is not captured.");
        await window.RunWorkForTests;
        Assert.Equal(captured + 1, scope.DeepCaptures);
        scope.Now = Air;
    }

    // ###########################################################################################
    // The whole of it: pins 1 and 3 - the ones with a baseline, checked - captured by a touch, each into the draft as it is read, one
    // step each; the baselines given the reading they had none of; and done, said and heard. "Capture baseline for [2] pins" begins it
    // and "Stop capturing" ends it (owner request, 2026-12-06: "If more than one pin is selected, then have the button name as "Capture
    // baseline for [12] pins"" - "Start automatic run" until then).
    // ###########################################################################################
    [Fact]
    public async Task The_pins_checked_are_captured_by_a_touch_each_into_the_draft()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();
        scope.DeepSteps.AddRange([new(DeepCaptureStage.Waiting), new(DeepCaptureStage.Triggered), new(DeepCaptureStage.Full), new(DeepCaptureStage.Reading, 1, 2)]);

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            Button run = In<Button>(window, "RunButton");
            Assert.Equal("Capture baseline for [2] pins", RunLabel(window));
            Assert.Equal(["1", "3"], Picked(window));
            await Until(() => scope.LiveReads >= 2, "The live screen is not read.");
            Assert.Equal(0, scope.StatusReads);

            Click(run);
            Assert.True(window.IsRunningForTests);
            Assert.Equal(ComponentPaneWording.StopCapturing, RunLabel(window));
            Assert.Equal(VirtualScopeWording.RunAirFirst, window.RunSaidForTests);
            Assert.False(OnScope<Button>(window, "CancelDeepButton").IsVisible);

            await SaidUntil(window, "Touch pin 1 - 1A");
            Assert.Equal([CaptureBeep.Ready], scope.Beeps);
            Assert.True(scope.StatusReads > 0);

            await TouchAndLift(window, scope);

            Assert.Equal("3", window.CurrentForTests!.Step.PinText);
            await SaidUntil(window, "Touch pin 3 - 1Y");

            await TouchAndLift(window, scope);

            Assert.False(window.IsRunningForTests);
            Assert.Equal("Capture baseline for [2] pins", RunLabel(window));
            Assert.Equal(VirtualScopeWording.RunDone, window.RunSaidForTests);
            Assert.Equal(
                [CaptureBeep.Ready, CaptureBeep.Felt, CaptureBeep.Lift, CaptureBeep.Ready, CaptureBeep.Felt, CaptureBeep.Lift, CaptureBeep.Ready],
                scope.Beeps);

            // "Say the pins out loud" unchecked: the beeps alone.
            Assert.False(In<CheckBox>(window, "SaysPinsCheckBox").IsChecked);
            Assert.Empty(scope.Said);

            // As part of a run, the settings read a moment ago handed along - a steady pin's memory read too, for its detail, never its
            // screen kept (owner report, 2026-12-10) - and the oscilloscope put back once, as it ends.
            Assert.All(scope.DeepAsked, asked => Assert.NotNull(asked!.Settings));
            Assert.All(scope.DeepAsked, asked => Assert.False(asked!.KeepsSteadyScreen));
            Assert.Equal(1, scope.DeepRunsEnded);

            // Set to the detail time per division as the round began - 10us, the longest the model has at or under the 50us at which the
            // DS2202A's 1.4M points fill at its fastest - and otherwise as the contributor set it, all through.
            Assert.Equal([("1", "10us")], scope.Applied.Select(set => (set.Pin, set.TimeDiv)));

            // Waiting, each - the draft has the baselines it had until they are set (owner request, 2026-12-10).
            Assert.All(window.TargetsForTests.Where(target => target.IsPicked), target => Assert.True(target.IsWaiting));
            Assert.All(Baselines(session), baseline => Assert.Equal(string.Empty, baseline.Recording));
            await SetWaiting(window);

            IReadOnlyList<ComponentImageEntry> baselines = Baselines(session);
            Assert.All(baselines, baseline => Assert.Equal((string.Empty, "High"), (baseline.File, baseline.ExpectedOscilloscopeReading)));
            Assert.All(baselines, baseline => Assert.EndsWith(".crtrec", baseline.Recording, StringComparison.Ordinal));

            // A step each.
            session.Undo();
            Dispatcher.UIThread.RunJobs();
            Assert.Equal(["1"], window.TargetsForTests.Where(target => target.IsCaptured).Select(target => target.Step.PinText));

            // Another pin shown, and what the run said goes.
            window.GoTo(0, setScope: false);
            Assert.Empty(window.RunSaidForTests);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // "SAY THE PINS OUT LOUD" (CaptureVoice; owner requests, 2026-12-08: "use a speech engine to say the number I need to probe next", and
    // "do keep those tones still, as I may want a switch between the two options"): checked - and remembered - the long beep is the pin to
    // probe said, as the round begins too, and the round's end "Done"; the short beep and the two high ones stay.
    // ###########################################################################################
    [Fact]
    public async Task With_the_pins_said_a_round_says_each_pin_to_probe_and_Done()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();
        scope.DeepSteps.AddRange([new(DeepCaptureStage.Waiting), new(DeepCaptureStage.Triggered), new(DeepCaptureStage.Full), new(DeepCaptureStage.Reading, 1, 2)]);
        bool remembered = false;

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            pane.SaysPinsSetting = () => remembered;
            pane.RememberSaysPins = value => remembered = value;
            BaselineCaptureWindow window = Open(pane);
            CheckBox says = In<CheckBox>(window, "SaysPinsCheckBox");
            Assert.Equal("Say the pins out loud", says.Content);
            Assert.False(says.IsChecked);

            says.IsChecked = true;
            Assert.True(remembered);

            window.StartRun();
            await SaidUntil(window, "Touch pin 1 - 1A");
            Assert.Equal(["Pin 1"], scope.Said);
            Assert.Empty(scope.Beeps);

            await TouchAndLift(window, scope);
            await SaidUntil(window, "Touch pin 3 - 1Y");
            Assert.Equal(["Pin 1", "Pin 3"], scope.Said);

            await TouchAndLift(window, scope);
            Assert.Equal(VirtualScopeWording.RunDone, window.RunSaidForTests);
            Assert.Equal(["Pin 1", "Pin 3", "Done"], scope.Said);
            Assert.Equal([CaptureBeep.Felt, CaptureBeep.Lift, CaptureBeep.Felt, CaptureBeep.Lift], scope.Beeps);

            // The next component's window has it checked.
            await CloseAsync(pane, window, host);
            Assert.True(pane.SaysPins);
        });
    }

    // With the pins said, a capture the probe slipped off says the same pin again - "Redo pin 1" - where the beeps are silent.
    [Fact]
    public async Task With_the_pins_said_a_slip_says_Redo_and_the_pin()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();
        scope.DeepParts.Enqueue(InTheAirCaptured());
        scope.DeepParts.Enqueue(InTheAirCaptured());
        scope.DeepParts.Enqueue(InTheAirCaptured());

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            pane.SaysPins = true;
            BaselineCaptureWindow window = Open(pane);
            Assert.True(In<CheckBox>(window, "SaysPinsCheckBox").IsChecked);

            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            // Held on: two captures slipped, each said, and the third taken.
            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = OnPin;
            await Until(() => window.TargetsForTests[0].IsCapturedHere, "It is not captured again.");
            await window.RunWorkForTests;
            Assert.Equal(3, scope.DeepCaptures);
            Assert.Equal(["Pin 1", "Redo pin 1", "Redo pin 1"], scope.Said);
            Assert.DoesNotContain(CaptureBeep.Ready, scope.Beeps);

            await CloseAsync(pane, window, host);
        });
    }

    // With the pins said, a pattern longer than the capture says "Redo pin 1" after its falling tones - and in the air it is not said again.
    [Fact]
    public async Task With_the_pins_said_a_pattern_longer_than_the_capture_says_Redo_after_its_falling_tones()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();
        scope.DeepResults.Enqueue(new DeepCaptureResult(StopsHalfway(), null));
        scope.DeepGate = new TaskCompletionSource();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            pane.SaysPins = true;
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = OnPin;
            await Until(() => scope.DeepCaptures == 1, "Pin 1 is not captured.");
            scope.Now = Air;
            scope.DeepGate.SetResult();

            await HasSaid(window, "Its pattern is longer than the capture");
            Assert.Equal(["Pin 1", "Redo pin 1"], scope.Said);
            Assert.Equal([CaptureBeep.Felt, CaptureBeep.Again], scope.Beeps);

            int reads = scope.LiveReads;
            await Until(() => scope.LiveReads > reads + 12, "The live screen is not read on.");
            Assert.Equal(["Pin 1", "Redo pin 1"], scope.Said);

            // Touched again and captured: on to pin 3, said once the probe is in the air.
            await TouchAndLift(window, scope);
            await SaidUntil(window, "touch pin 3");
            Assert.Equal(["Pin 1", "Redo pin 1", "Pin 3"], scope.Said);

            await CloseAsync(pane, window, host);
        });
    }

    // With no live screen to feel the probe on, each pin waits for Enter - and, with the pins said, is said as it is shown; the end "Done".
    [Fact]
    public async Task With_the_pins_said_a_round_waiting_for_Enter_says_each_pin_as_it_is_shown()
    {
        DraftSession session = this.thisDraft.Open();
        var scope = new FakeBaselineScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            pane.SaysPins = true;
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            await SaidUntil(window, "Probe pin 1");
            Assert.Equal(["Pin 1"], scope.Said);

            VirtualScope(window).KeyPress(Key.Enter, RawInputModifiers.None, PhysicalKey.Enter, null);
            await Until(() => window.CurrentForTests!.Step.PinText == "3", "Enter does not capture and go on.");
            await window.RunWorkForTests;
            Assert.Equal(["Pin 1", "Pin 3"], scope.Said);

            VirtualScope(window).KeyPress(Key.Enter, RawInputModifiers.None, PhysicalKey.Enter, null);
            await Until(() => !window.IsRunningForTests, "The round does not end.");
            await window.RunWorkForTests;
            Assert.Equal(2, scope.Captures);
            Assert.Equal(["Pin 1", "Pin 3", "Done"], scope.Said);
            Assert.Empty(scope.Beeps);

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

    // A reading swinging over the trigger level is a touch as well as a moved level is - and "Right" goes on in a run as ever.
    [Fact]
    public async Task A_triggering_signal_is_a_touch_and_Right_goes_on()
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
            await Until(() => window.CurrentForTests!.Step.PinText == "3", "The triggering signal is not captured.");
            Assert.Equal(1, scope.DeepCaptures);

            // Right goes on in a run as ever, capturing nothing.
            VirtualScope(window).KeyPress(Key.Left, RawInputModifiers.None, PhysicalKey.ArrowLeft, null);
            Assert.Equal("1", window.CurrentForTests!.Step.PinText);
            VirtualScope(window).KeyPress(Key.Right, RawInputModifiers.None, PhysicalKey.ArrowRight, null);
            await Until(() => window.CurrentForTests!.Step.PinText == "3", "Right does not go on.");
            Assert.True(window.IsRunningForTests);
            Assert.Equal(VirtualScopeWording.RunAirFirst, window.RunSaidForTests);
            Assert.Equal(1, scope.DeepCaptures);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // Owner report, 2026-12-02: "how to deal with measuring a GND pin, as it will never trigger". Two low ticks, and it is captured
    // by itself after a while though nothing is felt; felt by its noise before that, it is captured at once.
    // ###########################################################################################
    [Fact]
    public async Task A_ground_pin_is_captured_by_itself()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.AtGroundAfterForTests = TimeSpan.FromSeconds(1.2);
            window.PickPins(_ => []);
            window.GoToPin("7", pickIt: true);
            window.StartRun();
            await SaidUntil(window, "touch pin 7 - GND - captured by itself after 6 seconds");
            Assert.Equal([CaptureBeep.Ready], scope.Beeps);
            Assert.Equal(0, scope.DeepCaptures);

            await Until(() => !window.IsRunningForTests, "The ground pin is not captured.");

            Assert.Equal(1, scope.DeepCaptures);
            Assert.Equal([CaptureBeep.Ready, CaptureBeep.Felt, CaptureBeep.Ready], scope.Beeps);
            Assert.Equal(VirtualScopeWording.RunDone, window.RunSaidForTests);
            await SetWaiting(window);
            Assert.Contains(Baselines(session), baseline => baseline.Pin == "7" && baseline.Name == "GND");

            await CloseAsync(pane, window, host);
        });
    }

    // By the noise it picks up, as measured: 8 steps of the converter where the air has 3.
    [Fact]
    public async Task A_ground_pin_is_felt_by_its_noise()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();
        scope.Now = Screen(i => (byte)(50 + (i % 4)));

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.PickPins(_ => []);
            window.GoToPin("7", pickIt: true);
            window.StartRun();
            await SaidUntil(window, "touch pin 7");
            await Task.Delay(400, TestContext.Current.CancellationToken);

            scope.Now = Screen(i => (byte)(47 + (i % 9)));
            await Until(() => scope.DeepCaptures == 1, "The ground pin is not felt.");
            await Until(() => !window.IsRunningForTests, "The run does not end.");
            Assert.Equal([CaptureBeep.Ready, CaptureBeep.Felt, CaptureBeep.Ready], scope.Beeps);

            await CloseAsync(pane, window, host);
        });
    }

    // Enter captures the pin shown at any time - the footswitch, for a pin nothing is felt on.
    [Fact]
    public async Task Enter_captures_the_pin_shown_in_a_run()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            scope.DeepSteps.AddRange([new(DeepCaptureStage.Triggered), new(DeepCaptureStage.Full)]);
            window.StartRun();

            VirtualScope(window).KeyPress(Key.Enter, RawInputModifiers.None, PhysicalKey.Enter, null);
            await Until(() => window.CurrentForTests!.Step.PinText == "3", "Enter does not capture.");
            await window.RunWorkForTests;

            // Not felt, so it is the measurement's own trigger that is heard.
            Assert.Equal([CaptureBeep.Felt, CaptureBeep.Lift], scope.Beeps.Where(beep => beep != CaptureBeep.Ready));

            Assert.Equal(1, scope.DeepCaptures);
            Assert.True(window.IsRunningForTests);
            Assert.True(window.TargetsForTests[0].IsCapturedHere);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // Owner report, 2026-12-02: the probe slipped as the pin was measured, and put back it was not measured again. The capture slipped -
    // it reads as the air where the live screen did not - so nothing of it is kept; it is said and sounded, and the probe back on the
    // pin captures it, with no air asked for. A third in a row is taken as it is.
    // ###########################################################################################
    [Fact]
    public async Task A_capture_the_probe_slipped_off_is_taken_again()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();
        scope.DeepParts.Enqueue(InTheAirCaptured());
        scope.DeepParts.Enqueue(InTheAirCaptured());
        scope.DeepParts.Enqueue(InTheAirCaptured());

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            // Held on: the probe never leaves the pin as the live screen shows it.
            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = OnPin;
            await SaidUntil(window, "The probe slipped - touch pin 1 - 1A again");
            Assert.False(window.CurrentForTests!.IsCapturedHere);
            Assert.DoesNotContain(CaptureBeep.Lift, scope.Beeps);

            await Until(() => window.TargetsForTests[0].IsCapturedHere, "It is not captured again.");
            await window.RunWorkForTests;
            Assert.Equal(3, scope.DeepCaptures);
            Assert.Equal(3, scope.Beeps.Count(beep => beep == CaptureBeep.Felt));
            Assert.True(window.IsRunningForTests);

            await CloseAsync(pane, window, host);
        });
    }

    // A clock of 1 MHz, 0 to 3 V, captured at 2 us/div - and one that stops halfway, captured at 1 us/div: a pattern longer than the capture.
    private static DeepTrace Clock(int count = 100_000, double secondsPerDivision = 2e-6, int stopsAt = int.MaxValue)
    {
        var preamble = new WaveformPreamble(count, 1e-9, -count / 2 * 1e-9, 0, 0.04, 100, 0);
        var channel = new VirtualScopeChannelSettings(1, 1, 0, "DC", preamble);
        var settings = new VirtualScopeSettings(secondsPerDivision, 0, 1e9, "EDGE", "CHAN1", 1.5, "POS", "AUTO", [channel]);
        byte[] codes = [.. Enumerable.Range(0, count).Select(i => (byte)(i < stopsAt && i % 1000 < 500 ? 175 : 100))];
        return new DeepTrace(codes, preamble, settings, channel, count, 14);
    }

    private static DeepTrace StopsHalfway() => Clock(200_000, 1e-6, stopsAt: 100_000);

    private static List<string> TimeDivsSet(FakeBaselineScope scope) => [.. scope.Applied.Select(setting => setting.TimeDiv)];

    // ###########################################################################################
    // GOING BY THE PROBE ALONE, CRT PICKS THE VIEW (AutomaticView; owner requests, 2026-12-08): a clock of 1 MHz captured at 2 us/div goes
    // into the draft shown a period a division - its picture's view and the row's settings that view's - the oscilloscope left as it is set.
    // ###########################################################################################
    [Fact]
    public async Task Going_by_the_probe_alone_the_view_is_picked()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();
        scope.DeepResult = new DeepCaptureResult(Clock(), null);

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            await SaidUntil(window, "touch pin 1");
            await TouchAndLift(window, scope);

            // Waiting, it is replayed from the view picked - and set, the baseline has it.
            Assert.Equal(1e-6, RecordingView.TryRead(window.TargetsForTests[0].ShownView)!.SecondsPerDivision, 15);
            await SetWaiting(window);

            ComponentImageEntry first = Baselines(session)[0];
            Assert.NotEqual(string.Empty, first.ThumbnailView);
            Assert.Equal(1e-6, RecordingView.TryRead(first.ThumbnailView)!.SecondsPerDivision, 15);
            Assert.Equal("1us", first.TimeDiv);
            Assert.Equal(["10us"], TimeDivsSet(scope));
            Assert.DoesNotContain(CaptureBeep.Again, scope.Beeps);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // A PATTERN LONGER THAN THE CAPTURE (owner request, 2026-12-08: "do point 2, and then I probably need to get another distinct sound for
    // that, so I know I need to repeat the same pin"): nothing of it goes in, the oscilloscope is set to ten times the time per division -
    // that alone - its own sound and words say to touch the same pin again, and once that pin is in, the time per division the round went
    // by is put back.
    // ###########################################################################################
    [Fact]
    public async Task A_pattern_longer_than_the_capture_is_captured_again_longer_on_the_same_pin()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();
        scope.DeepResults.Enqueue(new DeepCaptureResult(StopsHalfway(), null));
        scope.DeepGate = new TaskCompletionSource();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            // Touched, and lifted while it is read.
            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = OnPin;
            await Until(() => scope.DeepCaptures == 1, "Pin 1 is not captured.");
            scope.Now = Air;
            scope.DeepGate.SetResult();

            await SaidUntil(window, $"Its pattern is longer than the capture - touch pin 1 - 1A again, captured at {MicroSign.Shown("10us")} a division");
            Assert.False(window.TargetsForTests[0].IsCapturedHere);
            Assert.Equal("1", window.CurrentForTests!.Step.PinText);
            Assert.Equal("Scope baseline/U27_1.png", Baselines(session)[0].File);
            Assert.Equal(1, scope.Beeps.Count(beep => beep == CaptureBeep.Again));
            Assert.True(window.IsRunningForTests);

            // After the detail time per division the round began with: triggered in the middle of its 0 to 3 V swing - where it was
            // captured at too.
            await Until(() => scope.Applied.Count == 2, "The oscilloscope is not set longer.");
            ComponentImageEntry set = scope.Applied[1];
            Assert.Equal(("1", "10us", string.Empty, "1.5V"), (set.Pin, set.TimeDiv, set.VoltsDiv, set.TriggerLevelVolts));

            // In the air it stays said - and touched again, the same pin is captured, and the round's time per division put back.
            int reads = scope.LiveReads;
            await Until(() => scope.LiveReads > reads + 12, "The live screen is not read on.");
            Assert.Contains("touch pin 1 - 1A again", window.RunSaidForTests, StringComparison.Ordinal);

            await TouchAndLift(window, scope);
            Assert.Equal(2, scope.DeepCaptures);
            Assert.Equal("3", window.CurrentForTests!.Step.PinText);
            await Until(() => TimeDivsSet(scope).Count == 3, "The time per division is not put back.");
            Assert.Equal(["10us", "10us", "1us"], TimeDivsSet(scope));

            await CloseAsync(pane, window, host);
        });
    }

    // A C64's paddle line, as the owner captured the 250425's U28 pin 2 (2026-12-08): held at 0 V half of every 512 us, then an RC ramp
    // up toward 1.4 V - 0.7 ms of it at 10 us/div, one emptying in it, under a trigger at 2.1 V above all of it.
    private static DeepTrace Paddle()
    {
        const int count = 700_000;
        var preamble = new WaveformPreamble(count, 1e-9, -count / 2 * 1e-9, 0, 0.04, 100, 0);
        var channel = new VirtualScopeChannelSettings(1, 1, 0, "DC", preamble);
        var settings = new VirtualScopeSettings(1e-5, 0, 1e9, "EDGE", "CHAN1", 2.1, "POS", "AUTO", [channel]);
        byte[] codes = [.. Enumerable.Range(0, count).Select(i =>
        {
            int at = (i + 300_000) % 512_000 - 256_000;
            return (byte)(100 + Math.Round(at < 0 ? 0 : 1.4 * (1 - Math.Exp(-at / 40_000.0)) / 0.04));
        })];
        return new DeepTrace(codes, preamble, settings, channel, count, 14);
    }

    // ###########################################################################################
    // TOO FEW EDGES TO TELL ITS PATTERN BY (owner requests: 2026-12-08, the paddle line "should much better use 500uS to capture many more
    // of those spikes and then it should have its trigger level adjusted so it is within range of the measurement"; 2026-12-09, "I would
    // rather start out in a higher T/DIV"): nothing of the capture goes in, the oscilloscope is set to the longest time per division it
    // has - 1 ms here - and a trigger level of 0.7 V, the middle of the pin's swing; the same pin is touched again, and once it is in, the
    // round's 10 us/div and 2.1 V are put back.
    // ###########################################################################################
    [Fact]
    public async Task A_pin_with_too_few_edges_is_captured_again_as_long_as_the_oscilloscope_goes_triggered_within_its_swing()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();
        scope.Model = new OscilloscopeEntry { TimeDivList = "1uS,2uS,5uS,10uS,20uS,50uS,100uS,200uS,500uS,1mS", VoltsDivList = "500mV,1V,2V" };
        scope.DeepResults.Enqueue(new DeepCaptureResult(Paddle(), null));

        // Captured again at the 1 ms it was set to - the fake follows no setting - the model's longest, so it goes in as it is.
        scope.DeepResults.Enqueue(new DeepCaptureResult(Steady(175, secondsPerDivision: 1e-3), null));

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = OnPin;
            await HasSaid(window, "Its pattern is longer than the capture - touch pin 1 - 1A again, captured at 1ms a division");

            // After the detail time per division the round began with - 50us here, the DS2202A's own.
            await Until(() => scope.Applied.Count >= 2, "The oscilloscope is not set longer.");
            Assert.Equal("50us", scope.Applied[0].TimeDiv);
            ComponentImageEntry set = scope.Applied[1];
            Assert.Equal(("1", "1ms", string.Empty, "0.7V"), (set.Pin, set.TimeDiv, set.VoltsDiv, set.TriggerLevelVolts));

            // Held on, the same pin is captured again - the first capture never in - and in, the round's own settings are put back.
            await Until(() => window.TargetsForTests[0].IsCapturedHere, "Pin 1 is not captured again.");
            await window.RunWorkForTests;
            Assert.Equal(2, scope.DeepCaptures);
            Assert.Equal(1e-3, window.TargetsForTests[0].Trace!.Settings.SecondsPerDivision);
            await Until(() => scope.Applied.Count >= 3, "The round's settings are not put back.");
            ComponentImageEntry back = scope.Applied[2];
            Assert.Equal(("1", "10us", "2.1V"), (back.Pin, back.TimeDiv, back.TriggerLevelVolts));

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // A STEADY PIN IS CAPTURED IN DETAIL, THEN LOOKED AT LONGER (owner request, 2026-12-10, of U18's pins: "When this is either HIGH or
    // LOW, then it should use the higest possible T/DIV that can capture all details at lowest T/DIV" - and pin 8, mostly high with spikes
    // now and then, "the goal there is to know the trend"; asked, "Detail, then a long look"): the round captures at the detail time per
    // division it set - 50 us here, the most the deepest memory holds at the fastest sampling - and, reading steady, the same pin is
    // touched again at the model's longest, 20 ms, with the falling tones; steady there too, the DETAILED capture is the one that waits to
    // be set, and the round's 50 us is put back.
    // ###########################################################################################
    [Fact]
    public async Task A_steady_pin_is_looked_at_longer_and_keeps_its_detailed_capture_when_steady_there_too()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();
        scope.Model = new OscilloscopeEntry { TimeDivList = "1uS,2uS,5uS,10uS,20uS,50uS,100uS,200uS,500uS,1mS,2mS,5mS,10mS,20mS", VoltsDivList = "500mV,1V,2V" };

        // The fake follows no setting: each capture at the time per division CRT set for it.
        scope.DeepResults.Enqueue(new DeepCaptureResult(Steady(175, secondsPerDivision: 5e-5), null));
        scope.DeepResults.Enqueue(new DeepCaptureResult(Steady(175, secondsPerDivision: 2e-2), null));

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            await SaidUntil(window, "touch pin 1");
            Assert.Equal(("1", "50us"), (scope.Applied[0].Pin, scope.Applied[0].TimeDiv));

            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = OnPin;
            await HasSaid(window, "It reads steady - touch pin 1 - 1A again, to look at 20ms a division");
            Assert.Contains(CaptureBeep.Again, scope.Beeps);
            await Until(() => scope.Applied.Count >= 2, "The oscilloscope is not set longer.");
            Assert.Equal(("1", "20ms"), (scope.Applied[1].Pin, scope.Applied[1].TimeDiv));

            // Held on: captured again, steady there too - the detailed capture waits, and the round's 50 us is put back.
            await Until(() => window.TargetsForTests[0].IsCapturedHere && !window.IsBusy, "Pin 1 is not captured again.");
            await window.RunWorkForTests;
            Assert.Equal(2, scope.DeepCaptures);
            Assert.Equal(5e-5, window.TargetsForTests[0].Trace!.Settings.SecondsPerDivision);
            await Until(() => scope.Applied.Count >= 3, "The round's settings are not put back.");
            Assert.Equal(("1", "50us"), (scope.Applied[2].Pin, scope.Applied[2].TimeDiv));

            await CloseAsync(pane, window, host);
        });
    }

    // Looked at longer, a pin that goes away from where it sits now and then - pin 8's spikes, the trend - keeps the LONG capture.
    [Fact]
    public async Task A_steady_pin_that_dips_now_and_then_when_looked_at_longer_keeps_the_long_capture()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();
        scope.Model = new OscilloscopeEntry { TimeDivList = "1uS,2uS,5uS,10uS,20uS,50uS,100uS,200uS,500uS,1mS,2mS,5mS,10mS,20mS", VoltsDivList = "500mV,1V,2V" };
        scope.DeepResults.Enqueue(new DeepCaptureResult(Steady(175, secondsPerDivision: 5e-5), null));
        scope.DeepResults.Enqueue(new DeepCaptureResult(SteadyWithDips(2e-2), null));

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = OnPin;
            await HasSaid(window, "It reads steady - touch pin 1 - 1A again, to look at 20ms a division");

            await Until(() => window.TargetsForTests[0].IsCapturedHere && !window.IsBusy, "Pin 1 is not captured again.");
            await window.RunWorkForTests;
            Assert.Equal(2, scope.DeepCaptures);
            Assert.Equal(2e-2, window.TargetsForTests[0].Trace!.Settings.SecondsPerDivision);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // THE LIVE SCREENS OF THE TOUCH DECIDE THE TIME PER DIVISION OF THE CAPTURE (LiveScout; owner request, 2026-12-11: "you evaluate via
    // the incoming live-data what is the best T/DIV to capture this deep capture in. The idea is to get the most details in the lowest
    // possible T/DIV (50 us) - but if there are sporadic dips/spikes then a higher T/DIV is needed"): a pin not busy as it is touched,
    // the oscilloscope saying it is at the round's detail time per division, is looked at on its own screen at the longest, and captured
    // ONCE at the time per division those screens ask - no second capture and no "Redo". The fake shows NowAt's screen while set to
    // 20 ms/div.
    // ###########################################################################################
    private const string EveryTimeDiv = "1uS,2uS,5uS,10uS,20uS,50uS,100uS,200uS,500uS,1mS,2mS,5mS,10mS,20mS";

    private static FakeBaselineScope LookedAtQuickly(VirtualScopeFrame atTheLongest)
    {
        FakeBaselineScope scope = InTheAir();
        scope.Model = new OscilloscopeEntry { TimeDivList = EveryTimeDiv, VoltsDivList = "500mV,1V,2V" };
        scope.Now = Level(51, 5e-5);
        scope.NowAt["20ms"] = atTheLongest;
        return scope;
    }

    // Steady at the touch and at the look: captured once, at the detail - a capture reading steady is not looked at again, longer.
    [Fact]
    public async Task A_pin_steady_at_its_quick_look_is_captured_once_at_the_detail()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = LookedAtQuickly(Level(126, 2e-2));
        scope.DeepResults.Enqueue(new DeepCaptureResult(Steady(175, secondsPerDivision: 5e-5), null));

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = Level(126, 5e-5);
            await HasSaid(window, "a quick look at 20ms a division first");

            await Until(() => window.TargetsForTests[0].IsCapturedHere && !window.IsBusy, "Pin 1 is not captured.");
            await window.RunWorkForTests;

            // Captured once, at the detail - the oscilloscope set to the longest for the look and back.
            Assert.Equal(1, scope.DeepCaptures);
            Assert.DoesNotContain(CaptureBeep.Again, scope.Beeps);
            Assert.Equal(5e-5, window.TargetsForTests[0].Trace!.Settings.SecondsPerDivision);
            Assert.Equal(["50us", "20ms", "50us"], scope.Applied.Select(applied => applied.TimeDiv).Take(3));

            await CloseAsync(pane, window, host);
        });
    }

    // *** A CAPTURE HELD FOR A STEADY PIN'S LONG LOOK GOES WITH THE OSCILLOSCOPE (a third code review, 2026-12-11). *** A steady pin's
    // capture was held while the pin was to be captured again at the longest; the oscilloscope gone and back, the pin was felt anew at the
    // detail and captured as its live screens asked - and the capture held from before was kept in place of that one.
    [Fact]
    public async Task A_capture_held_before_the_oscilloscope_went_is_not_kept_in_place_of_the_pins_next()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = LookedAtQuickly(Level(51, 2e-2));
        scope.Now = Air;
        scope.DeepResults.Enqueue(new DeepCaptureResult(Steady(175, secondsPerDivision: 5e-5), null));
        scope.DeepResults.Enqueue(new DeepCaptureResult(Steady(170, secondsPerDivision: 5e-5), null));

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            // Touched at 1 us a division - not the detail, so judged by its capture alone: steady, held, and to be captured again longer.
            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = OnPin;
            await Until(() => scope.Beeps.Contains(CaptureBeep.Again), "Pin 1 is not to be captured again, longer.");
            Assert.Equal(1, scope.DeepCaptures);

            // The oscilloscope gone and back: pin 1 felt anew at the round's detail, looked at quickly and captured as that says.
            window.ShowScopeConnected(false);
            scope.Now = Level(51, 5e-5);
            window.ShowScopeConnected(true);
            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air once the oscilloscope is back.");
            scope.Now = Level(126, 5e-5);
            await Until(() => window.TargetsForTests[0].IsCapturedHere && !window.IsBusy, "Pin 1 is not captured.");
            await window.RunWorkForTests;

            Assert.Equal(2, scope.DeepCaptures);
            Assert.Equal(170, window.TargetsForTests[0].Trace!.Codes[0]);

            await CloseAsync(pane, window, host);
        });
    }

    // A logic swing with many edges on the screen of the touch - a clock, a bus line: a detail capture shows what it does, so it is
    // captured at the detail at once, with no look.
    [Fact]
    public async Task A_pin_busy_as_it_is_touched_is_captured_at_the_detail_with_no_look()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = LookedAtQuickly(Level(126, 2e-2));
        scope.DeepResults.Enqueue(new DeepCaptureResult(Square(5e-5), null));

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            // 0 V and 5 V in turn, 20 points each: 35 rising edges on the screen.
            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = DetailScreen(at => (byte)(at / 20 % 2 == 0 ? 51 : 176));

            await Until(() => window.TargetsForTests[0].IsCapturedHere && !window.IsBusy, "Pin 1 is not captured.");
            await window.RunWorkForTests;
            Assert.Equal(1, scope.DeepCaptures);
            Assert.DoesNotContain(window.RunSaidLogForTests!, said => said.Contains("a quick look"));
            Assert.DoesNotContain("20ms", scope.Applied.Select(applied => applied.TimeDiv));

            await CloseAsync(pane, window, host);
        });
    }

    // AND THAT CAPTURE IS KEPT, whatever pattern it guesses (owner report, 2026-12-11, of U18's pin 11 on the 250425, an address line:
    // busy as it was touched and captured at 50 us a division, its capture then found "a pattern longer than the capture" and it was
    // taken again at 500 us - "it looks all yellow ... I would have liked that it actually did the capture also in 50 us"). A capture
    // that stops halfway asks for one ten times as long; of a busy pin it is the one kept.
    [Fact]
    public async Task A_busy_pin_is_kept_at_the_detail_though_its_capture_finds_a_longer_pattern()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = LookedAtQuickly(Level(126, 2e-2));
        scope.DeepResults.Enqueue(new DeepCaptureResult(Clock(200_000, 5e-5, stopsAt: 100_000), null));

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.RunSaidLogForTests = [];
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = DetailScreen(at => (byte)(at / 20 % 2 == 0 ? 51 : 176));

            await Until(() => window.TargetsForTests[0].IsCapturedHere && !window.IsBusy, "Pin 1 is not captured.");
            await window.RunWorkForTests;
            Assert.Equal(1, scope.DeepCaptures);
            Assert.DoesNotContain(CaptureBeep.Again, scope.Beeps);
            Assert.DoesNotContain(window.RunSaidLogForTests, said => said.Contains("Its pattern is longer"));
            Assert.Equal(5e-5, window.TargetsForTests[0].Trace!.Settings.SecondsPerDivision);
            Assert.Equal(["50us"], scope.Applied.Select(applied => applied.TimeDiv));

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // A PIN WHOSE SCREEN IS CUT OFF (ScreenClipping; owner report, 2026-12-11, of U18's pin 28, the 12 V supply, captured at 1 V a
    // division with 0 V three divisions down: "it shows as a pure flat line, and that seems not right - surely there must be some noise
    // there?" - every point was the converter's top). The oscilloscope's volts are raised for the pin on the same touch, the pin is
    // captured as the screen then holds it, and the round's volts and 0 V are put back after it.
    // ###########################################################################################
    private static VirtualScopeFrame VoltsScreen(byte code, double voltsPerDivision, double zeroVolts, double secondsPerDivision)
    {
        WaveformPreamble scale = ScreenScale with
        {
            XIncrement = secondsPerDivision / 100,
            XOrigin = -7 * secondsPerDivision,
            YIncrement = voltsPerDivision / 25,
            YOrigin = zeroVolts / voltsPerDivision * 25,
        };
        var channel = new VirtualScopeChannelSettings(1, voltsPerDivision, zeroVolts, "DC", scale);
        var settings = new VirtualScopeSettings(secondsPerDivision, 0, 2e9, "EDGE", "CHAN1", 1.5, "POS", "AUTO", [channel]);
        byte[] codes = [.. Enumerable.Repeat(code, 1400)];
        return new VirtualScopeFrame(settings, [new VirtualScopeChannel(channel, codes, scale.VoltsOf(codes))]);
    }

    // The 12 V pin as the oscilloscope reads it: the converter's top at 1 V a division, and code 202 - 12 V - at 2 V with 0 V 6 V down.
    private static FakeBaselineScope CutOffAtOneVolt(string voltsDivs, byte at2V = 202)
    {
        FakeBaselineScope scope = LookedAtQuickly(Level(126, 2e-2));
        scope.Model = new OscilloscopeEntry { TimeDivList = EveryTimeDiv, VoltsDivList = voltsDivs };
        scope.NowAt.Clear();
        scope.NowBy = (time, volts) => volts switch
        {
            "2V" => VoltsScreen(at2V, 2, -6, time == "20ms" ? 2e-2 : 5e-5),
            "5V" => VoltsScreen(132, 5, -15, time == "20ms" ? 2e-2 : 5e-5),
            _ => null,
        };
        return scope;
    }

    private static List<string> Set(FakeBaselineScope scope) => [.. scope.Applied.Select(applied => applied.TimeDiv + applied.VoltsDiv)];

    [Fact]
    public async Task A_pin_cut_off_at_the_top_of_the_screen_has_the_volts_raised_before_it_is_captured()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = CutOffAtOneVolt("500mV,1V,2V,5V");
        scope.DeepResults.Enqueue(new DeepCaptureResult(Steady(175, secondsPerDivision: 5e-5), null));
        scope.DeepGate = new TaskCompletionSource();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.RunSaidLogForTests = [];
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = VoltsScreen(255, 1, -3, 5e-5);
            await HasSaid(window, "Hold the probe still - the pin reads past the screen, so 2V a division first");

            // Captured only once the screen holds it: by then set to 2 V a division, 0 V 6 V under the middle, and looked at quickly.
            await Until(() => scope.DeepCaptures == 1, "Pin 1 is not being captured.");
            Assert.Equal(["50us", "2V", "20ms", "50us"], Set(scope));
            Assert.Equal(-6, scope.ZeroSet[^1]);
            scope.DeepGate.SetResult();

            await Until(() => window.TargetsForTests[0].IsCapturedHere && !window.IsBusy, "Pin 1 is not captured.");
            await window.RunWorkForTests;
            Assert.Equal(1, scope.DeepCaptures);
            Assert.DoesNotContain(CaptureBeep.Again, scope.Beeps);

            // The round's detail, the volts raised, the quick look and back - a steady pin - and the round's volts and 0 V after it.
            await Until(() => scope.Applied.Count >= 5, "The round's volts a division are not put back.");
            Assert.Equal(["50us", "2V", "20ms", "50us", "1V"], Set(scope));
            Assert.Equal([-6, -3], scope.ZeroSet.TakeLast(2));

            await CloseAsync(pane, window, host);
        });
    }

    // Still the converter's top at 2 V a division: raised again, to 5 V - 0 V staying three divisions down.
    [Fact]
    public async Task A_pin_still_cut_off_at_the_next_volts_has_them_raised_again()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = CutOffAtOneVolt("500mV,1V,2V,5V", at2V: 255);
        scope.DeepResults.Enqueue(new DeepCaptureResult(Steady(175, secondsPerDivision: 5e-5), null));
        scope.DeepGate = new TaskCompletionSource();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.RunSaidLogForTests = [];
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = VoltsScreen(255, 1, -3, 5e-5);
            await HasSaid(window, "so 2V a division first");
            await HasSaid(window, "so 5V a division first");

            await Until(() => scope.DeepCaptures == 1, "Pin 1 is not being captured.");
            Assert.Equal(["50us", "2V", "5V", "20ms", "50us"], Set(scope));
            Assert.Equal(-15, scope.ZeroSet[^1]);
            scope.DeepGate.SetResult();

            await Until(() => window.TargetsForTests[0].IsCapturedHere && !window.IsBusy, "Pin 1 is not captured.");
            await window.RunWorkForTests;
            Assert.Equal(1, scope.DeepCaptures);

            await Until(() => scope.Applied.Count >= 6, "The round's volts a division are not put back.");
            Assert.Equal(["50us", "2V", "5V", "20ms", "50us", "1V"], Set(scope));
            Assert.Equal([-6, -15, -3], scope.ZeroSet.TakeLast(3));

            await CloseAsync(pane, window, host);
        });
    }

    // A model with no step over the one it is at: nothing to raise, so the pin is captured as it is - once, and nothing set for it.
    [Fact]
    public async Task A_pin_cut_off_with_no_volts_further_up_is_captured_as_it_is()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = CutOffAtOneVolt("500mV,1V");
        scope.NowBy = (time, _) => time == "20ms" ? VoltsScreen(255, 1, -3, 2e-2) : null;
        scope.DeepResults.Enqueue(new DeepCaptureResult(Steady(175, secondsPerDivision: 5e-5), null));

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.RunSaidLogForTests = [];
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = VoltsScreen(255, 1, -3, 5e-5);

            await Until(() => window.TargetsForTests[0].IsCapturedHere && !window.IsBusy, "Pin 1 is not captured.");
            await window.RunWorkForTests;
            Assert.Equal(1, scope.DeepCaptures);
            Assert.DoesNotContain(window.RunSaidLogForTests, said => said.Contains("reads past the screen"));
            Assert.All(scope.Applied, applied => Assert.Equal(string.Empty, applied.VoltsDiv));

            await CloseAsync(pane, window, host);
        });
    }

    // The round stopped while the volts are raised for a pin, its capture under way: the round's volts and 0 V are put back.
    [Fact]
    public async Task A_round_stopped_puts_the_volts_it_raised_for_a_pin_back()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = CutOffAtOneVolt("500mV,1V,2V,5V");
        scope.DeepGate = new TaskCompletionSource();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.RunSaidLogForTests = [];
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = VoltsScreen(255, 1, -3, 5e-5);
            await Until(() => scope.DeepCaptures == 1, "Pin 1 is not being captured.");
            Assert.Contains("2V", Set(scope));

            // "Stop capturing": what the round set for the pin is put back.
            Click(In<Button>(window, "RunButton"));
            Assert.False(window.IsRunningForTests);
            scope.DeepGate.SetResult();
            await window.RunWorkForTests;
            await Until(() => Set(scope).LastOrDefault() == "1V", "The round's volts a division are not put back.");
            await Until(() => scope.ZeroSet[^1] == -3, "The round's 0 V is not put back.");

            await CloseAsync(pane, window, host);
        });
    }

    // *** STOPPED WHILE THE SCREENS AT THE RAISED VOLTS ARE READ, NOTHING IS WIDENED AGAIN (a third code review, 2026-12-11). *** The
    // round's volts were put back, and the next widening step took the raised volts for the round's and set wider ones over the ended
    // round. Still cut off at 2 V, the screen is read up to 0.4 s - one screen, the very same again and again - and stopped in that time,
    // held there (WideningHeldForTests; CI, 2026-12-17: on a loaded runner the test's poll missed the 0.4 s, and stopped the round only
    // once it had gone on to 5 V and a quick look).
    [Fact]
    public async Task A_round_stopped_while_the_raised_volts_are_read_widens_nothing_more()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = CutOffAtOneVolt("500mV,1V,2V,5V", at2V: 255);

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.RunSaidLogForTests = [];
            window.WideningHeldForTests = new TaskCompletionSource();
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = VoltsScreen(255, 1, -3, 5e-5);
            await HasSaid(window, "so 2V a division first");
            await Until(() => window.LookScreensTakenForTests >= 1, "The screen at 2V a division is not read.");

            Click(In<Button>(window, "RunButton"));
            Assert.False(window.IsRunningForTests);
            await window.RunWorkForTests;
            await Until(() => Set(scope).LastOrDefault() == "1V", "The round's volts a division are not put back.");

            Assert.DoesNotContain("5V", Set(scope));
            Assert.DoesNotContain(window.RunSaidLogForTests, said => said.Contains("so 5V a division first"));
            Assert.Equal(0, scope.DeepCaptures);
            Assert.Equal(-3, scope.ZeroSet[^1]);

            await CloseAsync(pane, window, host);
        });
    }

    // A dip to 0 V with every keyboard scan, every 42 columns of the look - 16.8 ms: captured at 5 ms a division, four of them across
    // the screen, triggered halfway down - once. And kept though that capture reads steady (owner report, 2026-12-11, of U28's pin 1:
    // "one time it did select a too detailed T/DIV, which would not show the spikes" - its dips at the capture's own 0.5 V, one long
    // capture in three read steady and was captured again at the detail).
    [Fact]
    public async Task A_pin_dipping_with_every_scan_is_captured_once_at_5_ms_whatever_that_capture_reads()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = LookedAtQuickly(Screen(at => (byte)(at % 84 == 0 ? 51 : 126), 2e-2));
        scope.DeepResults.Enqueue(new DeepCaptureResult(Steady(175, secondsPerDivision: 5e-3), null));
        scope.DeepResults.Enqueue(new DeepCaptureResult(Steady(175, secondsPerDivision: 5e-5), null));

        // The oscilloscope says it is at 5 ms once set to it (code review, 2026-12-11: it kept saying 50 us, and the capture was kept
        // only because a capture the oscilloscope never got to was taken for the screens' - since judged as any detail capture).
        scope.NowAt["5ms"] = Level(126, 5e-3);

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = Level(126, 5e-5);
            await HasSaid(window, "a quick look at 20ms a division first");
            await HasSaid(window, "Hold the probe still - captured at 5ms a division, as its live screen asks");

            await Until(() => window.TargetsForTests[0].IsCapturedHere && !window.IsBusy, "Pin 1 is not captured.");
            await window.RunWorkForTests;
            Assert.Equal(1, scope.DeepCaptures);
            Assert.DoesNotContain(CaptureBeep.Again, scope.Beeps);
            Assert.Equal(5e-3, window.TargetsForTests[0].Trace!.Settings.SecondsPerDivision);

            // The longest for the look, 5 ms and halfway down for the capture, and the round's own back after it.
            await Until(() => scope.Applied.Count >= 4, "The round's time per division is not put back.");
            Assert.Equal(["50us", "20ms", "5ms", "50us"], scope.Applied.Select(applied => applied.TimeDiv).Take(4));
            Assert.Equal("1.5V", scope.Applied[2].TriggerLevelVolts);

            await CloseAsync(pane, window, host);
        });
    }

    // One dip on the look's only screen - no two to time: captured at the longest, where the oscilloscope is, triggered halfway down.
    [Fact]
    public async Task A_pin_the_quick_look_finds_going_away_once_is_captured_at_the_longest()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = LookedAtQuickly(Screen(at => (byte)(at == 700 ? 51 : 126), 2e-2));
        scope.DeepResults.Enqueue(new DeepCaptureResult(SteadyWithDips(2e-2), null));

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = Level(126, 5e-5);
            await HasSaid(window, "a quick look at 20ms a division first");
            await HasSaid(window, "Hold the probe still - captured at 20ms a division, as its live screen asks");

            await Until(() => window.TargetsForTests[0].IsCapturedHere && !window.IsBusy, "Pin 1 is not captured.");
            await window.RunWorkForTests;
            Assert.Equal(1, scope.DeepCaptures);
            Assert.DoesNotContain(CaptureBeep.Again, scope.Beeps);
            Assert.Equal(2e-2, window.TargetsForTests[0].Trace!.Settings.SecondsPerDivision);
            await Until(() => scope.Applied.Count >= 4, "The round's time per division is not put back.");
            Assert.Equal(["50us", "20ms", "20ms", "50us"], scope.Applied.Select(applied => applied.TimeDiv).Take(4));
            Assert.Equal("1.5V", scope.Applied[2].TriggerLevelVolts);

            await CloseAsync(pane, window, host);
        });
    }

    // What ONE screen of the look showed and the next did not - a single dip in half a second, or the probe moving - is captured at the
    // longest all the same; and that capture reading steady after all, the pin is captured again at the detail, for its detail, which
    // is kept: the falling tones as for any capture taken again. The test holds the look open while it changes what the oscilloscope
    // shows, so that the look takes exactly the two screens.
    [Fact]
    public async Task What_one_screen_of_the_look_alone_showed_is_captured_again_at_the_detail_when_it_reads_steady()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = LookedAtQuickly(Screen(at => (byte)(at == 700 ? 51 : 126), 2e-2));
        scope.DeepResults.Enqueue(new DeepCaptureResult(Steady(175, secondsPerDivision: 2e-2), null));
        scope.DeepResults.Enqueue(new DeepCaptureResult(Steady(175, secondsPerDivision: 5e-5), null));

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            var look = new TaskCompletionSource();
            window.LookHeldForTests = look;
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = Level(126, 5e-5);

            // The screen with the dip, then one without.
            await Until(() => window.LookScreensTakenForTests == 1, "The look takes no screen.");
            scope.NowAt["20ms"] = Level(126, 2e-2);
            await Until(() => window.LookScreensTakenForTests == 2, "The look does not take the second screen.");
            look.SetResult();

            // The probe still on it, it is felt anew at once - what is said of it goes as soon as it is.
            await HasSaid(window, $"It reads steady after all - touch pin 1 - 1A again, captured at {MicroSign.Shown("50us")} a division for its detail");
            await Until(() => window.TargetsForTests[0].IsCapturedHere && !window.IsBusy && scope.DeepCaptures == 2, "Pin 1 is not captured again.");
            await window.RunWorkForTests;
            Assert.Contains(CaptureBeep.Again, scope.Beeps);
            Assert.Equal(2, scope.DeepCaptures);
            Assert.Equal(5e-5, window.TargetsForTests[0].Trace!.Settings.SecondsPerDivision);

            await CloseAsync(pane, window, host);
        });
    }

    // A paddle line's ramp: one step in the 0.7 ms of the touch's screen and a look as flat as a steady pin's - every column of it holds
    // a whole ramp. The touch's own screen tells: captured once at 200 us a division, a third of what that screen holds, triggered in
    // the middle of the step. (Judged as a capture would be, it had too few edges to tell by, and went to the longest, 20 ms.)
    [Fact]
    public async Task A_pin_whose_pattern_only_the_touch_shows_is_captured_once_at_a_few_repeats_of_it()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = LookedAtQuickly(Level(126, 2e-2));
        scope.DeepResults.Enqueue(new DeepCaptureResult(SteadyWithDips(2e-4), null));

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            // 3 V, then 5 V from 0.26 ms to 0.52 ms - one step up and one down in the 0.7 ms the screen shows at 50 us/div.
            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = DetailScreen(at => (byte)(at is >= 520 and < 1040 ? 176 : 126));
            await HasSaid(window, "a quick look at 20ms a division first");
            await HasSaid(window, $"Hold the probe still - captured at {MicroSign.Shown("200us")} a division, as its live screen asks");

            await Until(() => window.TargetsForTests[0].IsCapturedHere && !window.IsBusy, "Pin 1 is not captured.");
            await window.RunWorkForTests;
            Assert.Equal(1, scope.DeepCaptures);
            Assert.DoesNotContain(CaptureBeep.Again, scope.Beeps);
            Assert.Equal(2e-4, window.TargetsForTests[0].Trace!.Settings.SecondsPerDivision);

            // Set to the longest for the look, to 200 us and the middle of the step for the capture, and back after it.
            await Until(() => scope.Applied.Count >= 4, "The round's time per division is not put back.");
            Assert.Equal(["50us", "20ms", "200us", "50us"], scope.Applied.Select(applied => applied.TimeDiv).Take(4));
            Assert.Equal("4V", scope.Applied[2].TriggerLevelVolts);

            await CloseAsync(pane, window, host);
        });
    }

    // A screen at the round's detail, 50 us/div, its points 0.5 us apart as the oscilloscope's are - 0.7 ms over 1,400 points.
    private static VirtualScopeFrame DetailScreen(Func<int, byte> codeAt)
    {
        WaveformPreamble scale = ScreenScale with { XIncrement = 5e-7, XOrigin = -3.5e-4 };
        var channel = new VirtualScopeChannelSettings(1, 1, 0, "DC", scale);
        var settings = new VirtualScopeSettings(5e-5, 0, 2e9, "EDGE", "CHAN1", 1.5, "POS", "AUTO", [channel]);
        byte[] codes = [.. Enumerable.Range(0, 1400).Select(codeAt)];
        return new VirtualScopeFrame(settings, [new VirtualScopeChannel(channel, codes, scale.VoltsOf(codes))]);
    }

    // An oscilloscope that does not say it is at the longest once set to it has nothing to look at: the pin captured as ever - at the
    // detail, and reading steady, looked at again at the longest.
    [Fact]
    public async Task A_quick_look_the_oscilloscope_never_gets_to_captures_the_pin_as_ever()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = LookedAtQuickly(Level(126, 2e-2));
        scope.NowAt.Clear();
        scope.DeepResults.Enqueue(new DeepCaptureResult(Steady(175, secondsPerDivision: 5e-5), null));

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = Level(126, 5e-5);
            await HasSaid(window, "It reads steady - touch pin 1 - 1A again, to look at 20ms a division");
            await Until(() => scope.Applied.Count >= 4, "The oscilloscope is not set longer for the second capture.");
            Assert.Equal(["50us", "20ms", "50us", "20ms"], scope.Applied.Select(applied => applied.TimeDiv).Take(4));

            await CloseAsync(pane, window, host);
        });
    }

    // 0 V and 5 V in turn, 1,000 points each - a line busy all through its capture.
    private static DeepTrace Square(double secondsPerDivision)
    {
        var preamble = new WaveformPreamble(50_000, 1e-9, -25e-6, 0, 0.04, 100, 0);
        var channel = new VirtualScopeChannelSettings(1, 1, 0, "DC", preamble);
        var settings = new VirtualScopeSettings(secondsPerDivision, 0, 1e9, "EDGE", "CHAN1", 1.5, "POS", "AUTO", [channel]);
        byte[] codes = [.. Enumerable.Range(0, 50_000).Select(at => (byte)(at / 1_000 % 2 == 0 ? 100 : 225))];
        return new DeepTrace(codes, preamble, settings, channel, 50_000, 14);
    }

    // Steady at about 3 V, with a dip to 0 V of 200 points every 10,000 - a line pulled low now and then.
    private static DeepTrace SteadyWithDips(double secondsPerDivision)
    {
        var preamble = new WaveformPreamble(50_000, 1e-9, -25e-6, 0, 0.04, 100, 0);
        var channel = new VirtualScopeChannelSettings(1, 1, 0, "DC", preamble);
        var settings = new VirtualScopeSettings(secondsPerDivision, 0, 1e9, "EDGE", "CHAN1", 1.5, "POS", "AUTO", [channel]);
        byte[] codes = [.. Enumerable.Range(0, 50_000).Select(at => (byte)(at % 10_000 is >= 5_000 and < 5_200 ? 100 : 175))];
        return new DeepTrace(codes, preamble, settings, channel, 50_000, 14);
    }

    // At most twice a pin: the third capture goes in as it is - and the round's time per division is put back once.
    [Fact]
    public async Task A_pin_is_captured_again_longer_twice_at_most()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();

        for (int i = 0; i < 3; i++)
        {
            scope.DeepResults.Enqueue(new DeepCaptureResult(StopsHalfway(), null));
        }

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            // Held on all through.
            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = OnPin;
            await Until(() => window.TargetsForTests[0].IsCapturedHere, "Pin 1 is not captured in the end.");
            await window.RunWorkForTests;

            Assert.Equal(3, scope.DeepCaptures);
            Assert.Equal(2, scope.Beeps.Count(beep => beep == CaptureBeep.Again));
            await Until(() => TimeDivsSet(scope).Count == 4, "The time per division is not put back.");
            Assert.Equal(["10us", "10us", "10us", "1us"], TimeDivsSet(scope));

            await CloseAsync(pane, window, host);
        });
    }

    // Another pin shown before the same one was touched again: the round's time per division back.
    [Fact]
    public async Task Another_pin_shown_puts_the_rounds_time_per_division_back()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();
        scope.DeepResults.Enqueue(new DeepCaptureResult(StopsHalfway(), null));
        scope.DeepGate = new TaskCompletionSource();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = OnPin;
            await Until(() => scope.DeepCaptures == 1, "Pin 1 is not captured.");
            scope.Now = Air;
            scope.DeepGate.SetResult();
            await SaidUntil(window, "touch pin 1 - 1A again");

            window.GoTo(2, setScope: false);
            await Until(() => TimeDivsSet(scope).Count == 3, "The time per division is not put back.");
            Assert.Equal(["10us", "10us", "1us"], TimeDivsSet(scope));
            Assert.False(window.TargetsForTests[0].IsCapturedHere);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // *** CLOSING IN A ROUND STOPS IT BEFORE THE CAPTURES WAITING ARE ASKED ABOUT (code review, 2026-12-11). *** Asked with the round
    // still going, the probe on the next pin was felt, beeped and captured while the question was read, and "Throw them away" took
    // captures it never counted. The round is stopped first; nothing is captured under the question.
    // ###########################################################################################
    [Fact]
    public async Task Closing_in_a_round_stops_it_before_the_captures_waiting_are_asked_about()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            await SaidUntil(window, "touch pin 1");
            await TouchAndLift(window, scope);
            await SaidUntil(window, "Touch pin 3");

            var answer = new TaskCompletionSource<CapturesWaitingChoice>();
            bool? runningWhenAsked = null;
            int counted = 0;
            window.AskAboutWaitingForTests = count =>
            {
                runningWhenAsked = window.IsRunningForTests;
                counted = count;
                return answer.Task;
            };

            window.Close();
            await Until(() => runningWhenAsked is not null, "The captures waiting are not asked about.");
            Assert.False(runningWhenAsked);
            Assert.Equal(1, counted);

            // The probe on pin 3 while it is asked: nothing felt, nothing captured.
            int captures = scope.DeepCaptures;
            int reads = scope.LiveReads;
            scope.Now = OnPin;
            await Until(() => scope.LiveReads > reads + 8, "The live screen is not read on.");
            Assert.Equal(captures, scope.DeepCaptures);
            Assert.False(window.IsRunningForTests);

            answer.SetResult(CapturesWaitingChoice.ThrowAway);
            await window.AskingForTests;
            Dispatcher.UIThread.RunJobs();
            Assert.False(window.IsVisible);
            Assert.Equal(0, window.WaitingForTests);
            host.Close();
        });
    }

    // ###########################################################################################
    // *** THE PANE'S QUESTION ONLY PAUSES A ROUND (a second code review, 2026-12-11). *** Going back to the "Contribute" tab after a pick on
    // another tab asks about the captures waiting, and stopped the round - "Cancel" and it had to be started again. While it is asked
    // nothing is felt or captured; answered, the round goes on, the probe seen in the air first.
    // ###########################################################################################
    [Fact]
    public async Task The_panes_question_pauses_a_round_which_goes_on_once_answered()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            await SaidUntil(window, "touch pin 1");
            await TouchAndLift(window, scope);
            await SaidUntil(window, "Touch pin 3");
            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");

            var answer = new TaskCompletionSource<CapturesWaitingChoice>();
            window.AskAboutWaitingForTests = _ => answer.Task;
            Assert.True(pane.KeepsItselfOpen());
            await Until(() => window.IsAskingAboutWaitingForTests, "The captures waiting are not asked about.");

            // The probe on pin 3 while it is asked: the round waits, nothing captured.
            int captures = scope.DeepCaptures;
            int reads = scope.LiveReads;
            scope.Now = OnPin;
            await Until(() => scope.LiveReads > reads + 8, "The live screen is not read on.");
            Assert.Equal(captures, scope.DeepCaptures);
            Assert.True(window.IsRunningForTests);
            Assert.False(await window.CaptureCurrentAsync());

            // "Cancel": the round goes on - pin 3 captured once the probe was seen in the air.
            scope.Now = Air;
            answer.SetResult(CapturesWaitingChoice.Cancel);
            await window.AskingForTests;
            Assert.True(window.IsRunningForTests);
            await TouchAndLift(window, scope);
            Assert.False(window.IsRunningForTests);
            Assert.Equal(2, window.WaitingForTests);

            window.AskAboutWaitingForTests = _ => Task.FromResult(CapturesWaitingChoice.ThrowAway);
            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // *** A LOOK ENDED UNDER THE PANE'S QUESTION CAPTURES NOTHING, AND THE ROUND GOES ON (a third code review, 2026-12-11). *** The
    // question came while a pin was looked at quickly; the look ended into a capture the question refused, and that ended the round for
    // good - pins left to go round needed a new "Capture baseline for ... pins". Now the look ends early, the round's detail set again,
    // and the pin is felt anew once the question is answered.
    // ###########################################################################################
    [Fact]
    public async Task A_look_ended_under_the_panes_question_captures_nothing_and_the_round_goes_on()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = LookedAtQuickly(Level(126, 2e-2));
        scope.DeepResults.Enqueue(new DeepCaptureResult(Square(5e-5), null));

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            // Pin 1, busy: captured at once, and waiting to be set as its baseline.
            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = DetailScreen(at => (byte)(at / 20 % 2 == 0 ? 51 : 176));
            await Until(() => window.TargetsForTests[0].IsCapturedHere && !window.IsBusy, "Pin 1 is not captured.");
            await window.RunWorkForTests;
            scope.Now = Level(51, 5e-5);
            await SaidUntil(window, "touch pin 3");

            // Pin 3 touched, and looked at quickly - held there.
            var look = new TaskCompletionSource();
            window.LookHeldForTests = look;
            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air at pin 3.");
            scope.Now = Level(126, 5e-5);
            await Until(() => window.LookScreensTakenForTests >= 1, "The look takes no screen.");

            // The pane asks about pin 1's capture, and the look ends under the question: nothing captured, the round still going.
            var answer = new TaskCompletionSource<CapturesWaitingChoice>();
            window.AskAboutWaitingForTests = _ => answer.Task;
            Assert.True(pane.KeepsItselfOpen());
            await Until(() => window.IsAskingAboutWaitingForTests, "The captures waiting are not asked about.");
            look.SetResult();
            await window.RunWorkForTests;
            Assert.Equal(1, scope.DeepCaptures);
            Assert.True(window.IsRunningForTests);
            Assert.Equal("50us", scope.Applied[^1].TimeDiv);

            // "Cancel": the probe lifted and touched again, pin 3 is captured.
            window.LookHeldForTests = null;
            scope.Now = Level(51, 5e-5);
            answer.SetResult(CapturesWaitingChoice.Cancel);
            await window.AskingForTests;
            Assert.True(window.IsRunningForTests);
            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air after the question.");
            scope.Now = Level(126, 5e-5);
            BaselineCaptureTarget pin3 = window.TargetsForTests.First(target => target.Step.PinText == "3");
            await Until(() => pin3.IsCapturedHere && !window.IsBusy, "Pin 3 is not captured after the question.");
            await window.RunWorkForTests;
            Assert.Equal(2, scope.DeepCaptures);

            window.AskAboutWaitingForTests = _ => Task.FromResult(CapturesWaitingChoice.ThrowAway);
            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // *** A CAPTURE NOT SET AS ITS BASELINE WHILE SOMETHING IS UNDER WAY SAYS SO (a fourth code review, 2026-12-11). *** It was refused
    // with nothing said, and after "Set all as baselines" the window simply stayed open.
    // ###########################################################################################
    [Fact]
    public async Task Setting_the_captures_waiting_while_a_pin_is_looked_at_says_why_it_waits()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = LookedAtQuickly(Level(126, 2e-2));
        scope.DeepResults.Enqueue(new DeepCaptureResult(Square(5e-5), null));

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            // Pin 1 captured, waiting; pin 3 looked at quickly - held there.
            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = DetailScreen(at => (byte)(at / 20 % 2 == 0 ? 51 : 176));
            await Until(() => window.TargetsForTests[0].IsCapturedHere && !window.IsBusy, "Pin 1 is not captured.");
            await window.RunWorkForTests;
            scope.Now = Level(51, 5e-5);
            await SaidUntil(window, "touch pin 3");

            var look = new TaskCompletionSource();
            window.LookHeldForTests = look;
            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air at pin 3.");
            scope.Now = Level(126, 5e-5);
            await Until(() => window.LookScreensTakenForTests >= 1, "The look takes no screen.");

            Assert.False(await window.SetAllWaitingAsync());
            Assert.True(window.TargetsForTests[0].IsWaiting);
            TextBlock problem = In<TextBlock>(window, "ProblemText");
            Assert.True(problem.IsVisible);
            Assert.Equal(ComponentPaneWording.RunSetWhenDone, problem.Text);

            look.SetResult();
            await window.RunWorkForTests;
            window.AskAboutWaitingForTests = _ => Task.FromResult(CapturesWaitingChoice.ThrowAway);
            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // *** NO KEY WHILE A PIN IS LOOKED AT BEFORE ITS CAPTURE (a second code review, 2026-12-11). *** A key moved to another pin, or set the
    // oscilloscope under the look, and the pin was captured at another time per division than the one the look chose. Escape stops the
    // round, as it does with nothing under way.
    // ###########################################################################################
    [Fact]
    public async Task No_key_works_while_a_pin_is_looked_at_and_Escape_stops_the_round()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = LookedAtQuickly(Level(126, 2e-2));

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            var look = new TaskCompletionSource();
            window.LookHeldForTests = look;
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = Level(126, 5e-5);
            await Until(() => window.LookScreensTakenForTests >= 1, "The look takes no screen.");

            BaselineRunWindow virtualScope = VirtualScope(window);
            virtualScope.KeyPress(Key.Right, RawInputModifiers.None, PhysicalKey.ArrowRight, keySymbol: null);
            virtualScope.KeyPress(Key.Add, RawInputModifiers.None, PhysicalKey.NumPadAdd, keySymbol: null);
            Assert.Equal(0, window.CurrentIndexForTests);
            Assert.Empty(scope.TimeDivSteps);

            virtualScope.KeyPress(Key.Escape, RawInputModifiers.None, PhysicalKey.Escape, keySymbol: null);
            Assert.False(window.IsRunningForTests);

            look.SetResult();
            await window.RunWorkForTests;
            Assert.Equal(0, scope.DeepCaptures);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // *** A ROUND STOPPED DURING A QUICK LOOK SENDS NOTHING AFTER ITS OWN PUT-BACK (CI, 2026-12-17). *** The look ended by the stop set
    // the detail time per division itself - after the round's end had put its settings back, so the last thing the oscilloscope was sent
    // came from a round that was over. The round's end sets the detail now, as the look would have, and the look sets nothing.
    // ###########################################################################################
    [Fact]
    public async Task A_round_stopped_during_a_quick_look_sends_nothing_after_its_own_put_back()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = LookedAtQuickly(Level(126, 2e-2));

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            var look = new TaskCompletionSource();
            window.LookHeldForTests = look;
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = Level(126, 5e-5);
            await Until(() => window.LookScreensTakenForTests >= 1, "The look takes no screen.");
            Assert.Equal("20ms", scope.Applied[^1].TimeDiv);

            Click(In<Button>(window, "RunButton"));
            Assert.False(window.IsRunningForTests);
            Assert.Equal("50us", scope.Applied[^1].TimeDiv);
            int sent = scope.Applied.Count;

            look.SetResult();
            await window.RunWorkForTests;
            Dispatcher.UIThread.RunJobs();

            Assert.Equal(sent, scope.Applied.Count);
            Assert.Equal(0, scope.DeepCaptures);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // *** A LOOK THAT FAILS IS SAID, AND STOPS THE ROUND AT ITS DETAIL (a third code review, 2026-12-11). *** A round's work is awaited by
    // nobody, and a look had no catch of its own: what went wrong went unseen, "Looking quickly" stayed on the screen, and the oscilloscope
    // stayed at the look's 20 ms a division.
    // ###########################################################################################
    [Fact]
    public async Task A_look_that_fails_is_said_and_stops_the_round_at_its_detail()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = LookedAtQuickly(Level(126, 2e-2));
        var logged = new System.Collections.Concurrent.ConcurrentQueue<(LogCategory Category, string Message)>();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            var look = new TaskCompletionSource();
            window.LookHeldForTests = look;
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = Level(126, 5e-5);
            await Until(() => window.LookScreensTakenForTests >= 1, "The look takes no screen.");
            Assert.Equal("20ms", scope.Applied[^1].TimeDiv);

            Logger.SeenForTests = (category, message) => logged.Enqueue((category, message));

            try
            {
                look.SetException(new InvalidOperationException("A look gone wrong"));
                await window.RunWorkForTests;
            }
            finally
            {
                Logger.SeenForTests = null;
            }

            Assert.False(window.IsRunningForTests);
            Assert.Contains(logged, line => line.Category == LogCategory.CRIT && line.Message.Contains("A look gone wrong", StringComparison.Ordinal));
            Assert.Equal(0, scope.DeepCaptures);
            await Until(() => scope.Applied[^1].TimeDiv == "50us", "The round's detail is not set again.");

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // *** A ROUND'S SETTINGS PUT BACK WHILE THE OSCILLOSCOPE IS GONE ARE SENT ONCE IT IS BACK (a second code review, 2026-12-11). *** Sent
    // to no session, the volts a round raised for a pin stayed on the oscilloscope after the round was stopped.
    // ###########################################################################################
    [Fact]
    public async Task Volts_put_back_while_the_oscilloscope_is_gone_are_sent_once_it_is_back()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = CutOffAtOneVolt("500mV,1V,2V,5V");
        scope.DeepGate = new TaskCompletionSource();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.RunSaidLogForTests = [];
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = VoltsScreen(255, 1, -3, 5e-5);
            await Until(() => scope.DeepCaptures == 1, "Pin 1 is not being captured.");
            Assert.Contains("2V", Set(scope));

            // The oscilloscope gone, then "Stop capturing": nothing can be sent to it.
            window.ShowScopeConnected(false);
            int sent = scope.Applied.Count;
            int zeros = scope.ZeroSet.Count;
            Click(In<Button>(window, "RunButton"));
            Assert.False(window.IsRunningForTests);
            scope.DeepGate.SetResult();
            await window.RunWorkForTests;
            Assert.Equal(sent, scope.Applied.Count);

            // Back: the round's volts and 0 V put back.
            window.ShowScopeConnected(true);
            await Until(() => Set(scope).Skip(sent).Contains("1V"), "The round's volts a division are not put back once the oscilloscope is back.");
            await Until(() => scope.ZeroSet.Skip(zeros).Contains(-3), "The round's 0 V is not put back once the oscilloscope is back.");

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // *** THE OSCILLOSCOPE BACK, THE PIN SHOWN IS SET AFTER WHAT A ROUND PUT BACK (code review loop, fifth round, 2026-12-11). *** Sent
    // after the pin's own set-up, a stopped round's volts were what "Image capture" then captured with - and the pin's set-up asked for
    // while a round's setting was still being sent waited for nothing: it was never sent.
    // ###########################################################################################
    [Fact]
    public async Task The_oscilloscope_back_the_pin_shown_is_set_after_what_a_round_put_back()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = CutOffAtOneVolt("500mV,1V,2V,5V");
        scope.DeepGate = new TaskCompletionSource();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.RunSaidLogForTests = [];
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = VoltsScreen(255, 1, -3, 5e-5);
            await Until(() => scope.DeepCaptures == 1, "Pin 1 is not being captured.");

            // The oscilloscope gone, the round stopped - its volts put back once it is back - and "Image capture" picked.
            window.ShowScopeConnected(false);
            int sent = scope.Applied.Count;
            Click(In<Button>(window, "RunButton"));
            scope.DeepGate.SetResult();
            await window.RunWorkForTests;
            window.UseCaptureMode(deep: false);
            Assert.Equal(sent, scope.Applied.Count);

            // Back: the round's volts, then pin 1 as it was measured - 50us and 1V.
            window.ShowScopeConnected(true);
            await Until(
                () => scope.Applied.Skip(sent).Any(applied => applied.TimeDiv.Length == 0 && applied.VoltsDiv == "1V") &&
                      scope.Applied.Skip(sent).Any(applied => applied.TimeDiv == "50us" && applied.VoltsDiv == "1V"),
                "The round's volts and pin 1's set-up are not both sent once the oscilloscope is back.");

            List<ComponentImageEntry> back = [.. scope.Applied.Skip(sent)];
            Assert.True(
                back.FindLastIndex(applied => applied.TimeDiv == "50us") > back.FindLastIndex(applied => applied.TimeDiv.Length == 0),
                "The round's put-back was sent after pin 1's own set-up.");

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // *** THE OSCILLOSCOPE BACK IN A ROUND BY THE PROBE ALONE, THE ROUND'S TIME PER DIVISION IS SET AGAIN (code review, 2026-12-11). ***
    // A look or a capture longer that ended while it was gone set it back to no session, and every pin after it was captured at 20 ms.
    // ###########################################################################################
    [Fact]
    public async Task The_oscilloscope_back_in_a_round_has_the_rounds_time_per_division_set_again()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            await SaidUntil(window, "touch pin 1");
            await Until(() => TimeDivsSet(scope).Count == 1, "The detail time per division is not set as the round begins.");

            window.ShowScopeConnected(false);
            window.ShowScopeConnected(true);

            await Until(() => TimeDivsSet(scope).Count == 2, "The detail time per division is not set again.");
            Assert.Equal(["10us", "10us"], TimeDivsSet(scope));
            Assert.True(window.IsRunningForTests);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // *** "ENTER TO START EACH CAPTURE" CHECKED AND UNCHECKED WHILE A PIN WAITS TO BE CAPTURED AGAIN, LONGER, KEEPS THE LONGER TIME PER
    // DIVISION (code review, 2026-12-11). *** Unchecked, the detail was set over it, and the longer capture was taken at the detail.
    // ###########################################################################################
    [Fact]
    public async Task Enter_to_capture_toggled_keeps_the_longer_time_per_division_of_a_pin_captured_again()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();
        scope.Model = new OscilloscopeEntry { TimeDivList = EveryTimeDiv, VoltsDivList = "500mV,1V,2V" };
        scope.DeepResults.Enqueue(new DeepCaptureResult(StopsHalfway(), null));
        scope.DeepGate = new TaskCompletionSource();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = OnPin;
            await Until(() => scope.DeepCaptures == 1, "Pin 1 is not captured.");
            scope.Now = Air;
            scope.DeepGate.SetResult();
            await SaidUntil(window, "touch pin 1 - 1A again");
            await Until(() => TimeDivsSet(scope).Count == 2, "The oscilloscope is not set longer.");
            List<string> set = TimeDivsSet(scope);
            Assert.Equal("50us", set[0]);
            Assert.NotEqual("50us", set[1]);

            CheckBox enter = In<CheckBox>(window, "EnterToCaptureCheckBox");
            enter.IsChecked = true;
            enter.IsChecked = false;
            Dispatcher.UIThread.RunJobs();

            int reads = scope.LiveReads;
            await Until(() => scope.LiveReads > reads + 4, "The live screen is not read on.");
            Assert.Equal(set, TimeDivsSet(scope));

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // *** A PIN THE OSCILLOSCOPE NEVER TAKES TO ITS LONGER TIME PER DIVISION IS JUDGED BY ITS DETAIL CAPTURE (code review, 2026-12-11). ***
    // Its live screens asked for 5 ms, the oscilloscope stayed at the detail, and that capture was kept as the screens' - steady, it was
    // never looked at longer.
    // ###########################################################################################
    [Fact]
    public async Task A_pin_the_oscilloscope_never_takes_to_its_longer_time_per_division_is_judged_by_its_detail_capture()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = LookedAtQuickly(Screen(at => (byte)(at % 84 == 0 ? 51 : 126), 2e-2));
        scope.DeepResults.Enqueue(new DeepCaptureResult(Steady(175, secondsPerDivision: 5e-5), null));

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = Level(126, 5e-5);
            await HasSaid(window, "a quick look at 20ms a division first");

            // Set to 5 ms, it keeps saying 50 us: captured at the detail - and, reading steady, looked at again at the longest.
            await HasSaid(window, "It reads steady - touch pin 1 - 1A again, to look at 20ms a division");
            Assert.Equal(1, scope.DeepCaptures);
            Assert.Contains(CaptureBeep.Again, scope.Beeps);

            await CloseAsync(pane, window, host);
        });
    }

    // With "ENTER to start each capture" what was set is kept: no view picked, nothing captured again - it may just have been set by hand.
    [Fact]
    public async Task With_ENTER_to_start_each_capture_the_capture_is_kept_as_it_was_set()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();
        scope.DeepResult = new DeepCaptureResult(StopsHalfway(), null);

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            In<CheckBox>(window, "EnterToCaptureCheckBox").IsChecked = true;

            window.StartRun();
            await SaidUntil(window, "touch pin 1 - 1A - Enter captures it");
            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = OnPin;
            await SaidUntil(window, "On pin 1 - 1A");

            VirtualScope(window).KeyPress(Key.Enter, RawInputModifiers.None, PhysicalKey.Enter, null);
            await Until(() => window.TargetsForTests[0].IsCapturedHere, "Enter does not capture.");
            await window.RunWorkForTests;

            // Nothing set - not even the detail time per division - and a steady screen may be kept as it is.
            Assert.Equal(1, scope.DeepCaptures);
            Assert.DoesNotContain(CaptureBeep.Again, scope.Beeps);
            Assert.Empty(scope.Applied);
            Assert.True(scope.DeepAsked[0]!.KeepsSteadyScreen);
            await SetWaiting(window);
            Assert.Equal(string.Empty, Baselines(session)[0].ThumbnailView);

            await CloseAsync(pane, window, host);
        });
    }

    // Slipped off before it was held long enough: nothing is captured, and it is sounded - then put back, it is.
    [Fact]
    public async Task Slipped_off_before_the_capture_is_sounded_and_the_same_pin_waited_for()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            // One reading on the pin, and off it again.
            scope.NowOnce = OnPin;
            await SaidUntil(window, "The probe slipped - touch pin 1 - 1A again");
            Assert.Equal([CaptureBeep.Ready, CaptureBeep.Felt], scope.Beeps);
            Assert.Equal(0, scope.DeepCaptures);

            scope.Now = OnPin;
            await Until(() => window.TargetsForTests[0].IsCapturedHere, "It is not captured once put back.");

            await CloseAsync(pane, window, host);
        });
    }

    // A new pin with no signal name cannot be captured into the draft: the run stops there, saying why, nothing taken.
    [Fact]
    public async Task A_new_pin_with_no_signal_name_stops_the_run_and_says_why()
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

            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = OnPin;
            await Until(() => !window.IsRunningForTests, "The run does not stop.");

            Assert.Equal(ComponentPaneWording.RunNeedsName, Said(window, "ProblemText"));
            Assert.False(window.CurrentForTests!.IsCapturedHere);
            Assert.Equal(0, scope.DeepCaptures);
            Assert.Empty(window.RunSaidForTests);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // A round with "Image capture" (owner request, 2026-12-05: the way of capturing is chosen before the round begins): the probe watched
    // by the live screen as ever, each pin's SCREEN captured into the draft as its picture, with no recording - and the oscilloscope set
    // for the next pin as its baseline was measured, as a screen capture has always needed.
    // ###########################################################################################
    [Fact]
    public async Task An_image_capture_run_takes_each_pins_screen()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            Click(OnScope<Button>(window, "ImageModeButton"));

            window.StartRun();
            Assert.True(window.IsRunningForTests);
            await SaidUntil(window, "touch pin 1");

            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = OnPin;
            await Until(() => window.TargetsForTests[0].IsCapturedHere, "Pin 1 is not captured.");
            await window.RunWorkForTests;
            scope.Now = Air;

            Assert.Equal((1, 0), (scope.Captures, scope.DeepCaptures));
            Assert.Equal("Scope baseline/U27_1.png", Baselines(session)[0].File);
            await SetWaiting(window);
            ComponentImageEntry first = Baselines(session)[0];
            Assert.Equal(string.Empty, first.Recording);
            Assert.EndsWith(".png", first.File, StringComparison.Ordinal);
            Assert.NotEqual("Scope baseline/U27_1.png", first.File);

            Assert.Equal("3", window.CurrentForTests!.Step.PinText);
            await Until(() => scope.Applied.Any(baseline => baseline.Pin == "3"), "The oscilloscope is not set for pin 3.");

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // Owner decision, 2026-12-02: "leave it as I set it, as the new capturing will have it differently" - with "Deep capture" no pin shown sets
    // the oscilloscope as its old baseline was measured, in a run or out of one. Without it, every pin does.
    // ###########################################################################################
    [Fact]
    public async Task With_Deep_capture_the_oscilloscope_is_left_as_it_is_set()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            await SaidUntil(window, "touch pin 1");
            await TouchAndLift(window, scope);
            Assert.Equal("3", window.CurrentForTests!.Step.PinText);

            Click(In<Button>(window, "RunButton"));
            window.GoTo(0, setScope: true);
            window.GoTo(2, setScope: true);
            pane.ShowScopeConnected(false);
            pane.ShowScopeConnected(true);

            // The round's detail time per division alone.
            Assert.Equal(["10us"], TimeDivsSet(scope));

            Click(OnScope<Button>(window, "ImageModeButton"));
            window.GoTo(0, setScope: true);
            await Until(() => scope.Applied.Count == 2, "A pin shown is not set.");
            Assert.Equal("1", scope.Applied[1].Pin);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // "ENTER to start each capture" (owner requests, 2026-12-02 - "ENTER to start capture" until 2026-12-06): a touch is felt, nothing
    // captured until Enter - nor heard: "it should not beep when detecting a trigger - only when I am doing the actual measurement" - then,
    // its settings read anew as they may just have been set, the pin is captured, with its short beep as it triggers, into the draft, and
    // the run goes on, as it ever does. NO LONG BEEP AS THE
    // RUN STARTS (owner request, 2026-12-04: "it should only beep when I have pressed ENTER _and_ it detects a trigger point") - only once
    // a capture is in, ready for the next pin.
    // ###########################################################################################
    [Fact]
    public async Task With_ENTER_to_start_capture_a_touched_pin_waits_for_Enter()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();

        await UiTest.RunAsync(async () =>
        {
            // Said to trigger, not to after all, and to: one short beep all the same.
            scope.DeepSteps.AddRange(
                [new(DeepCaptureStage.Waiting), new(DeepCaptureStage.Triggered), new(DeepCaptureStage.Waiting), new(DeepCaptureStage.Triggered), new(DeepCaptureStage.Full)]);
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            CheckBox enter = In<CheckBox>(window, "EnterToCaptureCheckBox");
            Assert.Equal("ENTER to start each capture", enter.Content);
            Assert.False(enter.IsChecked);
            enter.IsChecked = true;

            window.StartRun();
            await SaidUntil(window, "touch pin 1 - 1A - Enter captures it");
            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = OnPin;
            await SaidUntil(window, "On pin 1 - 1A - set the oscilloscope as needed, Enter captures it");
            Assert.Empty(scope.Beeps);

            // Held on and on, and set: nothing is captured, and the oscilloscope is what the keys turn.
            VirtualScope(window).KeyPress(Key.Up, RawInputModifiers.None, PhysicalKey.ArrowUp, null);
            Assert.Equal([1], scope.TriggerSteps);
            int reads = scope.LiveReads;
            await Until(() => scope.LiveReads > reads + 12, "The live screen is not read on.");
            Assert.Equal(0, scope.DeepCaptures);

            VirtualScope(window).KeyPress(Key.Enter, RawInputModifiers.None, PhysicalKey.Enter, null);
            await Until(() => window.CurrentForTests!.Step.PinText == "3", "Enter does not capture and go on.");
            await window.RunWorkForTests;
            Assert.Null(scope.DeepAsked.Single()!.Settings);
            Assert.True(window.TargetsForTests[0].IsCapturedHere);
            Assert.True(window.IsRunningForTests);
            Assert.Equal([CaptureBeep.Felt, CaptureBeep.Lift], scope.Beeps);

            // Still on pin 1, pin 3 waits for the air as ever - and, a capture in, the long beep says it is ready for the next.
            Assert.Equal(VirtualScopeWording.RunAirFirst, window.RunSaidForTests);
            scope.Now = Air;
            await SaidUntil(window, "touch pin 3");
            Assert.Equal([CaptureBeep.Felt, CaptureBeep.Lift, CaptureBeep.Ready], scope.Beeps);

            // The next component's window has it as it was left.
            await CloseAsync(pane, window, host);
            Assert.True(pane.EnterToCapture);
        });
    }

    // ###########################################################################################
    // The 0V position as a run starts (owner request, 2026-12-04: "the 0V position should default to whatever the previous measurement was,
    // and if no number for that, then it should be -3V as default"): where the previous baseline of the pin it starts on puts it, a
    // recording as CRT shows it - a picture says no number, -3V. Once going, the oscilloscope is left as it is set. (The capture here waits
    // for Enter, which keeps what was set: going by the probe alone CRT would show it with 0V at -3V - owner request, 2026-12-09.)
    // ###########################################################################################
    [Fact]
    public async Task A_run_starts_at_the_0V_position_of_the_previous_baseline_else_at_minus_3V()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();
        scope.DeepResult = new DeepCaptureResult(Steady(175, offset: -2), null);

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            Assert.Empty(scope.ZeroSet);
            In<CheckBox>(window, "EnterToCaptureCheckBox").IsChecked = true;

            // Pin 1's baseline is a picture.
            window.StartRun();
            Assert.Equal([-3.0], scope.ZeroSet);
            await SaidUntil(window, "touch pin 1 - 1A - Enter captures it");
            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = OnPin;
            await SaidUntil(window, "On pin 1 - 1A");
            VirtualScope(window).KeyPress(Key.Enter, RawInputModifiers.None, PhysicalKey.Enter, null);
            await Until(() => window.TargetsForTests[0].IsCapturedHere, "Enter does not capture.");
            await window.RunWorkForTests;
            Assert.Equal([-3.0], scope.ZeroSet);
            VirtualScope(window).KeyPress(Key.Escape, RawInputModifiers.None, PhysicalKey.Escape, null);
            Assert.False(window.IsRunningForTests);

            // Set as its baseline, a recording of 0V at -2V - Enter on the page begins a run on it. (Waiting, it is no baseline yet.)
            await SetWaiting(window);
            window.GoTo(0, setScope: false);
            window.Activate();
            In<ListBox>(window, "TargetsList").Focus();
            window.KeyPress(Key.Enter, RawInputModifiers.None, PhysicalKey.Enter, null);
            Assert.Equal([-3.0, -2.0], scope.ZeroSet);
            await window.RunWorkForTests;

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // Owner report, 2026-12-02: "The first pin works fine, and I can control the scope with my keyboard, but for the second pin ... it
    // does not work on scope but it seems to show in screen that it does something". With no run going Enter took one capture, and
    // the keys then turned its replay. Enter on the page begins the run - the capture button's key (owner request, 2026-12-06) - Enter
    // in the virtual oscilloscope captures the pin shown, and the next is live, the keys the oscilloscope's.
    // ###########################################################################################
    [Fact]
    public async Task With_ENTER_to_start_each_capture_Enter_begins_the_run_and_the_next_pin_is_live()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();
        scope.Now = OnPin;

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            pane.EnterToCapture = true;
            BaselineCaptureWindow window = Open(pane);
            Assert.False(window.IsRunningForTests);

            window.Activate();
            In<ListBox>(window, "TargetsList").Focus();
            window.KeyPress(Key.Enter, RawInputModifiers.None, PhysicalKey.Enter, null);
            Assert.True(window.IsRunningForTests);
            Assert.Equal(0, scope.DeepCaptures);

            VirtualScope(window).KeyPress(Key.Enter, RawInputModifiers.None, PhysicalKey.Enter, null);
            await Until(() => window.CurrentForTests!.Step.PinText == "3", "Enter does not capture the pin and go on.");
            await window.RunWorkForTests;

            Assert.True(window.IsRunningForTests);
            Assert.True(window.TargetsForTests[0].IsCapturedHere);
            Assert.True(window.IsLiveForTests);
            VirtualScope(window).KeyPress(Key.Down, RawInputModifiers.None, PhysicalKey.ArrowDown, null);
            Assert.Equal([-1], scope.TriggerSteps);

            // Its settings are known again once the key has reached the oscilloscope - and then the probe is felt.
            scope.Now = Air;
            await SaidUntil(window, "touch pin 3");

            // A pin captured before is live in a run too - its capture shown only as asked for.
            window.GoTo(0, setScope: false);
            Assert.True(window.IsLiveForTests);
            Assert.Equal("Show capture", OnScope<Button>(window, "ShowLiveButton").Content);
            VirtualScope(window).KeyPress(Key.Up, RawInputModifiers.None, PhysicalKey.ArrowUp, null);
            Assert.Equal([-1, 1], scope.TriggerSteps);

            // The run over, it is replayed again.
            VirtualScope(window).KeyPress(Key.Escape, RawInputModifiers.None, PhysicalKey.Escape, null);
            Assert.False(window.IsRunningForTests);
            Assert.True(window.IsReplayForTests);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // A key's step reaches the oscilloscope a moment after it is pressed: what was read before that is not taken for how it is set -
    // a capture would be stored with the settings before.
    // ###########################################################################################
    [Fact]
    public async Task After_a_key_the_settings_are_read_again_before_anything_is_felt()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            int settingsRead = scope.SettingsReads;
            VirtualScope(window).KeyPress(Key.Add, RawInputModifiers.None, PhysicalKey.NumPadAdd, null);
            await Until(() => scope.SettingsReads >= settingsRead + 2, "The settings are not read again.");
            scope.Now = OnPin;
            await Until(() => scope.DeepCaptures == 1, "The pin is not captured.");

            await CloseAsync(pane, window, host);
        });
    }

    // Lifted before Enter, the pin is waited for again - heard - and a capture that slipped is too. A ground pin waits for Enter as well.
    [Fact]
    public async Task With_ENTER_to_start_capture_a_slip_is_told_and_no_ground_pin_captures_itself()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            pane.EnterToCapture = true;
            BaselineCaptureWindow window = Open(pane);
            Assert.True(In<CheckBox>(window, "EnterToCaptureCheckBox").IsChecked);
            window.AtGroundAfterForTests = TimeSpan.FromSeconds(0.3);
            window.StartRun();
            await SaidUntil(window, "touch pin 1");
            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = OnPin;
            await SaidUntil(window, "Enter captures it");
            await SaidUntil(window, "On pin 1");

            scope.Now = Air;
            await SaidUntil(window, "The probe slipped - touch pin 1 - 1A again");
            Assert.Empty(scope.Beeps);

            // Back on it, and Enter: the capture is held against what the pin read - this one is the air's.
            scope.DeepParts.Enqueue(InTheAirCaptured());
            scope.Now = OnPin;
            await SaidUntil(window, "On pin 1");

            // Everything the run says from here is recorded: the slip is said until the next live reading, 40 ms later, which a
            // look at the notice now and then can miss.
            var said = new List<string>();
            using IDisposable listening = In<TextBlock>(window, "DeepNoticeText").GetObservable(BoldRuns.MarkedTextProperty)
                .Subscribe(new AnonymousObserver<string?>(text => said.Add(text ?? string.Empty)));
            VirtualScope(window).KeyPress(Key.Enter, RawInputModifiers.None, PhysicalKey.Enter, null);
            await Until(() => scope.DeepCaptures == 1 && !window.IsBusy, "Enter captures nothing.");
            await Until(
                () => said.Any(text => text.StartsWith("The probe slipped", StringComparison.Ordinal)),
                $"The run never says the probe slipped - it said: {string.Join(" | ", said)}");
            Assert.DoesNotContain(CaptureBeep.Lift, scope.Beeps);
            Assert.False(window.CurrentForTests!.IsCapturedHere);

            // A ground pin: Enter alone.
            scope.Now = Air;
            window.GoToPin("7", pickIt: true);
            await SaidUntil(window, "touch pin 7 - GND - Enter captures it");
            int captures = scope.DeepCaptures;
            await Task.Delay(700, TestContext.Current.CancellationToken);
            Dispatcher.UIThread.RunJobs();
            Assert.Equal(captures, scope.DeepCaptures);

            // Unchecked in the run: felt anew, and captured by itself.
            In<CheckBox>(window, "EnterToCaptureCheckBox").IsChecked = false;
            await Until(() => scope.DeepCaptures > captures, "The ground pin is not captured by itself.");
            await window.RunWorkForTests;

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // "ENTER to start each capture" goes by the live screen, which tells what the probe does: there in either way of capturing with a
    // model CRT can read the memory of, and with no other. A round goes without it too, each pin waiting for Enter or "Capture".
    // ###########################################################################################
    [Fact]
    public async Task ENTER_to_start_each_capture_goes_with_the_live_screen()
    {
        DraftSession session = this.thisDraft.Open();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, InTheAir());
            BaselineCaptureWindow window = Open(pane);
            Assert.True(In<CheckBox>(window, "EnterToCaptureCheckBox").IsEnabled);
            Assert.True(In<Button>(window, "RunButton").IsEnabled);

            Click(OnScope<Button>(window, "ImageModeButton"));
            Assert.True(In<CheckBox>(window, "EnterToCaptureCheckBox").IsEnabled);
            Assert.True(In<Button>(window, "RunButton").IsEnabled);

            // The same pane with another oscilloscope - never a second pane on the draft, which CRT never has.
            await Settled(pane, window);
            pane.CloseBaselineCaptureWindow();
            await window.LiveLoopForTests;
            pane.Scope = new FakeBaselineScope();

            window = Open(pane);
            Assert.False(In<CheckBox>(window, "EnterToCaptureCheckBox").IsEnabled);
            Assert.True(In<Button>(window, "RunButton").IsEnabled);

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

            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = OnPin;
            await Until(() => !window.IsRunningForTests, "The run does not stop.");

            Assert.Equal(1, scope.DeepCaptures);
            Assert.Equal(ComponentPaneWording.DeepCaptureFailed(VirtualScopeWording.ChannelOff), Said(window, "ProblemText"));

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // A run is shown in the virtual oscilloscope (owner requests, 2026-12-02: "I want the red dashed part to popout to its own window", and
    // 2026-12-05: "the controlling should only happen in the "virtual oscilloscope" window"): what is shown of the pin, what to do now, the
    // live screen, its settings in it, the baseline and its fields - following the run from pin to pin, while the page keeps its picture
    // and fields. It STAYS as the run ends ("Do not auto-close the window, as I cannot finish processing the image before it closes"), and
    // closed by hand a run ends and nothing is live any more.
    // ###########################################################################################
    [Fact]
    public async Task A_run_is_shown_in_the_virtual_oscilloscope()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            await Until(() => window.LiveFrameForTests is not null, "The live screen is not read.");
            BaselineRunWindow run = window.RunWindowForTests!;

            Click(In<Button>(window, "RunButton"));
            Assert.Same(run, window.RunWindowForTests);
            Assert.True(run.IsVisible);
            Assert.Same(window, run.Owner);
            Assert.Equal(ScopeFormatting.BuildOscilloscopeWindowTitle(VirtualScopeWording.RunWindowTitle("U27"), true, true, true), run.Title);
            Assert.All(new[] { In<Control>(window, "PicturesPanel"), In<Grid>(window, "FactsGrid") }, part => Assert.True(part.IsVisible));

            await SaidUntil(window, "touch pin 1");
            Assert.Equal(window.RunSaidForTests, SaidIn(run, "SaidText"));
            Assert.Equal(Said(window, "CurrentText"), SaidIn(run, "CurrentText"));
            Assert.Contains("1A", SaidIn(run, "CurrentText"), StringComparison.Ordinal);
            Assert.False(run.GetControl<Button>("CancelDeepButton").IsVisible);

            // The settings as the oscilloscope says them, and which way it triggers.
            Assert.Equal(["1µs", "1V", "1.5V", "Rising", "0V"], Values(run));

            // And beside the graph (owner request, 2026-12-03) - its duty cycle too (2026-12-04).
            Assert.Equal(["Vpp", "Vmax", "Vavg", "Vmin", "Duty", "Frequency"], run.GetControl<VirtualScopeView>("ScreenView").Readings.Select(reading => reading.Name));
            Assert.False(run.GetControl<PulsePicker>("PulsePicker").IsVisible);

            // The current and active baseline, and its fields.
            Assert.True(run.GetControl<Border>("BaselineFrame").IsVisible);
            Assert.Equal("Current and active baseline   50µs, 1V, 1.5V", SaidIn(run, "BaselineHeaderText"));
            Assert.Equal((false, false, true), (Shows(run, "SetThumbnailButton"), Shows(run, "ShowLiveButton"), Shows(run, "RunButton")));
            Assert.Equal(ComponentPaneWording.StopCapturing, run.GetControl<Button>("RunButton").Content);
            List<string> fields = run.GetControl<Grid>("FactsGrid").Children.OfType<TextBlock>().Where(block => block.IsVisible).Select(BoldRuns.TextOf).ToList();
            Assert.Contains(ComponentPaneWording.FactMachineState, fields);
            Assert.Contains("At the READY prompt", fields);

            // On to the next pin.
            await TouchAndLift(window, scope);
            Assert.Contains("1Y", SaidIn(run, "CurrentText"), StringComparison.Ordinal);
            Assert.Contains("1 of 2", SaidIn(run, "ProgressText"), StringComparison.Ordinal);

            // Done: it stays, the last capture replayed in it - waiting to be set as its baseline, not green - and the button that stops a
            // round gone.
            await SaidUntil(window, "touch pin 3");
            await TouchAndLift(window, scope);
            Assert.False(window.IsRunningForTests);
            Assert.Same(run, window.RunWindowForTests);
            Assert.True(run.IsVisible);
            Assert.False(Shows(run, "RunButton"));
            Assert.Equal(VirtualScopeWording.RunDone, SaidIn(run, "SaidText"));
            Assert.True(window.IsReplayForTests);
            Assert.True(run.GetControl<VirtualScopeView>("ScreenView").CanMove);
            int sent = scope.TriggersSet.Count;
            PickTriggerTypeIn(run, 1);
            Assert.Equal(TriggerEdges.Falling, window.ReplayViewForTests!.TriggerSlope);
            Assert.Equal("Falling", Values(run)[3]);
            Assert.Equal(sent, scope.TriggersSet.Count);
            Assert.StartsWith(ComponentPaneWording.RunCaptureWaiting, SaidIn(run, "LiveHeaderText"), StringComparison.Ordinal);
            Assert.DoesNotContain("Captured", run.GetControl<Border>("LiveFrame").Classes);
            Assert.True(Shows(run, "SetThumbnailButton"));
            Assert.Equal(ComponentPaneWording.SetViewAsBaseline, run.GetControl<Button>("SetThumbnailButton").Content);
            Assert.True(In<Control>(window, "PicturesPanel").IsVisible);

            run.Close();
            Assert.Null(window.RunWindowForTests);
            Assert.False(window.IsLiveForTests);
            Assert.False(window.IsReplayForTests);
            Assert.All(new[] { In<Control>(window, "PicturesPanel"), In<Grid>(window, "FactsGrid") }, part => Assert.True(part.IsVisible));

            await CloseAsync(pane, window, host);
        });
    }

    // The oscilloscope is turned from it: at a control in its screen by the wheel, a drag or an arrow, by its markers, and by the keys.
    [Fact]
    public async Task In_the_runs_window_the_oscilloscope_is_turned()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            BaselineRunWindow run = window.RunWindowForTests!;
            await SaidUntil(window, "touch pin 1");
            Tick();

            VirtualScopeView turned = run.GetControl<VirtualScopeView>("ScreenView");
            Point InRun(int control, bool up = true) => turned.TranslatePoint(turned.ControlForTests(control, up), run)!.Value;

            run.MouseWheel(InRun(2), new Vector(0, 1));
            Assert.Equal([1], scope.TriggerSteps);

            run.MouseDown(InRun(2, up: false), MouseButton.Left);
            run.MouseUp(InRun(2, up: false), MouseButton.Left);
            Assert.Equal([1, -1], scope.TriggerSteps);

            run.MouseDown(InRun(0), MouseButton.Left);
            run.MouseMove(InRun(0) - new Point(0, DialTurns.DragPixelsPerStep * 2));
            run.MouseUp(InRun(0) - new Point(0, DialTurns.DragPixelsPerStep * 2), MouseButton.Left);
            Assert.Equal([1, 1], scope.TimeDivSteps);

            run.MouseWheel(InRun(1), new Vector(0, 1));
            Assert.Equal([2.0], scope.VoltsDivSet);
            run.MouseWheel(InRun(4), new Vector(0, -1));
            Assert.Equal([-1], scope.ZeroSteps);

            // And what it triggers on (owner request, 2026-12-04: "also be something that can be set by the scope").
            PickTriggerTypeIn(run, 1);
            Assert.Equal(TriggerEdges.Falling, scope.TriggersSet[^1].Edge);

            // The level's marker and 0 V's on its screen.
            VirtualScopeView screen = run.GetControl<VirtualScopeView>("ScreenView");
            run.MouseWheel(screen.TranslatePoint(screen.LevelMarkerForTests!.Value, run)!.Value, new Vector(0, 1));
            run.MouseWheel(screen.TranslatePoint(screen.ZeroMarkerForTests!.Value, run)!.Value, new Vector(0, -1));
            Assert.Equal([1, -1, 1], scope.TriggerSteps);
            Assert.Equal([-1, -1], scope.ZeroSteps);

            // The keys are the capture window's.
            run.KeyPress(Key.Up, RawInputModifiers.None, PhysicalKey.ArrowUp, null);
            Assert.Equal([1, -1, 1, 1], scope.TriggerSteps);
            run.KeyPress(Key.Right, RawInputModifiers.None, PhysicalKey.ArrowRight, null);
            await Until(() => window.CurrentForTests!.Step.PinText == "3", "Right does not go on.");

            // Escape stops the run, and then closes that window alone.
            run.KeyPress(Key.Escape, RawInputModifiers.None, PhysicalKey.Escape, null);
            Assert.False(window.IsRunningForTests);
            Assert.True(run.IsVisible);
            Assert.Equal((false, true), (Shows(run, "SaidText"), Shows(run, "IdleText")));
            run.KeyPress(Key.Escape, RawInputModifiers.None, PhysicalKey.Escape, null);
            Assert.False(run.IsVisible);
            Assert.True(window.IsVisible);

            await CloseAsync(pane, window, host);
        });

    }

    // ###########################################################################################
    // "I need to also to be able to select the thumbnail image in here" (owner, 2026-12-02): once the run is over every capture is looked
    // through in its window - zoomed, and set as the baseline with that view, a step of the draft (owner request, 2026-12-10: until then the
    // current and active baseline beside it is the draft's as it was).
    // ###########################################################################################
    [Fact]
    public async Task In_the_runs_window_a_view_is_set_as_the_thumbnail()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            BaselineRunWindow run = window.RunWindowForTests!;
            await SaidUntil(window, "touch pin 1");
            Assert.Equal("Current and active baseline   50µs, 1V, 1.5V", SaidIn(run, "BaselineHeaderText"));
            await TouchAndLift(window, scope);

            // Pin 3 live, not captured yet: its baseline as it is.
            await SaidUntil(window, "touch pin 3");
            Assert.True(Shows(run, "BaselineFrame"));
            Assert.StartsWith(ComponentPaneWording.PictureActive, SaidIn(run, "BaselineHeaderText"), StringComparison.Ordinal);
            await TouchAndLift(window, scope);

            // Back to pin 1: zoomed in on its screen, and set.
            Click(run.GetControl<Button>("PreviousButton"));
            Assert.Equal("1", window.CurrentForTests!.Step.PinText);
            Tick();
            VirtualScopeView screen = run.GetControl<VirtualScopeView>("ScreenView");
            Point middle = screen.TranslatePoint(screen.PlaceForTests(0), run)!.Value;
            run.MouseWheel(middle, new Vector(0, 1));
            double zoomed = window.ReplayViewForTests!.SecondsPerDivision;
            Assert.Equal(5e-6, zoomed, 12);
            Assert.Equal(OnScope<VirtualScopeView>(window, "ScreenView").ControlValues[0], Values(run)[0]);

            // Its thumbnail - the line's and the pane's - shows it at once (owner request, 2026-12-04: "When I click the "Set view as
            // thumbnail", then I want it to reflect instantly in the thumbnails for it").
            ComponentPaneBaselineRow row = window.CurrentForTests!.Row!;
            await Until(() => row.Thumbnail is not null, "The baseline's thumbnail is not drawn.");
            Avalonia.Media.Imaging.Bitmap before = row.Thumbnail!;

            // In this window too: ONE baseline, the draft's - the earlier one while the capture waits - and it follows (owner requests,
            // 2026-12-04: "I do expect it will update that thumbnail in the top-right corner, as this is then the new baseline", then "I
            // always only want to see ONE previous baseline"; 2026-12-10: "Until this is clicked then I want to see the old baseline image").
            Image shown = run.GetControl<Image>("BaselineImage");
            Assert.True(Shows(run, "BaselineFrame"));
            Assert.Equal("Current and active baseline   50µs, 1V, 1.5V", SaidIn(run, "BaselineHeaderText"));
            Avalonia.Media.IImage? shownBefore = shown.Source;
            Assert.NotNull(shownBefore);
            Assert.Equal("Set view as baseline", run.GetControl<Button>("SetThumbnailButton").Content);
            Assert.Equal("Scope baseline/U27_1.png", Baselines(session).Single(baseline => baseline.Pin == "1").File);

            Click(run.GetControl<Button>("SetThumbnailButton"));
            await window.SettingForTests;
            Assert.NotSame(before, row.Thumbnail);
            Dispatcher.UIThread.RunJobs();
            await window.ImagesReadForTests;
            Dispatcher.UIThread.RunJobs();
            Assert.NotNull(shown.Source);
            Assert.NotSame(shownBefore, shown.Source);
            Assert.StartsWith("Current and active baseline   5µs, ", SaidIn(run, "BaselineHeaderText"), StringComparison.Ordinal);
            ComponentImageEntry set = Baselines(session).Single(baseline => baseline.Pin == "1");
            Assert.NotEmpty(set.ThumbnailView);
            Assert.Equal(VirtualScopeWording.TimeDiv(zoomed), MicroSign.Shown(set.TimeDiv));

            // Paused and played by a click on it, and as captured again.
            run.MouseDown(middle, MouseButton.Left);
            run.MouseUp(middle, MouseButton.Left);
            Assert.Equal("Play", run.GetControl<Button>("PauseReplayButton").Content);
            Click(run.GetControl<Button>("PauseReplayButton"));
            Assert.Equal("Pause", run.GetControl<Button>("PauseReplayButton").Content);
            Click(run.GetControl<Button>("AsCapturedButton"));
            Assert.Equal(1e-5, window.ReplayViewForTests!.SecondsPerDivision);

            // On to the next, and live, where a capture waits to be set as the baseline and stays on the screen.
            Click(run.GetControl<Button>("NextButton"));
            Assert.Equal("3", window.CurrentForTests!.Step.PinText);
            Click(run.GetControl<Button>("ShowLiveButton"));
            Assert.True(window.IsLiveForTests);
            Assert.False(screen.CanMove);
            Assert.True(await window.CaptureCurrentAsync());
            Assert.True(window.TargetsForTests[2].IsWaiting);
            Assert.True(window.IsReplayForTests);

            // Begun again on the page - every pin checked captured, it goes round them again (owner report, 2026-12-04) - and stopped here.
            Click(In<Button>(window, "RunButton"));
            Assert.True(window.IsRunningForTests);
            Assert.Equal("3", window.CurrentForTests!.Step.PinText);
            Click(run.GetControl<Button>("RunButton"));
            Assert.False(window.IsRunningForTests);

            await CloseAsync(pane, window, host);
            Assert.False(run.IsVisible);
        });
    }

    // ###########################################################################################
    // In a run too: a pin captured before has its capture shown as asked for, and the run waits - the keys the replay's, nothing felt,
    // a touch captures nothing - until the oscilloscope is shown live again, or another pin is.
    // ###########################################################################################
    [Fact]
    public async Task In_a_run_a_capture_is_looked_at_while_the_run_waits()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            BaselineRunWindow run = window.RunWindowForTests!;
            await SaidUntil(window, "touch pin 1");
            await TouchAndLift(window, scope);
            await SaidUntil(window, "touch pin 3");

            Click(run.GetControl<Button>("PreviousButton"));
            Assert.True(window.IsLiveForTests);
            Click(run.GetControl<Button>("ShowLiveButton"));
            Assert.True(window.IsReplayForTests);
            Assert.True(window.IsRunningForTests);
            Assert.Equal(VirtualScopeWording.RunHeldForCapture, SaidIn(run, "SaidText"));
            Assert.Equal("Show live", run.GetControl<Button>("ShowLiveButton").Content);

            run.KeyPress(Key.Subtract, RawInputModifiers.None, PhysicalKey.NumPadSubtract, null);
            Assert.Equal(1e-5, window.ReplayViewForTests!.SecondsPerDivision);
            Assert.Empty(scope.TimeDivSteps);

            // Set as the baseline with that view.
            Assert.Equal("Scope baseline/U27_1.png", Baselines(session).Single(baseline => baseline.Pin == "1").File);
            Click(run.GetControl<Button>("SetThumbnailButton"));
            await window.SettingForTests;
            Assert.Equal("10us", Baselines(session).Single(baseline => baseline.Pin == "1").TimeDiv);
            Assert.True(window.IsReplayForTests);

            scope.Now = OnPin;
            await Task.Delay(600, TestContext.Current.CancellationToken);
            Dispatcher.UIThread.RunJobs();
            Assert.Equal(1, scope.DeepCaptures);

            // Live again, the probe is seen in the air first.
            scope.Now = Air;
            Click(run.GetControl<Button>("ShowLiveButton"));
            Assert.True(window.IsLiveForTests);
            await SaidUntil(window, "touch pin 1");

            // Shown again, and on to the next pin: live, and captured as ever.
            Click(run.GetControl<Button>("ShowLiveButton"));
            run.KeyPress(Key.Right, RawInputModifiers.None, PhysicalKey.ArrowRight, null);
            await Until(() => window.CurrentForTests!.Step.PinText == "3", "Right does not go on.");
            Assert.True(window.IsLiveForTests);
            await SaidUntil(window, "touch pin 3");
            await TouchAndLift(window, scope);
            Assert.Equal(VirtualScopeWording.RunDone, window.RunSaidForTests);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // "When in "Automatic run" window, then clicking the "Current and active baseline" thumbnail only opens it in a new static window - not
    // in the "virtual scope" window?" (owner report, 2026-12-04): in a run too the baseline replays as it is pointed at, and on the screen as
    // it is clicked - turned there and set as the baseline's view - while the run waits, as for a capture looked at, until "Show live".
    // ###########################################################################################
    [Fact]
    public async Task In_a_run_the_current_baseline_is_replayed_on_the_screen_while_the_run_waits()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            var viewers = new List<WorklogPhotoViewerWindow>();
            BaselineCaptureWindow window = Open(pane, viewers);
            window.StartRun();
            BaselineRunWindow run = window.RunWindowForTests!;
            await SaidUntil(window, "touch pin 1");
            await TouchAndLift(window, scope);
            await SaidUntil(window, "touch pin 3");

            // Pin 1's capture set as its baseline as it waits.
            await SetWaiting(window);
            string timeDiv = MicroSign.Shown(Baselines(session).Single(baseline => baseline.Pin == "1").TimeDiv);

            // Back to pin 1, live: its baseline is the capture just taken, a recording.
            Click(run.GetControl<Button>("PreviousButton"));
            Assert.True(window.IsLiveForTests);
            Assert.StartsWith($"Current and active baseline   {timeDiv}, ", SaidIn(run, "BaselineHeaderText"), StringComparison.Ordinal);

            // Pointed at, it replays in its picture.
            RecordingHoverReplay hover = run.GetControl<RecordingHoverReplay>("BaselineHover");
            await hover.PointAsync(true);
            Assert.True(hover.IsReplayingForTests);
            await hover.PointAsync(false);

            // Clicked, on the screen - no picture opened on its own - and the run waits.
            Press(run, run.GetControl<Panel>("BaselinePicture"));
            await Until(() => window.IsBaselineOnScreenForTests, "The baseline is not replayed on the run's screen.");
            Assert.Empty(viewers);
            Assert.True(window.IsRunningForTests);
            Assert.Equal(VirtualScopeWording.RunHeldForBaseline, SaidIn(run, "SaidText"));
            Assert.StartsWith($"{ComponentPaneWording.ScreenCaptured}   {timeDiv}, ", SaidIn(run, "LiveHeaderText"), StringComparison.Ordinal);
            Assert.Equal("Show live", run.GetControl<Button>("ShowLiveButton").Content);
            Assert.True(Shows(run, "SetThumbnailButton"));

            // The keys turn it, not the oscilloscope; set as the baseline's view.
            // (Turned shorter: captured at this model's longest, 10 us a division, it goes no longer.)
            double before = window.ReplayViewForTests!.SecondsPerDivision;
            run.KeyPress(Key.Add, RawInputModifiers.None, PhysicalKey.NumPadAdd, null);
            double turned = window.ReplayViewForTests!.SecondsPerDivision;
            Assert.NotEqual(before, turned);
            Assert.Empty(scope.TimeDivSteps);
            Click(run.GetControl<Button>("SetThumbnailButton"));
            Assert.Equal(BaselineSettingWords.TimeDiv(turned), Baselines(session).Single(baseline => baseline.Pin == "1").TimeDiv);
            Assert.True(window.IsBaselineOnScreenForTests);

            // Nothing is felt meanwhile.
            scope.Now = OnPin;
            await Task.Delay(600, TestContext.Current.CancellationToken);
            Dispatcher.UIThread.RunJobs();
            Assert.Equal(1, scope.DeepCaptures);

            // Live again, the probe is seen in the air first.
            scope.Now = Air;
            Click(run.GetControl<Button>("ShowLiveButton"));
            Assert.True(window.IsLiveForTests);
            Assert.False(window.IsBaselineOnScreenForTests);
            await SaidUntil(window, "touch pin 1");

            await CloseAsync(pane, window, host);
        });
    }

    // Closed by hand it stops the run, a capture under way called off from it as from the capture window - and it opens where it was left.
    [Fact]
    public async Task The_runs_window_closed_stops_the_run_and_it_opens_where_it_was_left()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            WindowPlace? remembered = null;
            pane.RunWindowPlace = () => remembered ?? new WindowPlace("Normal", 1300, 800, 70, 80);
            pane.RememberRunWindowPlace = place => remembered = place;
            BaselineCaptureWindow window = Open(pane);

            window.StartRun();
            BaselineRunWindow run = window.RunWindowForTests!;
            Assert.Equal((1300d, 800d, new PixelPoint(70, 80)), (run.Width, run.Height, run.Position));
            run.Position = new PixelPoint(90, 100);
            Dispatcher.UIThread.RunJobs();
            run.Close();
            Assert.False(window.IsRunningForTests);
            Assert.Null(window.RunWindowForTests);
            Assert.True(In<Control>(window, "PicturesPanel").IsVisible);
            Assert.Equal(new WindowPlace("Normal", 1300, 800, 90, 100), remembered);

            window.StartRun();
            run = window.RunWindowForTests!;
            Assert.Equal(new PixelPoint(90, 100), run.Position);
            await SaidUntil(window, "touch pin 1");
            scope.DeepGate = new TaskCompletionSource();
            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = OnPin;
            await Until(() => run.GetControl<Button>("CancelDeepButton").IsVisible, "A capture under way cannot be called off.");
            Click(run.GetControl<Button>("CancelDeepButton"));
            await Until(() => !window.IsRunningForTests, "The run does not stop.");
            Assert.False(window.CurrentForTests!.IsCapturedHere);

            // Begun on the page and stopped from it - the same window - and the capture window closed under it.
            scope.DeepGate = null;
            scope.Now = Air;
            Click(In<Button>(window, "RunButton"));
            Assert.True(window.IsRunningForTests);
            Assert.Same(run, window.RunWindowForTests);
            Click(run.GetControl<Button>("RunButton"));
            Assert.False(window.IsRunningForTests);
            Assert.True(run.IsVisible);

            window.StartRun();
            await CloseAsync(pane, window, host);
            Assert.False(run.IsVisible);
            Assert.False(window.IsRunningForTests);
        });
    }

    private static bool Shows(BaselineRunWindow run, string name) => run.GetControl<Control>(name).IsVisible;

    private static string SaidIn(BaselineRunWindow run, string name) => BoldRuns.TextOf(run.GetControl<TextBlock>(name));

    // What the controls in its screen say.
    private static IReadOnlyList<string> Values(BaselineRunWindow run) => run.GetControl<VirtualScopeView>("ScreenView").ControlValues;

    // A kind of trigger picked in the run window's "Trigger type".
    private static void PickTriggerTypeIn(BaselineRunWindow run, int type)
    {
        Tick();
        VirtualScopeView screen = run.GetControl<VirtualScopeView>("ScreenView");
        Point at = screen.TranslatePoint(screen.TriggerTypeForTests(type), run)!.Value;
        run.MouseMove(at);
        run.MouseDown(at, MouseButton.Left);
        run.MouseUp(at, MouseButton.Left);
    }

    private static void Tick()
    {
        Dispatcher.UIThread.RunJobs();
        AvaloniaHeadlessPlatform.ForceRenderTimerTick();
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
            VirtualScope(window).KeyPress(Key.Escape, RawInputModifiers.None, PhysicalKey.Escape, null);
            Assert.False(window.IsRunningForTests);
            Assert.Empty(window.RunSaidForTests);
            Assert.True(window.IsVisible);

            window.StartRun();
            await SaidUntil(window, "touch pin 1");
            scope.DeepGate = new TaskCompletionSource();
            await Until(() => window.IsProbeReadyForTests, "The round never sees the probe in the air.");
            scope.Now = OnPin;
            await Until(() => scope.DeepCaptures == 1, "No capture began.");
            VirtualScope(window).KeyPress(Key.Escape, RawInputModifiers.None, PhysicalKey.Escape, null);
            await Until(() => !window.IsRunningForTests, "The run does not stop.");

            Assert.False(window.CurrentForTests!.IsCapturedHere);
            Assert.True(window.IsVisible);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // Owner report, 2026-12-02: "It now states the scope is not connected, though the window title clearly shows it is connected". The
    // oscilloscope gone for a moment, the run waits for it and goes on once it is back - the probe seen in the air again, the
    // settings read again - and nothing says it is gone any more.
    // ###########################################################################################
    [Fact]
    public async Task A_run_waits_for_an_oscilloscope_that_is_gone_and_goes_on_once_it_is_back()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            pane.ShowScopeConnected(false);
            Assert.True(window.IsRunningForTests);
            Assert.Equal(VirtualScopeWording.RunScopeGone, window.RunSaidForTests);

            // Its own window stays, with nothing on the screen that is not there - never a capture replayed in its place.
            BaselineRunWindow run = window.RunWindowForTests!;
            Assert.True(run.IsVisible);
            Assert.Equal(VirtualScopeWording.RunScopeGone, SaidIn(run, "SaidText"));
            Assert.Equal(["-", "-", "-", "-", "-"], Values(run));
            Assert.Null(run.GetControl<VirtualScopeView>("ScreenView").LevelDrawnForTests);

            // Nothing can be captured meanwhile, and trying to does not end the run.
            VirtualScope(window).KeyPress(Key.Enter, RawInputModifiers.None, PhysicalKey.Enter, null);
            await window.RunWorkForTests;
            Assert.Equal((0, true), (scope.DeepCaptures, window.IsRunningForTests));
            Assert.True(In<Button>(window, "RunButton").IsEnabled);

            pane.ShowScopeConnected(true);
            await SaidUntil(window, "touch pin 1");
            Assert.False(In<TextBlock>(window, "ProblemText").IsVisible);
            Assert.Equal("1.5V", Values(run)[2]);
            await TouchAndLift(window, scope);
            Assert.Equal("3", window.CurrentForTests!.Step.PinText);

            // Gone with a pin captured before shown: not its capture either.
            window.GoTo(0, setScope: false);
            pane.ShowScopeConnected(false);
            Assert.False(window.IsReplayForTests);
            Assert.Contains("Live", SaidIn(run, "LiveHeaderText"), StringComparison.Ordinal);
            pane.ShowScopeConnected(true);
            window.GoTo(2, setScope: false);

            // Gone in the middle of a reading, with nothing said of it: read on once it answers again.
            await SaidUntil(window, "touch pin 3");
            scope.Now = null;
            scope.LiveFrames.Clear();
            int reads = scope.LiveReads;
            await Until(() => scope.LiveReads >= reads + 2, "It is not asked again.");
            Assert.True(window.IsRunningForTests);
            scope.Now = Air;
            await TouchAndLift(window, scope);
            Assert.Equal(VirtualScopeWording.RunDone, window.RunSaidForTests);

            await CloseAsync(pane, window, host);
        });
    }

    // Not in a run, the oscilloscope gone is said by its notice alone - and the live screen is read on once it is back.
    [Fact]
    public async Task An_oscilloscope_that_is_back_is_shown_live_again()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);

            pane.ShowScopeConnected(false);
            Assert.True(In<Border>(window, "NoScopeNotice").IsVisible);
            Assert.False(window.IsLiveForTests);

            pane.ShowScopeConnected(true);
            Assert.False(In<Border>(window, "NoScopeNotice").IsVisible);
            Assert.True(window.IsLiveForTests);
            int reads = scope.LiveReads;
            await Until(() => scope.LiveReads >= reads + 2, "The live screen is not read on.");

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // The other way of capturing chosen, or the window closed: the round ends with each - the virtual oscilloscope staying with the first,
    // going with the second - the oscilloscope put back as each found it, and nothing captured once it is closed.
    // ###########################################################################################
    [Fact]
    public async Task The_run_ends_with_another_capture_mode_and_as_the_window_closes()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);

            window.StartRun();
            Click(OnScope<Button>(window, "ImageModeButton"));
            Assert.False(window.IsRunningForTests);
            Assert.NotNull(window.RunWindowForTests);
            Assert.Equal(1, scope.DeepRunsEnded);
            Click(OnScope<Button>(window, "DeepModeButton"));

            // Closed in a round: over, the virtual oscilloscope with it.
            window.StartRun();
            await SaidUntil(window, "touch pin 1");
            BaselineRunWindow run = window.RunWindowForTests!;
            window.Close();
            Assert.False(window.IsRunningForTests);
            Assert.Null(window.RunWindowForTests);
            Assert.False(run.IsVisible);
            Assert.Equal(2, scope.DeepRunsEnded);

            // Nothing is captured once it is closed.
            scope.Now = OnPin;
            await Task.Delay(500, TestContext.Current.CancellationToken);
            Dispatcher.UIThread.RunJobs();
            Assert.Equal(0, scope.DeepCaptures);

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

    // ###########################################################################################
    // A ROUND GOES ROUND EVERY PIN CHECKED, from the pin shown, captured before or not (owner report, 2026-12-04: "when I have captured a
    // deep scan, and I actually want to do the same again, then I click again the "Start automatic run", but it does not do anything?") -
    // each into the draft again - and done. WITH NONE CHECKED, THE PIN SELECTED ALONE (owner request, 2026-12-06: "If either no pins are
    // checked in its checkbox or one pin is checked ... rename the button ... to "Capture baseline for pin [4]""); with neither, it says
    // so and nothing starts.
    // ###########################################################################################
    [Fact]
    public async Task A_round_goes_round_the_pins_checked_from_the_pin_shown_else_the_pin_selected_alone()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = InTheAir();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);

            // Pins 1 and 3 checked, each captured by hand.
            Assert.True(await window.CaptureCurrentAsync());
            window.GoTo(2, setScope: false);
            Assert.True(await window.CaptureCurrentAsync());
            Assert.All(window.TargetsForTests.Where(target => target.IsPicked), target => Assert.True(target.IsCapturedHere));

            // Round again, from the pin shown.
            window.StartRun();
            Assert.True(window.IsRunningForTests);
            Assert.Equal("3", window.CurrentForTests!.Step.PinText);
            Assert.Contains("1 - 1A", BoldRuns.TextOf(In<TextBlock>(window, "NextText")), StringComparison.Ordinal);

            await SaidUntil(window, "touch pin 3");
            await TouchAndLiftAgain(window, scope);
            Assert.True(window.IsRunningForTests);
            Assert.Equal("1", window.CurrentForTests!.Step.PinText);
            Assert.Equal(ComponentPaneWording.RunShownIsLast, BoldRuns.TextOf(In<TextBlock>(window, "NextText")));

            await SaidUntil(window, "touch pin 1");
            await TouchAndLiftAgain(window, scope);
            Assert.False(window.IsRunningForTests);
            Assert.Equal(VirtualScopeWording.RunDone, window.RunSaidForTests);

            // None checked: the pin selected alone - begun and stopped by the page's button.
            window.PickPins(_ => []);
            Assert.True(window.GoToPin("5", pickIt: false));
            Button run = In<Button>(window, "RunButton");
            Assert.Equal("Capture baseline for pin [5]", RunLabel(window));
            Click(run);
            Assert.True(window.IsRunningForTests);
            Assert.Equal("5", window.CurrentForTests!.Step.PinText);
            Assert.Equal(ComponentPaneWording.RunShownIsLast, BoldRuns.TextOf(In<TextBlock>(window, "NextText")));
            Assert.Equal(ComponentPaneWording.StopCapturing, RunLabel(window));
            Click(run);
            Assert.False(window.IsRunningForTests);

            // Neither - the window as it opens, no pin checked or selected: said, and nothing starts.
            await Settled(pane, window);
            pane.CloseBaselineCaptureWindow();
            await window.LiveLoopForTests;

            BaselineCaptureWindow fresh = pane.OpenBaselineCaptureWindow()!;
            Assert.Equal(-1, fresh.CurrentIndexForTests);
            Assert.False(In<Button>(fresh, "RunButton").IsEnabled);
            fresh.StartRun();
            Assert.False(fresh.IsRunningForTests);
            Assert.Equal(ComponentPaneWording.RunNothingPicked, Said(fresh, "ProblemText"));

            await CloseAsync(pane, fresh, host);
        });
    }

    // The probe put on a pin captured already, which is captured again - and lifted.
    private static async Task TouchAndLiftAgain(BaselineCaptureWindow window, FakeBaselineScope scope)
    {
        int captured = scope.DeepCaptures;

        scope.Now = OnPin;
        await Until(() => scope.DeepCaptures > captured, "The pin is not captured again.");
        await window.RunWorkForTests;
        Assert.Equal(captured + 1, scope.DeepCaptures);
        scope.Now = Air;
    }
}
