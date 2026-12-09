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

    private static VirtualScopeFrame Level(byte level) => Screen(_ => level);

    private static VirtualScopeFrame Screen(Func<int, byte> codeAt)
    {
        var channel = new VirtualScopeChannelSettings(1, 1, 0, "DC", ScreenScale);
        var settings = new VirtualScopeSettings(1e-6, 0, 1e9, "EDGE", "CHAN1", 1.5, "POS", "AUTO", [channel]);
        byte[] codes = [.. Enumerable.Range(0, 1400).Select(codeAt)];
        return new VirtualScopeFrame(settings, [new VirtualScopeChannel(channel, codes, ScreenScale.VoltsOf(codes))]);
    }

    // A pin at 3 V, as it is captured - and what is captured once the probe has slipped off it.
    private static DeepTrace Captured() => Steady(175);

    private static DeepTrace InTheAirCaptured() => Steady(100);

    private static DeepTrace Steady(byte code, double offset = 0)
    {
        var preamble = new WaveformPreamble(50_000, 1e-9, -25e-6, 0, 0.04, 100, 0);
        var channel = new VirtualScopeChannelSettings(1, 1, offset, "DC", preamble);
        var settings = new VirtualScopeSettings(2e-6, 0, 1e9, "EDGE", "CHAN1", 1.5, "POS", "AUTO", [channel]);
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

    // The probe put on the pin shown, which is captured into the draft - and lifted.
    private static async Task TouchAndLift(BaselineCaptureWindow window, FakeBaselineScope scope)
    {
        BaselineCaptureTarget shown = window.CurrentForTests!;
        int captured = scope.DeepCaptures;

        scope.Now = OnPin;
        await Until(() => shown.IsCaptured, "The pin is not captured.");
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

            // As part of a run, the settings read a moment ago handed along - and the oscilloscope put back once, as it ends.
            Assert.All(scope.DeepAsked, asked => Assert.NotNull(asked!.Settings));
            Assert.Equal(1, scope.DeepRunsEnded);

            // Set as the contributor set it, all through.
            Assert.Empty(scope.Applied);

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
            scope.Now = OnPin;
            await Until(() => window.TargetsForTests[0].IsCaptured, "It is not captured again.");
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

            scope.Now = OnPin;
            await Until(() => scope.DeepCaptures == 1, "Pin 1 is not captured.");
            scope.Now = Air;
            scope.DeepGate.SetResult();

            await SaidUntil(window, "Its pattern is longer than the capture");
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
            Assert.True(window.TargetsForTests[0].IsCaptured);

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
            scope.Now = OnPin;
            await SaidUntil(window, "The probe slipped - touch pin 1 - 1A again");
            Assert.False(window.CurrentForTests!.IsCaptured);
            Assert.DoesNotContain(CaptureBeep.Lift, scope.Beeps);

            await Until(() => window.TargetsForTests[0].IsCaptured, "It is not captured again.");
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

            ComponentImageEntry first = Baselines(session)[0];
            Assert.NotEqual(string.Empty, first.ThumbnailView);
            Assert.Equal(1e-6, RecordingView.TryRead(first.ThumbnailView)!.SecondsPerDivision, 15);
            Assert.Equal("1us", first.TimeDiv);
            Assert.Empty(scope.Applied);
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
            scope.Now = OnPin;
            await Until(() => scope.DeepCaptures == 1, "Pin 1 is not captured.");
            scope.Now = Air;
            scope.DeepGate.SetResult();

            await SaidUntil(window, $"Its pattern is longer than the capture - touch pin 1 - 1A again, captured at {MicroSign.Shown("10us")} a division");
            Assert.False(window.TargetsForTests[0].IsCaptured);
            Assert.Equal("1", window.CurrentForTests!.Step.PinText);
            Assert.Equal("Scope baseline/U27_1.png", Baselines(session)[0].File);
            Assert.Equal(1, scope.Beeps.Count(beep => beep == CaptureBeep.Again));
            Assert.True(window.IsRunningForTests);

            // Triggered in the middle of its 0 to 3 V swing - where it was captured at too.
            ComponentImageEntry set = Assert.Single(scope.Applied);
            Assert.Equal(("1", "10us", string.Empty, "1.5V"), (set.Pin, set.TimeDiv, set.VoltsDiv, set.TriggerLevelVolts));

            // In the air it stays said - and touched again, the same pin is captured, and the round's time per division put back.
            int reads = scope.LiveReads;
            await Until(() => scope.LiveReads > reads + 12, "The live screen is not read on.");
            Assert.Contains("touch pin 1 - 1A again", window.RunSaidForTests, StringComparison.Ordinal);

            await TouchAndLift(window, scope);
            Assert.Equal(2, scope.DeepCaptures);
            Assert.Equal("3", window.CurrentForTests!.Step.PinText);
            await Until(() => TimeDivsSet(scope).Count == 2, "The time per division is not put back.");
            Assert.Equal(["10us", "1us"], TimeDivsSet(scope));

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

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.StartRun();
            await SaidUntil(window, "touch pin 1");

            scope.Now = OnPin;
            await SaidUntil(window, "Its pattern is longer than the capture - touch pin 1 - 1A again, captured at 1ms a division");
            Assert.False(window.TargetsForTests[0].IsCaptured);

            ComponentImageEntry set = Assert.Single(scope.Applied);
            Assert.Equal(("1", "1ms", string.Empty, "0.7V"), (set.Pin, set.TimeDiv, set.VoltsDiv, set.TriggerLevelVolts));

            // Held on, the same pin is captured again - and in, the round's own settings are put back.
            await Until(() => window.TargetsForTests[0].IsCaptured, "Pin 1 is not captured again.");
            await window.RunWorkForTests;
            await Until(() => scope.Applied.Count == 2, "The round's settings are not put back.");
            ComponentImageEntry back = scope.Applied[1];
            Assert.Equal(("1", "10us", "2.1V"), (back.Pin, back.TimeDiv, back.TriggerLevelVolts));

            await CloseAsync(pane, window, host);
        });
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
            scope.Now = OnPin;
            await Until(() => window.TargetsForTests[0].IsCaptured, "Pin 1 is not captured in the end.");
            await window.RunWorkForTests;

            Assert.Equal(3, scope.DeepCaptures);
            Assert.Equal(2, scope.Beeps.Count(beep => beep == CaptureBeep.Again));
            await Until(() => TimeDivsSet(scope).Count == 3, "The time per division is not put back.");
            Assert.Equal(["10us", "10us", "1us"], TimeDivsSet(scope));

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

            scope.Now = OnPin;
            await Until(() => scope.DeepCaptures == 1, "Pin 1 is not captured.");
            scope.Now = Air;
            scope.DeepGate.SetResult();
            await SaidUntil(window, "touch pin 1 - 1A again");

            window.GoTo(2, setScope: false);
            await Until(() => TimeDivsSet(scope).Count == 2, "The time per division is not put back.");
            Assert.Equal(["10us", "1us"], TimeDivsSet(scope));
            Assert.False(window.TargetsForTests[0].IsCaptured);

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
            scope.Now = OnPin;
            await SaidUntil(window, "On pin 1 - 1A");

            VirtualScope(window).KeyPress(Key.Enter, RawInputModifiers.None, PhysicalKey.Enter, null);
            await Until(() => window.TargetsForTests[0].IsCaptured, "Enter does not capture.");
            await window.RunWorkForTests;

            Assert.Equal(1, scope.DeepCaptures);
            Assert.DoesNotContain(CaptureBeep.Again, scope.Beeps);
            Assert.Empty(scope.Applied);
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
            await Until(() => window.TargetsForTests[0].IsCaptured, "It is not captured once put back.");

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

            scope.Now = OnPin;
            await Until(() => !window.IsRunningForTests, "The run does not stop.");

            Assert.Equal(ComponentPaneWording.RunNeedsName, Said(window, "ProblemText"));
            Assert.False(window.CurrentForTests!.IsCaptured);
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

            scope.Now = OnPin;
            await Until(() => window.TargetsForTests[0].IsCaptured, "Pin 1 is not captured.");
            await window.RunWorkForTests;
            scope.Now = Air;

            Assert.Equal((1, 0), (scope.Captures, scope.DeepCaptures));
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
            Assert.Empty(scope.Applied);

            Click(OnScope<Button>(window, "ImageModeButton"));
            window.GoTo(0, setScope: true);
            await Until(() => scope.Applied.Count == 1, "A pin shown is not set.");
            Assert.Equal("1", scope.Applied[0].Pin);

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
            Assert.True(window.TargetsForTests[0].IsCaptured);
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
            scope.Now = OnPin;
            await SaidUntil(window, "On pin 1 - 1A");
            VirtualScope(window).KeyPress(Key.Enter, RawInputModifiers.None, PhysicalKey.Enter, null);
            await Until(() => window.TargetsForTests[0].IsCaptured, "Enter does not capture.");
            await window.RunWorkForTests;
            Assert.Equal([-3.0], scope.ZeroSet);
            VirtualScope(window).KeyPress(Key.Escape, RawInputModifiers.None, PhysicalKey.Escape, null);
            Assert.False(window.IsRunningForTests);

            // Now a recording of 0V at -2V - Enter on the page begins a run on it.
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
            Assert.True(window.TargetsForTests[0].IsCaptured);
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
            Assert.False(window.CurrentForTests!.IsCaptured);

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

            // Done: it stays, the last capture replayed in it - in the draft already - and the button that stops a round gone.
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
            Assert.StartsWith(ComponentPaneWording.ScreenCaptured, SaidIn(run, "LiveHeaderText"), StringComparison.Ordinal);
            Assert.Contains("Captured", run.GetControl<Border>("LiveFrame").Classes);
            Assert.True(Shows(run, "SetThumbnailButton"));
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
    // through in its window - zoomed, and its view set as the thumbnail, a step of the draft.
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
            Assert.Equal(1e-6, zoomed, 12);
            Assert.Equal(OnScope<VirtualScopeView>(window, "ScreenView").ControlValues[0], Values(run)[0]);

            // Its thumbnail - the line's and the pane's - shows it at once (owner request, 2026-12-04: "When I click the "Set view as
            // thumbnail", then I want it to reflect instantly in the thumbnails for it").
            ComponentPaneBaselineRow row = window.CurrentForTests!.Row!;
            await Until(() => row.Thumbnail is not null, "The capture's thumbnail is not drawn.");
            Avalonia.Media.Imaging.Bitmap before = row.Thumbnail!;

            // In this window too: ONE baseline, the capture - and it follows (owner requests, 2026-12-04: "I do expect it will update
            // that thumbnail in the top-right corner, as this is then the new baseline", then "I always only want to see ONE previous baseline").
            Image shown = run.GetControl<Image>("BaselineImage");
            Assert.True(Shows(run, "BaselineFrame"));
            Assert.StartsWith("Current and active baseline   2µs, ", SaidIn(run, "BaselineHeaderText"), StringComparison.Ordinal);
            Avalonia.Media.IImage? shownBefore = shown.Source;
            Assert.NotNull(shownBefore);
            Assert.Equal("Set view as baseline", run.GetControl<Button>("SetThumbnailButton").Content);

            Click(run.GetControl<Button>("SetThumbnailButton"));
            Assert.NotSame(before, row.Thumbnail);
            Dispatcher.UIThread.RunJobs();
            Assert.NotNull(shown.Source);
            Assert.NotSame(shownBefore, shown.Source);
            Assert.StartsWith("Current and active baseline   1µs, ", SaidIn(run, "BaselineHeaderText"), StringComparison.Ordinal);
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
            Assert.Equal(2e-6, window.ReplayViewForTests!.SecondsPerDivision);

            // On to the next, and live, where a capture goes into the draft at once and stays on the screen.
            Click(run.GetControl<Button>("NextButton"));
            Assert.Equal("3", window.CurrentForTests!.Step.PinText);
            Click(run.GetControl<Button>("ShowLiveButton"));
            Assert.True(window.IsLiveForTests);
            Assert.False(screen.CanMove);
            Assert.True(await window.CaptureCurrentAsync());
            Assert.True(window.TargetsForTests[2].IsCaptured);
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
            Assert.Equal(5e-6, window.ReplayViewForTests!.SecondsPerDivision);
            Assert.Empty(scope.TimeDivSteps);
            Click(run.GetControl<Button>("SetThumbnailButton"));
            Assert.Equal("5us", Baselines(session).Single(baseline => baseline.Pin == "1").TimeDiv);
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

            // Back to pin 1, live: its baseline is the capture just taken, a recording.
            Click(run.GetControl<Button>("PreviousButton"));
            Assert.True(window.IsLiveForTests);
            Assert.StartsWith("Current and active baseline   2µs, ", SaidIn(run, "BaselineHeaderText"), StringComparison.Ordinal);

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
            Assert.StartsWith(ComponentPaneWording.ScreenCaptured + "   2µs, ", SaidIn(run, "LiveHeaderText"), StringComparison.Ordinal);
            Assert.Equal("Show live", run.GetControl<Button>("ShowLiveButton").Content);
            Assert.True(Shows(run, "SetThumbnailButton"));

            // The keys turn it, not the oscilloscope; set as the baseline's view.
            run.KeyPress(Key.Subtract, RawInputModifiers.None, PhysicalKey.NumPadSubtract, null);
            Assert.Equal(5e-6, window.ReplayViewForTests!.SecondsPerDivision);
            Assert.Empty(scope.TimeDivSteps);
            Click(run.GetControl<Button>("SetThumbnailButton"));
            Assert.Equal("5us", Baselines(session).Single(baseline => baseline.Pin == "1").TimeDiv);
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
            scope.Now = OnPin;
            await Until(() => run.GetControl<Button>("CancelDeepButton").IsVisible, "A capture under way cannot be called off.");
            Click(run.GetControl<Button>("CancelDeepButton"));
            await Until(() => !window.IsRunningForTests, "The run does not stop.");
            Assert.False(window.CurrentForTests!.IsCaptured);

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
            scope.Now = OnPin;
            await Until(() => scope.DeepCaptures == 1, "No capture began.");
            VirtualScope(window).KeyPress(Key.Escape, RawInputModifiers.None, PhysicalKey.Escape, null);
            await Until(() => !window.IsRunningForTests, "The run does not stop.");

            Assert.False(window.CurrentForTests!.IsCaptured);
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
            Assert.All(window.TargetsForTests.Where(target => target.IsPicked), target => Assert.True(target.IsCaptured));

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
