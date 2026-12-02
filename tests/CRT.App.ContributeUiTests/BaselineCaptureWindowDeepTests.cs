using Avalonia.Controls;
using Avalonia.Headless;
using Avalonia.Input;
using Avalonia.LogicalTree;
using Avalonia.Threading;
using CRT;
using Handlers.DataHandling;
using Handlers.Oscilloscope;
using static ClassicRepairToolbox.Tests.Ui.BaselineCaptureTesting;

namespace ClassicRepairToolbox.Tests.Ui;

// ###########################################################################################
// "Capture from oscilloscope pin-by-pin" WITH A DEEP CAPTURE OFFERED (BaselineCaptureWindow.DeepCapture.cs; the deep capture
// plan, phase 3): the oscilloscope live beside the baseline, its memory captured as a recording, replayed with the dials, and
// accepted as a baseline with no image. The oscilloscope is a fake (FakeBaselineScope).
// ###########################################################################################
[Collection("HeadlessUi")]
public sealed class BaselineCaptureWindowDeepTests : IDisposable
{
    private readonly Draft thisDraft = new();

    public void Dispose() => this.thisDraft.Dispose();

    private static readonly WaveformPreamble ScreenScale = WaveformPreamble.TryParse("0,0,1400,1,1e-08,-7e-06,0,4e-02,-76,127")!;

    private static VirtualScopeSettings Settings(double secondsPerDivision = 1e-6) => new(
        secondsPerDivision, 0, 1e9, "EDGE", "CHAN1", 0.75, "POS", "TD", [new VirtualScopeChannelSettings(1, 1, 0, "DC", ScreenScale)]);

    private static VirtualScopeFrame Frame(byte level, VirtualScopeSettings? settings = null)
    {
        VirtualScopeSettings set = settings ?? Settings();
        byte[] codes = Enumerable.Repeat(level, 1400).ToArray();
        return new VirtualScopeFrame(set, [new VirtualScopeChannel(set.Channels[0], codes, ScreenScale.VoltsOf(codes))]);
    }

    // A square wave captured at 2 us/div, 500 mV/div, triggered at 1.5 V.
    private static DeepTrace Trace()
    {
        byte[] codes = Enumerable.Range(0, 100_000).Select(i => (byte)(i % 2000 < 1000 ? 100 : 175)).ToArray();
        var preamble = new WaveformPreamble(100_000, 1e-9, -50e-6, 0, 0.04, 100, 0);
        var channel = new VirtualScopeChannelSettings(1, 0.5, 0, "DC", preamble);
        var settings = new VirtualScopeSettings(2e-6, 0, 1e9, "EDGE", "CHAN1", 1.5, "POS", "TD", [channel]);
        return new DeepTrace(codes, preamble, settings, channel, 100_000, 14);
    }

    private static FakeBaselineScope DeepScope() => new()
    {
        DeepCapture = SimulatedRigol.Ds2202A,
        Model = new OscilloscopeEntry { TimeDivList = "500nS,1uS,2uS,5uS,10uS", VoltsDivList = "500mV,1V,2V" },
        LiveFrames = { Frame(60), Frame(130) },
        DeepResult = new DeepCaptureResult(Trace(), null),
    };

    private static async Task CloseAsync(ComponentPane pane, BaselineCaptureWindow window, Window host)
    {
        await Settled(pane, window);
        pane.CloseBaselineCaptureWindow();
        await window.LiveLoopForTests;
        host.Close();
    }

    // Nothing of it for anybody else: no live screen, no dials, no checkbox - Enter captures the screen, as ever.
    [Fact]
    public async Task With_no_deep_capture_offered_the_window_is_as_it_was()
    {
        DraftSession session = this.thisDraft.Open();
        var scope = new FakeBaselineScope { LiveFrames = { Frame(60) } };

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);

            Assert.False(In<StackPanel>(window, "DeepCapturePanel").IsVisible);
            Assert.False(In<Grid>(window, "DeepPanel").IsVisible);
            Assert.False(In<VirtualScopeView>(window, "ScreenView").IsVisible);
            Assert.True(In<Border>(window, "SingleFrame").IsVisible);

            await window.CaptureCurrentAsync();
            Assert.Equal((1, 0, 0), (scope.Captures, scope.DeepCaptures, scope.LiveReads));

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // The oscilloscope live beside the pin's baseline - across both places for a pin with none - read on and on, its settings
    // and readings said, and let go of as the window closes.
    // ###########################################################################################
    [Fact]
    public async Task The_oscilloscope_is_shown_live_beside_the_pins_baseline()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);

            Assert.True(window.IsLiveForTests);
            await Until(() => window.LiveFrameForTests is not null && scope.LiveReads >= 3, "The live screen is not read on.");

            Assert.True(In<StackPanel>(window, "DeepCapturePanel").IsVisible);
            Assert.Single(In<StackPanel>(window, "DeepCapturePanel").GetLogicalDescendants().OfType<TextBlock>(), text => text.Classes.Contains("AdminLock"));
            Assert.True(In<VirtualScopeView>(window, "ScreenView").IsVisible);
            Assert.True(In<Border>(window, "OldFrame").IsVisible);
            Assert.StartsWith("Baseline", Said(window, "OldHeaderText"), StringComparison.Ordinal);
            Assert.DoesNotContain("Old", In<Border>(window, "OldFrame").Classes);
            Assert.Contains("1us/div", Said(window, "NewHeaderText"), StringComparison.Ordinal);
            Assert.Equal(("0.75V", "1us", "1V"), (Said(window, "TriggerDialText"), Said(window, "TimeDialText"), Said(window, "VoltsDialText")));
            Assert.Equal((2, 5), (Grid.GetColumn(In<Border>(window, "NewFrame")), Grid.GetColumnSpan(In<Border>(window, "NewFrame"))));
            Assert.False(In<Button>(window, "AsCapturedButton").IsVisible);

            // Pin 2 has no baseline: the screen alone.
            window.GoToPin("2", pickIt: true);
            Assert.True(window.IsLiveForTests);
            Assert.False(In<Border>(window, "OldFrame").IsVisible);
            Assert.Equal((0, 7), (Grid.GetColumn(In<Border>(window, "NewFrame")), Grid.GetColumnSpan(In<Border>(window, "NewFrame"))));

            // The keys turn the oscilloscope.
            window.KeyPress(Key.Up, RawInputModifiers.None, PhysicalKey.ArrowUp, null);
            window.KeyPress(Key.Add, RawInputModifiers.None, PhysicalKey.NumPadAdd, null);
            Assert.Equal([1], scope.TriggerSteps);
            Assert.Equal([-1], scope.TimeDivSteps);

            // The oscilloscope gone: no screen of it, until it is back.
            pane.ShowScopeConnected(false);
            Assert.False(window.IsLiveForTests);
            pane.ShowScopeConnected(true);
            Assert.True(window.IsLiveForTests);

            await CloseAsync(pane, window, host);
            Assert.True(scope.LiveEnded >= 1);
        });
    }

    // ###########################################################################################
    // Enter takes the memory: its steps said over the buttons, then replayed beside the old baseline, not yet accepted - and
    // accepted, the baseline has that recording and no image, the capture's own settings, in ONE step of the draft.
    // ###########################################################################################
    [Fact]
    public async Task A_deep_capture_is_replayed_beside_the_old_baseline_and_accepted_as_a_recording_with_no_image()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();
        scope.DeepSteps.Add(new DeepCaptureProgress(DeepCaptureStage.Waiting));
        scope.DeepSteps.Add(new DeepCaptureProgress(DeepCaptureStage.Reading, 500_000, 1_400_000));
        scope.DeepGate = new TaskCompletionSource();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            string? kept = null;
            pane.CaptureWrittenForTests = path => kept = path;

            Task capturing = window.CaptureCurrentAsync();
            await Until(() => In<Border>(window, "DeepNotice").IsVisible && Said(window, "DeepNoticeText").StartsWith("Memory full", StringComparison.Ordinal), "The read is not said.");
            Assert.True(window.IsBusy);
            scope.DeepGate.SetResult();
            await capturing;

            Assert.False(In<Border>(window, "DeepNotice").IsVisible);
            Assert.True(window.IsReplayForTests);
            Assert.EndsWith(".crtrec", kept, StringComparison.Ordinal);
            Assert.True(File.Exists(kept));
            Assert.True(window.CurrentForTests!.IsWaiting);
            Assert.StartsWith("Old baseline", Said(window, "OldHeaderText"), StringComparison.Ordinal);
            Assert.Contains("Old", In<Border>(window, "OldFrame").Classes);
            Assert.Contains("ToCheck", In<Border>(window, "NewFrame").Classes);
            Assert.Contains("replaying", Said(window, "ScreenLineText"), StringComparison.Ordinal);
            Assert.Equal("2us  (was 50us)", window.FactShownForTests(ComponentPaneWording.FactTimeDiv));
            Assert.Equal(0, scope.Captures);

            await window.AcceptAndContinueAsync();

            ComponentImageEntry accepted = Baselines(session)[0];
            Assert.Equal((string.Empty, "Scope baseline/U27_1_1A.crtrec"), (accepted.File, accepted.Recording));
            Assert.Equal(("2us", "500mV", "1.5V", "At the READY prompt"), (accepted.TimeDiv, accepted.VoltsDiv, accepted.TriggerLevelVolts, accepted.MachineState));
            Assert.Contains(session.ListedFiles.Keys, name => name == accepted.Recording);
            Assert.True(window.TargetsForTests[0].IsAccepted);
            Assert.False(File.Exists(kept));

            // The next pin, live again - and back on the accepted one, its replay.
            Assert.Equal(2, window.CurrentIndexForTests);
            Assert.True(window.IsLiveForTests);
            window.GoTo(0, setScope: false);
            Assert.True(window.IsReplayForTests);
            Assert.Contains("Accepted", In<Border>(window, "NewFrame").Classes);

            // Undone, it is as it was before: its image, and live beside it.
            session.Undo();
            Dispatcher.UIThread.RunJobs();
            Assert.Equal(("Scope baseline/U27_1.png", string.Empty), (Baselines(session)[0].File, Baselines(session)[0].Recording));
            Assert.False(window.TargetsForTests[0].IsAccepted);
            Assert.True(window.IsLiveForTests);

            // And again with the Redo.
            session.Redo();
            Dispatcher.UIThread.RunJobs();
            Assert.True(window.TargetsForTests[0].IsAccepted);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // In the replay the dials and keys turn the REPLAY, never the oscilloscope - "As captured" takes it back - and "Show live"
    // shows the oscilloscope, where they turn that again.
    // ###########################################################################################
    [Fact]
    public async Task In_the_replay_the_keys_turn_the_replay_and_Show_live_goes_back_to_the_oscilloscope()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            await window.CaptureCurrentAsync();

            Assert.Equal(new ReplayView(2e-6, 0.5, 1.5), window.ReplayViewForTests);
            window.KeyPress(Key.Subtract, RawInputModifiers.None, PhysicalKey.NumPadSubtract, null);
            window.KeyPress(Key.Up, RawInputModifiers.None, PhysicalKey.ArrowUp, null);
            window.KeyPress(Key.NumPad2, RawInputModifiers.None, PhysicalKey.NumPad2, null);

            Assert.Equal((5e-6, 2.0, 1.75), (window.ReplayViewForTests!.SecondsPerDivision, window.ReplayViewForTests.VoltsPerDivision, window.ReplayViewForTests.TriggerLevel!.Value));
            Assert.Contains("Replayed at 5us/div, 2V/div, trigger 1.75V", Said(window, "ScreenLineText"), StringComparison.Ordinal);
            Assert.Equal("5us", Said(window, "TimeDialText"));
            Assert.Empty(scope.TriggerSteps);
            Assert.Empty(scope.TimeDivSteps);
            Assert.Empty(scope.VoltsDivSet);

            Click(In<Button>(window, "AsCapturedButton"));
            Assert.Equal(new ReplayView(2e-6, 0.5, 1.5), window.ReplayViewForTests);

            Click(In<Button>(window, "PauseReplayButton"));
            Assert.Equal("Play", In<Button>(window, "PauseReplayButton").Content);

            Click(In<Button>(window, "ShowLiveButton"));
            Assert.True(window.IsLiveForTests);
            Assert.Equal("Show capture", In<Button>(window, "ShowLiveButton").Content);
            window.KeyPress(Key.Up, RawInputModifiers.None, PhysicalKey.ArrowUp, null);
            Assert.Equal([1], scope.TriggerSteps);

            Click(In<Button>(window, "ShowLiveButton"));
            Assert.True(window.IsReplayForTests);

            await CloseAsync(pane, window, host);
        });
    }

    // Escape - "Cancel capture" - calls a deep capture off: nothing waits, nothing is said, and the window stays.
    [Fact]
    public async Task Escape_calls_a_deep_capture_off_and_the_window_stays()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();
        scope.DeepGate = new TaskCompletionSource();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);

            Task capturing = window.CaptureCurrentAsync();
            await Until(() => scope.DeepCaptures == 1, "No deep capture began.");

            // No other key does anything meanwhile.
            window.KeyPress(Key.Right, RawInputModifiers.None, PhysicalKey.ArrowRight, null);
            Assert.Equal(0, window.CurrentIndexForTests);

            window.KeyPress(Key.Escape, RawInputModifiers.None, PhysicalKey.Escape, null);
            await capturing;

            Assert.True(window.IsVisible);
            Assert.False(window.CurrentForTests!.IsWaiting);
            Assert.False(In<TextBlock>(window, "ProblemText").IsVisible);
            Assert.True(window.IsLiveForTests);

            await CloseAsync(pane, window, host);
        });
    }

    [Fact]
    public async Task A_deep_capture_that_fails_says_why_and_stays_live()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();
        scope.DeepResult = new DeepCaptureResult(null, VirtualScopeWording.ChannelOff);

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);

            await window.CaptureCurrentAsync();

            Assert.Equal(ComponentPaneWording.DeepCaptureFailed(VirtualScopeWording.ChannelOff), Said(window, "ProblemText"));
            Assert.False(window.CurrentForTests!.IsWaiting);
            Assert.True(window.IsLiveForTests);

            await CloseAsync(pane, window, host);
        });
    }

    // Unchecked, the oscilloscope's screen is captured as a picture - and the window shows what it ever did.
    [Fact]
    public async Task With_Deep_capture_unchecked_the_screen_is_captured()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);

            In<CheckBox>(window, "DeepCaptureCheckBox").IsChecked = false;
            Assert.False(window.IsLiveForTests);
            Assert.False(In<VirtualScopeView>(window, "ScreenView").IsVisible);

            await window.CaptureCurrentAsync();

            Assert.Equal((1, 0), (scope.Captures, scope.DeepCaptures));
            Assert.True(In<Image>(window, "NowImage").IsVisible);
            Assert.Equal((4, 3), (Grid.GetColumn(In<Border>(window, "NewFrame")), Grid.GetColumnSpan(In<Border>(window, "NewFrame"))));

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // At the window's smallest the pin's column scrolls: nothing lies over anything else, and the buttons stay in sight.
    // ###########################################################################################
    [Fact]
    public async Task At_the_windows_smallest_the_pins_column_scrolls_and_nothing_overlaps()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            window.Width = window.MinWidth;
            window.Height = window.MinHeight;
            await window.CaptureCurrentAsync();

            for (int i = 0; i < 4; i++)
            {
                AvaloniaHeadlessPlatform.ForceRenderTimerTick();
                Dispatcher.UIThread.RunJobs();
            }

            ScrollViewer scroller = In<ScrollViewer>(window, "PinScroller");
            Assert.True(scroller.Extent.Height > scroller.Viewport.Height);

            List<Control> parts = In<Grid>(window, "PinGrid").Children.Where(child => child.IsVisible && child.Bounds.Height > 0).ToList();
            foreach ((Control above, Control below) in parts.OrderBy(child => child.Bounds.Top).Zip(parts.OrderBy(child => child.Bounds.Top).Skip(1)))
            {
                Assert.True(above.Bounds.Bottom <= below.Bounds.Top + 0.5, $"{above.Name} lies over {below.Name}.");
            }

            Assert.True(In<Panel>(window, "PicturesPanel").Bounds.Height >= 160);
            await CloseAsync(pane, window, host);
        });
    }

    // Captured deep and the window closed without accepting: the recording goes from the user's folder, as a screen does.
    [Fact]
    public async Task A_deep_capture_not_accepted_goes_with_the_window()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            string? kept = null;
            pane.CaptureWrittenForTests = path => kept = path;

            await window.CaptureCurrentAsync();
            Assert.True(File.Exists(kept));

            await CloseAsync(pane, window, host);
            Assert.False(File.Exists(kept));
            Assert.Equal("Scope baseline/U27_1.png", Baselines(session)[0].File);
        });
    }
}
