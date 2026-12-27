using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Shapes;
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
// plan, phase 3): the oscilloscope live beside the baseline, its memory captured as a recording - a baseline with no image in the
// draft as it is taken - and replayed with the dials. The oscilloscope is a fake (FakeBaselineScope).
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

    // ###########################################################################################
    // A model CRT cannot read the memory of: "Deep capture" greyed out and "Image capture" chosen, what it takes said instead - a round
    // still begun, each pin waiting for Enter - and the virtual oscilloscope has no live screen, saying so until the screen's picture is
    // captured, which it then shows.
    // ###########################################################################################
    [Fact]
    public async Task With_no_deep_capture_offered_the_window_is_as_it_was()
    {
        DraftSession session = this.thisDraft.Open();
        var scope = new FakeBaselineScope { LiveFrames = { Frame(60) } };

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);

            Assert.False(OnScope<Button>(window, "DeepModeButton").IsEnabled);
            Assert.Contains("Selected", OnScope<Button>(window, "ImageModeButton").Classes);
            Assert.DoesNotContain("Selected", OnScope<Button>(window, "DeepModeButton").Classes);
            Assert.True(In<TextBlock>(window, "NoDeepCaptureText").IsVisible);
            Assert.Contains("\"Test deep capture\"", In<TextBlock>(window, "NoDeepCaptureText").Text, StringComparison.Ordinal);
            Assert.True(In<Button>(window, "RunButton").IsEnabled);

            Assert.False(OnScope<VirtualScopeView>(window, "ScreenView").IsVisible);
            Assert.True(OnScope<TextBlock>(window, "NoScreenText").IsVisible);
            Assert.False(OnScope<Image>(window, "PictureImage").IsVisible);

            // Nothing to call off with no capture under way (render check, 2026-12-05: "Cancel capture" stood in the notice), and the
            // notice says what Enter does.
            Assert.False(OnScope<Button>(window, "CancelDeepButton").IsVisible);
            Assert.Equal(VirtualScopeWording.RunIdle, OnScope<TextBlock>(window, "IdleText").Text);

            await window.CaptureCurrentAsync();
            await window.ImagesReadForTests;
            Dispatcher.UIThread.RunJobs();
            Assert.Equal((1, 0, 0), (scope.Captures, scope.DeepCaptures, scope.LiveReads));
            Assert.False(OnScope<Button>(window, "CancelDeepButton").IsVisible);
            Assert.False(OnScope<TextBlock>(window, "NoScreenText").IsVisible);
            Assert.True(OnScope<Image>(window, "PictureImage").IsVisible);
            Assert.NotNull(OnScope<Image>(window, "PictureImage").Source);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // "it can manage to capture both a static image, but also a deep capture, so it needs to be selectable inside the virtual
    // oscilloscope window" (owner request, 2026-12-06 - over the pins on the page from 2026-12-05 until then): two buttons in the
    // virtual oscilloscope, one of them selected - "Image capture" takes the oscilloscope's screen, its picture shown there, while
    // "Deep capture" takes its memory and the screen is live again. The choice is the pane's for the next time the window opens.
    // ###########################################################################################
    [Fact]
    public async Task The_capture_mode_is_chosen_in_the_virtual_oscilloscope()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);

            Assert.True(OnScope<Button>(window, "DeepModeButton").IsEnabled);
            Assert.Contains("Selected", OnScope<Button>(window, "DeepModeButton").Classes);
            Assert.True(In<Button>(window, "RunButton").IsEnabled);
            Assert.True(window.IsLiveForTests);

            Click(OnScope<Button>(window, "ImageModeButton"));
            Assert.Contains("Selected", OnScope<Button>(window, "ImageModeButton").Classes);
            Assert.DoesNotContain("Selected", OnScope<Button>(window, "DeepModeButton").Classes);
            Assert.False(pane.CaptureDeep);

            // Still live: the screen is what is captured, and what the probe is watched by in a run.
            Assert.True(window.IsLiveForTests);
            Assert.True(In<Button>(window, "RunButton").IsEnabled);

            await window.CaptureCurrentAsync();
            Assert.Equal((1, 0), (scope.Captures, scope.DeepCaptures));
            Assert.False(window.IsLiveForTests);
            Assert.True(OnScope<Image>(window, "PictureImage").IsVisible);
            Assert.False(OnScope<VirtualScopeView>(window, "ScreenView").IsVisible);

            // Back to "Deep capture" the capture stays shown; the next pin is live.
            Click(OnScope<Button>(window, "DeepModeButton"));
            Assert.True(pane.CaptureDeep);
            Assert.True(OnScope<Image>(window, "PictureImage").IsVisible);
            window.GoBy(1);
            Assert.Equal("3", window.CurrentForTests!.Step.PinText);
            Assert.True(window.IsLiveForTests);
            Assert.True(OnScope<VirtualScopeView>(window, "ScreenView").IsVisible);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // The oscilloscope live in the virtual oscilloscope beside the pin's baseline - alone for a pin with none - read on and on, its
    // settings and readings said, the keys there turning it, and let go of as the window closes.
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

            Assert.True(OnScope<Button>(window, "DeepModeButton").IsEnabled);
            Assert.False(In<TextBlock>(window, "NoDeepCaptureText").IsVisible);
            Assert.True(OnScope<VirtualScopeView>(window, "ScreenView").IsVisible);
            Assert.Equal(VirtualScopeWording.RunIdle, OnScope<TextBlock>(window, "IdleText").Text);
            Assert.True(OnScope<Border>(window, "BaselineFrame").IsVisible);
            Assert.Equal("Current and active baseline   50µs, 1V, 1.5V", Said(window, "OldHeaderText"));
            Assert.DoesNotContain("Old", OnScope<Border>(window, "BaselineFrame").Classes);
            Assert.Contains("1µs/div", Said(window, "NewHeaderText"), StringComparison.Ordinal);
            Assert.Equal(["1µs", "1V", "0.75V"], Values(window).Take(3));
            Assert.False(OnScope<Button>(window, "AsCapturedButton").IsVisible);

            // Pin 2 has no baseline: the screen alone.
            window.GoToPin("2", pickIt: true);
            Assert.True(window.IsLiveForTests);
            Assert.False(OnScope<Border>(window, "BaselineFrame").IsVisible);

            // The keys turn the oscilloscope.
            VirtualScope(window).KeyPress(Key.Up, RawInputModifiers.None, PhysicalKey.ArrowUp, null);
            VirtualScope(window).KeyPress(Key.Add, RawInputModifiers.None, PhysicalKey.NumPadAdd, null);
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
    // Enter takes the memory: its steps said over the buttons, then replayed - waiting to be set as the baseline (owner request, 2026-12-10:
    // "do not set a new baseline image until the user click this "Set as baseline""), the draft's baseline beside it as it was. Set, the
    // baseline has that recording and no image, the capture's own settings, in ONE step of the draft, and beside it is the current and
    // active baseline - the capture. It stays on the screen, "Captured baseline"; an Undo takes it back.
    // ###########################################################################################
    [Fact]
    public async Task A_deep_capture_is_a_recording_with_no_image_set_as_the_baseline_and_replayed()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();
        scope.DeepSteps.Add(new DeepCaptureProgress(DeepCaptureStage.Waiting));
        scope.DeepSteps.Add(new DeepCaptureProgress(DeepCaptureStage.Triggered));
        scope.DeepSteps.Add(new DeepCaptureProgress(DeepCaptureStage.Full));
        scope.DeepSteps.Add(new DeepCaptureProgress(DeepCaptureStage.Reading, 500_000, 1_400_000));
        scope.DeepGate = new TaskCompletionSource();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            string? kept = null;
            pane.CaptureWrittenForTests = path => kept = path;

            Task<bool> capturing = window.CaptureCurrentAsync();
            const string Fetching = "Oscilloscope memory being fetched: Reading ";
            await Until(() => In<Border>(window, "DeepNotice").IsVisible && Said(window, "DeepNoticeText").StartsWith(Fetching, StringComparison.Ordinal), "The read is not said.");

            // Counted down between the reads, to a tenth of a second (owner request, 2026-12-04).
            string first = Said(window, "DeepNoticeText");
            Assert.Matches("secs left$", first);
            await Until(() => Said(window, "DeepNoticeText") != first, "The read is not counted down.");
            Assert.StartsWith(Fetching, Said(window, "DeepNoticeText"), StringComparison.Ordinal);
            Assert.True(window.IsBusy);
            Assert.Equal([CaptureBeep.Felt, CaptureBeep.Lift], scope.Beeps);
            scope.DeepGate.SetResult();
            Assert.True(await capturing);
            Assert.Equal([CaptureBeep.Felt, CaptureBeep.Lift, CaptureBeep.Ready], scope.Beeps);

            // Waiting: replayed, said to wait, not green - the draft's baseline as it was, beside it, and its file in the user's folder.
            Assert.True(window.TargetsForTests[0].IsWaiting);
            Assert.True(window.IsReplayForTests);
            Assert.StartsWith(ComponentPaneWording.RunCaptureWaiting, Said(window, "NewHeaderText"), StringComparison.Ordinal);
            Assert.DoesNotContain("Captured", OnScope<Border>(window, "LiveFrame").Classes);
            Assert.Equal("Current and active baseline   50µs, 1V, 1.5V", Said(window, "OldHeaderText"));
            Assert.Equal(("Scope baseline/U27_1.png", string.Empty), (Baselines(session)[0].File, Baselines(session)[0].Recording));
            Assert.True(File.Exists(kept));

            await SetWaiting(window);

            // In the draft, its file gone from the user's folder.
            ComponentImageEntry captured = Baselines(session)[0];
            Assert.Equal((string.Empty, "Scope baseline/U27_1_1A.crtrec"), (captured.File, captured.Recording));
            Assert.Equal(("2us", "500mV", "1.5V", "At the READY prompt"), (captured.TimeDiv, captured.VoltsDiv, captured.TriggerLevelVolts, captured.MachineState));
            Assert.Contains(session.ListedFiles.Keys, name => name == captured.Recording);
            Assert.Equal(DraftStepWording.ComponentBaselines("U27"), session.UndoDescription);
            Assert.True(window.TargetsForTests[0].IsCaptured);
            Assert.EndsWith(".crtrec", kept, StringComparison.Ordinal);
            Assert.False(File.Exists(kept));

            // On the screen, replayed as "Captured baseline", the pin still shown; beside it ONE picture, the baseline as the draft has it
            // now - the capture (owner request, 2026-12-04: "I always only want to see ONE previous baseline").
            Assert.False(In<Border>(window, "DeepNotice").IsVisible);
            Assert.Equal(0, window.CurrentIndexForTests);
            Assert.True(window.IsReplayForTests);
            Assert.StartsWith(ComponentPaneWording.ScreenCaptured, Said(window, "NewHeaderText"), StringComparison.Ordinal);
            Assert.Contains("Captured", OnScope<Border>(window, "LiveFrame").Classes);
            Assert.Contains("replaying", Said(window, "ScreenLineText"), StringComparison.Ordinal);
            Assert.Equal("Current and active baseline   2µs, 500mV, 1.5V", Said(window, "OldHeaderText"));
            Assert.Equal("2µs  (was 50µs)", window.FactShownForTests(ComponentPaneWording.FactTimeDiv));
            Assert.Equal(0, scope.Captures);

            // The next pin live - and back on the captured one, its replay.
            window.GoTo(2, setScope: false);
            Assert.True(window.IsLiveForTests);
            window.GoTo(0, setScope: false);
            Assert.True(window.IsReplayForTests);

            // Undone, it is as it was before: its image, and live beside it.
            session.Undo();
            Dispatcher.UIThread.RunJobs();
            Assert.Equal(("Scope baseline/U27_1.png", string.Empty), (Baselines(session)[0].File, Baselines(session)[0].Recording));
            Assert.False(window.TargetsForTests[0].IsCaptured);
            Assert.True(window.IsLiveForTests);

            // And again with the Redo.
            session.Redo();
            Dispatcher.UIThread.RunJobs();
            Assert.True(window.TargetsForTests[0].IsCaptured);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // "I only want to see the one thumbnail selected as baseline - when I hover it, it can do the replay, but clicking that thumbnail will
    // then go into this same "virtual oscilloscope" window, where I can control this replay" (owner request, 2026-12-04): a baseline whose
    // recording is on this computer replays in its picture while it is pointed at, and on the screen once it is clicked - turned there,
    // and set as the baseline's view.
    // ###########################################################################################
    [Fact]
    public async Task The_current_baseline_replays_as_it_is_pointed_at_and_on_the_screen_as_it_is_clicked()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow first = Open(pane);
            await CaptureAndSet(first);
            await Settled(pane, first);
            pane.CloseBaselineCaptureWindow();
            await first.LiveLoopForTests;

            // Opened again: pin 1's baseline is a recording, live beside it.
            BaselineCaptureWindow window = Open(pane);
            Assert.Equal("1", window.CurrentForTests!.Step.PinText);
            Assert.True(window.IsLiveForTests);
            Assert.Equal("Current and active baseline   2µs, 500mV, 1.5V", Said(window, "OldHeaderText"));
            RecordingHoverReplay hover = OnScope<RecordingHoverReplay>(window, "BaselineHover");
            Assert.False(hover.IsReplayingForTests);

            // Pointed at, it replays in its picture - and stops as the pointer leaves.
            Panel picture = OnScope<Panel>(window, "BaselinePicture");
            Tick();
            Point inPicture = picture.TranslatePoint(new Point(picture.Bounds.Width / 2, picture.Bounds.Height / 2), VirtualScope(window))!.Value;
            VirtualScope(window).MouseMove(inPicture);
            await Until(() => hover.IsReplayingForTests, "The baseline does not replay as it is pointed at.");
            Assert.Equal(100_000, hover.TraceForTests!.Count);

            // The trace alone - no controls over it, no readings under it: the picture is small.
            Dispatcher.UIThread.RunJobs();
            Assert.Empty(hover.ScreenForTests.ControlValues);
            Assert.Empty(hover.ScreenForTests.Readings);
            Assert.Equal(ComponentPaneWording.PictureHintReplay, OnScope<TextBlock>(window, "PictureHintText").Text);

            VirtualScope(window).MouseMove(new Point(2, 2));
            Assert.False(hover.IsReplayingForTests);

            // Clicked, it is replayed on the screen, the oscilloscope left alone.
            Press(VirtualScope(window), picture);
            await Until(() => window.IsBaselineOnScreenForTests, "The baseline is not replayed on the screen.");
            Assert.Equal("Captured baseline   2µs, 500mV, 1.5V", Said(window, "NewHeaderText"));
            Assert.Equal(new ReplayView(2e-6, 0.5, 1.5), window.ReplayViewForTests);
            Assert.True(OnScope<Button>(window, "SetThumbnailButton").IsVisible);
            Assert.Equal("Show live", OnScope<Button>(window, "ShowLiveButton").Content);
            Assert.True(OnScope<Border>(window, "BaselineFrame").IsVisible);

            VirtualScope(window).KeyPress(Key.Subtract, RawInputModifiers.None, PhysicalKey.NumPadSubtract, null);
            Assert.Equal(5e-6, window.ReplayViewForTests!.SecondsPerDivision);
            Assert.Empty(scope.TimeDivSteps);

            // Its view set as the baseline's: the draft's, said beside it - and it stays on the screen.
            Click(OnScope<Button>(window, "SetThumbnailButton"));
            Dispatcher.UIThread.RunJobs();
            ComponentImageEntry set = Baselines(session)[0];
            Assert.NotEmpty(set.ThumbnailView);
            Assert.Equal("5us", set.TimeDiv);
            Assert.Equal("Current and active baseline   5µs, 500mV, 1.5V", Said(window, "OldHeaderText"));
            Assert.True(window.IsBaselineOnScreenForTests);

            // "Show live" goes back to the oscilloscope.
            Click(OnScope<Button>(window, "ShowLiveButton"));
            Assert.True(window.IsLiveForTests);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // THE PIN'S PICTURE ON THE PAGE, CLICKED (owner request, 2026-12-05: "When I then click the thumbnail image, and it is a deep capture,
    // then it should go to the "virtual oscilloscope" window, where I can tweak the baseline and select a new baseline or capture a new
    // one"): a deep capture is replayed on the virtual oscilloscope's screen, and a baseline whose recording is here too - the window
    // opened for it when it was closed - never seen large; the hint over it says so.
    // ###########################################################################################
    [Fact]
    public async Task A_recordings_picture_clicked_on_the_page_is_replayed_in_the_virtual_oscilloscope()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();
        var viewers = new List<WorklogPhotoViewerWindow>();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane, viewers);
            await CaptureAndSet(window);
            await window.ImagesReadForTests;
            Dispatcher.UIThread.RunJobs();

            // Live again, the capture's picture on the page pointed at and clicked: replayed on the screen.
            Click(OnScope<Button>(window, "ShowLiveButton"));
            Assert.True(window.IsLiveForTests);
            Panel picture = In<Panel>(window, "SinglePicture");
            Tick();
            window.MouseMove(picture.TranslatePoint(new Point(picture.Bounds.Width / 2, picture.Bounds.Height / 2), window)!.Value);
            Assert.Equal(ComponentPaneWording.PictureHintVirtualScope, In<TextBlock>(window, "PictureHintText").Text);
            Press(window, picture);
            Assert.True(window.IsReplayForTests);
            Assert.Empty(viewers);

            // The window opened again with the virtual oscilloscope closed: pin 1's baseline is that recording, and its picture clicked
            // opens the virtual oscilloscope replaying it.
            await Settled(pane, window);
            pane.CloseBaselineCaptureWindow();
            await window.LiveLoopForTests;

            window = OpenPage(pane, viewers);
            window.GoToPin("1", pickIt: false);
            Assert.Null(window.RunWindowForTests);
            await Settled(pane, window);
            Press(window, In<Panel>(window, "SinglePicture"));
            await Until(() => window.IsBaselineOnScreenForTests, "The baseline is not replayed in the virtual oscilloscope.");
            Assert.NotNull(window.RunWindowForTests);
            Assert.Empty(viewers);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // *** THE PAGE'S PICTURE IS THE BASELINE THE DRAFT HAS, A CAPTURE WAITING OR NOT (a second code review, 2026-12-11). *** It shows
    // the baseline until the capture is set (owner request, 2026-12-10: "Until this is clicked then I want to see the old baseline image
    // as-is"), and clicked it replayed the capture waiting - not what was clicked. It is the baseline that is replayed.
    // ###########################################################################################
    [Fact]
    public async Task The_pages_picture_clicked_with_a_capture_waiting_replays_the_baseline_not_the_capture()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();
        var viewers = new List<WorklogPhotoViewerWindow>();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane, viewers);
            await CaptureAndSet(window);

            // Captured again, waiting; live again.
            Assert.True(await window.CaptureCurrentAsync());
            Assert.True(window.CurrentForTests!.IsWaiting);
            await window.ImagesReadForTests;
            Dispatcher.UIThread.RunJobs();
            Click(OnScope<Button>(window, "ShowLiveButton"));
            Assert.True(window.IsLiveForTests);

            Press(window, In<Panel>(window, "SinglePicture"));
            await Until(() => window.IsBaselineOnScreenForTests, "The baseline is not replayed on the screen.");
            Assert.False(window.IsReplayForTests);
            Assert.Empty(viewers);
            Assert.True(window.CurrentForTests!.IsWaiting);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // *** THE BASELINE'S OWN VIEW SET WHILE A CAPTURE WAITS IS THE BASELINE'S, NOT TYPED FOR THE CAPTURE (code review loop, 2026-12-11).
    // *** Replayed on the screen with a capture waiting, "Set view as baseline" sets the old baseline's view and with it its T/DIV, V/DIV
    // and trigger level - which the capture took as settings typed for it: thrown away, the three went back and the view stayed, the
    // baseline's picture zoomed to 5 us saying 2 us.
    // ###########################################################################################
    [Fact]
    public async Task The_baselines_view_set_while_a_capture_waits_stays_with_its_settings_as_the_capture_is_thrown_away()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();
        var viewers = new List<WorklogPhotoViewerWindow>();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane, viewers);
            await CaptureAndSet(window);

            // Captured again, waiting; the baseline replayed on the screen.
            Assert.True(await window.CaptureCurrentAsync());
            Assert.True(window.CurrentForTests!.IsWaiting);
            await window.ImagesReadForTests;
            Dispatcher.UIThread.RunJobs();
            Click(OnScope<Button>(window, "ShowLiveButton"));
            Press(window, In<Panel>(window, "SinglePicture"));
            await Until(() => window.IsBaselineOnScreenForTests, "The baseline is not replayed on the screen.");

            // Zoomed out and its view set: the baseline's, at 5 us, the capture still waiting.
            VirtualScope(window).KeyPress(Key.Subtract, RawInputModifiers.None, PhysicalKey.NumPadSubtract, null);
            Click(OnScope<Button>(window, "SetThumbnailButton"));
            Dispatcher.UIThread.RunJobs();
            ComponentImageEntry set = Baselines(session)[0];
            Assert.Equal("5us", set.TimeDiv);
            Assert.True(window.CurrentForTests!.IsWaiting);

            // The capture thrown away: the baseline keeps the view set and the settings it says.
            await Settled(pane, window);
            window.AskAboutWaitingForTests = _ => Task.FromResult(CapturesWaitingChoice.ThrowAway);
            Assert.True(pane.KeepsItselfOpen());
            await Until(() => !window.IsAskingAboutWaitingForTests, "The question is never answered.");
            await window.AskingForTests;
            Dispatcher.UIThread.RunJobs();

            ComponentImageEntry kept = Baselines(session)[0];
            Assert.False(window.CurrentForTests!.IsWaiting);
            Assert.Equal(set.ThumbnailView, kept.ThumbnailView);
            Assert.Equal((set.TimeDiv, set.VoltsDiv, set.TriggerLevelVolts), (kept.TimeDiv, kept.VoltsDiv, kept.TriggerLevelVolts));

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // *** THE QUESTION WAITING FOR A CAPTURE UNDER WAY IS SAID TO (code review loop, 2026-12-11). *** The pane refused by the captures
    // waiting, the window came to the front and asked nothing while a deep capture was still under way - one waiting for its trigger
    // can wait for ever. It says the question comes once that capture has ended, and asks it then.
    // ###########################################################################################
    [Fact]
    public async Task The_question_waiting_for_a_capture_under_way_says_so_and_comes_once_it_has_ended()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            Assert.True(await window.CaptureCurrentAsync());
            Assert.True(window.TargetsForTests[0].IsWaiting);

            // Captured again, held inside the read of the memory.
            scope.DeepGate = new TaskCompletionSource();
            Task<bool> again = window.CaptureCurrentAsync();
            await Until(() => window.IsBusy, "The capture never began.");

            int asked = 0;
            var answer = new TaskCompletionSource<CapturesWaitingChoice>();
            window.AskAboutWaitingForTests = _ =>
            {
                asked++;
                return answer.Task;
            };

            Assert.True(pane.KeepsItselfOpen());
            await Until(() => Said(window, "ProblemText") == ComponentPaneWording.RunAskedWhenDone, "Nothing says why nothing is asked.");
            Assert.Equal(0, asked);

            // The capture ended: asked, and the sentence gone.
            scope.DeepGate.SetResult();
            Assert.True(await again);
            await Until(() => asked == 1, "The question never comes.");
            Assert.NotEqual(ComponentPaneWording.RunAskedWhenDone, Said(window, "ProblemText"));

            answer.SetResult(CapturesWaitingChoice.Cancel);
            await window.AskingForTests;
            Dispatcher.UIThread.RunJobs();
            Assert.True(window.TargetsForTests[0].IsWaiting);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // *** A RECORDING SEEN LARGE IS DRAWN OFF THE UI THREAD (code review, 2026-12-07). *** Seen large where it is not replayed - its trace
    // read failed a moment before, and the failure is kept - its 1.4 million points were drawn 1400 wide inside the click, the window
    // frozen meanwhile. The viewer now comes once the picture is drawn, a picture of its own (the viewer disposes what it shows).
    // ###########################################################################################
    [Fact]
    public async Task A_recordings_picture_seen_large_is_drawn_before_the_viewer_opens_not_inside_the_click()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();
        var viewers = new List<WorklogPhotoViewerWindow>();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane, viewers);
            await CaptureAndSet(window);
            await window.ImagesReadForTests;
            Dispatcher.UIThread.RunJobs();

            window.OpenPicture(window.CurrentForTests!);
            Assert.Empty(viewers);

            await window.ImagesReadForTests;
            Dispatcher.UIThread.RunJobs();

            WorklogPhotoViewerWindow viewer = Assert.Single(viewers);
            Assert.Equal("Pin 1 - 1A - " + ComponentPaneWording.PictureKind(true), viewer.ShownTitleForTests);
            Assert.NotNull(viewer.ShownForTests);

            await CloseAsync(pane, window, host);
        });
    }

    // A baseline with no recording on this computer - an image - is seen large as it is clicked, not replayed.
    [Fact]
    public async Task A_baseline_with_no_recording_is_seen_large_as_it_is_clicked()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            var viewers = new List<WorklogPhotoViewerWindow>();
            BaselineCaptureWindow window = Open(pane, viewers);
            Assert.True(window.IsLiveForTests);

            // Pointed at, nothing replays: there is no recording.
            Panel picture = OnScope<Panel>(window, "BaselinePicture");
            Tick();
            VirtualScope(window).MouseMove(picture.TranslatePoint(new Point(picture.Bounds.Width / 2, picture.Bounds.Height / 2), VirtualScope(window))!.Value);
            await window.ImagesReadForTests;
            Dispatcher.UIThread.RunJobs();
            Assert.False(OnScope<RecordingHoverReplay>(window, "BaselineHover").IsReplayingForTests);

            Press(VirtualScope(window), picture);
            await window.ImagesReadForTests;

            Assert.False(window.IsBaselineOnScreenForTests);
            Assert.True(window.IsLiveForTests);
            Assert.Equal("Pin 1 - 1A - Current and active baseline", Assert.Single(viewers).ShownTitleForTests);
            Assert.Equal(ComponentPaneWording.PictureHint, OnScope<TextBlock>(window, "PictureHintText").Text);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // "When the oscilloscope is not connected (powered off), then I want the possibility to see the virtual oscilloscope and edit the
    // baseline image, if the data is already deep capture. I know I cannot take a new capture, but I can work on the virtual data" (owner
    // request, 2026-12-08): "Open in virtual oscilloscope" on a deep capture whose recording is here - an image has none - replays it
    // in the virtual oscilloscope alone, the page never shown, with no oscilloscope connected: turned there, "Set view as baseline" one
    // step of the draft, and no "Show capture" to a screen with nothing on it. Closed, the pane lets go of it.
    // ###########################################################################################
    [Fact]
    public async Task A_deep_capture_is_opened_in_the_virtual_oscilloscope_with_no_oscilloscope_connected()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow first = Open(pane);
            await CaptureAndSet(first);
            await Settled(pane, first);
            pane.CloseBaselineCaptureWindow();
            await first.LiveLoopForTests;

            // The oscilloscope gone: pin 1's baseline is a recording on this computer, pin 3's an image.
            pane.ShowScopeConnected(false);
            await pane.ThumbnailsLoadedForTests;
            Dispatcher.UIThread.RunJobs();

            ComponentPaneBaselineRow deep = pane.BaselineRows.Single(row => row.Pin == "1");
            ComponentPaneBaselineRow image = pane.BaselineRows.Single(row => row.Pin == "3");
            Assert.True(deep.IsRecordingHere);
            Assert.False(image.IsRecordingHere);
            Assert.False(deep.CaptureOffered);

            int capturesBefore = scope.DeepCaptures;
            Assert.True(await pane.OpenBaselineInVirtualScopeAsync(deep));
            BaselineCaptureWindow window = pane.CaptureWindowForTests!;
            Assert.NotNull(window);
            Assert.True(window.IsVirtualScopeAlone);
            Assert.False(window.IsVisible);
            Assert.True(window.IsBaselineOnScreenForTests);
            Assert.Equal("1", window.CurrentForTests!.Step.PinText);
            Assert.True(OnScope<Button>(window, "SetThumbnailButton").IsVisible);
            Assert.False(OnScope<Button>(window, "ShowLiveButton").IsVisible);

            // Turned in the replay and set as the baseline's view - the oscilloscope sent nothing, as there is none.
            VirtualScope(window).KeyPress(Key.Subtract, RawInputModifiers.None, PhysicalKey.NumPadSubtract, null);
            Assert.Equal(5e-6, window.ReplayViewForTests!.SecondsPerDivision);
            Click(OnScope<Button>(window, "SetThumbnailButton"));
            Dispatcher.UIThread.RunJobs();

            ComponentImageEntry set = Baselines(session).Single(baseline => baseline.Pin == "1");
            Assert.NotEmpty(set.ThumbnailView);
            Assert.Equal("5us", set.TimeDiv);
            Assert.Empty(scope.TimeDivSteps);
            Assert.Equal(capturesBefore, scope.DeepCaptures);

            // Closed, nothing is left open for it.
            await Settled(pane, window);
            VirtualScope(window).Close();
            Dispatcher.UIThread.RunJobs();
            Assert.Null(pane.CaptureWindowForTests);
            await window.LiveLoopForTests;
            host.Close();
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
            VirtualScope(window).KeyPress(Key.Subtract, RawInputModifiers.None, PhysicalKey.NumPadSubtract, null);
            VirtualScope(window).KeyPress(Key.Up, RawInputModifiers.None, PhysicalKey.ArrowUp, null);
            VirtualScope(window).KeyPress(Key.NumPad2, RawInputModifiers.None, PhysicalKey.NumPad2, null);

            Assert.Equal((5e-6, 2.0, 1.6), (window.ReplayViewForTests!.SecondsPerDivision, window.ReplayViewForTests.VoltsPerDivision, window.ReplayViewForTests.TriggerLevel!.Value));
            Assert.Equal(["5µs", "2V", "1.6V"], Values(window).Take(3));
            Assert.Empty(scope.TriggerSteps);
            Assert.Empty(scope.TimeDivSteps);
            Assert.Empty(scope.VoltsDivSet);

            Click(OnScope<Button>(window, "AsCapturedButton"));
            Assert.Equal(new ReplayView(2e-6, 0.5, 1.5), window.ReplayViewForTests);

            Click(OnScope<Button>(window, "PauseReplayButton"));
            Assert.Equal("Play", OnScope<Button>(window, "PauseReplayButton").Content);

            Click(OnScope<Button>(window, "ShowLiveButton"));
            Assert.True(window.IsLiveForTests);
            Assert.Equal("Show capture", OnScope<Button>(window, "ShowLiveButton").Content);
            VirtualScope(window).KeyPress(Key.Up, RawInputModifiers.None, PhysicalKey.ArrowUp, null);
            Assert.Equal([1], scope.TriggerSteps);

            Click(OnScope<Button>(window, "ShowLiveButton"));
            Assert.True(window.IsReplayForTests);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // The pointer over the replay (owner requests, 2026-12-02): a line down with the trace's moment and volts there, one across with its own
    // volts, snapped - playing on under it all the while. The wheel zooms by the oscilloscope's own steps (owner requests, 2026-12-03), where the
    // pointer is (owner request, 2026-12-04 - the trigger stayed in the middle until then). A click pauses it, and plays it on.
    // ###########################################################################################
    [Fact]
    public async Task The_pointer_reads_the_replay_and_the_wheel_zooms_by_the_scopes_steps()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            VirtualScopeView screen = OnScope<VirtualScopeView>(window, "ScreenView");

            // The live screen is read too (owner request, 2026-12-04) - its own points: the last frame the oscilloscope gives, once it is there
            // (read at once, the first one could still be on the screen).
            await Until(() => window.LiveFrameForTests?.Channels[0].Codes[0] == 130, "The live screen's last frame is not read.");
            Tick();
            VirtualScope(window).MouseMove(At(VirtualScope(window), screen, 2));
            Assert.Equal(3.16, screen.CursorForTests!.Least!.Value, 9);

            await window.CaptureCurrentAsync();
            Tick();
            Assert.True(window.IsReplayForTests);

            Plays(window, true);
            Assert.Null(screen.CursorForTests);
            Assert.Null(screen.LevelForTests);

            VirtualScope(window).MouseMove(At(VirtualScope(window), screen, 2));
            Plays(window, true);
            ReplayCursor pointed = screen.CursorForTests!;
            Assert.Equal(4e-6, pointed.Seconds, 8);
            Assert.NotNull(pointed.Least);

            // Its box is as wide whatever it says - off the trace too, where it has nothing to say.
            Tick();
            double width = screen.CursorWidthForTests;
            Assert.True(width > 0);

            foreach (double divisions in new[] { -6.5, 0, 3.2 })
            {
                VirtualScope(window).MouseMove(At(VirtualScope(window), screen, divisions));
                Plays(window, true);
                Tick();
                Assert.Equal(width, screen.CursorWidthForTests);
            }

            // In the middle of the screen 0 V - and off it, snapped to a fiftieth of a volt at 1 V a division (owner request, 2026-12-04: "not
            // snap so much, as I sometimes want to be more precise about it"); over the grid no line across.
            double division = screen.DivisionHeightForTests;
            VirtualScope(window).MouseMove(At(VirtualScope(window), screen, 2));
            Assert.Equal("0.00V", screen.LevelForTests);
            VirtualScope(window).MouseMove(At(VirtualScope(window), screen, 2) - new Point(0, division * 0.23));
            Assert.Matches("^0[.][0-9][02468]V$", screen.LevelForTests);
            VirtualScope(window).MouseMove(At(VirtualScope(window), screen, 2) - new Point(0, screen.Bounds.Height / 2 - 1));
            Assert.Null(screen.LevelForTests);

            // And in time to a fiftieth of a division or so - 50 ns at 2 us a division.
            VirtualScope(window).MouseMove(At(VirtualScope(window), screen, 2.03));
            double pointedMoment = screen.CursorForTests!.Seconds;
            Assert.InRange(pointedMoment, 4.0e-6, 4.1e-6);
            Assert.Equal(Math.Round(pointedMoment / 5e-8) * 5e-8, pointedMoment, 15);

            // The wheel: a step of the oscilloscope's own a notch - 2 us to 1 us, to 500 ns - where the pointer is: the 4 us after the trigger
            // under it stays under it, the trigger moving left of the middle, 3 us before it - six divisions.
            VirtualScope(window).MouseWheel(At(VirtualScope(window), screen, 2), new Vector(0, 1));
            Assert.Equal("1µs", Values(window)[0]);
            Assert.Equal(4e-6, screen.CursorForTests!.Seconds, 9);
            VirtualScope(window).MouseWheel(At(VirtualScope(window), screen, 2), new Vector(0, 1));
            ReplayView zoomed = window.ReplayViewForTests!;
            Assert.Equal(
                new ReplayView(5e-7, 0.5, 1.5, TimeOffset: 3e-6),
                zoomed with { SecondsPerDivision = Math.Round(zoomed.SecondsPerDivision, 12), TimeOffset = Math.Round(zoomed.TimeOffset, 12) });
            Assert.Equal(4e-6, screen.CursorForTests!.Seconds, 9);
            Assert.Equal(-6, screen.TriggerDivisionsForTests!.Value, 9);
            Assert.Equal(screen.PlaceForTests(-6).X, screen.MomentLineForTests!.Value, 9);
            Assert.Equal("500ns", Values(window)[0]);
            Assert.Contains(Math.Round(window.ReplayMomentForTests, 12), new DeepReplay(window.CurrentForTests!.Trace!)
                .CrossingsAt(1.5, TriggerEdges.Rising).Select(moment => Math.Round(moment, 12)));
            Plays(window, true);

            // A click pauses it - the numpad then goes on to the next step of the same trace - and one plays it on.
            ClickOn(VirtualScope(window), screen, 2);
            Assert.Equal("Play", OnScope<Button>(window, "PauseReplayButton").Content);
            Plays(window, false);
            double moment = window.ReplayMomentForTests;
            VirtualScope(window).MouseWheel(At(VirtualScope(window), screen, 2), new Vector(0, -1));
            VirtualScope(window).KeyPress(Key.Add, RawInputModifiers.None, PhysicalKey.NumPadAdd, null);
            Assert.Equal(5e-7, window.ReplayViewForTests!.SecondsPerDivision, 12);
            Assert.Equal(moment, window.ReplayMomentForTests);
            Assert.Empty(scope.TimeDivSteps);

            // Paused it stays so, zoomed and dragged and off the screen - the trace the one it was.
            VirtualScope(window).MouseWheel(At(VirtualScope(window), screen, 2), new Vector(0, -1));
            VirtualScope(window).MouseMove(At(VirtualScope(window), OnScope<Button>(window, "AsCapturedButton"), 0));
            Assert.Null(screen.CursorForTests);
            Plays(window, false);
            Assert.Equal(moment, window.ReplayMomentForTests);
            ClickOn(VirtualScope(window), screen, -4);
            Assert.Equal("Pause", OnScope<Button>(window, "PauseReplayButton").Content);
            Plays(window, true);

            // No drag is a click, and none pauses it.
            VirtualScope(window).MouseDown(At(VirtualScope(window), screen, 0), MouseButton.Left);
            VirtualScope(window).MouseMove(At(VirtualScope(window), screen, 3));
            VirtualScope(window).MouseUp(At(VirtualScope(window), screen, 3), MouseButton.Left);
            Assert.Equal("Pause", OnScope<Button>(window, "PauseReplayButton").Content);
            Plays(window, true);

            // A double-click puts the trigger back in the middle, all else as it is (owner request, 2026-12-04: "Doubleclicking in graph area
            // should keep V/DIV as-is but it should center at the horizontal trigger level") - playing or paused as it was.
            VirtualScope(window).MouseWheel(OnControl(window, 1), new Vector(0, 1));
            ReplayView before = window.ReplayViewForTests!;
            Assert.NotEqual(0.5, before.VoltsPerDivision);
            Assert.NotEqual(0, before.TimeOffset);
            VirtualScope(window).MouseMove(At(VirtualScope(window), screen, -2));
            VirtualScope(window).MouseDown(At(VirtualScope(window), screen, -2), MouseButton.Left);
            VirtualScope(window).MouseUp(At(VirtualScope(window), screen, -2), MouseButton.Left);
            VirtualScope(window).MouseDown(At(VirtualScope(window), screen, -2), MouseButton.Left);
            VirtualScope(window).MouseUp(At(VirtualScope(window), screen, -2), MouseButton.Left);
            Assert.Equal(before with { TimeOffset = 0 }, window.ReplayViewForTests);
            Assert.Equal(0, screen.TriggerDivisionsForTests!.Value, 9);
            Assert.Equal("Pause", OnScope<Button>(window, "PauseReplayButton").Content);

            await CloseAsync(pane, window, host);
        });
    }

    private static void ClickOn(Window window, VirtualScopeView screen, double divisions)
    {
        window.MouseMove(At(window, screen, divisions));
        window.MouseDown(At(window, screen, divisions), MouseButton.Left);
        window.MouseMove(At(window, screen, divisions) + new Point(2, 1));
        window.MouseUp(At(window, screen, divisions) + new Point(2, 1), MouseButton.Left);
    }

    // ###########################################################################################
    // "Set view as baseline" (owner request, 2026-12-02): the picture of a capture drawn by the view and the trace on the screen, its
    // settings the view's (owner decision, 2026-12-02: "should follow the image displayed initially"), a step of the draft which "Undo"
    // takes back - the capture waiting put in by its first press (owner request, 2026-12-10), the draft's baseline as it was until then.
    // As captured, by none.
    // ###########################################################################################
    [Fact]
    public async Task Set_view_as_thumbnail_is_the_view_the_baselines_picture_is_drawn_by()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            VirtualScopeView screen = OnScope<VirtualScopeView>(window, "ScreenView");
            Button set = OnScope<Button>(window, "SetThumbnailButton");
            Assert.False(set.IsVisible);

            Assert.True(await window.CaptureCurrentAsync());
            await window.ImagesReadForTests;
            Tick();
            Assert.True(set.IsVisible);
            Assert.Equal(ComponentPaneWording.SetViewAsBaseline, set.Content);
            Assert.True(window.CurrentForTests!.IsWaiting);
            Assert.Equal(("Scope baseline/U27_1.png", "50us", "1V"), (Baselines(session)[0].File, Baselines(session)[0].TimeDiv, Baselines(session)[0].VoltsDiv));

            // Zoomed in on a trace, its 0 V moved and its settings turned, then off the screen to the button.
            window.NextReplayFrameForTests();
            VirtualScope(window).MouseMove(At(VirtualScope(window), screen, 2));
            VirtualScope(window).MouseWheel(At(VirtualScope(window), screen, 2), new Vector(0, 1));
            VirtualScope(window).KeyPress(Key.NumPad2, RawInputModifiers.None, PhysicalKey.NumPad2, null);
            double chosen = window.ReplayChosenForTests!.Value;

            // Off the screen, on the way to the button, it plays on - the picture is of the trace that was zoomed in on all the same.
            VirtualScope(window).MouseMove(At(VirtualScope(window), set, 0));
            Plays(window, true);
            Click(set);
            await window.SettingForTests;
            await pane.ThumbnailsLoadedForTests;
            Assert.False(window.CurrentForTests!.IsWaiting);
            string view = window.ReplayViewForTests!.PictureOf(window.CurrentForTests!.Trace!, chosen);
            Assert.Equal((view, "1us", "2V", "1.5V"), SaysOf(Baselines(session)[0]));
            Assert.Equal("Oscilloscope baselines of [U27]", session.UndoDescription);
            Assert.NotNull(window.CurrentForTests!.Row!.Thumbnail);

            // The settings said are the view's.
            Assert.Equal("1µs, 2V, 1.5V", window.CurrentForTests!.Settings);
            Assert.Contains("1µs, 2V, 1.5V", Said(window, "NewHeaderText"), StringComparison.Ordinal);

            // Another view: one step more.
            Tick();
            VirtualScope(window).MouseWheel(At(VirtualScope(window), screen, -3), new Vector(0, 3));
            Click(set);
            await pane.ThumbnailsLoadedForTests;
            string another = Baselines(session)[0].ThumbnailView;
            Assert.NotEqual(view, another);
            Assert.Equal(VirtualScopeWording.TimeDiv(window.ReplayViewForTests!.SecondsPerDivision), Baselines(session)[0].TimeDiv);
            Assert.Equal(window.ReplayViewForTests!.PictureOf(window.CurrentForTests!.Trace!, window.ReplayChosenForTests!.Value), another);

            session.Undo();
            Dispatcher.UIThread.RunJobs();
            Assert.Equal((view, "1us", "2V", "1.5V"), SaysOf(Baselines(session)[0]));
            Assert.True(window.TargetsForTests[0].IsCaptured);
            session.Redo();
            Dispatcher.UIThread.RunJobs();
            Assert.Equal(another, Baselines(session)[0].ThumbnailView);

            // As captured, whichever trace it plays: no view - and paused on another trace, that one.
            Click(OnScope<Button>(window, "AsCapturedButton"));
            window.NextReplayFrameForTests();
            Click(set);
            Assert.Equal((string.Empty, "2us", "500mV", "1.5V"), SaysOf(Baselines(session)[0]));
            Click(OnScope<Button>(window, "PauseReplayButton"));
            VirtualScope(window).KeyPress(Key.Up, RawInputModifiers.None, PhysicalKey.ArrowUp, null);
            Click(set);
            Assert.Contains("trigger=1.6", Baselines(session)[0].ThumbnailView, StringComparison.Ordinal);
            Assert.DoesNotContain("trigger=1.60", Baselines(session)[0].ThumbnailView, StringComparison.Ordinal);
            Assert.Equal("1.6V", Baselines(session)[0].TriggerLevelVolts);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // Dragged, a replay's trace moves with its trigger and its times, as a stopped oscilloscope's horizontal position (owner question,
    // 2026-12-04: "shouldn't it then update the timing in the graph, as I am moving the entire graph? Likewise the horizontal trigger does not
    // move?" - it went to the trigger nearest where it was let go of until then) - held while it is, and played on from there, or stays,
    // paused; no further than the recording's ends.
    // ###########################################################################################
    [Fact]
    public async Task A_drag_moves_the_trace_its_trigger_and_its_times_together()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            VirtualScopeView screen = OnScope<VirtualScopeView>(window, "ScreenView");

            await window.CaptureCurrentAsync();
            Tick();
            double[] triggers = new DeepReplay(window.CurrentForTests!.Trace!).CrossingsAt(1.5, TriggerEdges.Rising);
            Assert.Contains(window.ReplayMomentForTests, triggers);
            double before = window.ReplayMomentForTests;

            // 3.2 divisions to the left at 2 us: the middle of the screen 6.4 us after the trigger, which stands 3.2 divisions left of it - the
            // trace around the same trigger.
            VirtualScope(window).MouseMove(At(VirtualScope(window), screen, 0));
            VirtualScope(window).MouseDown(At(VirtualScope(window), screen, 0), MouseButton.Left);
            VirtualScope(window).MouseMove(At(VirtualScope(window), screen, -3.2));
            double held = window.ReplayMomentForTests;
            Assert.Equal(before, held);
            Assert.Equal(6.4e-6, window.ReplayViewForTests!.TimeOffset, 12);
            Assert.Equal(-3.2, screen.TriggerDivisionsForTests!.Value, 9);
            Assert.Equal("6.4µs", screen.AxesNow().Times[7].Text);
            Plays(window, false);
            Assert.Equal(held, window.ReplayMomentForTests);
            VirtualScope(window).MouseUp(At(VirtualScope(window), screen, -3.2), MouseButton.Left);
            Assert.Equal(6.4e-6, window.ReplayViewForTests!.TimeOffset, 12);
            Assert.Equal(held, window.ReplayChosenForTests);

            // Let go of, it plays on from there: the trace it was dragged on, then the next.
            Assert.Equal(held, window.ReplayMomentForTests);
            Assert.Equal("Pause", OnScope<Button>(window, "PauseReplayButton").Content);
            Plays(window, true);

            // Past the recording's start: its first point at the screen's left edge, around the same trigger.
            Click(OnScope<Button>(window, "PauseReplayButton"));
            double paused = window.ReplayMomentForTests;

            for (int i = 0; i < 8; i++)
            {
                VirtualScope(window).MouseDown(At(VirtualScope(window), screen, -6), MouseButton.Left);
                VirtualScope(window).MouseMove(At(VirtualScope(window), screen, 6));
                VirtualScope(window).MouseUp(At(VirtualScope(window), screen, 6), MouseButton.Left);
            }

            Assert.Equal(paused, window.ReplayMomentForTests);
            Assert.Equal(window.CurrentForTests!.Trace!.SecondsAt(0) - paused + 14e-6, window.ReplayViewForTests!.TimeOffset, 12);
            Assert.Equal("Play", OnScope<Button>(window, "PauseReplayButton").Content);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // SHIFT and a drag select a part of the time (owner request, 2026-12-04: "When I hold down SHIFT, then I want to see a highlighted/selected
    // area, and then the bottom row of data should show data for this selected area only. Also, I would like somehow to see the selected time
    // span"): live and replayed, its span written on it, the readings under the graph of it alone - its own frequency and duty cycle. A
    // click with SHIFT lets go of it.
    // ###########################################################################################
    [Fact]
    public async Task Shift_and_a_drag_select_a_part_the_readings_measure()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            VirtualScopeView screen = OnScope<VirtualScopeView>(window, "ScreenView");
            await Until(() => window.LiveFrameForTests is not null, "The live screen is not read.");
            Tick();

            // Live, at 1 us a division: from the screen's middle, either way round.
            SelectWithShift(VirtualScope(window), screen, 1, -1);
            Assert.Equal(new ScopeSelection(-1e-6, 1e-6), Rounded(screen.Selection));
            Assert.Equal("2.00µs", screen.SelectionSpanForTests);

            // Kept as it is captured: two microseconds round the trigger, a rising edge of the 3 V square wave.
            await window.CaptureCurrentAsync();
            Tick();
            Click(OnScope<Button>(window, "PauseReplayButton"));
            Assert.Equal(new ScopeSelection(-1e-6, 1e-6), Rounded(screen.Selection));
            Assert.Equal("3V", Reading(screen, "Vpp"));

            // Three periods of 2 us: 500 kHz, high half of the time.
            SelectWithShift(VirtualScope(window), screen, -1.5, 1.5);
            Assert.Equal("6.00µs", screen.SelectionSpanForTests);
            Assert.StartsWith("500", Reading(screen, "Frequency"), StringComparison.Ordinal);
            Assert.Equal("50.0%", Reading(screen, "Duty"));

            // Its high level alone - from 0.2 to 0.8 us after the rising edge: steady, no frequency, no duty cycle.
            SelectWithShift(VirtualScope(window), screen, 0.1, 0.4);
            Assert.Equal("0.60µs", screen.SelectionSpanForTests);
            Assert.Equal(("0V", "3V", "-", "-"), (Reading(screen, "Vpp"), Reading(screen, "Vavg"), Reading(screen, "Frequency"), Reading(screen, "Duty")));

            // A click with SHIFT lets go of it: the screen's readings again.
            VirtualScope(window).MouseDown(At(VirtualScope(window), screen, 3), MouseButton.Left, RawInputModifiers.Shift);
            VirtualScope(window).MouseUp(At(VirtualScope(window), screen, 3), MouseButton.Left, RawInputModifiers.Shift);
            Assert.Null(screen.Selection);
            Assert.Null(screen.SelectionSpanForTests);
            Assert.Equal("3V", Reading(screen, "Vpp"));
            Assert.Equal("Play", OnScope<Button>(window, "PauseReplayButton").Content);

            await CloseAsync(pane, window, host);
        });

        static string Reading(VirtualScopeView screen, string name) => screen.Readings.Single(reading => reading.Name == name).Value;

        static ScopeSelection? Rounded(ScopeSelection? selection) =>
            selection is { } selected ? new ScopeSelection(Math.Round(selected.From, 12), Math.Round(selected.To, 12)) : null;
    }

    // A drag with SHIFT held, from so many divisions right of the screen's middle to so many.
    private static void SelectWithShift(Window window, VirtualScopeView screen, double from, double to)
    {
        window.MouseMove(At(window, screen, from), RawInputModifiers.Shift);
        window.MouseDown(At(window, screen, from), MouseButton.Left, RawInputModifiers.Shift);
        window.MouseMove(At(window, screen, (from + to) / 2), RawInputModifiers.Shift);
        window.MouseMove(At(window, screen, to), RawInputModifiers.Shift);
        window.MouseUp(At(window, screen, to), MouseButton.Left, RawInputModifiers.Shift);
    }

    // ###########################################################################################
    // What is triggered on, picked in the screen's "Trigger type" (owner requests, 2026-12-03, and 2026-12-04: "the 3 trigger types should be
    // moved to there, and also be something that can be set by the scope"): live the OSCILLOSCOPE'S, its level along - once captured the
    // replay's, its triggers then that edge's, and nothing more to the oscilloscope.
    // ###########################################################################################
    [Fact]
    public async Task The_trigger_type_is_picked_in_the_screen()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            PulsePicker pulses = OnScope<PulsePicker>(window, "PulsePicker");
            await Until(() => window.LiveFrameForTests is not null, "The live screen is not read.");
            Assert.Equal("Rising", Values(window)[3]);
            Assert.False(pulses.IsVisible);

            // Live: set on the oscilloscope, at the level it has.
            PickTriggerType(window, 1);
            Assert.Equal((TriggerEdges.Falling, (PulseTrigger?)null, (double?)0.75), scope.TriggersSet[^1]);
            PickTriggerType(window, 2);
            Assert.Equal(TriggerEdges.Rising, scope.TriggersSet[^1].Edge);
            Assert.Equal((true, false), (scope.TriggersSet[^1].Pulse!.High, scope.TriggersSet[^1].Pulse!.Longer));
            Assert.Equal(0.75, scope.TriggersSet[^1].Level);

            // Captured: the replay's.
            await window.CaptureCurrentAsync();
            int sent = scope.TriggersSet.Count;
            Assert.Equal("Rising", Values(window)[3]);
            PickTriggerType(window, 1);
            Assert.Equal("Falling", Values(window)[3]);
            Assert.Equal(TriggerEdges.Falling, window.ReplayViewForTests!.TriggerSlope);
            Assert.Contains(window.ReplayMomentForTests, new DeepReplay(window.CurrentForTests!.Trace!).CrossingsAt(1.5, TriggerEdges.Falling));
            Assert.Equal(sent, scope.TriggersSet.Count);

            // The wheel over it goes round the kinds - and back.
            VirtualScope(window).MouseWheel(OnControl(window, 3), new Vector(0, 1));
            Assert.Equal("Pulse", Values(window)[3]);
            Assert.True(pulses.IsVisible);
            VirtualScope(window).MouseWheel(OnControl(window, 3), new Vector(0, -1));
            Assert.Equal("Falling", Values(window)[3]);
            Assert.False(pulses.IsVisible);

            // Kept with the view - the capture waiting set as the baseline with it - and as captured again.
            Click(OnScope<Button>(window, "PauseReplayButton"));
            Click(OnScope<Button>(window, "SetThumbnailButton"));
            await window.SettingForTests;
            Assert.Contains("edge=falling", window.CurrentForTests!.Row!.Committed.ThumbnailView, StringComparison.Ordinal);
            Click(OnScope<Button>(window, "AsCapturedButton"));
            Assert.Equal("Rising", Values(window)[3]);
            Assert.Equal(sent, scope.TriggersSet.Count);

            await CloseAsync(pane, window, host);
        });
    }

    // A kind of trigger picked: a press and a release on it in "Trigger type".
    private static void PickTriggerType(BaselineCaptureWindow window, int type)
    {
        Tick();
        VirtualScopeView screen = OnScope<VirtualScopeView>(window, "ScreenView");
        Point at = screen.TranslatePoint(screen.TriggerTypeForTests(type), VirtualScope(window))!.Value;
        VirtualScope(window).MouseMove(at);
        VirtualScope(window).MouseDown(at, MouseButton.Left);
        VirtualScope(window).MouseUp(at, MouseButton.Left);
    }

    // ###########################################################################################
    // A pulse the oscilloscope triggers on, live: said as "Pulse", its width under the screen - and changed there, on the oscilloscope,
    // its level by the pulse's own command and not the edge's keys.
    // ###########################################################################################
    [Fact]
    public async Task A_live_pulse_trigger_is_changed_on_the_oscilloscope()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();
        var pulse = new PulseTrigger(true, true, 1e-6);
        scope.LiveFrames.Clear();
        scope.LiveFrames.Add(Frame(60, Settings() with { TriggerMode = "PULS", TriggerSlope = TriggerEdges.Falling, Pulse = pulse }));

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            PulsePicker pulses = OnScope<PulsePicker>(window, "PulsePicker");
            await Until(() => window.LiveFrameForTests is not null && pulses.IsVisible, "The live pulse is not shown.");
            Assert.Equal("Pulse", Values(window)[3]);
            Assert.Equal("1µs", pulses.WidthForTests);

            Click(pulses.PulsePartsForTests.More);
            Assert.Equal((TriggerEdges.Falling, (PulseTrigger?)pulse.Stepped(1), (double?)0.75), scope.TriggersSet[^1]);
            Click(pulses.PulsePartsForTests.Low);
            Assert.Equal(pulse with { High = false }, scope.TriggersSet[^1].Pulse);
            Click(pulses.PulsePartsForTests.Shorter);
            Assert.Equal(pulse with { Longer = false }, scope.TriggersSet[^1].Pulse);

            // Its level up a step: the pulse's command, the next level after it from the one sent.
            VirtualScope(window).MouseWheel(OnControl(window, 2), new Vector(0, 1));
            (string _, PulseTrigger? levelled, double? up) = scope.TriggersSet[^1];
            Assert.Equal(pulse, levelled);
            Assert.True(up > 0.75);
            VirtualScope(window).MouseWheel(OnControl(window, 2), new Vector(0, 1));
            Assert.True(scope.TriggersSet[^1].Level > up);
            Assert.Empty(scope.TriggerSteps);

            // An edge picked from it: the edge, at the level last sent.
            double? level = scope.TriggersSet[^1].Level;
            PickTriggerType(window, 0);
            Assert.Equal((TriggerEdges.Rising, (PulseTrigger?)null, level), scope.TriggersSet[^1]);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // A pulse's width triggered on in a replay (owner request, 2026-12-03: "A pulse-width trigger would be the most useful one to add for a
    // replay"): its triggers the ends of the pulses as long or as short as asked - and kept with the view.
    // ###########################################################################################
    [Fact]
    public async Task A_pulse_is_triggered_on_in_a_replay()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();

        // High for 2 us of every 5 - and once, in the middle, for 200 ns.
        DeepTrace square = Trace();
        byte[] codes = Enumerable.Range(0, 100_000)
            .Select(i => (byte)(i % 5000 < 2000 || i is >= 53_500 and < 53_700 ? 175 : 100)).ToArray();
        scope.DeepResult = new DeepCaptureResult(
            new DeepTrace(codes, square.Preamble with { XIncrement = 1e-9 }, square.Settings, square.Channel, codes.Length, 14), null);

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            PulsePicker pulses = OnScope<PulsePicker>(window, "PulsePicker");
            await Until(() => window.LiveFrameForTests is not null, "The live screen is not read.");

            await window.CaptureCurrentAsync();
            DeepTrace trace = window.CurrentForTests!.Trace!;
            double glitch = trace.SecondsAt(53_700);
            PickTriggerType(window, 2);
            Assert.Equal("Pulse", Values(window)[3]);
            Assert.True(pulses.IsVisible);

            // It starts at the glitch: the step over the shortest high pulse there is.
            Assert.Equal(new PulseTrigger(true, false, 2.5e-7), window.ReplayViewForTests!.Pulse);
            Assert.Equal("250ns", pulses.WidthForTests);
            Assert.Equal(glitch, window.ReplayMomentForTests, 2e-9);
            Assert.Contains("replaying its one trigger", Said(window, "ScreenLineText"), StringComparison.Ordinal);

            Click(pulses.PulsePartsForTests.Less);
            Assert.Equal("200ns", pulses.WidthForTests);
            Click(pulses.PulsePartsForTests.Less);
            Assert.Contains("no high pulse is shorter than 150ns", Said(window, "ScreenLineText"), StringComparison.Ordinal);
            Click(pulses.PulsePartsForTests.More);
            Click(pulses.PulsePartsForTests.More);
            Click(pulses.PulsePartsForTests.Longer);
            Assert.DoesNotContain("one trigger", Said(window, "ScreenLineText"), StringComparison.Ordinal);
            Assert.All(
                new DeepReplay(trace).TriggersOf(window.ReplayViewForTests!),
                end => Assert.NotEqual(glitch, end, 1e-8));

            // Low ones by the same width, then the edge again - none of it sent to the oscilloscope.
            Click(pulses.PulsePartsForTests.Low);
            Assert.Equal(new PulseTrigger(false, true, 2.5e-7), window.ReplayViewForTests!.Pulse);
            Click(OnScope<Button>(window, "PauseReplayButton"));
            Click(OnScope<Button>(window, "SetThumbnailButton"));
            await window.SettingForTests;
            Assert.Contains("pulse=low>2.5E-07", window.CurrentForTests!.Row!.Committed.ThumbnailView, StringComparison.Ordinal);
            PickTriggerType(window, 0);
            Assert.Null(window.ReplayViewForTests!.Pulse);
            Assert.Equal("Rising", Values(window)[3]);
            Assert.False(pulses.IsVisible);
            Assert.Empty(scope.TriggersSet);

            await CloseAsync(pane, window, host);
        });
    }

    // Another kind of trigger than an edge or a pulse: "-", and a kind picked sets the oscilloscope to it.
    [Fact]
    public async Task Another_kind_of_trigger_is_said_as_none_of_the_three()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();
        scope.LiveFrames.Clear();
        scope.LiveFrames.Add(Frame(60, Settings() with { TriggerMode = "SLOP", TriggerSlope = "", TriggerSource = "", TriggerLevel = null }));

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            await Until(() => window.LiveFrameForTests is not null, "The live screen is not read.");

            Assert.Equal("-", Values(window)[3]);
            Assert.False(OnScope<PulsePicker>(window, "PulsePicker").IsVisible);
            PickTriggerType(window, 0);
            Assert.Equal((TriggerEdges.Rising, (PulseTrigger?)null, (double?)null), scope.TriggersSet[^1]);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // A captured clock's frequency is the same on every trace of it (owner report, 2026-12-03), under the graph - "Frequency", never
    // "Pulsing" (beside it too until 2026-12-06 - owner request: "Remove the "Frequency" and "duty" texts next to the "Show capture"
    // button").
    // ###########################################################################################
    [Fact]
    public async Task A_replays_frequency_is_the_same_on_every_trace()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();

        // 985,249 Hz at a nanosecond a point: no whole number of points a period.
        byte[] codes = Enumerable.Range(0, 100_000).Select(i => (byte)(i * 985_249.0 / 1e9 % 1 < 0.5 ? 100 : 175)).ToArray();
        DeepTrace square = Trace();
        scope.DeepResult = new DeepCaptureResult(new DeepTrace(codes, square.Preamble, square.Settings, square.Channel, codes.Length, 14), null);

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            VirtualScopeView screen = OnScope<VirtualScopeView>(window, "ScreenView");
            await window.CaptureCurrentAsync();
            var said = new HashSet<string>(StringComparer.Ordinal);

            for (int i = 0; i < 12; i++)
            {
                window.NextReplayFrameForTests();
                window.SayReadingsAgainForTests();
                window.NextReplayFrameForTests();
                said.Add(screen.Readings[^1].Value);
            }

            Assert.Equal("Frequency", screen.Readings[^1].Name);
            Assert.StartsWith("985.2", Assert.Single(said), StringComparison.Ordinal);
            Assert.Equal("3V", screen.Readings.Single(reading => reading.Name == "Vpp").Value);

            await CloseAsync(pane, window, host);
        });
    }

    // What the controls in the screen say, and a place on one.
    private static IReadOnlyList<string> Values(BaselineCaptureWindow window) => OnScope<VirtualScopeView>(window, "ScreenView").ControlValues;

    private static Point OnControl(BaselineCaptureWindow window, int index, bool up = true)
    {
        Tick();
        VirtualScopeView screen = OnScope<VirtualScopeView>(window, "ScreenView");
        return screen.TranslatePoint(screen.ControlForTests(index, up), VirtualScope(window))!.Value;
    }

    private static (string View, string Time, string Volts, string Trigger) SaysOf(ComponentImageEntry row) =>
        (row.ThumbnailView, row.TimeDiv, row.VoltsDiv, row.TriggerLevelVolts);

    // ###########################################################################################
    // The values along the axes (owner request, 2026-12-02), live and replayed - the times from the trigger, wherever the screen is, the
    // volts following the 0 V position.
    // ###########################################################################################
    [Fact]
    public async Task The_axes_say_the_value_of_every_division()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            VirtualScopeView screen = OnScope<VirtualScopeView>(window, "ScreenView");
            await Until(() => window.LiveFrameForTests is not null, "The live screen is not read.");
            Tick();

            Assert.Equal(("-7µs", "0µs", "7µs"), Ends(screen.AxesNow().Times));
            Assert.Equal(("4V", "0V", "-4V"), Ends(screen.AxesNow().Volts));

            await window.CaptureCurrentAsync();
            Tick();
            Assert.Equal(("-14µs", "0µs", "14µs"), Ends(screen.AxesNow().Times));
            Assert.Equal(("2V", "0V", "-2V"), Ends(screen.AxesNow().Volts));

            // Dragged two divisions right, the times with it (owner question, 2026-12-04).
            VirtualScope(window).MouseDown(At(VirtualScope(window), screen, 0), MouseButton.Left);
            VirtualScope(window).MouseMove(At(VirtualScope(window), screen, 2));
            VirtualScope(window).MouseUp(At(VirtualScope(window), screen, 2), MouseButton.Left);
            VirtualScope(window).MouseWheel(OnControl(window, 4), new Vector(0, 1));
            Assert.Equal(("-18µs", "-4µs", "10µs"), Ends(screen.AxesNow().Times));
            Assert.Equal(("1.5V", "-0.5V", "-2.5V"), Ends(screen.AxesNow().Volts));

            await CloseAsync(pane, window, host);
        });

        static (string First, string Middle, string Last) Ends(IReadOnlyList<ScopeAxisLabel> labels) =>
            (labels[0].Text, labels[labels.Count / 2].Text, labels[^1].Text);
    }

    // ###########################################################################################
    // The 0 V position (owner requests, 2026-12-02): its control, or the marker dragged, by a volt - or a division where that is less -
    // the replay's, and live the oscilloscope's own.
    // ###########################################################################################
    [Fact]
    public async Task The_zero_position_is_moved_by_its_control_and_its_marker()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            VirtualScopeView screen = OnScope<VirtualScopeView>(window, "ScreenView");
            await Until(() => window.LiveFrameForTests is not null, "The live screen is not read.");
            Tick();

            // Live: the oscilloscope's, by a drag of the marker and a notch on the control - half a volt a step (owner request, 2026-12-04:
            // "intervals of 0.5V instead of 1V"), so two divisions at 1 V a division are four.
            Assert.Equal("0V", Values(window)[4]);
            DragZero(VirtualScope(window), screen, up: 2.02);
            Assert.Equal(4, scope.ZeroSteps.Sum());
            VirtualScope(window).MouseWheel(OnControl(window, 4), new Vector(0, -1));
            Assert.Equal(3, scope.ZeroSteps.Sum());
            Assert.True(window.IsLiveForTests);

            // The replay's, and nothing more to the oscilloscope.
            await window.CaptureCurrentAsync();
            Tick();
            int sent = scope.ZeroSteps.Count;
            DragZero(VirtualScope(window), screen, up: -1.01);
            Assert.Equal(-1, window.ReplayViewForTests!.ZeroDivisions, 9);
            Assert.Equal("-0.5V", Values(window)[4]);
            VirtualScope(window).MouseWheel(OnControl(window, 4), new Vector(0, 2));
            Assert.Equal(1, window.ReplayViewForTests!.ZeroDivisions, 9);
            Assert.Equal(sent, scope.ZeroSteps.Count);

            // The marker went with it, to be dragged again; as captured it is where it was.
            Tick();
            DragZero(VirtualScope(window), screen, up: 1.01);
            Assert.Equal(2, window.ReplayViewForTests!.ZeroDivisions, 9);
            Click(OnScope<Button>(window, "AsCapturedButton"));
            Assert.Equal(0, window.ReplayViewForTests!.ZeroDivisions);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // The trigger's level moved on the graph (owner request, 2026-12-02: "When I hover the trigger level in the graph area, then I should be
    // able to move it up/down while live view runs"): its marker or - live - anywhere along its line, dragged or by the wheel, a
    // quarter of a volt a step; drawn there at once, before the oscilloscope says so. The replay's by its marker, its screen being
    // dragged through time.
    // ###########################################################################################
    [Fact]
    public async Task The_trigger_level_is_moved_on_the_graph()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            VirtualScopeView screen = OnScope<VirtualScopeView>(window, "ScreenView");
            await Until(() => window.LiveFrameForTests is not null, "The live screen is not read.");
            Tick();

            // At 1 V a division, from 0.75 V: its dashed line always there (owner request, 2026-12-04), in all its color while pointed at.
            Assert.Equal(0.75, screen.LevelDrawnForTests);
            Assert.True(screen.IsLevelLineDrawnForTests);
            Assert.False(screen.IsLevelLinePointedForTests);

            // And its moment's, down the grid (owner request, 2026-12-04: "have the same for the horizontal trigger").
            Assert.Equal(screen.PlaceForTests(0).X, screen.MomentLineForTests!.Value, 9);
            VirtualScope(window).MouseMove(At(VirtualScope(window), screen, 3));
            Assert.False(screen.IsLevelLinePointedForTests);
            Point along = new(At(VirtualScope(window), screen, 3).X, OnWindow(VirtualScope(window), screen, screen.LevelMarkerForTests!.Value).Y);
            VirtualScope(window).MouseMove(along);
            Assert.True(screen.IsLevelLinePointedForTests);

            // Dragged along its line, half a division up: five 0.1 V steps (owner request, 2026-12-08), drawn there though the
            // oscilloscope still says 0.75 V - from 0.75 V to the step above it, 0.8 V, then on to 1.2 V.
            Drag(VirtualScope(window), screen, along, up: 0.52);
            Assert.Equal(5, scope.TriggerSteps.Sum());
            Assert.Equal(1.2, screen.LevelDrawnForTests);
            Assert.True(window.IsLiveForTests);

            // By the wheel, over its marker.
            VirtualScope(window).MouseWheel(OnWindow(VirtualScope(window), screen, screen.LevelMarkerForTests!.Value), new Vector(0, -1));
            Assert.Equal(4, scope.TriggerSteps.Sum());
            Assert.Equal(1.1, screen.LevelDrawnForTests);

            // A replay's, at 0.5 V a division from 1.5 V: along its line a drag moves through time, its marker the level.
            await window.CaptureCurrentAsync();
            Tick();
            int sent = scope.TriggerSteps.Count;
            Point inReplay = new(At(VirtualScope(window), screen, 3).X, OnWindow(VirtualScope(window), screen, screen.LevelMarkerForTests!.Value).Y);
            Drag(VirtualScope(window), screen, inReplay, up: 0.6);
            Assert.Equal(1.5, window.ReplayViewForTests!.TriggerLevel);
            Drag(VirtualScope(window), screen, OnWindow(VirtualScope(window), screen, screen.LevelMarkerForTests!.Value), up: -0.45);
            Assert.Equal(1.3, window.ReplayViewForTests!.TriggerLevel);
            Assert.Equal(1.3, screen.LevelDrawnForTests);
            Assert.Equal(sent, scope.TriggerSteps.Count);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // Live, as in a replay (owner request, 2026-12-04: "When I am in "live view" and not yet has captured anything, then I would like the same
    // controls to work - e.g. zoom etc. and then it should reflect on scope. Also, I would like to see the same panel for the numbers"): the
    // wheel over the screen turns the oscilloscope's time per division, and the crosshair stands where the pointer is - frame after frame -
    // with what the screen reads there.
    // ###########################################################################################
    [Fact]
    public async Task Live_the_wheel_turns_the_oscilloscope_and_the_crosshair_reads_the_screen()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();
        scope.LiveFrames.Clear();
        scope.LiveFrames.Add(Frame(130));

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            VirtualScopeView screen = OnScope<VirtualScopeView>(window, "ScreenView");
            await Until(() => window.LiveFrameForTests is not null, "The live screen is not read.");
            Tick();
            Assert.True(window.IsLiveForTests);
            Assert.Null(screen.CursorLinesForTests);

            // 3.16 V all along, two divisions left of the middle.
            Point pointed = At(VirtualScope(window), screen, -2);
            VirtualScope(window).MouseMove(pointed);
            Assert.Equal(["Time: -2.00µs", "Vpp: 0V", "Vmax: 3.16V", "Vavg: 3.16V", "Vmin: 3.16V"], screen.CursorLinesForTests);
            Assert.NotNull(screen.LevelForTests);

            // Read on, it stays.
            int reads = scope.LiveReads;
            await Until(() => scope.LiveReads > reads + 2, "The live screen is not read on.");
            Assert.NotNull(screen.CursorLinesForTests);

            // The wheel: down longer, up shorter - the oscilloscope's, nothing replayed.
            VirtualScope(window).MouseWheel(pointed, new Vector(0, -1));
            VirtualScope(window).MouseWheel(pointed, new Vector(0, 1));
            Assert.Equal([1, -1], scope.TimeDivSteps);
            Assert.True(window.IsLiveForTests);

            VirtualScope(window).MouseMove(new Point(0, 0));
            Assert.Null(screen.CursorLinesForTests);

            await CloseAsync(pane, window, host);
        });
    }

    // A level off the screen has its marker at the edge, to be taken hold of there.
    [Fact]
    public async Task A_trigger_level_off_the_screen_is_taken_hold_of_at_its_edge()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();
        scope.LiveFrames.Clear();
        scope.LiveFrames.Add(Frame(60, Settings() with { TriggerLevel = 9 }));

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            VirtualScopeView screen = OnScope<VirtualScopeView>(window, "ScreenView");
            await Until(() => window.LiveFrameForTests is not null, "The live screen is not read.");
            Tick();

            Point marker = OnWindow(VirtualScope(window), screen, screen.LevelMarkerForTests!.Value);
            Assert.InRange(marker.Y, OnWindow(VirtualScope(window), screen, default).Y, OnWindow(VirtualScope(window), screen, screen.PlaceForTests(0)).Y);
            Drag(VirtualScope(window), screen, marker, up: -0.15);
            Assert.Equal(-1, scope.TriggerSteps.Sum());

            await CloseAsync(pane, window, host);
        });
    }

    private static Point OnWindow(Window window, VirtualScopeView screen, Point at) => screen.TranslatePoint(at, window)!.Value;

    // The 0 V marker dragged so many divisions up.
    private static void DragZero(Window window, VirtualScopeView screen, double up) =>
        Drag(window, screen, OnWindow(window, screen, screen.ZeroMarkerForTests!.Value), up);

    private static void Drag(Window window, VirtualScopeView screen, Point from, double up)
    {
        double division = screen.DivisionHeightForTests;
        Point to = from - new Point(0, up * division);

        window.MouseMove(from);
        window.MouseDown(from, MouseButton.Left);
        window.MouseMove(to);
        window.MouseUp(to, MouseButton.Left);
    }

    // ###########################################################################################
    // The screen is the same size however far it is zoomed, whatever the line under it then says - resized, what is under the pointer
    // would move away from it.
    // ###########################################################################################
    [Fact]
    public async Task The_screen_keeps_its_size_as_it_is_zoomed()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            VirtualScopeView screen = OnScope<VirtualScopeView>(window, "ScreenView");

            // Room enough that the screen takes what the lines under it leave.
            (window.Width, window.Height) = (1800, 1400);
            await window.CaptureCurrentAsync();
            Tick();
            Tick();
            Size captured = screen.Bounds.Size;
            Assert.True(captured.Height > 200);

            foreach (int notches in new[] { 3, 20, -40, 4 })
            {
                VirtualScope(window).MouseWheel(At(VirtualScope(window), screen, 3), new Vector(0, notches));
                Tick();
                Tick();
                Assert.Equal(captured, screen.Bounds.Size);
            }

            // Past the recording, and with nothing crossing the trigger level.
            for (int i = 0; i < 30; i++)
            {
                VirtualScope(window).KeyPress(Key.Down, RawInputModifiers.None, PhysicalKey.ArrowDown, null);
            }

            Tick();
            Tick();
            Assert.Contains("nothing crosses", Said(window, "ScreenLineText"), StringComparison.Ordinal);
            Assert.Equal(captured, screen.Bounds.Size);

            await CloseAsync(pane, window, host);
        });
    }

    // ###########################################################################################
    // Zoomed right out - to the first of the oscilloscope's own times that has it - the whole recording is on the screen, and stays there as the
    // pointer leaves.
    // ###########################################################################################
    [Fact]
    public async Task Zoomed_right_out_the_whole_recording_stays_on_the_screen()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            VirtualScopeView screen = OnScope<VirtualScopeView>(window, "ScreenView");
            await window.CaptureCurrentAsync();
            Tick();
            window.NextReplayFrameForTests();

            VirtualScope(window).MouseMove(At(VirtualScope(window), screen, 5));
            VirtualScope(window).MouseWheel(At(VirtualScope(window), screen, 5), new Vector(0, -40));
            double moment = window.ReplayMomentForTests;

            // All of it on the screen stands still, whatever is pressed.
            Plays(window, false);
            ReplayView whole = window.ReplayViewForTests!;
            Assert.Equal(1e-5, whole.SecondsPerDivision, 12);
            VirtualScope(window).MouseMove(At(VirtualScope(window), OnScope<Button>(window, "AsCapturedButton"), 0));
            Assert.Equal(moment, window.ReplayMomentForTests);

            await CloseAsync(pane, window, host);
        });
    }

    private static void Tick()
    {
        AvaloniaHeadlessPlatform.ForceRenderTimerTick();
        Dispatcher.UIThread.RunJobs();
    }

    // The middle of `control` - or, on the screen, so many divisions right of it.
    private static Point At(Window window, Control control, double divisions) => control.TranslatePoint(
        (control as VirtualScopeView)?.PlaceForTests(divisions) ?? new Point(control.Bounds.Width / 2, control.Bounds.Height / 2), window)!.Value;

    private static void Plays(BaselineCaptureWindow window, bool plays)
    {
        double before = window.ReplayMomentForTests;
        window.NextReplayFrameForTests();
        Assert.Equal(plays, window.ReplayMomentForTests != before);
    }

    // No replay plays by its timer in a test (TestAppBuilder), however long after its next frame was due - only as the test asks. By it, a
    // machine slower to draw a frame than the next was due never came to the end of RunJobs, and the run hung (CI, 2026-12-27).
    [Fact]
    public void A_replay_shows_its_next_frame_only_as_the_test_asks()
    {
        UiTest.Run(() =>
        {
            var player = new ScopeReplayPlayer(() => [], () => null);
            player.Start(Trace());
            double before = player.Moment;

            // A timer due is looked at once a job has run.
            for (int i = 0; i < 3; i++)
            {
                Thread.Sleep(DeepReplay.FrameEvery + TimeSpan.FromMilliseconds(10));
                Dispatcher.UIThread.Post(() => { });
                Dispatcher.UIThread.RunJobs();
            }

            Assert.Equal(before, player.Moment);
            player.ShowNextFrameForTests();
            Assert.NotEqual(before, player.Moment);
            player.Stop();
        });
    }

    // Escape - "Cancel capture" - calls a deep capture off: nothing is captured, nothing is said, and the window stays.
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
            VirtualScope(window).KeyPress(Key.Right, RawInputModifiers.None, PhysicalKey.ArrowRight, null);
            Assert.Equal(0, window.CurrentIndexForTests);

            VirtualScope(window).KeyPress(Key.Escape, RawInputModifiers.None, PhysicalKey.Escape, null);
            await capturing;

            Assert.True(window.IsVisible);
            Assert.False(window.CurrentForTests!.IsCaptured);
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
            Assert.False(window.CurrentForTests!.IsCaptured);
            Assert.True(window.IsLiveForTests);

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

    // Captured deep: the recording waits in the user's folder, and leaves it once set as the baseline in the draft, as a screen does - and
    // stays in the draft as the window closes.
    [Fact]
    public async Task A_deep_capture_leaves_the_users_folder_once_set_in_the_draft_and_stays_there()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            string? kept = null;
            bool layThere = false;
            pane.CaptureWrittenForTests = path =>
            {
                kept = path;
                layThere = File.Exists(path);
            };

            Assert.True(await window.CaptureCurrentAsync());
            Assert.True(layThere);
            Assert.True(File.Exists(kept));

            await SetWaiting(window);
            Assert.False(File.Exists(kept));

            await CloseAsync(pane, window, host);
            Assert.Equal("Scope baseline/U27_1_1A.crtrec", Baselines(session)[0].Recording);
        });
    }

    // ###########################################################################################
    // "Numpad .", "*" and "/" are an IMAGE capture's (owner request, 2026-12-06: "Only show "Numpad *" and "Numpad /" and "Numpad ." when
    // this is "Image" capture"): with "Deep capture" chosen they are not listed along the virtual oscilloscope's foot, and send nothing.
    // ###########################################################################################
    [Fact]
    public async Task The_numpads_acquisition_keys_are_an_image_captures_alone()
    {
        DraftSession session = this.thisDraft.Open();
        FakeBaselineScope scope = DeepScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            BaselineRunWindow virtualScope = VirtualScope(window);

            void Hit(Key key, PhysicalKey physical) => virtualScope.KeyPress(key, RawInputModifiers.None, physical, keySymbol: null);

            window.UseCaptureMode(deep: true);
            Assert.Equal(ComponentPaneWording.RunKeys(imageCapture: false).Select(key => key.Keys), virtualScope.KeysShownForTests());

            virtualScope.CaptureButton.Focus();
            Hit(Key.Decimal, PhysicalKey.NumPadDecimal);
            Hit(Key.Multiply, PhysicalKey.NumPadMultiply);
            Hit(Key.Divide, PhysicalKey.NumPadDivide);
            Dispatcher.UIThread.RunJobs();
            Assert.Empty(scope.Commands);

            window.UseCaptureMode(deep: false);
            Assert.Equal(ComponentPaneWording.RunKeys(imageCapture: true).Select(key => key.Keys), virtualScope.KeysShownForTests());

            await CloseAsync(pane, window, host);
        });
    }
}
