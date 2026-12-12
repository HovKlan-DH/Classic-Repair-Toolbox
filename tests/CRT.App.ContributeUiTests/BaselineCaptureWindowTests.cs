using Avalonia;
using Avalonia.Controls;
using Avalonia.Headless;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Threading;
using Avalonia.VisualTree;
using CRT;
using Handlers.DataHandling;
using Handlers.Geometry;
using Handlers.Oscilloscope;
using Handlers.Theming;
using static ClassicRepairToolbox.Tests.Ui.BaselineCaptureTesting;

namespace ClassicRepairToolbox.Tests.Ui;

// ###########################################################################################
// BaselineCaptureWindow - "CAPTURE FROM OSCILLOSCOPE PIN-BY-PIN" (owner requests, 2026-11-18: "how I easily can take an entire
// oscilloscope baseline in one go", the settings read back what the baseline stores; and 2026-11-20: "open this in a new window
// (remember size and position) ... support the same keyboard options as available in the component info window", then "it must
// stay on the pin, so I can check that it is good ... "Accept and continue to next pin"", "this must be accepted before it will be
// used", the old baseline beside the new one, every picture clicked to see it large, and the buttons standing still). Opened by the
// pane (ComponentPaneBaselineRunTests has the pane's side); what both share is BaselineCaptureTesting. The oscilloscope is a fake
// (FakeBaselineScope).
// ###########################################################################################
[Collection("HeadlessUi")]
public sealed class BaselineCaptureWindowTests : IDisposable
{
    private readonly Draft thisDraft = new();

    public void Dispose() => this.thisDraft.Dispose();

    // The draft - pin 1's earlier baseline the picture `earlier`, when given.
    private DraftSession OpenDraft(byte[]? earlier = null) => this.thisDraft.Open(earlier);

    // ###########################################################################################
    // GREYED OUT IS SEEN: the capture button's words - a TextBlock of their own, for the bold number - take the template presenter's
    // color, which Fluent greys out with the button (owner report, 2026-12-12, of the component info window's "Capture new baseline",
    // whose words were bound the same way: "$parent[ContentPresenter]" walks the LOGICAL tree, never reached the presenter, and App.axaml's
    // style for every TextBlock kept them in the window's text color - the button looked pressable while greyed out).
    // ###########################################################################################
    [Fact]
    public void The_words_of_the_capture_button_grey_out_with_it()
    {
        DraftSession session = this.OpenDraft();
        var scope = new FakeBaselineScope();

        UiTest.Run(() =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = OpenPage(pane);

            Button capture = In<Button>(window, "RunButton");
            TextBlock words = In<TextBlock>(window, "RunButtonText");
            Avalonia.Controls.Presenters.ContentPresenter presenter = capture.GetVisualDescendants()
                .OfType<Avalonia.Controls.Presenters.ContentPresenter>()
                .Single(part => part.Name == "PART_ContentPresenter");

            // Nothing checked or selected: greyed out, its words with it.
            Assert.False(capture.IsEnabled);
            Assert.Same(presenter.Foreground, words.Foreground);
            var greyedOut = presenter.Foreground;

            Click(In<Button>(window, "PickEveryPinButton"));
            Dispatcher.UIThread.RunJobs();

            Assert.True(capture.IsEnabled);
            Assert.NotSame(greyedOut, presenter.Foreground);
            Assert.Same(presenter.Foreground, words.Foreground);

            window.LetGo();
            host.Close();
        });
    }

    // ###########################################################################################
    // Offered while the oscilloscope is connected, it opens ONE window: every pin a line, NONE CHECKED (owner request, 2026-12-05: "select
    // "No pins" as default") AND NONE SELECTED - so the capture button, naming no pin, is greyed out (owner request, 2026-12-06: "If no pin
    // is selected then disable this capture button") - the oscilloscope connected said in the title (owner request, 2026-12-05) and
    // NOTHING SENT TO IT ("I do not want this page to be able to control the oscilloscope"). A quick pick (going to the first pin it
    // checks - owner request, 2026-11-20), a checkbox, a pin clicked on the case or a line clicked checks and shows again, and THE BUTTON
    // NAMES WHAT IT CAPTURES: the checked pins, else the pin selected (owner request, 2026-12-06: "Capture baseline for pin [4]" and
    // "Capture baseline for [12] pins"). The oscilloscope is set for the pin shown once the virtual oscilloscope is open.
    // ###########################################################################################
    [Fact]
    public void The_window_opens_with_no_pin_checked_or_selected_and_its_button_names_what_it_captures()
    {
        DraftSession session = this.OpenDraft();
        var scope = new FakeBaselineScope();

        UiTest.Run(() =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);

            Button button = Get<Button>(pane, "BaselineRunButton");
            Assert.Equal("Capture from oscilloscope pin-by-pin", button.Content);
            Assert.True(button.IsVisible);
            pane.ShowScopeConnected(false);
            Assert.False(button.IsVisible);
            pane.ShowScopeConnected(true);

            BaselineCaptureWindow window = OpenPage(pane);
            Button capture = In<Button>(window, "RunButton");

            Assert.True(window.IsVisible);
            Assert.Same(window, pane.CaptureWindowForTests);
            Assert.Same(window, pane.OpenBaselineCaptureWindow());
            Assert.Equal(ScopeFormatting.BuildOscilloscopeWindowTitle(ComponentPaneWording.CaptureWindowTitle("U27"), true, true, true), window.Title);
            Assert.Null(window.RunWindowForTests);
            Assert.Empty(scope.Applied);

            // Nothing checked, nothing selected: where to select one said, the button greyed out.
            Assert.Equal(14, window.TargetsForTests.Count);
            Assert.Empty(Picked(window));
            Assert.Equal(-1, window.CurrentIndexForTests);
            Assert.Null(window.CurrentForTests);
            Assert.Equal(string.Empty, Said(window, "CurrentText"));
            Assert.Equal(ComponentPaneWording.RunSelectAPin, In<TextBlock>(window, "CurrentDetails").Text);
            Assert.Equal(ComponentPaneWording.RunNothingPicked, Said(window, "ProgressText"));
            Assert.Equal(("Capture baseline", false), (RunLabel(window), capture.IsEnabled));
            Assert.False(In<Grid>(window, "EditGrid").IsVisible);

            PinoutDrawing drawing = In<PinoutDrawing>(window, "CasePinout");
            Assert.Empty(drawing.ChosenPinsForTests);
            Assert.Null(drawing.MarkedPinForTests);
            Assert.Equal(("Has a baseline", "No baseline yet"), (window.TargetsForTests[0].StateText, window.TargetsForTests[1].StateText));

            // The oscilloscope gone and back: said in the title, as CRT's other windows say it.
            pane.ShowScopeConnected(false);
            Assert.Equal(ScopeFormatting.BuildOscilloscopeWindowTitle(ComponentPaneWording.CaptureWindowTitle("U27"), true, true, false), window.Title);
            pane.ShowScopeConnected(true);
            Assert.Empty(scope.Applied);

            // The pins with a baseline: framed on the case, pin 1 shown - nothing next said outside a round - and still nothing set.
            Click(In<Button>(window, "PickWithBaselineButton"));
            Assert.Equal(["1", "3"], Picked(window));
            Assert.Equal([1, 3], drawing.ChosenPinsForTests.Order());
            Assert.Equal(0, window.CurrentIndexForTests);
            Assert.Equal("Pin 1 - 1A", Said(window, "CurrentText"));
            Assert.Equal("0 of 2 checked baselines captured", Said(window, "ProgressText"));
            Assert.False(In<Border>(window, "NextBorder").IsVisible);
            Assert.Equal(("Capture baseline for [2] pins", true), (RunLabel(window), capture.IsEnabled));
            Assert.Empty(scope.Applied);

            // The virtual oscilloscope open: on pin 1, the oscilloscope set as it was measured, its title saying the connection too, the
            // keys of an image capture along its foot.
            window.OpenRunWindow();
            BaselineRunWindow virtualScope = VirtualScope(window);
            Assert.True(virtualScope.IsVisible);
            Assert.Equal(ScopeFormatting.BuildOscilloscopeWindowTitle(VirtualScopeWording.RunWindowTitle("U27"), true, true, true), virtualScope.Title);
            Assert.Equal(ComponentPaneWording.RunKeys(imageCapture: true).Count, virtualScope.GetControl<ItemsControl>("KeysList").ItemCount);
            Assert.Equal(("1", "50us"), (scope.Applied[^1].Pin, scope.Applied[^1].TimeDiv));

            // No round going: its own round button not there, its capture button there.
            Assert.False(virtualScope.RunButton.IsVisible);
            Assert.True(virtualScope.CaptureButton.IsEnabled);

            // The gaps: every pin with no baseline - the ground and supply pins too (owner report, 2026-11-18) - pin 2 the first shown.
            Click(In<Button>(window, "PickWithoutBaselineButton"));
            Assert.Equal(12, Picked(window).Count);
            Assert.Contains("7", Picked(window));
            Assert.Contains("14", Picked(window));
            Assert.DoesNotContain("1", Picked(window));
            Assert.Equal(1, window.CurrentIndexForTests);
            Assert.Equal(2, drawing.MarkedPinForTests);
            Assert.Equal("Capture baseline for [12] pins", RunLabel(window));

            // Back to the pins with a baseline: pin 1 shown, the oscilloscope set for it.
            Click(In<Button>(window, "PickWithBaselineButton"));
            Assert.Equal(0, window.CurrentIndexForTests);
            Assert.Equal("1", scope.Applied[^1].Pin);

            Click(In<Button>(window, "PickEveryPinButton"));
            Assert.Equal(14, Picked(window).Count);
            Assert.Equal(0, window.CurrentIndexForTests);

            // None checked: nothing to go to - the pin shown stays, and the button captures it alone.
            window.GoTo(5, setScope: false);
            Click(In<Button>(window, "PickNoPinButton"));
            Assert.Empty(Picked(window));
            Assert.Equal(5, window.CurrentIndexForTests);
            Assert.Empty(drawing.ChosenPinsForTests);
            Assert.Equal(ComponentPaneWording.RunNothingPicked, Said(window, "ProgressText"));
            Assert.Equal(("Capture baseline for pin [6]", true), (RunLabel(window), capture.IsEnabled));

            // A checkbox in the list checks its pin - which the button captures, not the pin shown.
            window.TargetsForTests[6].IsPicked = true;
            Assert.Equal([7], drawing.ChosenPinsForTests);
            Assert.Equal("0 of 1 checked baseline captured", Said(window, "ProgressText"));
            Assert.Equal("Capture baseline for pin [7]", RunLabel(window));

            // A pin clicked on the case is shown and checked - with no baseline, the oscilloscope is left as it is.
            int applied = scope.Applied.Count;
            drawing.RaiseEvent(new PinPickedEventArgs(PinoutDrawing.PinPickedEvent, 5));
            Assert.Equal(4, window.CurrentIndexForTests);
            Assert.Equal(["5", "7"], Picked(window));
            Assert.Equal(5, drawing.MarkedPinForTests);
            Assert.Equal(applied, scope.Applied.Count);

            // A line clicked is shown, the oscilloscope set as it was measured.
            In<ListBox>(window, "TargetsList").SelectedIndex = 2;
            Assert.Equal(2, window.CurrentIndexForTests);
            Assert.Equal(("3", "1us"), (scope.Applied[^1].Pin, scope.Applied[^1].TimeDiv));

            // The oscilloscope gone: nothing can be captured.
            pane.ShowScopeConnected(false);
            Assert.False(capture.IsEnabled);
            pane.ShowScopeConnected(true);

            window.Close();
            Assert.Null(pane.CaptureWindowForTests);

            host.Close();
        });
    }

    // ###########################################################################################
    // NOTHING IN "CAPTURE FROM OSCILLOSCOPE PIN-BY-PIN" SETS THE OSCILLOSCOPE, ONLY THE VIRTUAL OSCILLOSCOPE (owner request, 2026-12-05: "I
    // do not want this page to be able to control the oscilloscope - instead the controlling should only happen in the "virtual
    // oscilloscope" window"): a pin shown and the oscilloscope's keys send nothing; Enter is the capture button (owner request,
    // 2026-12-06) - a round in the virtual oscilloscope on the pin selected, the oscilloscope set for it, the pin waiting for Enter there
    // where no live screen feels the probe; closed again, the round ends and a pin shown sends nothing.
    // ###########################################################################################
    [Fact]
    public void Only_the_virtual_oscilloscope_sets_the_oscilloscope_and_enter_brings_it()
    {
        DraftSession session = this.OpenDraft();
        var scope = new FakeBaselineScope();

        UiTest.Run(() =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = OpenPage(pane);

            void Hit(Key key, PhysicalKey physical) => window.KeyPress(key, RawInputModifiers.None, physical, keySymbol: null);

            window.GoTo(2, setScope: true);
            Hit(Key.Up, PhysicalKey.ArrowUp);
            Hit(Key.Add, PhysicalKey.NumPadAdd);
            Hit(Key.NumPad2, PhysicalKey.NumPad2);
            Hit(Key.Multiply, PhysicalKey.NumPadMultiply);
            Assert.Empty(scope.Applied);
            Assert.Empty(scope.TriggerSteps);
            Assert.Empty(scope.TimeDivSteps);
            Assert.Empty(scope.VoltsDivSet);
            Assert.Empty(scope.Commands);

            Hit(Key.Enter, PhysicalKey.Enter);
            Dispatcher.UIThread.RunJobs();
            BaselineRunWindow virtualScope = VirtualScope(window);
            Assert.True(virtualScope.IsVisible);
            Assert.Equal(("3", "1us"), (scope.Applied[^1].Pin, scope.Applied[^1].TimeDiv));
            Assert.Equal(0, scope.Captures);
            Assert.True(virtualScope.CaptureButton.IsEnabled);
            Assert.True(window.IsRunningForTests);
            Assert.Equal((ComponentPaneWording.StopCapturing, true), (virtualScope.RunButton.Content, virtualScope.RunButton.IsVisible));
            Assert.Equal(ComponentPaneWording.StopCapturing, RunLabel(window));

            // Closed: the round over, and a pin shown sends nothing any more.
            virtualScope.Close();
            Dispatcher.UIThread.RunJobs();
            Assert.Null(window.RunWindowForTests);
            Assert.False(window.IsRunningForTests);
            Assert.Equal("Capture baseline for pin [3]", RunLabel(window));

            int applied = scope.Applied.Count;
            window.GoTo(0, setScope: true);
            Assert.Equal(applied, scope.Applied.Count);

            window.LetGo();
            host.Close();
        });
    }

    // ###########################################################################################
    // A CAPTURE WAITS UNTIL IT IS SET AS THE PIN'S BASELINE (owner request, 2026-12-10: "do not set a new baseline image until the user
    // click this "Set as baseline" ... Until this is clicked then I want to see the old baseline image as-is"): the draft keeps the baseline
    // it had - beside the screen too - the line says the capture waits, and the window STAYS ON THE PIN, the virtual oscilloscope showing
    // the capture, never the live screen (owner report, 2026-12-06: "when it finished then it again did show the "Live" view (and not the
    // captured baseline)"). "Set as baseline" puts the image and what the oscilloscope says it is set to into the baseline as ONE step,
    // saved, the screen kept meanwhile gone. Its fields say what changed; captured again, it replaces it; one "Undo" takes one capture back.
    // ###########################################################################################
    [Fact]
    public async Task A_capture_waits_until_it_is_set_as_the_pins_baseline_and_stays_on_the_screen()
    {
        DraftSession session = this.OpenDraft();
        var scope = new FakeBaselineScope { Settings = new ScopeSettingsReading(0.0001, 2, 1.0) };

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            BaselineRunWindow virtualScope = VirtualScope(window);
            BaselineCaptureTarget pin1 = window.TargetsForTests[0];

            string? kept = null;
            pane.CaptureWrittenForTests = path => kept = path;
            int applied = scope.Applied.Count;
            string? undoBefore = session.UndoDescription;

            Assert.True(await window.CaptureCurrentAsync());

            // WAITING: the draft as it was, the capture in the user's folder, the line saying so - counted as captured here, not green.
            Assert.Equal("Scope baseline/U27_1.png", Baselines(session)[0].File);
            Assert.Equal(undoBefore, session.UndoDescription);
            Assert.NotNull(kept);
            Assert.True(File.Exists(kept));
            Assert.True(pin1.IsWaiting);
            Assert.False(pin1.IsCaptured);
            Assert.Equal(ComponentPaneWording.RunCaptureWaiting, pin1.StateText);
            Assert.Equal("50µs, 1V, 1.5V", pin1.Settings);
            Assert.Equal("1 of 2 checked baselines captured", Said(window, "ProgressText"));
            Assert.Equal([1], In<PinoutDrawing>(window, "CasePinout").DonePinsForTests);
            Assert.Equal(ComponentPaneWording.RunCaptureWaitingDetails + " Machine state: At the READY prompt", In<TextBlock>(window, "CurrentDetails").Text);
            Assert.DoesNotContain("Captured", In<Border>(window, "SingleFrame").Classes);
            Assert.Equal("1", window.FactShownForTests(ComponentPaneWording.FactPin));
            Assert.Equal("50µs", window.FactShownForTests(ComponentPaneWording.FactTimeDiv));

            // On the screen the capture, said to wait - the current and active baseline beside it the one the draft has - and the button
            // that sets it.
            Assert.True(virtualScope.PictureImage.IsVisible);
            Assert.False(virtualScope.ScreenView.IsVisible);
            Assert.Equal(ComponentPaneWording.RunCaptureWaiting + "   100µs, 2V, 1V", BoldRuns.TextOf(virtualScope.LiveHeaderText));
            Assert.DoesNotContain("Captured", virtualScope.LiveHeader.Classes);
            Assert.Equal(ComponentPaneWording.PictureActive + "   50µs, 1V, 1.5V", BoldRuns.TextOf(virtualScope.BaselineHeaderText));
            Button set = virtualScope.SetThumbnailButton;
            Assert.True(set.IsVisible);
            Assert.Equal(ComponentPaneWording.SetAsBaseline, set.Content);

            Click(set);
            await window.SettingForTests;
            Dispatcher.UIThread.RunJobs();

            // In the draft as ONE step, saved, the screen kept meanwhile gone.
            ComponentImageEntry captured = Baselines(session)[0];
            Assert.StartsWith("Scope baseline/U27_1_1A", captured.File, StringComparison.Ordinal);
            Assert.Equal(("1A", "100us", "2V", "1V", "At the READY prompt"), (captured.Name, captured.TimeDiv, captured.VoltsDiv, captured.TriggerLevelVolts, captured.MachineState));
            Assert.Equal(DraftStepWording.ComponentBaselines("U27"), session.UndoDescription);
            Assert.False(session.HasUnsavedChanges);
            Assert.NotNull(kept);
            Assert.False(File.Exists(kept));

            // Still on pin 1, the oscilloscope left as it is - its line captured, green, and counted.
            Assert.Equal(0, window.CurrentIndexForTests);
            Assert.Equal(applied, scope.Applied.Count);
            Assert.True(pin1.IsCaptured);
            Assert.Equal("Captured", pin1.StateText);
            Assert.Equal("100µs, 2V, 1V", pin1.Settings);
            Assert.Equal("1 of 2 checked baselines captured", Said(window, "ProgressText"));
            Assert.Equal([1], In<PinoutDrawing>(window, "CasePinout").DonePinsForTests);
            Assert.Equal(
                "Captured - it is the pin's baseline in your draft. Capturing it again replaces it. Machine state: At the READY prompt",
                In<TextBlock>(window, "CurrentDetails").Text);
            Assert.Contains("Captured", In<Border>(window, "SingleFrame").Classes);
            Assert.StartsWith("Baseline image", BoldRuns.TextOf(In<TextBlock>(window, "SingleHeaderText")), StringComparison.Ordinal);
            Assert.False(pin1.IsWaiting);

            // ON THE VIRTUAL OSCILLOSCOPE'S SCREEN THE CAPTURE, said as one - never the live screen - and beside it, as the current and
            // active baseline, the same.
            Assert.True(virtualScope.PictureImage.IsVisible);
            Assert.False(virtualScope.ScreenView.IsVisible);
            Assert.Equal("Captured baseline   100µs, 2V, 1V", BoldRuns.TextOf(virtualScope.LiveHeaderText));
            Assert.Contains("Captured", virtualScope.LiveHeader.Classes);
            Assert.Equal(ComponentPaneWording.PictureActive + "   100µs, 2V, 1V", BoldRuns.TextOf(virtualScope.BaselineHeaderText));
            Assert.False(set.IsVisible);

            // Its every field, the VALUE bold (owner request, 2026-11-20: "I want the value to be the important one here") - and what
            // changed since the baseline the window opened with.
            Assert.Equal(
                ["1", "1A", "(none)", "100µs  (was 50µs)", "2V  (was 1V)", "1V  (was 1.5V)", "At the READY prompt", "(none)"],
                new[]
                {
                    ComponentPaneWording.FactPin, ComponentPaneWording.FactSignalName, ComponentPaneWording.FactExpectedReading,
                    ComponentPaneWording.FactTimeDiv, ComponentPaneWording.FactVoltsDiv, ComponentPaneWording.FactTriggerLevel,
                    ComponentPaneWording.FactMachineState, ComponentPaneWording.FactNote,
                }.Select(window.FactShownForTests));
            Assert.Equal(["100µs"], BoldRuns.BoldPiecesOf(window.FactValueBlockForTests(ComponentPaneWording.FactTimeDiv)));
            Assert.Empty(BoldRuns.BoldPiecesOf(window.FactValueBlockForTests(ComponentPaneWording.FactNote)));

            // No regions on this board: the region is not shown.
            Assert.Null(window.FactShownForTests(ComponentPaneWording.FactRegion));

            // Pin 3, an answer the oscilloscope did not give leaving the baseline's as it was.
            window.GoBy(1);
            Assert.Equal(2, window.CurrentIndexForTests);
            Assert.Equal(("3", "1us"), (scope.Applied[^1].Pin, scope.Applied[^1].TimeDiv));
            scope.Settings = new ScopeSettingsReading(null, null, 0.8);
            await CaptureAndSet(window);

            ComponentImageEntry pin3 = Baselines(session)[1];
            Assert.Equal(("1us", "1V", "0.8V"), (pin3.TimeDiv, pin3.VoltsDiv, pin3.TriggerLevelVolts));
            Assert.Equal("2 of 2 checked baselines captured", Said(window, "ProgressText"));

            // Going back leaves pin 1 captured.
            window.GoBy(-1);
            Assert.Equal(0, window.CurrentIndexForTests);
            Assert.True(pin1.IsCaptured);

            // Captured again, it waits - the capture set before stays the baseline - and set, it replaces it: another file, still one baseline.
            window.GoBy(1);
            scope.Settings = new ScopeSettingsReading(0.0002, null, null);
            Assert.True(await window.CaptureCurrentAsync());
            Assert.Equal("1us", Baselines(session)[1].TimeDiv);
            Assert.True(window.TargetsForTests[2].IsWaiting);
            await SetWaiting(window);
            Assert.Equal(2, Baselines(session).Count);
            Assert.Equal("200us", Baselines(session)[1].TimeDiv);

            // One "Undo" takes back one capture - and the window stays, finding its baselines again.
            Assert.True(session.Undo());
            Dispatcher.UIThread.RunJobs();
            Assert.Equal(("1us", "0.8V"), (Baselines(session)[1].TimeDiv, Baselines(session)[1].TriggerLevelVolts));
            Assert.Same(window, pane.CaptureWindowForTests);
            Assert.True(window.TargetsForTests[2].IsCaptured);

            await Settled(pane, window);
            window.LetGo();
            host.Close();
        });
    }

    // ###########################################################################################
    // A pin with no baseline gets a new one as it is captured - its signal name the pinout's, changed before it is captured, in the
    // machine state the window says for new baselines - and then its fields are a baseline's, to be changed there. One with no name is
    // not captured until one is typed (RunNeedsName); captured again, it is the same new baseline.
    // ###########################################################################################
    [Fact]
    public async Task A_pin_with_no_baseline_gets_a_new_one_as_it_is_captured_and_one_with_no_name_is_not_captured()
    {
        DraftSession session = this.OpenDraft();
        var scope = new FakeBaselineScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);

            // The machine state of the baselines measured last, to start with.
            TextBox machineState = In<TextBox>(window, "MachineStateBox");
            Assert.Equal("At the READY prompt", machineState.Text);

            // The quick pick goes to the first pin it picks.
            int applied = scope.Applied.Count;
            window.PickPins(pins => pins.Where(pin => pin.Pin is "2" or "5").ToList());
            Assert.Equal(1, window.CurrentIndexForTests);
            machineState.Text = "Running a game";
            Assert.True(window.GoToPin("2", pickIt: false));

            Assert.Equal("No baseline yet - capturing it adds one. Machine state: Running a game", In<TextBlock>(window, "CurrentDetails").Text);
            Assert.True(In<TextBlock>(window, "NoImageText").IsVisible);
            Assert.Equal(ComponentPaneWording.RunNoPicture(hasBaseline: false), In<TextBlock>(window, "NoImageText").Text);
            Assert.Equal("1B", In<TextBox>(window, "NameBox").Text);
            Assert.False(In<Grid>(window, "EditGrid").IsVisible);

            // Nothing to set the oscilloscope by: it stays as it is.
            Assert.Equal(applied, scope.Applied.Count);

            // The name typed before capturing is the one it is captured under.
            scope.Settings = new ScopeSettingsReading(5e-07, 0.5, 1.4);
            In<TextBox>(window, "NameBox").Text = "B1";
            await CaptureAndSet(window);

            ComponentImageEntry added = Baselines(session)[^1];
            Assert.Equal(
                ("2", "B1", "Scope baseline/U27_2_B1.png", "500ns", "500mV", "1.4V", "Running a game"),
                (added.Pin, added.Name, added.File, added.TimeDiv, added.VoltsDiv, added.TriggerLevelVolts, added.MachineState));

            // A baseline now: its fields to change, the new pin's name box gone - still on pin 2.
            Assert.Equal(1, window.CurrentIndexForTests);
            Assert.Equal("2  B1", window.TargetsForTests[1].Label);
            Assert.False(In<StackPanel>(window, "NamePanel").IsVisible);
            Assert.True(In<Grid>(window, "EditGrid").IsVisible);
            Assert.Equal("B1", In<TextBox>(window, "EditNameBox").Text);
            Assert.Equal("500ns", window.FactShownForTests(ComponentPaneWording.FactTimeDiv));

            // On to pin 5, named as the 74LS08's datasheet names it; emptied, it is not captured until one is typed.
            window.GoBy(1);
            Assert.Equal(4, window.CurrentIndexForTests);
            TextBox name = In<TextBox>(window, "NameBox");
            Assert.False(string.IsNullOrEmpty(name.Text));
            name.Text = "";
            Assert.False(await window.CaptureCurrentAsync());
            Assert.Equal(1, scope.Captures);
            Assert.True(In<TextBlock>(window, "ProblemText").IsVisible);
            Assert.Equal(ComponentPaneWording.RunNeedsName, In<TextBlock>(window, "ProblemText").Text);
            Assert.False(window.TargetsForTests[4].IsCaptured);
            Assert.Equal(3, Baselines(session).Count);

            name.Text = "2A";
            await CaptureAndSet(window);

            Assert.Equal(("5", "2A"), (Baselines(session)[^1].Pin, Baselines(session)[^1].Name));
            Assert.Equal("5  2A", window.TargetsForTests[4].Label);
            Assert.Equal(4, Baselines(session).Count);

            // Gone back to and captured again, the new baseline is replaced - not added a second time.
            Assert.True(window.GoToPin("2", pickIt: false));
            await CaptureAndSet(window);
            Assert.Equal(4, Baselines(session).Count);

            await Settled(pane, window);
            window.LetGo();
            host.Close();
        });
    }

    // ###########################################################################################
    // THE PIN'S ONE PICTURE HERE, THE CAPTURE ON THE VIRTUAL OSCILLOSCOPE'S SCREEN (owner requests, 2026-12-05: "I only want to see the
    // thumbnail or baseline", and 2026-12-06: "it needs to be clear if the image is a "Baseline image" or a "Baseline capture""; "It must
    // be more clear when I view "Live view from oscilloscope" and "Captured baseline""): here the baseline as the draft has it, a strip
    // naming its kind with its settings - green once captured here; on the screen, with no live screen for this oscilloscope, why there is
    // nothing to see, then the picture captured, "Captured baseline" over it, the current and active baseline beside it.
    // ###########################################################################################
    [Fact]
    public async Task A_capture_is_the_pins_one_picture_here_and_the_picture_on_the_virtual_oscilloscopes_screen()
    {
        DraftSession session = this.OpenDraft(earlier: Screen(4, 3, SkiaSharp.SKColors.Black));
        var scope = new FakeBaselineScope { Screen = Screen(5, 3, SkiaSharp.SKColors.White), Settings = new ScopeSettingsReading(0.0001, null, null) };

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            BaselineRunWindow virtualScope = VirtualScope(window);

            TextBlock Header(string name) => In<TextBlock>(window, name);

            // Before a capture: the baseline, named by its kind - and on the screen why there is nothing to see, the baseline beside it.
            Assert.True(In<Border>(window, "SingleFrame").IsVisible);
            Assert.Equal("Baseline image   50µs, 1V, 1.5V", BoldRuns.TextOf(Header("SingleHeaderText")));
            Assert.Equal(["Baseline image"], BoldRuns.BoldPiecesOf(Header("SingleHeaderText")));
            Assert.DoesNotContain("Captured", In<Border>(window, "SingleFrame").Classes);
            Assert.True(virtualScope.NoScreenText.IsVisible);
            Assert.False(virtualScope.ScreenView.IsVisible);
            Assert.Equal(ComponentPaneWording.PictureNotCaptured, BoldRuns.TextOf(virtualScope.LiveHeaderText));
            Assert.True(virtualScope.BaselineFrame.IsVisible);
            Assert.Equal("Current and active baseline   50µs, 1V, 1.5V", BoldRuns.TextOf(virtualScope.BaselineHeaderText));

            Assert.True(await window.CaptureCurrentAsync());
            await window.ImagesReadForTests;
            Dispatcher.UIThread.RunJobs();

            // Waiting (owner request, 2026-12-10): here the baseline as it was; on the screen the picture taken, said to wait, not green -
            // the current and active baseline beside it the draft's still.
            Assert.Equal("Baseline image   50µs, 1V, 1.5V", BoldRuns.TextOf(Header("SingleHeaderText")));
            Assert.DoesNotContain("Captured", In<Border>(window, "SingleFrame").Classes);
            Assert.True(virtualScope.PictureImage.IsVisible);
            Assert.NotNull(virtualScope.PictureImage.Source);
            Assert.Equal(ComponentPaneWording.RunCaptureWaiting + "   100µs, 1V, 1.5V", BoldRuns.TextOf(virtualScope.LiveHeaderText));
            Assert.DoesNotContain("Captured", virtualScope.LiveFrame.Classes);
            Assert.Equal("Current and active baseline   50µs, 1V, 1.5V", BoldRuns.TextOf(virtualScope.BaselineHeaderText));
            Assert.Equal("Scope baseline/U27_1.png", Baselines(session)[0].File);

            await SetWaiting(window);
            await window.ImagesReadForTests;
            Dispatcher.UIThread.RunJobs();

            // Here: the capture, the draft's baseline now, green.
            Assert.True(In<Border>(window, "SingleFrame").IsVisible);
            Assert.Equal("Baseline image   100µs, 1V, 1.5V", BoldRuns.TextOf(Header("SingleHeaderText")));
            Assert.Contains("Captured", In<Border>(window, "SingleFrame").Classes);
            Assert.Contains("Captured", In<Border>(window, "SingleHeader").Classes);
            Assert.NotNull(In<Image>(window, "CurrentImage").Source);

            // On the screen: the picture taken, said to be the captured baseline, green too - the current and active baseline the capture.
            Assert.True(virtualScope.PictureImage.IsVisible);
            Assert.False(virtualScope.NoScreenText.IsVisible);
            Assert.NotNull(virtualScope.PictureImage.Source);
            Assert.Equal("Captured baseline   100µs, 1V, 1.5V", BoldRuns.TextOf(virtualScope.LiveHeaderText));
            Assert.Contains("Captured", virtualScope.LiveFrame.Classes);
            Assert.Equal("Current and active baseline   100µs, 1V, 1.5V", BoldRuns.TextOf(virtualScope.BaselineHeaderText));
            Assert.NotEqual("Scope baseline/U27_1.png", Baselines(session)[0].File);

            // Each strip rounded as the inside of its frame, so the frame's curve shows whole at the top corners (owner report,
            // 2026-11-20: "missing a pixel in its rounding").
            foreach ((Border outer, Border header) in new[]
            {
                (In<Border>(window, "SingleFrame"), In<Border>(window, "SingleHeader")),
                (virtualScope.LiveFrame, virtualScope.LiveHeader),
                (virtualScope.BaselineFrame, virtualScope.BaselineHeader),
            })
            {
                double inner = outer.CornerRadius.TopLeft - outer.BorderThickness.Top;
                Assert.Equal(new CornerRadius(inner, inner, 0, 0), header.CornerRadius);
            }

            // Another pin and back: still green - captured in this window.
            window.GoBy(1);
            window.GoBy(-1);
            Assert.Equal(0, window.CurrentIndexForTests);
            Assert.Contains("Captured", In<Border>(window, "SingleFrame").Classes);

            // Captured again and set: what changed said against the baseline the window opened with.
            scope.Settings = new ScopeSettingsReading(0.0002, null, null);
            await CaptureAndSet(window);

            Assert.Equal("Baseline image   200µs, 1V, 1.5V", BoldRuns.TextOf(Header("SingleHeaderText")));
            Assert.Equal("200µs  (was 50µs)", window.FactShownForTests(ComponentPaneWording.FactTimeDiv));

            await Settled(pane, window);
            window.LetGo();
            host.Close();
        });
    }

    // ###########################################################################################
    // THE PIN'S PICTURE IS CLICKED TO SEE IT LARGE (owner request, 2026-11-20: "click any image or thumbnail I see in this window and
    // then it will do the same image view as e.g. when working in worklogs"): the pin's picture - a capture once taken - and the current
    // and active baseline beside the virtual oscilloscope's screen; under each its settings named, the VALUES bold (owner request, the same
    // day: "again do remember to have the values "bold""). A thumbnail in the list shows its pin instead (owner request, 2026-12-05).
    // ###########################################################################################
    [Fact]
    public async Task The_pins_picture_opens_large_its_values_bold_and_a_thumbnail_shows_its_pin_picking_nothing()
    {
        DraftSession session = this.OpenDraft(earlier: Screen(4, 3, SkiaSharp.SKColors.Black));
        var scope = new FakeBaselineScope { Screen = Screen(4, 3, SkiaSharp.SKColors.White) };
        var viewers = new List<WorklogPhotoViewerWindow>();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane, viewers);
            await Settled(pane, window);

            // The pin shown's picture, pressed - its kind in the title.
            Press(window, In<Panel>(window, "SinglePicture"));
            WorklogPhotoViewerWindow shown = Assert.Single(viewers);
            Assert.Equal("Pin 1 - 1A - Baseline image", shown.ShownTitleForTests);
            await Until(() => shown.ShownForTests is not null, "the picture read for the viewer");

            // Pin 3's thumbnail, pressed: pin 3 SHOWN - picked or not as it was, no picture opened (owner request, 2026-12-05: "it should
            // show that entry (but not select it), and not open the image in a new window").
            bool pickedBefore = window.TargetsForTests[2].IsPicked;
            Control line = In<ListBox>(window, "TargetsList").ContainerFromIndex(2)!;
            Panel thumbnail = line.GetVisualDescendants().OfType<Panel>().Single(panel => panel.Classes.Contains("Thumbnail"));
            Press(window, thumbnail);

            Assert.Single(viewers);
            Assert.Equal(2, window.CurrentIndexForTests);
            Assert.Equal(pickedBefore, window.TargetsForTests[2].IsPicked);

            // Its picture pressed: large, its settings each named, the values bold - and gone at a click outside it.
            Press(window, In<Panel>(window, "SinglePicture"));
            Assert.Equal(2, viewers.Count);
            Assert.Equal("Pin 3 - 1Y - Baseline image", viewers[1].ShownTitleForTests);
            Assert.Equal("T/DIV: 1µs   |   V/DIV: 1V   |   Trigger level: 1.5V", RichNote.PlainOf(viewers[1].CommentForTests));
            Assert.Equal(["1µs", "1V", "1.5V"], BoldOfNote(viewers[1].CommentForTests));
            Assert.All(viewers, viewer => Assert.True(viewer.ClosesWhenLeft));

            // Pin 1 captured again and set: its picture here is the capture, the draft's baseline now - and the current and active baseline
            // beside the virtual oscilloscope's screen, pressed there, that same baseline (a picture, no recording to replay).
            window.GoTo(0, setScope: true);
            scope.Settings = new ScopeSettingsReading(0.0002, null, null);
            await CaptureAndSet(window);
            await window.ImagesReadForTests;
            Dispatcher.UIThread.RunJobs();

            Press(window, In<Panel>(window, "SinglePicture"));
            Assert.Equal("Pin 1 - 1A - Baseline image", viewers[^1].ShownTitleForTests);
            Assert.Equal("T/DIV: 200µs   |   V/DIV: 1V   |   Trigger level: 1.5V", RichNote.PlainOf(viewers[^1].CommentForTests));

            BaselineRunWindow virtualScope = VirtualScope(window);
            Press(virtualScope, virtualScope.BaselinePicture);
            await Until(() => viewers[^1].ShownTitleForTests == "Pin 1 - 1A - Current and active baseline", "the current baseline seen large");
            Assert.Equal("T/DIV: 200µs   |   V/DIV: 1V   |   Trigger level: 1.5V", RichNote.PlainOf(viewers[^1].CommentForTests));
            Assert.Equal(["200µs", "1V", "1.5V"], BoldOfNote(viewers[^1].CommentForTests));

            await Settled(pane, window);
            window.LetGo();
            host.Close();
        });
    }

    // ###########################################################################################
    // "Click to see it larger" FOLLOWS THE POINTER over a picture (owner request, 2026-11-20: "have the hover/helper text follow the
    // mouse, as it now shows below image") - beside it, drawn in the window and taking no click, never a tooltip (whose own window
    // under the pointer takes the next click); off a picture, or over one with nothing to show, it goes.
    // ###########################################################################################
    [Fact]
    public async Task The_hint_follows_the_pointer_over_a_picture_and_goes_off_it()
    {
        DraftSession session = this.OpenDraft();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, new FakeBaselineScope());
            BaselineCaptureWindow window = Open(pane);
            await Settled(pane, window);

            Panel picture = In<Panel>(window, "SinglePicture");
            Border hint = In<Border>(window, "PictureHint");

            Point Move(Control control, double x, double y)
            {
                AvaloniaHeadlessPlatform.ForceRenderTimerTick();
                Dispatcher.UIThread.RunJobs();

                Point at = control.TranslatePoint(new Point(x, y), window)!.Value;
                window.MouseMove(at);
                Dispatcher.UIThread.RunJobs();
                return at;
            }

            Point first = Move(picture, 20, 30);
            Assert.True(hint.IsVisible);
            Assert.Equal(ComponentPaneWording.PictureHint, In<TextBlock>(window, "PictureHintText").Text);
            Assert.Equal(first.X + PointerHintGeometry.Right, Canvas.GetLeft(hint), 3);
            Assert.Equal(first.Y + PointerHintGeometry.Below, Canvas.GetTop(hint), 3);

            Point second = Move(picture, 120, 60);
            Assert.Equal(second.X + PointerHintGeometry.Right, Canvas.GetLeft(hint), 3);
            Assert.Equal(second.Y + PointerHintGeometry.Below, Canvas.GetTop(hint), 3);

            // Taking no click: what is under it is pressed.
            Assert.False(In<Canvas>(window, "HintLayer").IsHitTestVisible);
            Assert.Null(hint.GetValue(ToolTip.TipProperty));
            Assert.Null(picture.GetValue(ToolTip.TipProperty));

            // Off the picture, it goes.
            Move(In<Button>(window, "CloseCaptureButton"), 5, 5);
            Assert.False(hint.IsVisible);

            // Over a pin with no picture, none.
            window.GoTo(1, setScope: false);
            Move(picture, 20, 30);
            Assert.False(hint.IsVisible);

            window.Close();
            host.Close();
        });
    }

    // ###########################################################################################
    // A picture seen large goes at a click outside it, as at Escape and its "Close" (owner request, 2026-11-20: "when I click with
    // mouse outside it, then it should also close the window") - shown beside the window, never as a dialog, which would refuse
    // that click; and "Close capturing" closes the window (owner request, the same day).
    // ###########################################################################################
    [Fact]
    public async Task A_picture_seen_large_goes_as_the_window_behind_it_is_clicked_and_close_capturing_closes()
    {
        DraftSession session = this.OpenDraft();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, new FakeBaselineScope());
            BaselineCaptureWindow window = Open(pane);
            await Settled(pane, window);

            // The real viewer, not a stand-in.
            window.ShowPictureOverrideForTests = null;
            window.OpenPicture(window.CurrentForTests!);

            WorklogPhotoViewerWindow viewer = Assert.Single(window.OwnedWindows.OfType<WorklogPhotoViewerWindow>());
            Dispatcher.UIThread.RunJobs();
            Assert.True(viewer.IsVisible);
            await Until(() => viewer.ShownForTests is not null, "the picture read for the viewer");

            // Clicked outside it: the window system tells it it is no longer the active window - which the headless platform, making
            // no other window inactive as one is activated, is asked to say here - and the viewer goes.
            // (Its hook is Avalonia's internal - read by reflection.)
            object platform = viewer.PlatformImpl!;
            var deactivated = (Action?)platform.GetType()
                .GetProperties(System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.Public | System.Reflection.BindingFlags.NonPublic)
                .First(property => property.Name.EndsWith("Deactivated", StringComparison.Ordinal) && property.PropertyType == typeof(Action))
                .GetValue(platform);
            Assert.NotNull(deactivated);
            deactivated();
            Dispatcher.UIThread.RunJobs();
            Assert.False(viewer.IsVisible);
            Assert.Empty(window.OwnedWindows.OfType<WorklogPhotoViewerWindow>());

            // "Close capturing" closes at once - no capture waits to be set as a baseline.
            Click(In<Button>(window, "CloseCaptureButton"));
            Assert.False(window.IsVisible);
            Assert.Null(pane.CaptureWindowForTests);

            host.Close();
        });
    }

    // ###########################################################################################
    // CLOSED BY HAND WITH A CAPTURE WAITING, IT ASKS (owner request, 2026-12-10; asked, "set them all, throw them away, or cancel";
    // CapturesWaitingWindow): "Cancel" keeps the window open with the capture waiting; set, the capture is the pin's baseline and the window
    // goes; thrown away, the draft keeps the baseline it had. Escape closes as "Close capturing" does; with nothing waiting nothing is
    // asked, and the pane letting go of the window - another component shown, say - asks nothing and throws a capture waiting away.
    // ###########################################################################################
    [Fact]
    public async Task Closing_with_a_capture_waiting_asks_to_set_it_throw_it_away_or_stay()
    {
        DraftSession session = this.OpenDraft();
        var scope = new FakeBaselineScope { Settings = new ScopeSettingsReading(0.0002, null, null) };

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            var asked = new List<int>();
            var answer = CapturesWaitingChoice.Cancel;
            string? kept = null;
            pane.CaptureWrittenForTests = path => kept = path;

            BaselineCaptureWindow OpenAsking()
            {
                BaselineCaptureWindow opened = Open(pane);
                opened.AskAboutWaitingForTests = count =>
                {
                    asked.Add(count);
                    return Task.FromResult(answer);
                };

                return opened;
            }

            BaselineCaptureWindow window = OpenAsking();
            Assert.True(await window.CaptureCurrentAsync());
            await Settled(pane, window);

            // "Cancel": the window stays, the capture waiting.
            Click(In<Button>(window, "CloseCaptureButton"));
            await window.AskingForTests;
            Dispatcher.UIThread.RunJobs();
            Assert.Equal([1], asked);
            Assert.True(window.IsVisible);
            Assert.Same(window, pane.CaptureWindowForTests);
            Assert.True(window.TargetsForTests[0].IsWaiting);
            Assert.True(File.Exists(kept));

            // Set: the pin's baseline, and the window gone with the virtual oscilloscope.
            answer = CapturesWaitingChoice.Set;
            Click(In<Button>(window, "CloseCaptureButton"));
            await window.AskingForTests;
            Dispatcher.UIThread.RunJobs();
            Assert.Equal([1, 1], asked);
            Assert.False(window.IsVisible);
            Assert.Null(pane.CaptureWindowForTests);
            Assert.Null(window.RunWindowForTests);
            Assert.StartsWith("Scope baseline/U27_1_1A", Baselines(session)[0].File, StringComparison.Ordinal);
            Assert.Equal("200us", Baselines(session)[0].TimeDiv);
            Assert.False(File.Exists(kept));

            // Thrown away, by Escape on the page: the draft keeps the baseline it had.
            window = OpenAsking();
            scope.Settings = new ScopeSettingsReading(0.0005, null, null);
            Assert.True(await window.CaptureCurrentAsync());
            await Settled(pane, window);
            answer = CapturesWaitingChoice.ThrowAway;
            window.Activate();
            window.KeyPress(Key.Escape, RawInputModifiers.None, PhysicalKey.Escape, keySymbol: null);
            await window.AskingForTests;
            Dispatcher.UIThread.RunJobs();
            Assert.Equal([1, 1, 1], asked);
            Assert.False(window.IsVisible);
            Assert.Null(pane.CaptureWindowForTests);
            Assert.Equal("200us", Baselines(session)[0].TimeDiv);
            Assert.False(File.Exists(kept));

            // Nothing waiting: nothing asked.
            window = OpenAsking();
            Click(In<Button>(window, "CloseCaptureButton"));
            Dispatcher.UIThread.RunJobs();
            Assert.False(window.IsVisible);
            Assert.Equal(3, asked.Count);

            // Let go of by the pane: nothing asked, the capture waiting thrown away.
            window = OpenAsking();
            Assert.True(await window.CaptureCurrentAsync());
            await Settled(pane, window);
            pane.CloseBaselineCaptureWindow();
            Dispatcher.UIThread.RunJobs();
            Assert.Equal(3, asked.Count);
            Assert.False(window.IsVisible);
            Assert.False(File.Exists(kept));
            Assert.Equal("200us", Baselines(session)[0].TimeDiv);

            await pane.ThumbnailsLoadedForTests;
            host.Close();
        });
    }

    // ###########################################################################################
    // THE BUTTONS NEVER MOVE (owner request, 2026-11-20: "The layout needs to be a little more static for the 3 buttons ... as it
    // can jump up and down, depending if it has image or not"): a pin with a picture, a new one with its name box and no picture,
    // and one captured again all show them in the same place - the capture button over the pins, "Close capturing" at the foot.
    // ###########################################################################################
    [Fact]
    public async Task The_buttons_stand_in_the_same_place_whatever_the_pin_shown()
    {
        DraftSession session = this.OpenDraft();
        var scope = new FakeBaselineScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);

            List<Point> Places()
            {
                window.UpdateLayout();
                return new[] { "RunButton", "PickWithBaselineButton", "CloseCaptureButton" }
                    .Select(name => In<Button>(window, name).TranslatePoint(new Point(0, 0), window)!.Value)
                    .ToList();
            }

            List<Point> withPicture = Places();

            window.GoTo(1, setScope: true);
            Assert.True(In<StackPanel>(window, "NamePanel").IsVisible);
            Assert.Equal(withPicture, Places());

            window.GoTo(0, setScope: true);
            Assert.True(await window.CaptureCurrentAsync());
            await window.ImagesReadForTests;
            Dispatcher.UIThread.RunJobs();
            Assert.Equal(withPicture, Places());

            await Settled(pane, window);
            window.LetGo();
            host.Close();
        });
    }

    // ###########################################################################################
    // THE VIRTUAL OSCILLOSCOPE'S KEYS, THE OWNER'S LIST (owner request, 2026-12-06: "Enter: Capture the pin   Arrow Up/Down Adjust trigger
    // level   Numpad +/- Adjust T/DIV   Numpad 1/2 1V or 2V V/DIV   Arrow Left/Right: Go to previous/next pin ... remove the option to go
    // directly to a pin number by pressing 0-9. Remove "Space" functionality. Only show "Numpad *" and "Numpad /" and "Numpad ." when this
    // is "Image" capture"): Left and Right the checked pin before and after, Up and Down the trigger level, numpad + and - the time per
    // division, 1 and 2 the volts, "." "*" "/" the model's commands - an image capture's - Enter captures and stays, Escape closes it; the
    // keys listed along its foot. The number keys go nowhere. In "Capture from oscilloscope pin-by-pin" only Left, Right and Escape - Enter
    // is its capture button - and in a text box the arrows, digits and Enter are the box's.
    // ###########################################################################################
    [Fact]
    public async Task The_virtual_oscilloscopes_keys_go_round_the_pins_set_the_oscilloscope_capture_and_close()
    {
        DraftSession session = this.OpenDraft();
        var scope = new FakeBaselineScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            BaselineRunWindow virtualScope = VirtualScope(window);
            virtualScope.CaptureButton.Focus();

            void Hit(Key key, PhysicalKey physical) => virtualScope.KeyPress(key, RawInputModifiers.None, physical, keySymbol: null);
            void HitHere(Key key, PhysicalKey physical) => window.KeyPress(key, RawInputModifiers.None, physical, keySymbol: null);

            // The keys along its foot: an image capture's, the numpad's three with them.
            Assert.Equal(ComponentPaneWording.RunKeys(imageCapture: true).Select(key => key.Keys), virtualScope.KeysShownForTests());

            // Right goes on - round the checked pins - and Left goes back; nothing is captured.
            Hit(Key.Right, PhysicalKey.ArrowRight);
            await Until(() => window.CurrentIndexForTests == 2, "Right going on");
            Hit(Key.Right, PhysicalKey.ArrowRight);
            await Until(() => window.CurrentIndexForTests == 0, "Right going round");
            Hit(Key.Left, PhysicalKey.ArrowLeft);
            Assert.Equal(2, window.CurrentIndexForTests);
            Assert.DoesNotContain(window.TargetsForTests, target => target.IsCaptured);
            Assert.Equal(0, scope.Captures);

            Hit(Key.Up, PhysicalKey.ArrowUp);
            Hit(Key.Down, PhysicalKey.ArrowDown);
            Hit(Key.Add, PhysicalKey.NumPadAdd);
            Hit(Key.Subtract, PhysicalKey.NumPadSubtract);
            Hit(Key.NumPad1, PhysicalKey.NumPad1);
            Hit(Key.NumPad2, PhysicalKey.NumPad2);
            Hit(Key.Decimal, PhysicalKey.NumPadDecimal);
            Hit(Key.Multiply, PhysicalKey.NumPadMultiply);
            Hit(Key.Divide, PhysicalKey.NumPadDivide);

            Assert.Equal([1, -1], scope.TriggerSteps);
            Assert.Equal([-1, 1], scope.TimeDivSteps);
            Assert.Equal([1.0, 2.0], scope.VoltsDivSet);
            Assert.Equal([ScopeCommandPalette.ClearStatistics, ScopeCommandPalette.Single, ScopeCommandPalette.Run], scope.Commands);
            Assert.Equal(2, window.CurrentIndexForTests);

            // The number keys go to no pin any more.
            Hit(Key.D1, PhysicalKey.Digit1);
            Hit(Key.D4, PhysicalKey.Digit4);
            Assert.Equal(2, window.CurrentIndexForTests);

            // In "Capture from oscilloscope pin-by-pin" the pins are gone round - the oscilloscope's keys and the digits do nothing there.
            In<Button>(window, "CloseCaptureButton").Focus();
            HitHere(Key.Right, PhysicalKey.ArrowRight);
            await Until(() => window.CurrentIndexForTests == 0, "Right going on there too");
            HitHere(Key.D3, PhysicalKey.Digit3);
            Assert.Equal(0, window.CurrentIndexForTests);

            foreach ((Key key, PhysicalKey physical) in new[]
            {
                (Key.Up, PhysicalKey.ArrowUp), (Key.Add, PhysicalKey.NumPadAdd), (Key.NumPad1, PhysicalKey.NumPad1), (Key.Decimal, PhysicalKey.NumPadDecimal),
            })
            {
                HitHere(key, physical);
            }

            Assert.Equal(2, scope.TriggerSteps.Count);
            Assert.Equal(2, scope.TimeDivSteps.Count);
            Assert.Equal(2, scope.VoltsDivSet.Count);
            Assert.Equal(3, scope.Commands.Count);

            // In a text box the arrows and Enter are the box's - nothing captured, no round begun.
            In<TextBox>(window, "MachineStateBox").Focus();
            HitHere(Key.Right, PhysicalKey.ArrowRight);
            HitHere(Key.Enter, PhysicalKey.Enter);
            Dispatcher.UIThread.RunJobs();
            Assert.Equal(0, window.CurrentIndexForTests);
            Assert.Equal(0, scope.Captures);
            Assert.False(window.IsRunningForTests);

            // In the virtual oscilloscope Enter captures - waiting to be set as the baseline - and stays on the pin; Right then goes on.
            virtualScope.CaptureButton.Focus();
            Hit(Key.Enter, PhysicalKey.Enter);
            await Until(() => window.TargetsForTests[0].IsCapturedHere && !window.IsBusy, "the Enter key's capture");
            Assert.Equal(1, scope.Captures);
            Assert.Equal(0, window.CurrentIndexForTests);
            await SetWaiting(window);
            Assert.StartsWith("Scope baseline/U27_1_1A", Baselines(session)[0].File, StringComparison.Ordinal);

            Hit(Key.Right, PhysicalKey.ArrowRight);
            await Until(() => window.CurrentIndexForTests == 2, "Right going on after the capture");
            Assert.Equal(1, scope.Captures);

            await Settled(pane, window);

            // Escape closes the virtual oscilloscope - then, in this window, this one.
            Hit(Key.Escape, PhysicalKey.Escape);
            Assert.Null(window.RunWindowForTests);
            Assert.False(virtualScope.IsVisible);
            Assert.True(window.IsVisible);

            HitHere(Key.Escape, PhysicalKey.Escape);
            Assert.Null(pane.CaptureWindowForTests);
            Assert.False(window.IsVisible);

            host.Close();
        });
    }

    // ###########################################################################################
    // The keys are the virtual oscilloscope's alone since 2026-12-06 (owner request: "only the "virtual osciloscope" should be able to
    // control the scope" - the component info window's "Numpad controls oscilloscope" went, and with it the "Learn more" beside it), so
    // the Wiki page about them is opened from beside its keys: a "Learn more" link, as every help button since CRT 4.0 reads.
    // ###########################################################################################
    [Fact]
    public void The_virtual_oscilloscope_has_learn_more_beside_its_keys_and_says_where_a_capture_goes()
    {
        DraftSession session = this.OpenDraft();
        var scope = new FakeBaselineScope();

        UiTest.Run(() =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);

            Button help = OnScope<Button>(window, "KeysHelpButton");
            Assert.Contains("LearnMore", help.Classes);
            Assert.True(help.IsEffectivelyVisible);
            Assert.Equal("Learn more", Assert.IsType<TextBlock>(help.Content).Text);
            Assert.Contains("\"Controlling oscilloscope with keyboard\"", Assert.IsType<string>(ToolTip.GetTip(help)), StringComparison.Ordinal);

            // And its "Capture" says where a capture goes here - the draft (a collection's says the collection).
            Assert.Equal(ComponentPaneWording.CaptureIntoDraftTip, ToolTip.GetTip(OnScope<Button>(window, "CaptureButton")));

            pane.CloseBaselineCaptureWindow();
            host.Close();
        });
    }

    // ###########################################################################################
    // The window opens where it was left, at the size it had (owner request, 2026-11-20: "remember size and position") -
    // maximized again when it was, its size before kept - over CRT's window when that place is on no screen any more, and made to fit
    // a screen smaller than the size it had.
    // ###########################################################################################
    [Fact]
    public void The_window_opens_where_it_was_left_and_is_remembered_as_it_closes()
    {
        DraftSession session = this.OpenDraft();

        UiTest.Run(() =>
        {
            (ComponentPane pane, Window host) = Shown(session, new FakeBaselineScope());

            WindowPlace? remembered = null;
            pane.CaptureWindowPlace = () => new WindowPlace("Normal", 1200, 760, 40, 50);
            pane.RememberCaptureWindowPlace = place => remembered = place;

            BaselineCaptureWindow window = OpenPage(pane);
            Assert.Equal((1200d, 760d), (window.Width, window.Height));
            Assert.Equal(new PixelPoint(40, 50), window.Position);

            window.Width = 1250;
            window.Position = new PixelPoint(60, 70);
            Dispatcher.UIThread.RunJobs();
            window.Close();

            Assert.Equal(new WindowPlace("Normal", 1250, 760, 60, 70), remembered);

            // Maximized: opened maximized, and its size and place before kept for when it is restored.
            pane.CaptureWindowPlace = () => remembered! with { State = "Maximized" };
            window = OpenPage(pane);
            Assert.Equal(WindowState.Maximized, window.WindowState);
            window.Close();
            Assert.Equal(new WindowPlace("Maximized", 1250, 760, 60, 70), remembered);

            // A place on no screen: over CRT's window, at the size it had.
            pane.CaptureWindowPlace = () => new WindowPlace("Normal", 1200, 760, 1_000_000, 1_000_000);
            window = OpenPage(pane);
            Assert.Equal(WindowStartupLocation.CenterOwner, window.WindowStartupLocation);
            Assert.NotEqual(new PixelPoint(1_000_000, 1_000_000), window.Position);
            Assert.Equal(1200d, window.Width);
            window.Close();

            // Left larger than the screen it opens on: made to fit it, its foot - the button bar - on the screen (code review,
            // 2026-11-21: left on a large monitor, it opened off the bottom of a laptop's).
            pane.CaptureWindowPlace = () => new WindowPlace("Normal", 1200, 100_000, 40, 50);
            window = OpenPage(pane);
            Avalonia.Platform.Screen screen = window.Screens.ScreenFromPoint(new PixelPoint(40, 50))!;
            double foot = window.Position.Y + ((window.Height + DialogPlacement.FrameAllowance.Height) * screen.Scaling);
            Assert.True(window.Height < 100_000);
            Assert.True(foot <= screen.WorkingArea.Bottom, $"its foot at {foot}, the screen's at {screen.WorkingArea.Bottom}");
            window.Close();

            host.Close();
        });
    }

    // ###########################################################################################
    // THE LINES FOLLOW THE DRAFT (code review, 2026-11-21): an "Undo" of a capture takes its line back - not captured, not counted,
    // not framed on the case, no baseline - and a baseline another editor adds meanwhile gets a line of its own, in its pin's place,
    // checked as that pin was; "Capture again" on it captures into it.
    // ###########################################################################################
    [Fact]
    public async Task An_undo_of_a_capture_takes_its_line_back_and_a_baseline_added_meanwhile_gets_its_own()
    {
        DraftSession session = this.OpenDraft();
        var scope = new FakeBaselineScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            PinoutDrawing drawing = In<PinoutDrawing>(window, "CasePinout");

            window.PickPins(pins => pins.Where(pin => pin.Pin == "5").ToList());
            BaselineCaptureTarget pin5 = window.TargetsForTests[4];
            Assert.Same(pin5, window.CurrentForTests);

            await CaptureAndSet(window);
            Assert.True(pin5.IsCaptured);
            Assert.Equal(3, Baselines(session).Count);
            Assert.Equal([5], drawing.DonePinsForTests);

            Assert.True(session.Undo());
            Dispatcher.UIThread.RunJobs();

            Assert.Equal(2, Baselines(session).Count);
            Assert.Same(pin5, window.TargetsForTests[4]);
            Assert.False(pin5.IsCaptured);
            Assert.Null(pin5.Row);
            Assert.Equal("No baseline yet", pin5.StateText);
            Assert.Equal("0 of 1 checked baseline captured", Said(window, "ProgressText"));
            Assert.Empty(drawing.DonePinsForTests);

            // A "Redo" brings it back: captured again (code review, 2026-11-21) - and taken back once more.
            Assert.True(session.Redo());
            Dispatcher.UIThread.RunJobs();
            Assert.True(pin5.IsCaptured);
            Assert.NotNull(pin5.Row);
            Assert.Equal("1 of 1 checked baseline captured", Said(window, "ProgressText"));
            Assert.Equal([5], drawing.DonePinsForTests);

            Assert.True(session.Undo());
            Dispatcher.UIThread.RunJobs();
            Assert.False(pin5.IsCaptured);

            // Another editor gives pin 5 a baseline: its own line, in the place of pin 5's new one, checked as that was.
            AddBaseline(session, new ComponentImageEntry { BoardLabel = "U27", Pin = "5", Name = "2A", File = "Scope baseline/U27_3.png", TimeDiv = "2us" });
            Dispatcher.UIThread.RunJobs();

            Assert.Equal(14, window.TargetsForTests.Count);
            BaselineCaptureTarget added = window.TargetsForTests[4];
            Assert.NotSame(pin5, added);
            Assert.Equal(("5  2A", "Has a baseline", true), (added.Label, added.StateText, added.IsPicked));
            Assert.Same(pane.BaselinesForTests[2], added.Row);

            // "Capture again" on it: its line, the oscilloscope set as it was measured, the capture waiting - set, into it.
            await pane.CaptureAgainInWindowAsync(pane.BaselinesForTests[2]);
            Assert.Same(added, window.CurrentForTests);
            Assert.Equal(("5", "2us"), (scope.Applied[^1].Pin, scope.Applied[^1].TimeDiv));
            Assert.True(added.IsWaiting);
            Assert.Equal("Scope baseline/U27_3.png", Baselines(session)[2].File);
            await SetWaiting(window);
            Assert.Equal(3, Baselines(session).Count);
            Assert.StartsWith("Scope baseline/U27_5_2A", Baselines(session)[2].File, StringComparison.Ordinal);
            Assert.True(added.IsCaptured);

            await Settled(pane, window);
            window.LetGo();
            host.Close();
        });
    }

    // ###########################################################################################
    // A pin clicked on the case picks EVERY line of it - a pin measured twice has two (code review, 2026-11-21: only the first was
    // picked, and the second never visited) - and the quick picks ask whether a pin has a baseline as it is NOW: one given its first
    // in this window is one "with", no longer one "without".
    // ###########################################################################################
    [Fact]
    public async Task A_pin_clicked_on_the_case_picks_every_line_of_it_and_the_quick_picks_go_by_the_baselines_now()
    {
        DraftSession session = this.OpenDraft();

        await UiTest.RunAsync(async () =>
        {
            AddBaseline(session, new ComponentImageEntry { BoardLabel = "U27", Pin = "3 [running]", Name = "1Y", File = "Scope baseline/U27_3.png" });

            (ComponentPane pane, Window host) = Shown(session, new FakeBaselineScope());
            BaselineCaptureWindow window = Open(pane);
            Assert.Equal(15, window.TargetsForTests.Count);

            Click(In<Button>(window, "PickNoPinButton"));
            In<PinoutDrawing>(window, "CasePinout").RaiseEvent(new PinPickedEventArgs(PinoutDrawing.PinPickedEvent, 3));
            Assert.Equal(["3", "3 [running]"], Picked(window));

            // Pin 2 given its first baseline in this window.
            window.PickPins(pins => pins.Where(pin => pin.Pin == "2").ToList());
            await CaptureAndSet(window);
            Assert.True(window.TargetsForTests[1].IsCaptured);

            Click(In<Button>(window, "PickWithBaselineButton"));
            Assert.Contains("2", Picked(window));

            Click(In<Button>(window, "PickWithoutBaselineButton"));
            Assert.DoesNotContain("2", Picked(window));

            await Settled(pane, window);
            window.LetGo();
            host.Close();
        });
    }

    // ###########################################################################################
    // A CAPTURE STILL BEING TAKEN AS THE WINDOW CLOSES IS NOT KEPT (code review, 2026-11-21): the window's own close is covered by no
    // "please wait", and a screen coming in after it was held by a closed window and left in the user's folder for good.
    // ###########################################################################################
    [Fact]
    public async Task A_capture_that_comes_in_after_the_window_closed_is_not_kept()
    {
        DraftSession session = this.OpenDraft();
        var scope = new FakeBaselineScope { CaptureGate = new TaskCompletionSource<byte[]?>() };

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);

            var written = new List<string>();
            pane.CaptureWrittenForTests = written.Add;

            Task capturing = window.CaptureCurrentAsync();
            await Until(() => scope.Captures == 1, "the capture asked of the oscilloscope");

            // It closes at once.
            window.Close();
            Assert.False(window.IsVisible);

            scope.CaptureGate.SetResult(FakeBaselineScope.Png);
            await capturing;

            // The screen let go of, nothing in the draft.
            string screen = Assert.Single(written);
            Assert.False(File.Exists(screen));
            Assert.DoesNotContain(window.TargetsForTests, target => target.IsCapturedHere);
            Assert.Equal("Scope baseline/U27_1.png", Baselines(session)[0].File);

            await window.ImagesReadForTests;
            await pane.ThumbnailsLoadedForTests;
            host.Close();
        });
    }

    // ###########################################################################################
    // QUITTING CRT WITH A CAPTURE WAITING ASKS FIRST (owner request, 2026-12-10 - a capture waits to be set as the pin's baseline): the
    // window, owned by CRT's, calls the quitting off and asks; "Cancel" leaves both open and the capture waiting, and answered, the
    // capture set, CRT goes on closing - this window with it, the baseline in the draft and nothing left in the user's folder. With
    // nothing waiting nothing is asked.
    // ###########################################################################################
    [Fact]
    public async Task Quitting_with_a_capture_waiting_asks_first_and_goes_on_once_answered()
    {
        DraftSession session = this.OpenDraft();
        var scope = new FakeBaselineScope { Settings = new ScopeSettingsReading(0.0002, null, null) };

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);

            string? kept = null;
            pane.CaptureWrittenForTests = path => kept = path;
            Assert.True(await window.CaptureCurrentAsync());
            await Settled(pane, window);

            var answers = new Queue<CapturesWaitingChoice>([CapturesWaitingChoice.Cancel, CapturesWaitingChoice.Set]);
            int asked = 0;
            window.AskAboutWaitingForTests = count =>
            {
                asked++;
                Assert.Equal(1, count);
                return Task.FromResult(answers.Dequeue());
            };

            bool crtAsked = false;
            host.Closing += (_, e) => crtAsked |= !e.Cancel;

            // "Cancel": CRT stays, and the capture waits on.
            host.Close();
            await window.AskingForTests;
            Assert.Equal(1, asked);
            Assert.True(host.IsVisible);
            Assert.True(window.IsVisible);
            Assert.True(window.TargetsForTests[0].IsWaiting);
            Assert.Equal("Scope baseline/U27_1.png", Baselines(session)[0].File);
            Assert.True(File.Exists(kept));

            // Set: into the draft, and the quitting goes on.
            host.Close();
            await window.AskingForTests;
            Dispatcher.UIThread.RunJobs();
            Assert.Equal(2, asked);
            Assert.True(crtAsked);
            Assert.False(host.IsVisible);
            Assert.False(window.IsVisible);
            Assert.Null(pane.CaptureWindowForTests);
            Assert.StartsWith("Scope baseline/U27_1_1A", Baselines(session)[0].File, StringComparison.Ordinal);
            Assert.Equal("200us", Baselines(session)[0].TimeDiv);
            Assert.False(File.Exists(kept));
        });
    }

    // ###########################################################################################
    // A CAPTURE WAITING HOLDS THE PANE ON ITS COMPONENT (code review, 2026-11-22, back with the waiting capture on 2026-12-10): asked to
    // leave it - another component, part, the table, "Clear", an update installed - the pane stays and the window asks, once however
    // often it is asked meanwhile; another region is refused alike, the region the captures were taken in is not. Answered "Throw them
    // away", nothing holds it any more and the window stays open. With nothing waiting nothing holds it.
    // ###########################################################################################
    [Fact]
    public async Task A_capture_waiting_holds_the_pane_on_its_component_and_the_window_asks()
    {
        DraftSession session = this.OpenDraft();
        var scope = new FakeBaselineScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);

            Assert.False(pane.KeepsItselfOpen());

            string? kept = null;
            pane.CaptureWrittenForTests = path => kept = path;
            Assert.True(await window.CaptureCurrentAsync());
            await Settled(pane, window);

            var answer = new TaskCompletionSource<CapturesWaitingChoice>();
            int asked = 0;
            window.AskAboutWaitingForTests = _ =>
            {
                asked++;
                return answer.Task;
            };

            Assert.True(pane.KeepsItselfOpen());
            Assert.True(pane.KeepsItselfOpen());
            Assert.False(pane.KeepsWaitingCaptures(window.RunRegion));
            Assert.True(pane.KeepsWaitingCaptures(window.RunRegion + "x"));
            await Until(() => asked == 1, "the question asked");

            answer.SetResult(CapturesWaitingChoice.ThrowAway);
            await window.AskingForTests;
            Assert.Equal(1, asked);
            Assert.True(window.IsVisible);
            Assert.False(window.TargetsForTests[0].IsWaiting);
            Assert.False(File.Exists(kept));
            Assert.Equal("Scope baseline/U27_1.png", Baselines(session)[0].File);
            Assert.False(pane.KeepsItselfOpen());

            await Settled(pane, window);
            window.LetGo();
            host.Close();
        });
    }

    // ###########################################################################################
    // *** A CLOSE COMING WHILE THE PANE'S QUESTION IS OPEN IS MADE ONCE IT IS ANSWERED (code review, 2026-12-11). *** The pane asks
    // about a capture waiting, closing nothing - and CRT quit meanwhile was called off for good: answered, CRT stayed open. "Cancel"
    // keeps it open; another answer closes it, and the window with it, asked once.
    // ###########################################################################################
    [Fact]
    public async Task Quitting_while_the_pane_asks_about_a_capture_waiting_goes_on_once_answered()
    {
        DraftSession session = this.OpenDraft();
        var scope = new FakeBaselineScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            Assert.True(await window.CaptureCurrentAsync());
            await Settled(pane, window);

            var answers = new Queue<TaskCompletionSource<CapturesWaitingChoice>>([new(), new()]);
            TaskCompletionSource<CapturesWaitingChoice>? asked = null;
            int questions = 0;
            window.AskAboutWaitingForTests = _ =>
            {
                questions++;
                asked = answers.Dequeue();
                return asked.Task;
            };

            // "Cancel": CRT stays, though it was quit meanwhile.
            Assert.True(pane.KeepsItselfOpen());
            await Until(() => questions == 1, "The pane's question is not asked.");
            host.Close();
            Assert.True(host.IsVisible);
            asked!.SetResult(CapturesWaitingChoice.Cancel);
            await window.AskingForTests;
            Dispatcher.UIThread.RunJobs();
            Assert.True(host.IsVisible);
            Assert.True(window.TargetsForTests[0].IsWaiting);

            // Answered, the quitting made: CRT and the window closed, asked once.
            Assert.True(pane.KeepsItselfOpen());
            await Until(() => questions == 2, "The pane's question is not asked again.");
            host.Close();
            asked!.SetResult(CapturesWaitingChoice.ThrowAway);
            await window.AskingForTests;
            Dispatcher.UIThread.RunJobs();
            Assert.Equal(2, questions);
            Assert.False(host.IsVisible);
            Assert.False(window.IsVisible);
            Assert.Equal("Scope baseline/U27_1.png", Baselines(session)[0].File);
        });
    }

    // ###########################################################################################
    // A CAPTURE WAITING WHOSE BASELINE GOES - deleted by another editor - goes with its line, and is NAMED IN THE LOG as nobody was asked
    // (code review, 2026-12-11: it went without a word).
    // ###########################################################################################
    [Fact]
    public async Task A_capture_waiting_whose_baseline_goes_is_thrown_away_and_named_in_the_log()
    {
        DraftSession session = this.OpenDraft();
        var scope = new FakeBaselineScope();
        var logged = new List<(LogCategory Category, string Message)>();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);

            string? kept = null;
            pane.CaptureWrittenForTests = path => kept = path;
            Assert.True(await window.CaptureCurrentAsync());
            await Settled(pane, window);
            Assert.True(window.TargetsForTests[0].IsWaiting);

            Logger.SeenForTests = (category, message) => logged.Add((category, message));

            try
            {
                session.Apply("Another editor", content => content with
                {
                    Board = content.Board.WithComponentSections(
                        componentImages: [.. content.Board.ComponentImages.Where(image => image.File != "Scope baseline/U27_1.png")]),
                });
                Dispatcher.UIThread.RunJobs();
            }
            finally
            {
                Logger.SeenForTests = null;
            }

            Assert.Equal(0, window.WaitingForTests);
            Assert.False(File.Exists(kept));
            Assert.Contains(logged, line => line.Category == LogCategory.WARN && line.Message.Contains("thrown away as its line went", StringComparison.Ordinal));

            await Settled(pane, window);
            window.LetGo();
            host.Close();
        });
    }

    // ###########################################################################################
    // NO KEY WHILE THE WINDOW WAITS (code review, 2026-11-21): a capture waits for the oscilloscope to be set for its pin, with no
    // "please wait" up yet - and Left then set it for another pin before the screen and the settings were read, so the capture was
    // stored with that pin's settings. And Enter in the virtual oscilloscope is the capture wherever the keyboard is - on a button a
    // click left it on too, never that button's - and Space on a line's checkbox checks it.
    // ###########################################################################################
    [Fact]
    public async Task No_key_works_while_the_window_waits_and_Enter_is_the_capture_wherever_the_keyboard_is()
    {
        DraftSession session = this.OpenDraft();
        var scope = new FakeBaselineScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            BaselineRunWindow virtualScope = VirtualScope(window);
            virtualScope.CaptureButton.Focus();

            void Hit(Key key, PhysicalKey physical) => window.KeyPress(key, RawInputModifiers.None, physical, keySymbol: null);
            void HitScope(Key key, PhysicalKey physical) => virtualScope.KeyPress(key, RawInputModifiers.None, physical, keySymbol: null);

            // The oscilloscope slow to be set for pin 1: the capture waits for it.
            var applying = new TaskCompletionSource();
            scope.ApplyGate = applying;
            window.GoTo(0, setScope: true);
            Task<bool> capturing = window.CaptureCurrentAsync();

            int applied = scope.Applied.Count;
            HitScope(Key.Left, PhysicalKey.ArrowLeft);
            HitScope(Key.Up, PhysicalKey.ArrowUp);
            HitScope(Key.Enter, PhysicalKey.Enter);
            Hit(Key.Left, PhysicalKey.ArrowLeft);
            Assert.Equal(0, window.CurrentIndexForTests);
            Assert.Equal(applied, scope.Applied.Count);
            Assert.Empty(scope.TriggerSteps);

            scope.ApplyGate = null;
            applying.SetResult();
            Assert.True(await capturing);
            Assert.True(window.TargetsForTests[0].IsCapturedHere);
            Assert.Equal(1, scope.Captures);

            // Enter is the footswitch's capture wherever the keyboard is in the virtual oscilloscope - on a button a click left it on too,
            // never that button's.
            window.GoTo(2, setScope: false);
            virtualScope.PreviousButton.Focus();
            HitScope(Key.Enter, PhysicalKey.Enter);
            await Until(() => scope.Captures == 2 && !window.IsBusy && window.TargetsForTests[2].IsCapturedHere, "Enter's capture taken");
            Assert.Equal(2, window.CurrentIndexForTests);

            // Space on a line's checkbox checks it - the pin shown stays.
            Control line = In<ListBox>(window, "TargetsList").ContainerFromIndex(4)!;
            CheckBox check = line.GetVisualDescendants().OfType<CheckBox>().First();
            window.Activate();
            check.Focus();
            Hit(Key.Space, PhysicalKey.Space);
            window.KeyRelease(Key.Space, RawInputModifiers.None, PhysicalKey.Space, keySymbol: null);
            Dispatcher.UIThread.RunJobs();
            Assert.True(window.TargetsForTests[4].IsPicked);
            Assert.Equal(2, window.CurrentIndexForTests);
            Assert.Equal(2, scope.Captures);

            await Settled(pane, window);
            window.LetGo();
            host.Close();
        });
    }

    // ###########################################################################################
    // A BASELINE THE PANE HOLDS BACK TAKES NO CAPTURE AS ITS BASELINE (code review, 2026-11-21: it read as accepted and the screen was
    // gone): its signal name emptied, the capture waits as any does, and set as the baseline it is said not to go in and why - nothing
    // changes in the draft, and the capture waits on, its screen kept, to be set once the name is there.
    // ###########################################################################################
    [Fact]
    public async Task A_baseline_held_back_takes_no_capture_as_its_baseline_and_says_why()
    {
        DraftSession session = this.OpenDraft();
        var scope = new FakeBaselineScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);

            // Pin 3's signal name emptied in the pane: held back there.
            pane.BaselinesForTests[1].Name = "";
            pane.CommitHeld();

            string? kept = null;
            pane.CaptureWrittenForTests = path => kept = path;
            Assert.True(window.GoToPin("3", pickIt: false));
            Assert.True(await window.CaptureCurrentAsync());
            Assert.True(window.TargetsForTests[2].IsWaiting);

            Assert.False(await window.SetAllWaitingAsync());

            Assert.Equal(
                ComponentPaneWording.BaselineHeldBack("An oscilloscope baseline needs its signal name."),
                In<TextBlock>(window, "ProblemText").Text);
            Assert.True(In<TextBlock>(window, "ProblemText").IsVisible);
            Assert.False(window.TargetsForTests[2].IsCaptured);
            Assert.True(window.TargetsForTests[2].IsWaiting);
            Assert.NotNull(kept);
            Assert.True(File.Exists(kept));
            Assert.Equal("Scope baseline/U27_3.png", Baselines(session)[1].File);

            await Settled(pane, window);
            window.LetGo();
            host.Close();
        });
    }

    // ###########################################################################################
    // THE OSCILLOSCOPE BACK IS SET FOR THE PIN SHOWN (code review, 2026-11-21): a pin moved to while it was gone was captured with
    // the oscilloscope as it was set for the pin before.
    // ###########################################################################################
    [Fact]
    public void The_oscilloscope_back_is_set_for_the_pin_shown()
    {
        DraftSession session = this.OpenDraft();
        var scope = new FakeBaselineScope();

        UiTest.Run(() =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            Assert.Equal("1", scope.Applied[^1].Pin);

            pane.ShowScopeConnected(false);
            window.GoTo(2, setScope: true);
            int applied = scope.Applied.Count;

            pane.ShowScopeConnected(true);
            Assert.Equal(applied + 1, scope.Applied.Count);
            Assert.Equal(("3", "1us"), (scope.Applied[^1].Pin, scope.Applied[^1].TimeDiv));

            // Still connected, told again: nothing sent again.
            pane.ShowScopeConnected(true);
            Assert.Equal(applied + 1, scope.Applied.Count);

            window.LetGo();
            host.Close();
        });
    }

    // ###########################################################################################
    // ON A BOARD WITH REGIONS A NEW PIN'S CAPTURE GOES INTO THE REGION SHOWN - and its "Region" says so, in its fields and among the
    // facts the virtual oscilloscope shows ("Applies to" until 2026-12-06 - owner request: "Applies to (which should be renamed to
    // "Region")"); one rule for both (BaselineSettingWords.Captured).
    // ###########################################################################################
    [Fact]
    public async Task On_a_board_with_regions_a_new_pins_capture_goes_into_the_region_shown_and_says_it()
    {
        DraftSession session = this.OpenDraft();

        await UiTest.RunAsync(async () =>
        {
            session.Apply("Regions", content => content with { Board = content.Board.WithRegions(["PAL", "NTSC"]) });

            (ComponentPane pane, Window host) = Shown(session, new FakeBaselineScope());
            BaselineCaptureWindow window = Open(pane);

            window.PickPins(pins => pins.Where(pin => pin.Pin == "5").ToList());
            await CaptureAndSet(window);

            Assert.Equal(("5", "PAL"), (Baselines(session)[^1].Pin, Baselines(session)[^1].Region));
            Assert.Equal("PAL", window.FactShownForTests(ComponentPaneWording.FactRegion));
            Assert.True(In<ComboBox>(window, "EditRegionBox").IsVisible);
            Assert.Equal("PAL", In<ComboBox>(window, "EditRegionBox").SelectedItem);
            Assert.Equal("Region", In<TextBlock>(window, "EditRegionLabel").Text);

            await Settled(pane, window);
            window.LetGo();
            host.Close();
        });
    }

    // ###########################################################################################
    // NOR DOES THE MOUSE MOVE TO ANOTHER PIN WHILE A CAPTURE IS UNDER WAY (code review, 2026-11-21: "Previous pin" clicked while the
    // oscilloscope was still being set for the pin captured set it for another, and the screen was stored with that pin's settings):
    // the virtual oscilloscope's "Previous pin", a line clicked, a quick pick and a pin clicked on the case all wait. And the case is
    // drawn again as the pane's package changes - a pin it adds is one to click.
    // ###########################################################################################
    [Fact]
    public async Task No_click_moves_to_another_pin_while_a_capture_is_under_way_and_the_case_follows_the_package()
    {
        DraftSession session = this.OpenDraft();
        var scope = new FakeBaselineScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            PinoutDrawing drawing = In<PinoutDrawing>(window, "CasePinout");

            var applying = new TaskCompletionSource();
            scope.ApplyGate = applying;
            window.GoTo(0, setScope: true);
            Task capturing = window.CaptureCurrentAsync();

            // Waiting for the oscilloscope is a wait the contributor watches - said, under the "please wait" of the virtual oscilloscope,
            // where the capture is taken.
            BusyOverlay overlay = BusyOverlay.For(VirtualScope(window))!;
            Assert.True(overlay.IsBusy);
            Assert.Equal(CrtWaitWording.SettingOscilloscope, overlay.Message);

            int applied = scope.Applied.Count;
            Click(VirtualScope(window).PreviousButton);
            In<ListBox>(window, "TargetsList").SelectedIndex = 2;
            Click(In<Button>(window, "PickEveryPinButton"));
            drawing.RaiseEvent(new PinPickedEventArgs(PinoutDrawing.PinPickedEvent, 7));

            Assert.Equal(0, window.CurrentIndexForTests);
            Assert.Equal(0, In<ListBox>(window, "TargetsList").SelectedIndex);
            Assert.Equal(["1", "3"], Picked(window));
            Assert.Equal(applied, scope.Applied.Count);

            scope.ApplyGate = null;
            applying.SetResult();
            await capturing;
            Assert.True(window.TargetsForTests[0].IsCapturedHere);

            // A DIP-16 now: the case has its pins 15 and 16 to click.
            Assert.Equal(14, drawing.LayoutForTests!.Pins.Count);
            Get<AutoCompleteBox>(pane, "PackageBox").Text = "DIP-16";
            pane.CommitHeld();
            Assert.Equal(16, window.TargetsForTests.Count(target => target.Step.Pin.Number is not null));
            Assert.Equal(16, drawing.LayoutForTests!.Pins.Count);

            await Settled(pane, window);
            window.LetGo();
            host.Close();
        });
    }

    // ###########################################################################################
    // THE WINDOW FITS THE SCREEN OF CRT'S WINDOW THE FIRST TIME TOO (code review, 2026-11-22: at its 1280 x 860, a laptop of 768 had
    // its button bar and keys under the screen's edge) - and a place kept on no screen any more is fitted to that screen.
    // ###########################################################################################
    [Fact]
    public void The_window_fits_the_screen_it_opens_on_with_no_place_kept_or_one_on_no_screen()
    {
        DraftSession session = this.OpenDraft();

        UiTest.Run(() =>
        {
            (ComponentPane pane, Window host) = Shown(session, new FakeBaselineScope());

            // A laptop's 1366 x 728 working area: 728 high less the frame's 40, as wide as it was.
            pane.CaptureWindowScreenForTests = (new PixelRect(0, 0, 1366, 728), 1.0);
            BaselineCaptureWindow window = OpenPage(pane);
            Assert.Equal((1280d, 688d), (window.Width, window.Height));
            window.Close();

            pane.CaptureWindowPlace = () => new WindowPlace("Normal", 1200, 1000, 1_000_000, 1_000_000);
            window = OpenPage(pane);
            Assert.Equal((1200d, 688d), (window.Width, window.Height));
            window.Close();

            host.Close();
        });
    }

    // ###########################################################################################
    // ONLY THE LAST PIN SHOWN GOES TO THE OSCILLOSCOPE (code review, 2026-11-22: each pin passed - Left held, "1" then "2" typed - queued
    // a set-up of its own, and a capture waited for them all while the oscilloscope stepped through pins nobody looked at): one set-up
    // at a time, the latest waiting, and a capture takes the pin shown last.
    // ###########################################################################################
    [Fact]
    public async Task Only_the_last_pin_shown_is_sent_to_the_oscilloscope()
    {
        DraftSession session = this.OpenDraft();
        var scope = new FakeBaselineScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            int before = scope.Applied.Count;

            // Pins 1 and 3 - the two with a baseline - shown in turn while the first set-up is still going out.
            var applying = new TaskCompletionSource();
            scope.ApplyGate = applying;
            window.GoTo(2, setScope: true);
            window.GoTo(0, setScope: true);
            window.GoTo(2, setScope: true);
            window.GoTo(0, setScope: true);
            window.GoTo(2, setScope: true);

            Assert.Equal(before + 1, scope.Applied.Count);

            scope.ApplyGate = null;
            applying.SetResult();
            await window.CaptureCurrentAsync();

            Assert.Equal(before + 2, scope.Applied.Count);
            Assert.Equal(("3", "1us"), (scope.Applied[^1].Pin, scope.Applied[^1].TimeDiv));
            Assert.True(window.TargetsForTests[2].IsCapturedHere);

            await Settled(pane, window);
            window.LetGo();
            host.Close();
        });
    }

    // ###########################################################################################
    // ANOTHER LINE SHOWN IN PLACE OF ONE GONE IS SET FOR (code review, 2026-11-22): the baseline shown taken away - deleted, or given
    // another pin - the window showed the pin's other baseline, but the oscilloscope stayed set for the one gone, and Enter captured it
    // with those settings.
    // ###########################################################################################
    [Fact]
    public void Another_line_shown_in_place_of_one_gone_sets_the_oscilloscope_for_it()
    {
        DraftSession session = this.OpenDraft();
        var scope = new FakeBaselineScope();

        UiTest.Run(() =>
        {
            // Pin 3 with a second baseline, at 2us.
            AddBaseline(session, new ComponentImageEntry { BoardLabel = "U27", Pin = "3", Name = "1Y", File = "Scope baseline/U27_1.png", TimeDiv = "2us", VoltsDiv = "1V", TriggerLevelVolts = "1.5V" });

            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);

            int first = window.TargetsForTests.ToList().FindIndex(target => target.Row?.Committed.TimeDiv == "1us");
            window.GoTo(first, setScope: true);
            Assert.Equal("1us", scope.Applied[^1].TimeDiv);

            // The 1us baseline taken away by another editor: the 2us one is shown, and the oscilloscope set for it.
            session.Apply("Another editor", content => content with
            {
                Board = content.Board.WithComponentSections(
                    componentImages: content.Board.ComponentImages.Where(image => !(image.Pin == "3" && image.TimeDiv == "1us")).ToList()),
            });
            Dispatcher.UIThread.RunJobs();

            Assert.Equal("2us", window.CurrentForTests!.Row!.Committed.TimeDiv);
            Assert.Equal(("3", "2us"), (scope.Applied[^1].Pin, scope.Applied[^1].TimeDiv));

            window.LetGo();
            host.Close();
        });
    }

    // ###########################################################################################
    // WITH NO LINE LEFT, NO PIN IS SHOWN (code review, 2026-11-22: every pin and baseline taken away in the pane, the window kept the
    // pin before - its heading, fields, picture and name box), and there is nothing to capture.
    // ###########################################################################################
    [Fact]
    public void With_no_line_left_no_pin_is_shown_and_nothing_can_be_captured()
    {
        DraftSession session = this.OpenDraft();

        UiTest.Run(() =>
        {
            (ComponentPane pane, Window host) = Shown(session, new FakeBaselineScope());
            BaselineCaptureWindow window = Open(pane);
            Assert.NotEqual(string.Empty, Said(window, "CurrentText"));

            // Another editor takes its case, its type number, its pins and its baselines away: nothing to go round.
            session.Apply("Another editor", content =>
            {
                BoardData board = ComponentPaneEdits.WithField(content.Board, "U27", "PAL", ComponentField.Package, string.Empty);
                board = ComponentPaneEdits.WithField(board, "U27", "PAL", ComponentField.TechnicalNameOrValue, string.Empty);

                return content with
                {
                    Board = board.WithComponentSections(
                        componentPins: board.ComponentPins.Where(pin => pin.BoardLabel != "U27").ToList(),
                        componentImages: board.ComponentImages.Where(image => image.BoardLabel != "U27").ToList()),
                };
            });
            Dispatcher.UIThread.RunJobs();

            Assert.Empty(window.TargetsForTests);
            Assert.Equal(string.Empty, Said(window, "CurrentText"));
            Assert.Equal(string.Empty, In<TextBlock>(window, "CurrentDetails").Text);
            Assert.False(In<StackPanel>(window, "NamePanel").IsVisible);
            Assert.Null(window.FactShownForTests(ComponentPaneWording.FactPin));
            Assert.Null(In<Image>(window, "CurrentImage").Source);
            Assert.False(OnScope<Button>(window, "CaptureButton").IsEnabled);
            Assert.False(In<Button>(window, "RunButton").IsEnabled);
            Assert.False(In<Grid>(window, "EditGrid").IsVisible);

            window.LetGo();
            host.Close();
        });
    }

    // ###########################################################################################
    // THE FIELDS OF THE BASELINE SHOWN ARE CHANGED HERE (owner request, 2026-12-06: "I need to be able to overwrite all values manually -
    // or at least these fields: Signal name, Expected reading, Machine state, Note, T/DIV (only if capture is "image"), V/DIV (only if
    // capture is "image"), Trigger level (only if capture is "image"), Applies to (which should be renamed to "Region")"): the pane's own
    // baseline row, into the draft as a box is left, Enter is pressed in one or another pin is shown - ONE step for what changed. A deep
    // capture's T/DIV, V/DIV and trigger level are its view's: shown, greyed out, and why said.
    // ###########################################################################################
    [Fact]
    public void The_fields_of_the_baseline_shown_are_changed_here_and_go_into_the_draft()
    {
        DraftSession session = this.OpenDraft();

        UiTest.Run(() =>
        {
            AddBaseline(session, new ComponentImageEntry { BoardLabel = "U27", Pin = "5", Name = "2A", Recording = "Scope baseline/U27_5.crtrec", TimeDiv = "2us", VoltsDiv = "1V", TriggerLevelVolts = "1.5V" });

            (ComponentPane pane, Window host) = Shown(session, new FakeBaselineScope());
            BaselineCaptureWindow window = Open(pane);
            Button elsewhere = In<Button>(window, "CloseCaptureButton");

            void Type(Control box, Action set)
            {
                box.Focus();
                set();
                elsewhere.Focus();
                Dispatcher.UIThread.RunJobs();
            }

            // Pin 1's baseline, its fields the pane's very row.
            Assert.Equal(0, window.CurrentIndexForTests);
            Grid fields = In<Grid>(window, "EditGrid");
            Assert.True(fields.IsVisible);
            Assert.Same(pane.BaselinesForTests[0], fields.DataContext);
            Assert.Equal(("1", "1A", "50us"), (In<TextBlock>(window, "EditPinText").Text, In<TextBox>(window, "EditNameBox").Text, In<AutoCompleteBox>(window, "EditTimeDivBox").Text));
            Assert.True(In<AutoCompleteBox>(window, "EditTimeDivBox").IsEnabled);
            Assert.False(In<TextBlock>(window, "RecordingSettingsText").IsVisible);

            // A box left: into the draft, one step.
            TextBox name = In<TextBox>(window, "EditNameBox");
            Type(name, () => name.Text = "1A out");
            Assert.Equal("1A out", Baselines(session)[0].Name);
            Assert.Equal(DraftStepWording.ComponentBaselines("U27"), session.UndoDescription);
            Assert.Equal("1  1A out", window.TargetsForTests[0].Label);

            AutoCompleteBox reading = In<AutoCompleteBox>(window, "EditReadingBox");
            Type(reading, () => reading.Text = "Pulsing");
            TextBox machine = In<TextBox>(window, "EditMachineStateBox");
            Type(machine, () => machine.Text = "Running a game");
            AutoCompleteBox timeDiv = In<AutoCompleteBox>(window, "EditTimeDivBox");
            Type(timeDiv, () => timeDiv.Text = "100us");
            AutoCompleteBox voltsDiv = In<AutoCompleteBox>(window, "EditVoltsDivBox");
            Type(voltsDiv, () => voltsDiv.Text = "2V");
            TextBox trigger = In<TextBox>(window, "EditTriggerLevelBox");
            Type(trigger, () => trigger.Text = "0.8V");

            ComponentImageEntry changed = Baselines(session)[0];
            Assert.Equal(
                ("Pulsing", "Running a game", "100us", "2V", "0.8V"),
                (changed.ExpectedOscilloscopeReading, changed.MachineState, changed.TimeDiv, changed.VoltsDiv, changed.TriggerLevelVolts));
            Assert.Equal("100µs", window.FactShownForTests(ComponentPaneWording.FactTimeDiv));

            // Enter in a box of one line puts it in too - the box keeping the keyboard.
            name.Focus();
            name.Text = "1A again";
            window.KeyPress(Key.Enter, RawInputModifiers.None, PhysicalKey.Enter, keySymbol: null);
            Dispatcher.UIThread.RunJobs();
            Assert.Equal("1A again", Baselines(session)[0].Name);
            Assert.False(window.IsRunningForTests);

            // Another pin shown puts in what was typed last.
            name.Text = "1A last";
            window.GoTo(2, setScope: false);
            Assert.Equal("1A last", Baselines(session)[0].Name);
            Assert.Same(pane.BaselinesForTests[1], fields.DataContext);

            // A deep capture's settings: its view's - shown, greyed out, and why said.
            Assert.True(window.GoToPin("5", pickIt: false));
            Assert.Equal("2us", In<AutoCompleteBox>(window, "EditTimeDivBox").Text);
            Assert.False(In<AutoCompleteBox>(window, "EditTimeDivBox").IsEnabled);
            Assert.False(In<AutoCompleteBox>(window, "EditVoltsDivBox").IsEnabled);
            Assert.False(In<TextBox>(window, "EditTriggerLevelBox").IsEnabled);
            Assert.True(In<TextBox>(window, "EditNameBox").IsEnabled);
            Assert.True(In<TextBlock>(window, "RecordingSettingsText").IsVisible);
            Assert.Equal(ComponentPaneWording.RecordingSettingsFromView, In<TextBlock>(window, "RecordingSettingsText").Text);
            Assert.StartsWith("Baseline capture", BoldRuns.TextOf(In<TextBlock>(window, "SingleHeaderText")), StringComparison.Ordinal);

            // No region on this board: no "Region" box.
            Assert.False(In<ComboBox>(window, "EditRegionBox").IsVisible);

            window.LetGo();
            host.Close();
        });
    }

    // ###########################################################################################
    // *** NO CAPTURE IS TAKEN WHILE ONE IS SET AS ITS BASELINE (a fourth code review, 2026-12-11). *** "Capture again" from the pane is
    // outside this window's wait: a capture of the same pin taken while its capture went in replaced it, the file being put deleted.
    // ###########################################################################################
    [Fact]
    public async Task No_capture_is_taken_while_a_capture_is_being_set_as_its_baseline()
    {
        DraftSession session = this.OpenDraft();
        var scope = new FakeBaselineScope();

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            Assert.True(await window.CaptureCurrentAsync());

            Task<bool>? duringTheSet = null;
            pane.FilesCopiedForTests = () =>
            {
                pane.FilesCopiedForTests = null;
                duringTheSet = window.CaptureCurrentAsync();
            };

            await SetWaiting(window);

            Assert.NotNull(duringTheSet);
            Assert.False(await duringTheSet!);
            Assert.Equal(1, scope.Captures);
            Assert.True(window.TargetsForTests[0].IsCaptured);
            Assert.False(window.TargetsForTests[0].IsWaiting);

            await Settled(pane, window);
            window.LetGo();
            host.Close();
        });
    }

    // ###########################################################################################
    // *** A SETTING TYPED WHILE AN IMAGE CAPTURE WAITS IS KEPT AS IT IS SET (a fourth code review, 2026-12-11). *** The fields are the
    // baseline the draft keeps until the capture is set: a V/DIV corrected there went into the old baseline, and "Set as baseline" wrote
    // the oscilloscope's reading over it. The other settings, not touched, are the oscilloscope's.
    // ###########################################################################################
    [Fact]
    public async Task A_setting_typed_while_an_image_capture_waits_is_kept_as_it_is_set()
    {
        DraftSession session = this.OpenDraft();
        var scope = new FakeBaselineScope { Settings = new ScopeSettingsReading(0.0001, 2, 1) };

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            Button elsewhere = In<Button>(window, "CloseCaptureButton");

            Assert.True(await window.CaptureCurrentAsync());
            Assert.True(window.TargetsForTests[0].IsWaiting);

            AutoCompleteBox voltsDiv = In<AutoCompleteBox>(window, "EditVoltsDivBox");
            voltsDiv.Focus();
            voltsDiv.Text = "5V";
            elsewhere.Focus();
            Dispatcher.UIThread.RunJobs();
            Assert.Equal("5V", Baselines(session)[0].VoltsDiv);

            await SetWaiting(window);

            ComponentImageEntry set = Baselines(session)[0];
            Assert.NotEqual("Scope baseline/U27_1.png", set.File);
            Assert.Equal(("100us", "5V", "1V"), (set.TimeDiv, set.VoltsDiv, set.TriggerLevelVolts));

            await Settled(pane, window);
            window.LetGo();
            host.Close();
        });
    }

    // ###########################################################################################
    // *** A SETTING TYPED WHILE A CAPTURE WAITS GOES BACK AS THE CAPTURE IS THROWN AWAY (code review loop, fifth round, 2026-12-11). ***
    // Typed for the capture, it went into the old baseline the draft keeps meanwhile - and "Throw them away" left the old picture saying
    // the capture's V/DIV. Captured again meanwhile, what the first capture found is put back; ONE step, which "Undo" takes back.
    // ###########################################################################################
    [Fact]
    public async Task A_setting_typed_while_a_capture_waits_goes_back_as_the_capture_is_thrown_away()
    {
        DraftSession session = this.OpenDraft();
        var scope = new FakeBaselineScope { Settings = new ScopeSettingsReading(0.0001, 2, 1) };

        await UiTest.RunAsync(async () =>
        {
            (ComponentPane pane, Window host) = Shown(session, scope);
            BaselineCaptureWindow window = Open(pane);
            Button elsewhere = In<Button>(window, "CloseCaptureButton");

            Assert.True(await window.CaptureCurrentAsync());

            AutoCompleteBox voltsDiv = In<AutoCompleteBox>(window, "EditVoltsDivBox");
            voltsDiv.Focus();
            voltsDiv.Text = "5V";
            elsewhere.Focus();
            Dispatcher.UIThread.RunJobs();
            Assert.Equal("5V", Baselines(session)[0].VoltsDiv);

            // Captured again: the one before let go of, and the V/DIV still the one to go back from.
            Assert.True(await window.CaptureCurrentAsync());
            Assert.True(window.TargetsForTests[0].IsWaiting);
            await Settled(pane, window);

            window.AskAboutWaitingForTests = _ => Task.FromResult(CapturesWaitingChoice.ThrowAway);
            Assert.True(pane.KeepsItselfOpen());
            await Until(() => !window.IsAskingAboutWaitingForTests, "The question is never answered.");
            await window.AskingForTests;
            Dispatcher.UIThread.RunJobs();

            ComponentImageEntry kept = Baselines(session)[0];
            Assert.False(window.TargetsForTests[0].IsWaiting);
            Assert.Equal("Scope baseline/U27_1.png", kept.File);
            Assert.Equal(("50us", "1V", "1.5V"), (kept.TimeDiv, kept.VoltsDiv, kept.TriggerLevelVolts));
            Assert.Equal("1V", voltsDiv.Text);

            // One step: "Undo" brings the typed V/DIV back.
            Assert.True(session.CanUndo);
            session.Undo();
            Assert.Equal("5V", Baselines(session)[0].VoltsDiv);

            await Settled(pane, window);
            window.LetGo();
            host.Close();
        });
    }

    // ###########################################################################################
    // A baseline's "Region" picked here moves it to that region (owner request, 2026-12-06): one step, the pane letting go of it as on
    // its own page - and the window, whose lines are of the region it opened in, no longer has a line of it.
    // ###########################################################################################
    [Fact]
    public void A_region_picked_for_the_baseline_shown_moves_it_to_that_region()
    {
        DraftSession session = this.OpenDraft();

        UiTest.Run(() =>
        {
            session.Apply("Regions", content => content with { Board = content.Board.WithRegions(["PAL", "NTSC"]) });

            (ComponentPane pane, Window host) = Shown(session, new FakeBaselineScope());
            BaselineCaptureWindow window = Open(pane);

            ComboBox region = In<ComboBox>(window, "EditRegionBox");
            Assert.True(region.IsVisible);
            Assert.Equal(pane.BaselinesForTests[0].AppliesTo, region.SelectedItem);

            region.SelectedItem = "NTSC";
            Dispatcher.UIThread.RunJobs();

            ComponentImageEntry moved = session.Content.Board.ComponentImages.Single(image => image.BoardLabel == "U27" && image.File == "Scope baseline/U27_1.png");
            Assert.Equal("NTSC", moved.Region);
            Assert.DoesNotContain(window.TargetsForTests, target => target.Row?.Committed.File == "Scope baseline/U27_1.png");
            Assert.Same(window, pane.CaptureWindowForTests);

            window.LetGo();
            host.Close();
        });
    }
}
